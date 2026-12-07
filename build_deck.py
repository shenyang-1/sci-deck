"""Lightweight incremental PPTX toolkit for scientific presentations & publication figures.

Works both as a declarative YAML builder (`python build_deck.py deck.yaml`)
and as a flexible Python library (`SlideCanvas` + `run_deck_builder`).
Default geometry unit is millimeters (`mm`), with `unit="pt"` also supported;
font sizes and stroke widths are always in points (`pt`).
"""

from __future__ import annotations

import argparse
import io
import json
import os
import re
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Callable

import yaml
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Mm, Pt

PT_PER_MM = 72.0 / 25.4
EMU_PER_INCH = 914400.0
SVG_EXT_URI = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
ASVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

DEFAULT_THEME = {
    "font_en": "Gill Sans MT",
    "font_zh": "Microsoft YaHei",
    "title_color": "#660874",
    "ink": "#1A1A1A",
    "muted": "#666666",
    "blue": "#216386",
    "teal": "#147C73",
    "accent": "#B65636",
    "arrow": "#888888",
    "divider": "#E0E0E0",
    "ph_bg": "#F9FAFB",
    "ph_bd": "#B8C4CC",
}

FIGURE_THEME = {
    **DEFAULT_THEME,
    "font_en": "Arial",
    "font_zh": None,
    "title_color": "#000000",
    "ink": "#000000",
    "muted": "#444444",
}

SYMBOLS = {
    "rightleftharpoons": "⇌",
    "Delta": "Δ",
    "alpha": "α",
    "beta": "β",
    "gamma": "γ",
    "delta": "δ",
    "rho": "ρ",
    "tau": "τ",
    "omega": "ω",
    "mu": "μ",
    "pm": "±",
    "times": "×",
    "to": "→",
    "le": "≤",
    "ge": "≥",
    "approx": "≈",
    "cdot": "·",
}

ALIGNS = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
SCRIPT_RE = re.compile(r"(\^\{[^}]+\}|_\{[^}]+\})")
SYMBOL_RE = re.compile(r"\\([A-Za-z]+)(?:\{\})?")


def rgb(color: str, theme: dict | None = None) -> RGBColor:
    val = (theme or DEFAULT_THEME).get(color, color)
    return RGBColor.from_string(val.lstrip("#"))


def parse_rich_text(text: str) -> list[tuple[str, str | None]]:
    """Expand light TeX symbols and ^{sup} / _{sub} into (chunk, script) runs."""
    expanded = SYMBOL_RE.sub(lambda m: SYMBOLS.get(m.group(1), m.group(0)), str(text))
    runs: list[tuple[str, str | None]] = []
    for part in SCRIPT_RE.split(expanded):
        if not part:
            continue
        if part.startswith("^{") and part.endswith("}"):
            runs.append((part[2:-1], "sup"))
        elif part.startswith("_{") and part.endswith("}"):
            runs.append((part[2:-1], "sub"))
        else:
            runs.append((part, None))
    return runs or [("", None)]


def set_east_asian_font(rPr, typeface: str) -> None:
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = OxmlElement("a:ea")
        latin = rPr.find(qn("a:latin"))
        if latin is not None:
            latin.addnext(ea)
        else:
            rPr.append(ea)
    ea.set("typeface", typeface)


def write_rich_text(
    tf, text: str, theme: dict, size: float, color: str, bold: bool = False,
    align: str = "left", font_en: str | None = None,
) -> None:
    tf.word_wrap = True
    tf.clear()
    font_zh = theme.get("font_zh")
    for idx, line in enumerate(str(text).split("\n")):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = ALIGNS.get(align, PP_ALIGN.LEFT)
        for chunk, script in parse_rich_text(line):
            run = p.add_run()
            run.text = chunk
            run.font.name = font_en or theme["font_en"]
            run.font.size = Pt(size)
            run.font.bold = bold
            run.font.color.rgb = rgb(color, theme)
            rPr = run._r.get_or_add_rPr()
            if font_zh:
                set_east_asian_font(rPr, font_zh)
            if script == "sup":
                rPr.set("baseline", "30000")
            elif script == "sub":
                rPr.set("baseline", "-25000")


def _next_media_partname(package, ext: str) -> PackURI:
    existing = {str(p.partname).lower() for p in package.iter_parts()}
    n = 1
    while True:
        cand = f"/ppt/media/image{n}.{ext.lstrip('.')}"
        if cand.lower() not in existing:
            return PackURI(cand)
        n += 1


def _render_svg_fallback_png(svg_path: Path, width_emu: int) -> bytes:
    import fitz

    with fitz.open(str(svg_path)) as doc:
        page = doc[0]
        target_w_in = max(width_emu / EMU_PER_INCH, 0.25)
        zoom = min(max((target_w_in * 300.0) / max(page.rect.width, 1.0), 2.0),
                   2400.0 / max(page.rect.width, page.rect.height, 1.0))
        return page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=True).tobytes("png")


def _image_natural_size(img_path: Path) -> tuple[float, float]:
    if img_path.suffix.lower() == ".svg":
        import fitz
        with fitz.open(str(img_path)) as doc:
            return doc[0].rect.width, doc[0].rect.height
    with Image.open(img_path) as im:
        return float(im.size[0]), float(im.size[1])


def _set_svg_ext(blip, svg_r_id: str | None) -> None:
    ext_lst = blip.find(qn("a:extLst"))
    if ext_lst is not None:
        for ext in list(ext_lst):
            if ext.get("uri") == SVG_EXT_URI:
                ext_lst.remove(ext)
    if svg_r_id is None:
        return
    if ext_lst is None:
        ext_lst = OxmlElement("a:extLst")
        blip.append(ext_lst)
    ext_lst.append(parse_xml(
        f'<a:ext xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" uri="{SVG_EXT_URI}">'
        f'<asvg:svgBlip xmlns:asvg="{ASVG_NS}" xmlns:r="{REL_NS}" r:embed="{svg_r_id}"/>'
        f'</a:ext>'
    ))


def _get_svg_rid(blip) -> str | None:
    ext_lst = blip.find(qn("a:extLst"))
    if ext_lst is None:
        return None
    for ext in ext_lst:
        if ext.get("uri") == SVG_EXT_URI:
            for child in ext:
                if child.tag.endswith("svgBlip"):
                    return child.get(qn("r:embed"))
    return None


def _add_svg_picture(slide, svg_path: Path, left, top, width, height):
    """Embed native vector SVG with an auto-generated fallback PNG per OOXML spec."""
    png_bytes = _render_svg_fallback_png(svg_path, int(width))
    shp = slide.shapes.add_picture(io.BytesIO(png_bytes), left, top, width, height)
    package = slide.part.package
    svg_part = Part(_next_media_partname(package, "svg"), "image/svg+xml", package, blob=svg_path.read_bytes())
    r_id = slide.part.relate_to(svg_part, RT.IMAGE)
    _set_svg_ext(shp._element.blipFill.blip, r_id)
    return shp


def _source_tag(img_path: Path, project_dir: Path) -> str:
    try:
        rel = img_path.resolve().relative_to(project_dir.resolve()).as_posix()
    except ValueError:
        rel = img_path.resolve().as_posix()
    return f"scideck:src={rel}"


class SlideCanvas:
    """Thin, non-restrictive helper bound to one slide (with raw `.slide` escape hatch)."""

    def __init__(self, prs: Presentation, slide, sid: str, project_dir: Path, theme: dict, unit: str = "mm"):
        if unit not in {"mm", "pt"}:
            raise ValueError(f"Unsupported unit '{unit}'. Use 'mm' or 'pt'.")
        self.prs = prs
        self.slide = slide
        self.sid = sid
        self.project_dir = project_dir
        self.theme = theme
        self.unit = unit
        self._u = Mm if unit == "mm" else Pt
        self.width = prs.slide_width.mm if unit == "mm" else prs.slide_width.pt
        self.height = prs.slide_height.mm if unit == "mm" else prs.slide_height.pt
        self._seq = 0

    def _tag(self, role: str | None = None) -> str:
        self._seq += 1
        return f"scideck:{self.sid}:{role or f'el{self._seq}'}"

    def title(self, text: str, size: float = 25.0, color: str = "title_color", bold: bool = False):
        shp = self.slide.shapes.title
        w_pt = self.prs.slide_width.pt
        if shp is None:
            shp = self.slide.shapes.add_textbox(Pt(28), Pt(14), Pt(w_pt - 56), Pt(46))
        else:
            shp.left, shp.top, shp.width, shp.height = Pt(28), Pt(14), Pt(w_pt - 56), Pt(46)
        shp.name = f"scideck:{self.sid}:title"
        write_rich_text(shp.text_frame, text, self.theme, size, color, bold=bold, align="left")
        return shp

    def label(
        self, l: float, t: float, w: float, h: float, text: str, size: float = 12.0,
        color: str = "ink", bold: bool = False, align: str = "left",
        font_en: str | None = None, role: str | None = None,
    ):
        u = self._u
        shp = self.slide.shapes.add_textbox(u(l), u(t), u(w), u(h))
        shp.name = self._tag(role)
        tf = shp.text_frame
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        write_rich_text(tf, text, self.theme, size, color, bold=bold, align=align, font_en=font_en)
        return shp

    def pic(
        self, path: str | Path, l: float, t: float, w: float | None = None, h: float | None = None,
        role: str | None = None,
    ):
        if w is None and h is None:
            raise ValueError("pic() requires at least one of w or h.")
        img_path = Path(path)
        if not img_path.is_absolute():
            img_path = (self.project_dir / img_path).resolve()
        if not img_path.exists():
            raise FileNotFoundError(f"Image not found: {img_path}")

        is_svg = img_path.suffix.lower() == ".svg"
        nat_w, nat_h = _image_natural_size(img_path)

        if w is not None and h is not None:
            scale = min(w / nat_w, h / nat_h)
            pw, ph = nat_w * scale, nat_h * scale
            pl, pt_ = l + (w - pw) / 2, t + (h - ph) / 2
        elif w is not None:
            pw, ph = w, w * (nat_h / nat_w)
            pl, pt_ = l, t
        else:
            ph, pw = h, h * (nat_w / nat_h)
            pl, pt_ = l, t

        u = self._u
        if is_svg:
            shp = _add_svg_picture(self.slide, img_path, u(pl), u(pt_), u(pw), u(ph))
        else:
            shp = self.slide.shapes.add_picture(str(img_path), u(pl), u(pt_), u(pw), u(ph))
        shp.name = self._tag(role)
        shp._element.nvPicPr.cNvPr.set("descr", _source_tag(img_path, self.project_dir))
        shp.box = (pl, pt_, pw, ph)
        if self.unit == "mm":
            shp.box_mm = shp.box
            shp.box_pt = tuple(v * PT_PER_MM for v in shp.box)
        else:
            shp.box_pt = shp.box
            shp.box_mm = tuple(v / PT_PER_MM for v in shp.box)
        return shp

    def hairline(self, l: float, t: float, w: float, h: float, color: str = "divider", role: str | None = None):
        u = self._u
        shp = self.slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, u(l), u(t), u(w), u(h))
        shp.name = self._tag(role)
        shp.fill.solid()
        shp.fill.fore_color.rgb = rgb(color, self.theme)
        shp.line.fill.background()
        shp.shadow.inherit = False
        return shp

    def arrow(self, l: float, t: float, w: float, h: float, color: str = "arrow", role: str | None = None):
        u = self._u
        shp = self.slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, u(l), u(t), u(w), u(h))
        shp.name = self._tag(role)
        shp.fill.solid()
        shp.fill.fore_color.rgb = rgb(color, self.theme)
        shp.line.fill.background()
        shp.shadow.inherit = False
        return shp

    def box(
        self, l: float, t: float, w: float, h: float, *, fill: str | None = None,
        line: str | None = "accent", line_width: float = 1.5, dash: bool = False,
        text: str | None = None, text_size: float = 10.5, text_color: str = "muted",
        role: str | None = None,
    ):
        u = self._u
        shp = self.slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, u(l), u(t), u(w), u(h))
        shp.name = self._tag(role)
        if fill:
            shp.fill.solid()
            shp.fill.fore_color.rgb = rgb(fill, self.theme)
        else:
            shp.fill.background()
        if line:
            shp.line.color.rgb = rgb(line, self.theme)
            shp.line.width = Pt(line_width)
            if dash:
                shp.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        else:
            shp.line.fill.background()
        shp.shadow.inherit = False
        if text is not None:
            shp.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            write_rich_text(shp.text_frame, text, self.theme, text_size, text_color, align="center")
        shp.box = (l, t, w, h)
        if self.unit == "mm":
            shp.box_mm = shp.box
            shp.box_pt = tuple(v * PT_PER_MM for v in shp.box)
        else:
            shp.box_pt = shp.box
            shp.box_mm = tuple(v / PT_PER_MM for v in shp.box)
        return shp

    def placeholder(
        self, l: float, t: float, w: float, h: float, text: str = "Placeholder",
        *, size: float = 9.0, show_size: bool = True, role: str | None = None,
    ):
        """Draw a dashed layout placeholder box (drop-in swappable with `pic()` via `.box`)."""
        label = str(text)
        if show_size:
            dim = f"{round(w, 1):g} × {round(h, 1):g} {self.unit}"
            label = f"{label}\n({dim})" if label else dim
        return self.box(
            l, t, w, h, fill="ph_bg", line="ph_bd", line_width=0.9, dash=True,
            text=label, text_size=size, text_color="muted", role=role,
        )

    def note(self, text: str) -> None:
        self.slide.notes_slide.notes_text_frame.text = str(text or "")


def compute_boxes(layout_kind: str, w: float, h: float, ratios: list[float] | None, unit: str = "mm"):
    k = (1.0 / PT_PER_MM) if unit == "mm" else 1.0
    x0, y0, cw, ch = 28.0 * k, 74.0 * k, w - 56.0 * k, h - 98.0 * k
    div_t, pad = 0.75 * k, 6.0 * k
    if layout_kind == "single":
        return [(x0, y0, cw, ch)], []
    if layout_kind == "2col":
        r = ratios or [0.5, 0.5]
        gap, total = 26.0 * k, sum(r[:2])
        w0 = (cw - gap) * (r[0] / total)
        return [(x0, y0, w0, ch), (x0 + w0 + gap, y0, cw - gap - w0, ch)], [(x0 + w0 + gap / 2, y0 + pad, div_t, ch - 2 * pad)]
    if layout_kind == "top-bottom":
        r = ratios or [0.5, 0.5]
        gap, total = 20.0 * k, sum(r[:2])
        h0 = (ch - gap) * (r[0] / total)
        return [(x0, y0, cw, h0), (x0, y0 + h0 + gap, cw, ch - gap - h0)], [(x0, y0 + h0 + gap / 2, cw, div_t)]
    if layout_kind == "3col":
        r = ratios or [1.0, 1.0, 1.0]
        gap, total = 22.0 * k, sum(r[:3])
        widths = [(cw - 2 * gap) * (v / total) for v in r[:3]]
        boxes, divs, cur = [], [], x0
        for i, bw in enumerate(widths):
            boxes.append((cur, y0, bw, ch))
            if i < 2:
                divs.append((cur + bw + gap / 2, y0 + pad, div_t, ch - 2 * pad))
            cur += bw + gap
        return boxes, divs
    raise ValueError(f"Unsupported layout '{layout_kind}'. Use: single, 2col, top-bottom, 3col.")


def render_spec_slide(ctx: SlideCanvas, spec: dict) -> None:
    k = (1.0 / PT_PER_MM) if ctx.unit == "mm" else 1.0
    if spec.get("title"):
        ctx.title(spec["title"])
    layout_kind = spec.get("layout", "single")
    boxes, divs = compute_boxes(layout_kind, ctx.width, ctx.height, spec.get("ratios"), unit=ctx.unit)
    if spec.get("divider", layout_kind in {"2col", "top-bottom"}):
        for i, dbox in enumerate(divs):
            ctx.hairline(*dbox, role=f"div{i}")
    for idx, (panel, (bx, by, bw, bh)) in enumerate(zip(spec.get("panels", []), boxes)):
        top, bottom = by, by + bh
        if panel.get("label"):
            ctx.label(bx, top, bw, 22.0 * k, panel["label"], 12.5, panel.get("label_color", "ink"),
                      bold=True, align=panel.get("align", "center"), role=f"p{idx}:label")
            top += 26.0 * k
        if panel.get("caption"):
            ch = (16.0 * (str(panel["caption"]).count("\n") + 1) + 4.0) * k
            ctx.label(bx, bottom - ch, bw, ch, panel["caption"], 10.0, "muted",
                      align=panel.get("align", "center"), role=f"p{idx}:cap")
            bottom -= ch + 4.0 * k
        body = (bx, top, bw, max(20.0 * k, bottom - top))
        if panel.get("image"):
            ctx.pic(panel["image"], *body, role=f"p{idx}:img")
        elif panel.get("placeholder"):
            ctx.placeholder(*body, panel["placeholder"], size=10.5, role=f"p{idx}:ph")
        elif panel.get("text"):
            ctx.label(*body, panel["text"], 12.0, "ink", align=panel.get("align", "left"), role=f"p{idx}:text")
    if "note" in spec:
        ctx.note(spec["note"])


def resolve_layout(prs: Presentation, spec):
    if isinstance(spec, int):
        return prs.slide_layouts[spec]
    for layout in prs.slide_layouts:
        if layout.name == spec:
            return layout
    return prs.slide_layouts[min(6, len(prs.slide_layouts) - 1)]


def clear_all_slides(prs: Presentation) -> None:
    sld_id_lst = prs.slides._sldIdLst
    for sld_id in list(sld_id_lst):
        prs.part.drop_rel(sld_id.rId)
        sld_id_lst.remove(sld_id)


def find_slide(prs: Presentation, slide_id: str):
    prefix = f"scideck:{slide_id}:"
    for idx, slide in enumerate(prs.slides, start=1):
        if any(sh.name.startswith(prefix) for sh in slide.shapes):
            return idx, slide
    return None, None


def run_fig_scripts(project_dir: Path, fig_arg: str, figs_dir: Path | None = None) -> None:
    fdir = figs_dir or (project_dir / "figs")
    if not fdir.exists():
        return
    if fig_arg == "all":
        scripts = sorted(fdir.glob("*.py"))
    else:
        scripts = []
        for name in (s.strip() for s in fig_arg.split(",") if s.strip()):
            p = fdir / (name if name.endswith(".py") else f"{name}.py")
            if not p.exists():
                matches = sorted(fdir.glob(f"*{name}*.py"))
                if len(matches) == 1:
                    p = matches[0]
                else:
                    raise FileNotFoundError(f"Figure script not found: {p}")
            scripts.append(p)
    for script in scripts:
        print(f"[figs] Running {script.name}")
        subprocess.run([sys.executable, str(script)], cwd=str(project_dir), check=True)


def _extract_pptx_raster_pics(pptx_path: Path) -> list[list[dict]]:
    """Extract non-SVG, unrotated, unflipped, effect-free raster pics per slide (in pt)."""
    prs = Presentation(str(pptx_path))
    pages: list[list[dict]] = []
    for slide in prs.slides:
        items: list[dict] = []
        for sh in slide.shapes:
            if sh._element.tag != qn("p:pic"):
                continue
            blip_fill = sh._element.blipFill
            blip = blip_fill.blip
            if _get_svg_rid(blip) is not None:
                continue
            # Skip PowerPoint recolor/opacity/effect transforms baked into exported bitmaps
            if any(ch.tag != qn("a:extLst") for ch in blip):
                continue
            if sh._element.spPr.find(qn("a:effectLst")) is not None and len(sh._element.spPr.find(qn("a:effectLst"))):
                continue
            xfrm = sh._element.spPr.find(qn("a:xfrm"))
            if xfrm is None:
                continue
            if int(xfrm.get("rot", "0")) != 0:
                continue
            if xfrm.get("flipH") in ("1", "true") or xfrm.get("flipV") in ("1", "true"):
                continue
            r_id = blip.get(qn("r:embed"))
            if not r_id or r_id not in slide.part.rels:
                continue

            blob = slide.part.related_part(r_id).blob
            src_rect = blip_fill.find(qn("a:srcRect"))
            if src_rect is not None:
                l = int(src_rect.get("l", "0"))
                t = int(src_rect.get("t", "0"))
                r = int(src_rect.get("r", "0"))
                b = int(src_rect.get("b", "0"))
                if min(l, t, r, b) < 0:
                    continue
                if any(v > 0 for v in (l, t, r, b)):
                    with Image.open(io.BytesIO(blob)) as im:
                        iw, ih = im.size
                        cx0 = max(0, int(round(iw * l / 100000.0)))
                        cy0 = max(0, int(round(ih * t / 100000.0)))
                        cx1 = min(iw, int(round(iw * (1.0 - r / 100000.0))))
                        cy1 = min(ih, int(round(ih * (1.0 - b / 100000.0))))
                        if cx1 <= cx0 or cy1 <= cy0:
                            continue
                        buf = io.BytesIO()
                        im.crop((cx0, cy0, cx1, cy1)).save(buf, format="PNG")
                        blob = buf.getvalue()

            with Image.open(io.BytesIO(blob)) as im:
                nat_w, nat_h = im.size
            x0, y0 = sh.left / 12700.0, sh.top / 12700.0
            x1, y1 = (sh.left + sh.width) / 12700.0, (sh.top + sh.height) / 12700.0
            items.append({"rect": (x0, y0, x1, y1), "w": nat_w, "h": nat_h, "blob": blob})
        pages.append(items)
    return pages


def restore_pdf_raster_images(pptx_path: Path, pdf_path: Path, tol_pt: float = 1.5) -> int:
    """Restore full-resolution PPTX raster images in place inside a PowerPoint-exported PDF."""
    pptx_pages = _extract_pptx_raster_pics(pptx_path)
    if not any(pptx_pages):
        return 0

    import fitz

    replaced = 0
    with fitz.open(str(pdf_path)) as doc:
        for page_idx, candidates in enumerate(pptx_pages):
            if not candidates or page_idx >= len(doc):
                continue
            page = doc[page_idx]
            # Collect unique, unrotated, unflipped PDF image slots keyed by xref
            pdf_slots: dict[int, dict] = {}
            for img in page.get_images(full=True):
                xref, pdf_w, pdf_h = img[0], img[2], img[3]
                if xref in pdf_slots:
                    continue
                rects = page.get_image_rects(xref, transform=True)
                if len(rects) != 1:
                    continue
                rect, mat = rects[0]
                if abs(mat.b) > 1e-3 or abs(mat.c) > 1e-3 or mat.a <= 0 or mat.d <= 0:
                    continue
                pdf_slots[xref] = {"xref": xref, "rect": rect, "w": pdf_w, "h": pdf_h}

            if not pdf_slots:
                continue

            # Strict 1-to-1 unique coordinate matching within ±tol_pt
            matches: list[tuple[dict, dict]] = []
            xref_hits: dict[int, int] = {}
            for cand in candidates:
                cx0, cy0, cx1, cy1 = cand["rect"]
                hits = [
                    slot for slot in pdf_slots.values()
                    if max(abs(slot["rect"].x0 - cx0), abs(slot["rect"].y0 - cy0),
                           abs(slot["rect"].x1 - cx1), abs(slot["rect"].y1 - cy1)) <= tol_pt
                ]
                if len(hits) == 1:
                    slot = hits[0]
                    matches.append((cand, slot))
                    xref_hits[slot["xref"]] = xref_hits.get(slot["xref"], 0) + 1

            existing_names = {img[7] for img in page.get_images(full=True)}
            page_replaced = 0
            for cand, slot in matches:
                if xref_hits[slot["xref"]] != 1:
                    continue
                if cand["w"] > slot["w"] or cand["h"] > slot["h"]:
                    page.replace_image(slot["xref"], stream=cand["blob"])
                    replaced += 1
                    page_replaced += 1
            if page_replaced > 0:
                # PyMuPDF replace_image() leaves unused /fzImgN entries in Resources/XObject; prune orphans.
                contents = page.read_contents()
                for img in page.get_images(full=True):
                    rname = img[7]
                    if rname and rname not in existing_names and f"/{rname}".encode("latin1") not in contents:
                        doc.xref_set_key(page.xref, f"Resources/XObject/{rname}", "null")

        if replaced > 0:
            tmp_pdf = pdf_path.with_suffix(".tmp.pdf")
            doc.save(str(tmp_pdf), garbage=4, deflate=True)
    if replaced > 0:
        os.replace(tmp_pdf, pdf_path)
    return replaced


def export_outputs(
    pptx_path: Path, out_dir: Path | None, updated: list[tuple[int, str]],
    *, preview: bool = False, pdf_path: Path | None = None, dpi: int | None = None,
) -> None:
    helper = Path(__file__).resolve().parent / "export_preview.ps1"
    if dpi is not None:
        # High-DPI rasterization path: read-only COM -> vector PDF -> restore full-res bitmaps -> PyMuPDF at exact DPI
        import fitz
        target_pdf = pdf_path or Path(tempfile.gettempdir()) / f"scideck_{pptx_path.stem}_{os.getpid()}.pdf"
        cmd = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(helper),
               "-PptxPath", str(pptx_path), "-PdfPath", str(target_pdf)]
        subprocess.run(cmd, check=True)
        restored = restore_pdf_raster_images(pptx_path, target_pdf)
        if restored:
            print(f"[export] Restored {restored} full-res raster image(s) in PDF")
        if out_dir is not None:
            out_dir.mkdir(parents=True, exist_ok=True)
            with fitz.open(str(target_pdf)) as doc:
                for idx, sid in updated:
                    pix = doc[idx - 1].get_pixmap(dpi=dpi, alpha=False)
                    pix.save(str(out_dir / f"{idx:02d}_{sid}_{dpi}dpi.png"))
        if pdf_path is None:
            target_pdf.unlink(missing_ok=True)
        return

    cmd = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(helper), "-PptxPath", str(pptx_path)]
    if pdf_path is not None:
        cmd += ["-PdfPath", str(pdf_path)]
    if preview and out_dir is not None and updated:
        specs = ",".join(f"{idx}:{sid}" for idx, sid in updated)
        cmd += ["-OutDir", str(out_dir), "-Specs", specs]
    subprocess.run(cmd, check=True)
    if pdf_path is not None and pdf_path.exists():
        restored = restore_pdf_raster_images(pptx_path, pdf_path)
        if restored:
            print(f"[export] Restored {restored} full-res raster image(s) in PDF")


def slide_id_of(slide, fallback_idx: int) -> str:
    for sh in slide.shapes:
        if sh.name.startswith("scideck:"):
            parts = sh.name.split(":")
            if len(parts) >= 2 and parts[1]:
                return parts[1]
    return f"slide_{fallback_idx}"


def refresh_images_in_pptx(
    prs: Presentation, project_dir: Path, target_ids: set[str] | None = None
) -> tuple[list[tuple[int, str]], int]:
    """Hot-swap linked images in place without touching text, lines, positions, or z-order."""
    updated: list[tuple[int, str]] = []
    replaced_count = 0
    for idx, slide in enumerate(prs.slides, start=1):
        sid = slide_id_of(slide, idx)
        if target_ids is not None and sid not in target_ids:
            continue
        slide_changed = False
        for sh in slide.shapes:
            if sh._element.tag != qn("p:pic"):
                continue
            descr = sh._element.nvPicPr.cNvPr.get("descr", "")
            if not descr.startswith("scideck:src="):
                continue
            raw_src = descr[len("scideck:src="):].strip()
            src_path = Path(raw_src)
            if not src_path.is_absolute():
                src_path = (project_dir / src_path).resolve()
            if not src_path.exists():
                print(f"[warn] Linked image missing, skipped: {src_path}")
                continue

            cur_l, cur_t, cur_w, cur_h = int(sh.left), int(sh.top), int(sh.width), int(sh.height)
            nat_w, nat_h = _image_natural_size(src_path)
            cur_ar = cur_w / max(cur_h, 1)
            nat_ar = nat_w / max(nat_h, 1e-6)
            if abs(cur_ar - nat_ar) / nat_ar > 0.002:
                scale = min(cur_w / nat_w, cur_h / nat_h)
                pw, ph = int(round(nat_w * scale)), int(round(nat_h * scale))
                sh.left = cur_l + (cur_w - pw) // 2
                sh.top = cur_t + (cur_h - ph) // 2
                sh.width, sh.height = pw, ph
            else:
                pw = cur_w

            blip = sh._element.blipFill.blip
            if src_path.suffix.lower() == ".svg":
                png_bytes = _render_svg_fallback_png(src_path, pw)
                _, png_rid = slide.part.get_or_add_image_part(io.BytesIO(png_bytes))
                blip.set(qn("r:embed"), png_rid)
                pkg = slide.part.package
                svg_part = Part(_next_media_partname(pkg, "svg"), "image/svg+xml", pkg, blob=src_path.read_bytes())
                svg_rid = slide.part.relate_to(svg_part, RT.IMAGE)
                _set_svg_ext(blip, svg_rid)
            else:
                _, img_rid = slide.part.get_or_add_image_part(str(src_path))
                blip.set(qn("r:embed"), img_rid)
                _set_svg_ext(blip, None)
            slide_changed = True
            replaced_count += 1
        if slide_changed:
            updated.append((idx, sid))
    return updated, replaced_count


def export_layout_json(
    pptx_path: Path, unit: str = "mm", target_ids: set[str] | None = None, out_path: str = "-"
) -> dict:
    """Read-only export of all shapes' current coordinates, text, and managed status."""
    prs = Presentation(str(pptx_path))
    div = 36000.0 if unit == "mm" else 12700.0
    data = {
        "pptx": str(pptx_path),
        "unit": unit,
        "canvas": {"w": round(prs.slide_width / div, 2), "h": round(prs.slide_height / div, 2)},
        "slides": [],
    }
    for idx, slide in enumerate(prs.slides, start=1):
        sid = slide_id_of(slide, idx)
        if target_ids is not None and sid not in target_ids:
            continue
        items = []
        for sh in slide.shapes:
            is_pic = sh._element.tag == qn("p:pic")
            descr = sh._element.nvPicPr.cNvPr.get("descr", "") if is_pic else ""
            if is_pic:
                kind = "svg" if _get_svg_rid(sh._element.blipFill.blip) else "image"
            elif sh.has_text_frame and sh.text_frame.text.strip():
                kind = "text"
            else:
                kind = "shape"
            entry = {
                "name": sh.name,
                "managed": sh.name.startswith("scideck:"),
                "kind": kind,
                "x": round(sh.left / div, 2),
                "y": round(sh.top / div, 2),
                "w": round(sh.width / div, 2),
                "h": round(sh.height / div, 2),
            }
            if descr.startswith("scideck:src="):
                entry["source"] = descr[len("scideck:src="):]
            if sh.has_text_frame and sh.text_frame.text.strip():
                entry["text"] = sh.text_frame.text.strip()
            items.append(entry)
        data["slides"].append({"index": idx, "id": sid, "shapes": items})

    text_out = json.dumps(data, ensure_ascii=False, indent=2)
    if out_path == "-":
        print(text_out)
    else:
        dst = Path(out_path).resolve()
        dst.parent.mkdir(parents=True, exist_ok=True)
        dst.write_text(text_out, encoding="utf-8")
        print(f"[layout] Exported -> {dst}")
    return data


def pull_images_from_pptx(pptx_path: Path, dst_dir: Path, target_ids: set[str] | None = None) -> list[Path]:
    """Read-only extraction of embedded SVG/raster images from a PPTX to a local folder."""
    prs = Presentation(str(pptx_path))
    dst_dir.mkdir(parents=True, exist_ok=True)
    saved: list[Path] = []
    for idx, slide in enumerate(prs.slides, start=1):
        sid = slide_id_of(slide, idx)
        if target_ids is not None and sid not in target_ids:
            continue
        seq = 0
        for sh in slide.shapes:
            if sh._element.tag != qn("p:pic"):
                continue
            seq += 1
            blip = sh._element.blipFill.blip
            r_id = _get_svg_rid(blip) or blip.get(qn("r:embed"))
            if not r_id or r_id not in slide.part.rels:
                continue
            part = slide.part.related_part(r_id)
            ext = Path(str(part.partname)).suffix or ".bin"
            raw_name = sh.name[len(f"scideck:{sid}:"):] if sh.name.startswith(f"scideck:{sid}:") else sh.name
            clean_name = re.sub(r"[^A-Za-z0-9._-]+", "_", raw_name).strip("_") or f"pic{seq}"
            out_file = dst_dir / f"{idx:02d}_{sid}_{clean_name}{ext}"
            if out_file.exists():
                out_file = dst_dir / f"{idx:02d}_{sid}_{clean_name}_{seq}{ext}"
            out_file.write_bytes(part.blob)
            saved.append(out_file)
    print(f"[pull] Extracted {len(saved)} image(s) -> {dst_dir}")
    return saved


def save_atomic(prs: Presentation, out: Path) -> None:
    tmp_out = out.with_suffix(".tmp.pptx")
    prs.save(str(tmp_out))
    try:
        os.replace(tmp_out, out)
    except PermissionError as exc:
        tmp_out.unlink(missing_ok=True)
        raise SystemExit(f"目标文件正被 PowerPoint 占用，请先关闭后再更新：{out}") from exc


def run_deck_builder(
    template: str | Path,
    output: str | Path,
    slides: list[tuple[str, dict | Callable[[SlideCanvas], None]]],
    *,
    project_dir: Path,
    layout: str | int = "仅标题",
    theme: dict | None = None,
    unit: str = "mm",
    figs_dir: Path | None = None,
    preview_dir: Path | None = None,
    cli_args: list[str] | None = None,
) -> Path:
    """Shared CLI + incremental build engine for YAML decks and custom Python decks."""
    ap = argparse.ArgumentParser(description="Build, refresh images, or inspect a scientific PPTX.")
    ap.add_argument("--slides", help="Comma-separated slide IDs to target (e.g. s2u-control,context-bench)")
    ap.add_argument("--figs", nargs="?", const="all", default=None, help="Run all or matching figure scripts")
    ap.add_argument("--refresh-images", action="store_true", help="Hot-swap linked images in place without touching layout, text, or lines")
    ap.add_argument("--export-layout", nargs="?", const="-", default=None, help="Read-only export of all shape coordinates & text to JSON (path or stdout)")
    ap.add_argument("--pull-images", type=Path, default=None, help="Read-only extract embedded SVG/raster images from PPTX into a folder")
    ap.add_argument("--preview", action="store_true", help="Export PNG previews for updated slides via PowerPoint")
    ap.add_argument("--pdf", action="store_true", help="Export lossless vector PDF alongside the PPTX")
    ap.add_argument("--dpi", type=int, default=None, help="Rasterize updated slides from vector PDF at exact DPI (e.g. 600)")
    ap.add_argument("--fresh", action="store_true", help="Re-clone fresh deck from read-only template")
    ap.add_argument("--reset-slide", action="store_true", help="Also clear manual shapes on updated slides")
    ap.add_argument("--output", type=Path, default=None, help="Optional override output PPTX path")
    args = ap.parse_args(cli_args)

    target_ids = {s.strip() for s in args.slides.split(",") if s.strip()} if args.slides else None
    out = Path(args.output or output)
    if not out.is_absolute():
        out = (project_dir / out).resolve()

    if args.export_layout is not None:
        if not out.exists():
            raise SystemExit(f"PPTX not found: {out}")
        export_layout_json(out, unit=unit, target_ids=target_ids, out_path=args.export_layout)
        return out

    if args.pull_images is not None:
        if not out.exists():
            raise SystemExit(f"PPTX not found: {out}")
        dst = args.pull_images if args.pull_images.is_absolute() else (project_dir / args.pull_images).resolve()
        pull_images_from_pptx(out, dst, target_ids=target_ids)
        return out

    if args.figs is not None:
        run_fig_scripts(project_dir, args.figs, figs_dir=figs_dir)

    if args.refresh_images:
        if not out.exists():
            raise SystemExit(f"PPTX not found for --refresh-images: {out}")
        prs = Presentation(str(out))
        updated, count = refresh_images_in_pptx(prs, project_dir, target_ids=target_ids)
        save_atomic(prs, out)
        print(f"[refresh] Replaced {count} image(s) in {out} | slides: {', '.join(sid for _, sid in updated) or 'none'}")
        if (args.preview or args.pdf or args.dpi) and updated:
            pdir = preview_dir or (out.parent / "previews")
            pdf_out = out.with_suffix(".pdf") if args.pdf else None
            export_outputs(out, pdir if (args.preview or args.dpi) else None, updated,
                           preview=args.preview, pdf_path=pdf_out, dpi=args.dpi)
            if pdf_out:
                print(f"[export] PDF -> {pdf_out}")
            if args.preview or args.dpi:
                tag = f" @ {args.dpi} dpi" if args.dpi else ""
                print(f"[preview] Exported {len(updated)} slide(s){tag} -> {pdir}")
        return out

    merged_theme = {**DEFAULT_THEME, **(theme or {})}
    tpl = Path(template)
    if not tpl.is_absolute():
        tpl = (project_dir / tpl).resolve()
    out.parent.mkdir(parents=True, exist_ok=True)

    fresh_build = args.fresh or not out.exists()
    if fresh_build:
        prs = Presentation(str(tpl))
        clear_all_slides(prs)
    else:
        prs = Presentation(str(out))

    default_layout = resolve_layout(prs, layout)
    updated: list[tuple[int, str]] = []

    for sid, handler in slides:
        if target_ids is not None and sid not in target_ids:
            continue
        idx, slide = find_slide(prs, sid)
        if slide is None:
            l_spec = handler.get("layout_master") if isinstance(handler, dict) else None
            slide = prs.slides.add_slide(resolve_layout(prs, l_spec) if l_spec is not None else default_layout)
            idx = len(prs.slides)
        title_el = slide.shapes.title._element if slide.shapes.title is not None else None
        for sh in list(slide.shapes):
            if sh._element is title_el:
                continue
            if args.reset_slide or sh.name.startswith("scideck:"):
                sh._element.getparent().remove(sh._element)
        ctx = SlideCanvas(prs, slide, sid, project_dir, merged_theme, unit=unit)
        if callable(handler):
            handler(ctx)
        else:
            render_spec_slide(ctx, handler)
        updated.append((idx, sid))

    save_atomic(prs, out)
    mode = "fresh" if fresh_build else "incremental"
    print(f"[deck] Saved ({mode}) -> {out} | updated: {', '.join(sid for _, sid in updated)}")

    if (args.preview or args.pdf or args.dpi) and updated:
        pdir = preview_dir or (out.parent / "previews")
        pdf_out = out.with_suffix(".pdf") if args.pdf else None
        export_outputs(out, pdir if (args.preview or args.dpi) else None, updated,
                       preview=args.preview, pdf_path=pdf_out, dpi=args.dpi)
        if pdf_out:
            print(f"[export] PDF -> {pdf_out}")
        if args.preview or args.dpi:
            tag = f" @ {args.dpi} dpi" if args.dpi else ""
            print(f"[preview] Exported {len(updated)} slide(s){tag} -> {pdir}")
    return out


def main() -> None:
    if len(sys.argv) < 2 or sys.argv[1].startswith("-"):
        raise SystemExit(
            "Usage:\n"
            "  python build_deck.py <deck.yaml> [--slides id1,id2] [--figs [names]] [--refresh-images] [--export-layout [out.json]] [--pull-images <dir>] [--preview] [--pdf] [--dpi 600] [--fresh]\n"
            "  python build_deck.py <file.pptx> [--refresh-images | --export-layout [out.json] | --pull-images <dir>]"
        )
    target = Path(sys.argv[1]).resolve()
    if target.suffix.lower() == ".pptx":
        run_deck_builder(target, target, [], project_dir=target.parent, cli_args=sys.argv[2:])
        return
    project_dir = target.parent
    cfg = yaml.safe_load(target.read_text(encoding="utf-8"))
    slides = [(str(spec["id"]), spec) for spec in cfg.get("slides", [])]
    run_deck_builder(
        cfg["template"],
        cfg.get("output", "build/deck.pptx"),
        slides,
        project_dir=project_dir,
        layout=cfg.get("layout", "仅标题"),
        theme=cfg.get("theme"),
        unit=cfg.get("unit", "mm"),
        cli_args=sys.argv[2:],
    )


if __name__ == "__main__":
    main()
