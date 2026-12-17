"""SlideCanvas drawing primitives and lightweight 4-grid declarative renderer."""

from __future__ import annotations

from pathlib import Path

from pptx import Presentation
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR
from pptx.util import Mm, Pt

from .media import add_svg_picture, image_natural_size, picture_source, source_tag
from .text import rgb, write_rich_text

PT_PER_MM = 72.0 / 25.4


def _attach_box(shp, box: tuple[float, float, float, float], unit: str) -> None:
    shp.box = box
    if unit == "mm":
        shp.box_mm = box
        shp.box_pt = tuple(v * PT_PER_MM for v in box)
    else:
        shp.box_pt = box
        shp.box_mm = tuple(v / PT_PER_MM for v in box)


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

        nat_w, nat_h = image_natural_size(img_path)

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
        if img_path.suffix.lower() == ".svg":
            shp = add_svg_picture(self.slide, img_path, u(pl), u(pt_), u(pw), u(ph))
        else:
            shp = self.slide.shapes.add_picture(picture_source(img_path, u(pw)), u(pl), u(pt_), u(pw), u(ph))
        shp.name = self._tag(role)
        shp._element.nvPicPr.cNvPr.set("descr", source_tag(img_path, self.project_dir))
        _attach_box(shp, (pl, pt_, pw, ph), self.unit)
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
        _attach_box(shp, (l, t, w, h), self.unit)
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
