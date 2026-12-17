"""Deck-level operations: template cloning, incremental rebuild, in-place image refresh, layout inspection."""

from __future__ import annotations

import io
import json
import os
import subprocess
import sys
from pathlib import Path
from typing import Callable

from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.oxml.ns import qn

from .canvas import SlideCanvas, render_spec_slide
from .media import (
    get_svg_rid,
    picture_source,
    resolve_source,
    image_natural_size,
    next_media_partname,
    render_svg_fallback_png,
    set_svg_ext,
    slide_id_of,
)
from .text import DEFAULT_THEME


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


def list_slides(pptx_path: Path, target_ids: set[str] | None = None) -> list[tuple[int, str]]:
    prs = Presentation(str(pptx_path))
    result: list[tuple[int, str]] = []
    for idx, slide in enumerate(prs.slides, start=1):
        sid = slide_id_of(slide, idx)
        if target_ids is None or sid in target_ids:
            result.append((idx, sid))
    return result


def save_atomic(prs: Presentation, out: Path) -> None:
    out.parent.mkdir(parents=True, exist_ok=True)
    tmp_out = out.with_suffix(".tmp.pptx")
    prs.save(str(tmp_out))
    try:
        os.replace(tmp_out, out)
    except PermissionError as exc:
        tmp_out.unlink(missing_ok=True)
        raise SystemExit(f"目标文件正被 PowerPoint 占用，请先关闭后再更新：{out}") from exc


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


def build_slides(
    template: Path,
    output: Path,
    slides: list[tuple[str, dict | Callable[[SlideCanvas], None]]],
    *,
    project_dir: Path,
    layout: str | int = "仅标题",
    theme: dict | None = None,
    unit: str = "mm",
    target_ids: set[str] | None = None,
    fresh: bool = False,
    reset_slide: bool = False,
) -> tuple[list[tuple[int, str]], bool]:
    if os.path.normcase(str(template.resolve())) == os.path.normcase(str(output.resolve())):
        raise SystemExit(f"禁止覆盖只读母版：output 与 template 指向同一文件：{output}")

    merged_theme = {**DEFAULT_THEME, **(theme or {})}
    fresh_build = fresh or not output.exists()
    if fresh_build:
        prs = Presentation(str(template))
        clear_all_slides(prs)
    else:
        prs = Presentation(str(output))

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
        # Remember manual layers by the number of generated shapes below them.
        manual = {}
        removed = 0
        old_media = set()
        for sh in list(slide.shapes):
            el = sh._element
            if el is title_el or (not reset_slide and not sh.name.startswith("scideck:")):
                manual[el] = removed
                continue
            old_media.update(el.xpath(".//@r:embed"))
            el.getparent().remove(el)
            removed += 1
        for rid in old_media:
            _drop_rel_if_unused(slide, rid)
        ctx = SlideCanvas(prs, slide, sid, project_dir, merged_theme, unit=unit)
        if callable(handler):
            handler(ctx)
        else:
            render_spec_slide(ctx, handler)
        if removed and manual:
            generated = [sh._element for sh in slide.shapes if sh._element not in manual]
            if generated:
                top = generated[-1]
                for el, below in manual.items():
                    if below == removed or below >= len(generated):
                        top.addnext(el)
                        top = el
                    elif below:
                        generated[below].addprevious(el)
        updated.append((idx, sid))

    if target_ids is not None and not updated:
        raise SystemExit(f"No matching slides: {', '.join(sorted(target_ids))}")
    save_atomic(prs, output)
    return updated, fresh_build


def _drop_rel_if_unused(slide, r_id: str | None) -> None:
    if not r_id or r_id not in slide.part.rels:
        return
    if not any(el.get(qn("r:embed")) == r_id for el in slide._element.iter()):
        slide.part.drop_rel(r_id)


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
            src_path = resolve_source(Path(raw_src), project_dir)
            if src_path is None:
                print(f"[warn] Linked image missing, skipped: {(project_dir / raw_src).resolve()}")
                continue

            cur_l, cur_t, cur_w, cur_h = int(sh.left), int(sh.top), int(sh.width), int(sh.height)
            nat_w, nat_h = image_natural_size(src_path)

            # Account for any manual PowerPoint crop (<a:srcRect>) so cropped panels keep exact frame
            vis_w, vis_h = nat_w, nat_h
            src_rect = sh._element.blipFill.find(qn("a:srcRect"))
            if src_rect is not None:
                l = int(src_rect.get("l", "0"))
                t = int(src_rect.get("t", "0"))
                r = int(src_rect.get("r", "0"))
                b = int(src_rect.get("b", "0"))
                fw = max(1.0 - (l + r) / 100000.0, 1e-4)
                fh = max(1.0 - (t + b) / 100000.0, 1e-4)
                vis_w, vis_h = nat_w * fw, nat_h * fh

            cur_ar = cur_w / max(cur_h, 1)
            nat_ar = vis_w / max(vis_h, 1e-6)
            if abs(cur_ar - nat_ar) / nat_ar > 0.002:
                scale = min(cur_w / vis_w, cur_h / vis_h)
                pw, ph = int(round(vis_w * scale)), int(round(vis_h * scale))
                sh.left = cur_l + (cur_w - pw) // 2
                sh.top = cur_t + (cur_h - ph) // 2
                sh.width, sh.height = pw, ph
            else:
                pw = cur_w

            blip = sh._element.blipFill.blip
            old_img_rid = blip.get(qn("r:embed"))
            old_svg_rid = get_svg_rid(blip)

            if src_path.suffix.lower() == ".svg":
                svg_bytes = src_path.read_bytes()
                if old_svg_rid and old_svg_rid in slide.part.rels and slide.part.related_part(old_svg_rid).blob == svg_bytes:
                    svg_rid = old_svg_rid
                else:
                    pkg = slide.part.package
                    svg_part = Part(next_media_partname(pkg, "svg"), "image/svg+xml", pkg, blob=svg_bytes)
                    svg_rid = slide.part.relate_to(svg_part, RT.IMAGE)
                png_bytes = render_svg_fallback_png(src_path, pw)
                _, png_rid = slide.part.get_or_add_image_part(io.BytesIO(png_bytes))
                blip.set(qn("r:embed"), png_rid)
                set_svg_ext(blip, svg_rid)
                if old_svg_rid != svg_rid:
                    _drop_rel_if_unused(slide, old_svg_rid)
                if old_img_rid != png_rid:
                    _drop_rel_if_unused(slide, old_img_rid)
            else:
                source = picture_source(src_path, round(pw * nat_w / vis_w))
                _, img_rid = slide.part.get_or_add_image_part(source)
                blip.set(qn("r:embed"), img_rid)
                set_svg_ext(blip, None)
                _drop_rel_if_unused(slide, old_svg_rid)
                if old_img_rid != img_rid:
                    _drop_rel_if_unused(slide, old_img_rid)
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
                kind = "svg" if get_svg_rid(sh._element.blipFill.blip) else "image"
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
                if entry["source"].lower().endswith(".pdf"):
                    entry["kind"] = "pdf"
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
