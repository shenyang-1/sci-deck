"""Restore linked vector panels in PowerPoint PDF exports."""
from __future__ import annotations

import os
import tempfile
from collections import Counter
from pathlib import Path

import fitz
from pptx import Presentation
from pptx.oxml.ns import qn

from .media import VECTOR_TYPES, get_svg_rid, panel_pdf, pdf_stamp, resolve_source


def _pictures(slide, root):
    for sh in slide.shapes:
        if sh._element.tag != qn("p:pic"):
            continue
        pic = sh._element
        blip = pic.blipFill.blip
        rid = blip.get(qn("r:embed"))
        if not rid or rid not in slide.part.rels:
            continue
        desc = pic.nvPicPr.cNvPr.get("descr", "")
        if not desc.startswith("scideck:src="):
            continue
        src = Path(desc.removeprefix("scideck:src="))
        if src.suffix.lower() not in VECTOR_TYPES:
            continue
        if get_svg_rid(blip):
            print(f"[warn] Legacy SVG embedding: {src}. Run refresh before export.")
            continue
        if src.anchor or ".." in src.parts:
            print(f"[warn] Use a project-relative panel path: {src}")
            continue
        source = resolve_source(src, root)
        if source is None:
            print(f"[warn] Panel source missing: {src}. Keeping PowerPoint preview.")
            continue
        props = pic.spPr
        xf = props.find(qn("a:xfrm"))
        geom = props.find(qn("a:prstGeom"))
        if (xf is None or sh.rotation or any(xf.get(k) in ("1", "true") for k in ("flipH", "flipV"))
                or any(ch.tag != qn("a:extLst") for ch in blip)
                or any(len(e) for e in props.findall(qn("a:effectLst")))
                or props.find(qn("a:custGeom")) is not None
                or (geom is not None and geom.get("prst") != "rect")):
            continue
        # Office clips the full picture outside the image. Match the uncropped box.
        w, h = sh.width.pt, sh.height.pt
        dx, dy = 1-sh.crop_left-sh.crop_right, 1-sh.crop_top-sh.crop_bottom
        if dx <= 0 or dy <= 0:
            continue
        if min(w, h) <= 0:
            continue
        w, h = w/dx, h/dy
        x, y = sh.left.pt-sh.crop_left*w, sh.top.pt-sh.crop_top*h
        yield (x, y, w, h), source, slide.part.related_part(rid).blob


def _slots(page, counts):
    """Match unrotated single-use image placements, ignoring inline images."""
    for info in page.get_image_info(xrefs=True):
        ref = info["xref"]
        if not ref or counts[ref] != 1:
            continue
        a, b, c, d, x, y = info["transform"]
        if min(a, d) > 0 and max(abs(b), abs(c)) < 0.001:
            yield ref, (x, y, a, d)


def restore_pdf_vector_images(pptx_path: Path, pdf_path: Path, *, project_dir=None) -> int:
    """Replace uniquely matched PDF preview images in a freshly exported PDF."""
    root = Path(project_dir or pptx_path.parent).resolve()
    prs = Presentation(str(pptx_path))
    # Count all linked panels before filtering, including pictures inside groups.
    total = sum(
        desc.startswith("scideck:src=") and desc.lower().endswith(VECTOR_TYPES)
        for slide in prs.slides
        for desc in slide._element.xpath(".//p:pic/p:nvPicPr/p:cNvPr/@descr")
    )
    if not total:
        return 0
    pages = [list(_pictures(slide, root)) for slide in prs.slides]
    if not any(pages):
        print(f"[export] Restored 0/{total} native vector panel(s).")
        return 0
    jobs = []
    with tempfile.TemporaryDirectory(dir=pdf_path.parent) as folder:
        tmp = Path(folder) / "restored.pdf"
        with fitz.open(pdf_path) as doc:
            if len(doc) != len(pages):
                print(f"[warn] Page count mismatch. Restored 0/{total} native vector panel(s).")
                return 0
            counts = Counter(i["xref"] for page in doc for i in page.get_image_info(xrefs=True))
            for page, pics in zip(doc, pages):
                if not pics or page.rotation:
                    continue
                slots = list(_slots(page, counts))
                for rect, path, preview in pics:
                    hits = [ref for ref, box in slots
                            if max(abs(u-v) for u, v in zip(rect, box)) < 0.2]
                    if len(hits) == 1:
                        jobs.append((hits[0], path, preview, rect))
            uses = Counter(job[0] for job in jobs)
            scratch = doc.new_page()
            replaced = 0
            for ref, path, preview, (_, _, width, height) in jobs:
                if uses[ref] != 1:
                    continue
                try:
                    data = path.read_bytes()
                    if b"scideck-pdf\x00" + pdf_stamp(data) not in preview:
                        print(f"[warn] {path.name} changed. Run refresh before export.")
                        continue
                    with panel_pdf(path, data) as panel:
                        if (panel.needs_pass or len(panel) != 1
                                or panel[0].rotation):
                            continue
                        r = panel[0].rect
                        if abs(r.width*height/(r.height*width)-1) > 0.005:
                            continue
                        source = scratch.show_pdf_page(r, panel, 0)
                except (OSError, RuntimeError, ValueError, fitz.FileDataError) as exc:
                    print(f"[export] Skipped {path.name}: {exc}")
                    continue
                doc.xref_copy(source, ref)
                # PDF images occupy a unit square before the Office placement transform.
                doc.xref_set_key(ref, "Matrix", f"[{1/r.width:.14f} 0 0 {1/r.height:.14f} 0 0]")
                replaced += 1
            print(f"[export] Restored {replaced}/{total} native vector panel(s).")
            if not replaced:
                return 0
            doc.delete_page(-1)
            doc.save(tmp, garbage=4, deflate=True)
        os.replace(tmp, pdf_path)
    return replaced
