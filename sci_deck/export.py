"""Read-only PowerPoint COM export (preview PNG / vector PDF) + full-res PDF bitmap restoration."""

from __future__ import annotations

import io
import os
import subprocess
import tempfile
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.oxml.ns import qn

from .media import get_svg_rid
from .vector import restore_pdf_vector_images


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
            desc = sh._element.nvPicPr.cNvPr.get("descr", "")
            if desc.startswith("scideck:src=") and desc.lower().endswith(".pdf"):
                continue  # Vector restoration owns these previews.
            if get_svg_rid(blip) is not None:
                continue
            if any(ch.tag != qn("a:extLst") for ch in blip):
                continue
            eff = sh._element.spPr.find(qn("a:effectLst"))
            if eff is not None and len(eff):
                continue
            xfrm = sh._element.spPr.find(qn("a:xfrm"))
            if xfrm is None or int(xfrm.get("rot", "0")) != 0:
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
        # Count total image-rect occurrences of each xref across the whole PDF to avoid cross-page side effects
        doc_xref_hits: dict[int, int] = {}
        for p in doc:
            for x in {img[0] for img in p.get_images(full=True)}:
                doc_xref_hits[x] = doc_xref_hits.get(x, 0) + len(p.get_image_rects(x))

        for page_idx, candidates in enumerate(pptx_pages):
            if not candidates or page_idx >= len(doc):
                continue
            page = doc[page_idx]
            pdf_slots: dict[int, dict] = {}
            for img in page.get_images(full=True):
                xref, pdf_w, pdf_h = img[0], img[2], img[3]
                if xref in pdf_slots or doc_xref_hits.get(xref, 0) != 1:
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


def _trim_pdf_pages(pdf_path: Path, page_indices_1based: list[int]) -> None:
    """Keep only selected 1-based pages in pdf_path when subset export is requested."""
    import fitz

    with fitz.open(str(pdf_path)) as doc:
        keep = [i - 1 for i in page_indices_1based if 1 <= i <= len(doc)]
        if not keep or len(keep) == len(doc):
            return
        doc.select(keep)
        tmp_pdf = pdf_path.with_suffix(".tmp.pdf")
        doc.save(str(tmp_pdf), garbage=4, deflate=True)
    os.replace(tmp_pdf, pdf_path)


def export_outputs(
    pptx_path: Path, out_dir: Path | None, updated: list[tuple[int, str]],
    *, preview: bool = False, pdf_path: Path | None = None, dpi: int | None = None,
    trim_pdf: bool = False, project_dir: Path | None = None,
) -> None:
    helper = Path(__file__).resolve().parent / "export_com.ps1"
    if dpi is not None:
        import fitz

        target_pdf = pdf_path or Path(tempfile.gettempdir()) / f"scideck_{pptx_path.stem}_{os.getpid()}.pdf"
        cmd = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(helper),
               "-PptxPath", str(pptx_path), "-PdfPath", str(target_pdf)]
        subprocess.run(cmd, check=True)
        restore_pdf_vector_images(pptx_path, target_pdf, project_dir=project_dir)
        restored = restore_pdf_raster_images(pptx_path, target_pdf)
        if restored:
            print(f"[export] Restored {restored} full-res raster image(s) in PDF")
        if out_dir is not None:
            out_dir.mkdir(parents=True, exist_ok=True)
            with fitz.open(str(target_pdf)) as doc:
                for idx, sid in updated:
                    pix = doc[idx - 1].get_pixmap(dpi=dpi, alpha=False)
                    pix.save(str(out_dir / f"{idx:02d}_{sid}_{dpi}dpi.png"))
        if pdf_path is not None and trim_pdf and updated:
            _trim_pdf_pages(pdf_path, [idx for idx, _ in updated])
        if pdf_path is None:
            target_pdf.unlink(missing_ok=True)
        return

    cmd = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(helper), "-PptxPath", str(pptx_path)]
    if pdf_path is not None:
        cmd += ["-PdfPath", str(pdf_path)]
    if preview and out_dir is not None and updated:
        specs = ",".join(f"{idx}:{sid}" for idx, sid in updated)
        cmd += ["-OutDir", str(out_dir.resolve()), "-Specs", specs]
    subprocess.run(cmd, check=True)
    if pdf_path is not None and pdf_path.exists():
        restore_pdf_vector_images(pptx_path, pdf_path, project_dir=project_dir)
        restored = restore_pdf_raster_images(pptx_path, pdf_path)
        if restored:
            print(f"[export] Restored {restored} full-res raster image(s) in PDF")
        if trim_pdf and updated:
            _trim_pdf_pages(pdf_path, [idx for idx, _ in updated])
