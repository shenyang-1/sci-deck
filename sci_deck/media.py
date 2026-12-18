"""Media helpers: natural sizing, vector previews, source tagging, and image pulling."""

from __future__ import annotations

import hashlib
import io
import re
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.oxml.ns import qn

EMU_PER_INCH = 914400.0
SVG_EXT_URI = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
VECTOR_TYPES = (".pdf", ".svg")


def panel_pdf(path: Path, data: bytes):
    """Open a PDF panel, converting SVG in memory only."""
    import fitz

    if path.suffix.lower() == ".svg":
        with fitz.open("svg", data) as svg:
            data = svg.convert_to_pdf()
    return fitz.open("pdf", data)


def pdf_stamp(data: bytes) -> bytes:
    return hashlib.sha256(data).hexdigest().encode("ascii")


def picture_source(path: Path, width_emu: int):
    """Render vector panels at 300 dpi at their placed size. Regular images pass through."""
    if path.suffix.lower() not in VECTOR_TYPES:
        return str(path)
    import fitz
    from PIL.PngImagePlugin import PngInfo

    data = path.read_bytes()
    with panel_pdf(path, data) as doc:
        if doc.needs_pass or len(doc) != 1 or doc[0].rotation:
            raise ValueError(f"Expected one unrotated, unlocked PDF page: {path}")
        page = doc[0]
        zoom = width_emu / EMU_PER_INCH * 300 / page.rect.width
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=True)
        info = PngInfo()
        info.add_text("scideck-pdf", pdf_stamp(data).decode("ascii"))
        buf = io.BytesIO()
        # Decode MuPDF's PNG to obtain straight (not premultiplied) alpha.
        with Image.open(io.BytesIO(pix.tobytes("png"))) as im:
            im.save(buf, "PNG", dpi=(300, 300), pnginfo=info)
        buf.seek(0)
        return buf


def image_natural_size(img_path: Path) -> tuple[float, float]:
    if img_path.suffix.lower() in VECTOR_TYPES:
        import fitz

        with fitz.open(str(img_path)) as doc:
            return float(doc[0].rect.width), float(doc[0].rect.height)
    with Image.open(img_path) as im:
        return float(im.size[0]), float(im.size[1])


def remove_svg_ext(blip) -> None:
    ext_lst = blip.find(qn("a:extLst"))
    if ext_lst is not None:
        for ext in list(ext_lst):
            if ext.get("uri") == SVG_EXT_URI:
                ext_lst.remove(ext)


def get_svg_rid(blip) -> str | None:
    ext_lst = blip.find(qn("a:extLst"))
    if ext_lst is None:
        return None
    for ext in ext_lst:
        if ext.get("uri") == SVG_EXT_URI:
            for child in ext:
                if child.tag.endswith("svgBlip"):
                    return child.get(qn("r:embed"))
    return None


def source_tag(img_path: Path, project_dir: Path) -> str:
    try:
        rel = img_path.resolve().relative_to(project_dir.resolve()).as_posix()
    except ValueError:
        rel = img_path.resolve().as_posix()
    return f"scideck:src={rel}"


def resolve_source(src: Path, project_dir: Path) -> Path | None:
    """Slide assets normally live beside the deck or one directory above it."""
    if src.is_absolute():
        return src if src.is_file() else None
    for root in (project_dir, project_dir.parent):
        candidate = (root / src).resolve()
        if candidate.is_file() and (src.suffix.lower() not in VECTOR_TYPES or candidate.is_relative_to(root.resolve())):
            return candidate
    return None


def slide_id_of(slide, fallback_idx: int) -> str:
    for sh in slide.shapes:
        if sh.name.startswith("scideck:"):
            parts = sh.name.split(":")
            if len(parts) >= 2 and parts[1]:
                return parts[1]
    return f"slide_{fallback_idx}"


def pull_images_from_pptx(pptx_path: Path, dst_dir: Path, target_ids: set[str] | None = None) -> list[Path]:
    """Read-only extraction of embedded SVG/raster images from a PPTX into dst_dir."""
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
            r_id = get_svg_rid(blip) or blip.get(qn("r:embed"))
            if not r_id or r_id not in slide.part.rels:
                continue
            part = slide.part.related_part(r_id)
            ext = Path(str(part.partname)).suffix or ".bin"
            prefix = f"scideck:{sid}:"
            raw_name = sh.name[len(prefix):] if sh.name.startswith(prefix) else sh.name
            clean_name = re.sub(r"[^A-Za-z0-9._-]+", "_", raw_name).strip("_") or f"pic{seq}"
            out_file = dst_dir / f"{idx:02d}_{sid}_{clean_name}{ext}"
            if out_file.exists():
                out_file = dst_dir / f"{idx:02d}_{sid}_{clean_name}_{seq}{ext}"
            out_file.write_bytes(part.blob)
            saved.append(out_file)
    print(f"[pull] Extracted {len(saved)} image(s) -> {dst_dir}")
    return saved
