"""Media helpers: natural sizing, native OOXML SVG embedding, source tagging, and image pulling."""

from __future__ import annotations

import hashlib
import io
import re
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement

EMU_PER_INCH = 914400.0
SVG_EXT_URI = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
ASVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def next_media_partname(package, ext: str) -> PackURI:
    existing = {str(p.partname).lower() for p in package.iter_parts()}
    n = 1
    while True:
        cand = f"/ppt/media/image{n}.{ext.lstrip('.')}"
        if cand.lower() not in existing:
            return PackURI(cand)
        n += 1


def pdf_stamp(data: bytes) -> bytes:
    return hashlib.sha256(data).hexdigest().encode("ascii")


def picture_source(path: Path, width_emu: int):
    """Render PDF panels at 300 dpi at their placed size. Regular images pass through."""
    if path.suffix.lower() != ".pdf":
        return str(path)
    import fitz
    from PIL.PngImagePlugin import PngInfo

    data = path.read_bytes()
    with fitz.open("pdf", data) as doc:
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


def render_svg_fallback_png(svg_path: Path, width_emu: int) -> bytes:
    import fitz

    with fitz.open(str(svg_path)) as doc:
        page = doc[0]
        target_w_in = max(width_emu / EMU_PER_INCH, 0.25)
        zoom = min(
            max((target_w_in * 300.0) / max(page.rect.width, 1.0), 2.0),
            2400.0 / max(page.rect.width, page.rect.height, 1.0),
        )
        return page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=True).tobytes("png")


def image_natural_size(img_path: Path) -> tuple[float, float]:
    if img_path.suffix.lower() in (".svg", ".pdf"):
        import fitz

        with fitz.open(str(img_path)) as doc:
            return float(doc[0].rect.width), float(doc[0].rect.height)
    with Image.open(img_path) as im:
        return float(im.size[0]), float(im.size[1])


def set_svg_ext(blip, svg_r_id: str | None) -> None:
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


def add_svg_picture(slide, svg_path: Path, left, top, width, height):
    """Embed native vector SVG with an OOXML-required fallback PNG."""
    svg_bytes = svg_path.read_bytes()
    png_bytes = render_svg_fallback_png(svg_path, int(width))
    shp = slide.shapes.add_picture(io.BytesIO(png_bytes), left, top, width, height)
    package = slide.part.package
    svg_part = Part(next_media_partname(package, "svg"), "image/svg+xml", package, blob=svg_bytes)
    r_id = slide.part.relate_to(svg_part, RT.IMAGE)
    set_svg_ext(shp._element.blipFill.blip, r_id)
    return shp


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
        if candidate.is_file() and (src.suffix.lower() != ".pdf" or candidate.is_relative_to(root.resolve())):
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
