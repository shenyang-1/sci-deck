"""Single-page PDF panels in editable presentations."""

import io

import fitz
from PIL import Image
import pytest
from pptx import Presentation
from pptx.util import Mm

from sci_deck import DEFAULT_THEME, SlideCanvas, refresh_images_in_pptx
from sci_deck.media import get_svg_rid


def _canvas(root):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    return SlideCanvas(prs, slide, "fig", root, DEFAULT_THEME)


def _panel(path, y=20, pages=1):
    with fitz.open() as doc:
        for _ in range(pages):
            doc.new_page(width=144, height=72).draw_line((10, y), (120, y), width=0.45)
        path.write_bytes(doc.tobytes())


def _previews(pic):
    assert pic._element.nvPicPr.cNvPr.get("descr") == "scideck:src=panel.pdf"
    blip = pic._element.blipFill.blip
    assert get_svg_rid(blip) is None
    png = pic.part.related_part(blip.rEmbed).blob
    with Image.open(io.BytesIO(png)) as im:
        assert im.format == "PNG" and im.mode == "RGBA"
        assert im.size == pytest.approx((80 * 300 / 25.4, 40 * 300 / 25.4), abs=1)
        assert im.getchannel("A").getextrema()[0] == 0
    return png


def test_pdf_preview_and_refresh(tmp_path):
    ctx = _canvas(tmp_path)
    path = tmp_path / "panel.pdf"
    _panel(path)
    pic = ctx.pic("panel.pdf", 10, 15, w=80, role="panel")
    assert pic.box == pytest.approx((10, 15, 80, 40))
    old_png = _previews(pic)
    pic.crop_left, pic.width, pic.left = 0.25, Mm(60), Mm(25)
    out = tmp_path / "fig.pptx"
    ctx.prs.save(out)
    _panel(path, y=50)
    prs = Presentation(out)
    assert refresh_images_in_pptx(prs, tmp_path) == ([(1, "fig")], 1)
    prs.save(out)
    updated = Presentation(out).slides[0].shapes[0]
    assert (updated.shape_id, updated.name) == (pic.shape_id, pic.name)
    assert (updated.left, updated.top, updated.width, updated.height, updated.crop_left) == (
        Mm(25), Mm(15), Mm(60), Mm(40), 0.25)
    assert _previews(updated) != old_png


def test_reject_multipage_panel(tmp_path):
    ctx = _canvas(tmp_path)
    _panel(tmp_path / "panel.pdf", pages=2)
    with pytest.raises(ValueError):
        ctx.pic("panel.pdf", 0, 0, w=80)
    assert len(ctx.slide.shapes) == 0


def test_pull_and_refresh_legacy_svg(tmp_path):
    from sci_deck.export import _extract_pptx_raster_pics

    ctx = _canvas(tmp_path)
    _panel(tmp_path / "panel.pdf")
    (tmp_path / "other.svg").write_text(
        '<svg xmlns="http://www.w3.org/2000/svg" width="144" height="72">'
        '<rect width="144" height="72" fill="blue"/></svg>')
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    from pptx.opc.package import Part
    from pptx.opc.packuri import PackURI
    from pptx.oxml import parse_xml
    from sci_deck.media import SVG_EXT_URI, pull_images_from_pptx

    legacy = ctx.pic("other.svg", 0, 0, w=80)
    data = (tmp_path / "other.svg").read_bytes()
    part = Part(PackURI("/ppt/media/old.svg"), "image/svg+xml", legacy.part.package, data)
    rid = legacy.part.relate_to(part, RT.IMAGE)
    legacy._element.blipFill.blip.append(parse_xml(
        '<a:extLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:s="http://schemas.microsoft.com/office/drawing/2016/SVG/main">'
        f'<a:ext uri="{SVG_EXT_URI}"><s:svgBlip r:embed="{rid}"/></a:ext></a:extLst>'))
    old = tmp_path / "old.pptx"
    ctx.prs.save(old)
    assert pull_images_from_pptx(old, tmp_path / "pull")[0].read_bytes() == data
    ctx.pic("panel.pdf", 0, 50, w=80)
    refresh_images_in_pptx(ctx.prs, tmp_path)
    out = tmp_path / "migrated.pptx"
    ctx.prs.save(out)
    first, second = Presentation(out).slides[0].shapes
    _previews(second)
    assert get_svg_rid(first._element.blipFill.blip) is None
    assert _extract_pptx_raster_pics(out) == [[]]
