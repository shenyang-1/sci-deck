"""Fast offline unit tests for sci-deck (no PowerPoint COM required)."""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Mm, Pt

from sci_deck import (
    DEFAULT_THEME,
    SlideCanvas,
    export_layout_json,
    parse_rich_text,
    pull_images_from_pptx,
    refresh_images_in_pptx,
    run_deck,
)
from sci_deck.export import _extract_pptx_raster_pics


def _make_blank_template(path: Path, w_mm: float = 210.0, h_mm: float = 297.0) -> Path:
    prs = Presentation()
    prs.slide_width = Mm(w_mm)
    prs.slide_height = Mm(h_mm)
    prs.save(str(path))
    return path


def _make_sample_svg(path: Path, marker: str = "V1") -> Path:
    path.write_text(
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 200 100" width="200" height="100">'
        f'<!-- {marker} -->'
        f'<rect x="5" y="5" width="190" height="90" fill="none" stroke="#1A1A1A" stroke-width="2"/>'
        f'<text x="20" y="55" font-family="Arial" font-size="14">Sample {marker}</text>'
        f'</svg>',
        encoding="utf-8",
    )
    return path


def _make_sample_png(path: Path, size: tuple[int, int] = (400, 300)) -> Path:
    im = Image.new("RGBA", size, (255, 255, 255, 0))
    ImageDraw.Draw(im).rectangle([20, 20, size[0] - 20, size[1] - 20], outline=(33, 99, 134, 255), width=8)
    im.save(path)
    return path


def test_parse_rich_text():
    runs = parse_rich_text(r"^{19}F R_{1\rho} \cdot p_{B} \Delta{}G \rightleftharpoons \tau_{ex}")
    assert runs == [
        ("19", "sup"),
        ("F R", None),
        ("1ρ", "sub"),
        (" · p", None),
        ("B", "sub"),
        (" ΔG ⇌ τ", None),
        ("ex", "sub"),
    ]


def test_svg_placeholder_refresh_inspect_pull(tmp_path: Path):
    tpl = _make_blank_template(tmp_path / "tpl.pptx")
    svg = _make_sample_svg(tmp_path / "panel_a.svg", "V1")
    out = tmp_path / "out.pptx"

    def slide_fn(ctx: SlideCanvas) -> None:
        p = ctx.pic(svg, 15, 20, w=80, role="panel_a")
        assert p.box == (15, 20, 80, 40.0)
        ph = ctx.placeholder(110, 20, 60, 40, "Pending", size=7.0, role="ph_b")
        assert ph.box == (110, 20, 60, 40)
        assert "(60 × 40 mm)" in ph.text_frame.text
        ctx.label(15, 62, 80, 5, "D_{2}O / ^{1}H", size=7.0, role="cap_a")

    run_deck(tpl, out, [("fig1", slide_fn)], project_dir=tmp_path, layout=6, cli_args=["--fresh"])

    # Verify SVG embedded + content type registered
    with zipfile.ZipFile(out) as z:
        assert any(n.endswith(".svg") for n in z.namelist())
        assert "image/svg+xml" in z.read("[Content_Types].xml").decode("utf-8")

    # Simulate PowerPoint hand-tweaks (drag panel_a + drag cap_a + add manual textbox)
    prs = Presentation(str(out))
    s = prs.slides[0]
    pic = next(sh for sh in s.shapes if sh.name.endswith(":panel_a"))
    cap = next(sh for sh in s.shapes if sh.name.endswith(":cap_a"))
    pic.left, pic.top, pic.width, pic.height = Mm(25), Mm(30), Mm(90), Mm(45)
    cap.left, cap.top = Mm(25), Mm(77)
    man = s.shapes.add_textbox(Mm(120), Mm(80), Mm(40), Mm(8))
    man.name = "User Note"
    man.text_frame.text = "Manual annotation"
    prs.save(str(out))

    # Update SVG on disk & hot-refresh in place
    _make_sample_svg(svg, "V2")
    prs2 = Presentation(str(out))
    updated, count = refresh_images_in_pptx(prs2, tmp_path)
    assert count == 1 and updated == [(1, "fig1")]
    prs2.save(str(out))

    # Inspect layout confirms hand-tweaks + unmanaged textbox preserved
    layout = export_layout_json(out, unit="mm", out_path=str(tmp_path / "layout.json"))
    by_name = {sh["name"]: sh for sh in layout["slides"][0]["shapes"]}
    assert by_name["scideck:fig1:panel_a"]["x"] == 25.0
    assert by_name["scideck:fig1:panel_a"]["w"] == 90.0
    assert by_name["scideck:fig1:cap_a"]["x"] == 25.0
    assert by_name["User Note"]["managed"] is False

    # Pull extracts updated V2 SVG
    pulled = pull_images_from_pptx(out, tmp_path / "pulled")
    assert len(pulled) == 1 and pulled[0].name == "01_fig1_panel_a.svg"
    assert "V2" in pulled[0].read_text(encoding="utf-8")


def test_extract_pptx_raster_pics_crop_and_skips(tmp_path: Path):
    tpl = _make_blank_template(tmp_path / "tpl.pptx")
    svg = _make_sample_svg(tmp_path / "vec.svg")
    png = _make_sample_png(tmp_path / "hi.png", (400, 300))
    out = tmp_path / "rasters.pptx"

    def slide_fn(ctx: SlideCanvas) -> None:
        ctx.pic(svg, 10, 10, w=40, role="svg")
        ctx.pic(png, 10, 40, w=50, role="normal")
        p_crop = ctx.pic(png, 70, 40, w=50, h=40, role="cropped")
        sr = OxmlElement("a:srcRect")
        for attr, val in (("l", "10000"), ("t", "20000"), ("r", "10000"), ("b", "20000")):
            sr.set(attr, val)
        p_crop._element.blipFill.insert(1, sr)
        p_rot = ctx.pic(png, 130, 40, w=40, role="rotated")
        p_rot.rotation = 45.0

    run_deck(tpl, out, [("r1", slide_fn)], project_dir=tmp_path, layout=6, cli_args=["--fresh"])
    pages = _extract_pptx_raster_pics(out)
    assert len(pages) == 1
    dims = sorted((item["w"], item["h"]) for item in pages[0])
    # SVG & rotated skipped; normal (400x300) + cropped 80%x60% (320x180) extracted
    assert dims == [(320, 180), (400, 300)]
    assert DEFAULT_THEME["font_zh"] is None


def test_template_overwrite_blocked(tmp_path: Path):
    import pytest

    tpl = _make_blank_template(tmp_path / "master.pptx")
    with pytest.raises(SystemExit, match="禁止覆盖只读母版"):
        run_deck(tpl, tpl, [("s1", lambda ctx: ctx.label(10, 10, 20, 5, "hi"))], project_dir=tmp_path, layout=6, cli_args=["--fresh"])


def test_cropped_refresh_keeps_frame_and_no_svg_bloat(tmp_path: Path):
    tpl = _make_blank_template(tmp_path / "tpl.pptx")
    svg = _make_sample_svg(tmp_path / "panel.svg", "V1")
    out = tmp_path / "layout" / "fig.pptx"

    def slide_fn(ctx: SlideCanvas) -> None:
        ctx.pic(svg, 15, 20, w=80, role="p1")

    run_deck(tpl, out, [("s1", slide_fn)], project_dir=tmp_path, layout=6, cli_args=["--fresh"])

    # Crop left/right 25% manually in PowerPoint (visible aspect becomes half width -> 40 x 40 mm)
    prs = Presentation(str(out))
    pic = prs.slides[0].shapes[0]
    sr = OxmlElement("a:srcRect")
    sr.set("l", "25000")
    sr.set("r", "25000")
    pic._element.blipFill.insert(1, sr)
    pic.width = Mm(40)
    pic.height = Mm(40)
    orig_box = (int(pic.left), int(pic.top), int(pic.width), int(pic.height))
    prs.save(str(out))

    # Refresh twice from out.parent (layout/) -> must auto-resolve parent project dir, keep cropped box, no SVG bloat
    for marker in ("V1", "V2", "V3"):
        _make_sample_svg(svg, marker)
        prs2 = Presentation(str(out))
        _, count = refresh_images_in_pptx(prs2, out.parent)
        assert count == 1
        prs2.save(str(out))

    prs3 = Presentation(str(out))
    pic3 = prs3.slides[0].shapes[0]
    assert (int(pic3.left), int(pic3.top), int(pic3.width), int(pic3.height)) == orig_box
    with zipfile.ZipFile(out) as z:
        svg_parts = [n for n in z.namelist() if n.endswith(".svg")]
        assert len(svg_parts) == 1, svg_parts


def test_restore_pdf_raster_replaces_unique_and_skips_cross_page_shared_xref(tmp_path: Path):
    import fitz
    from sci_deck import restore_pdf_raster_images

    tpl = _make_blank_template(tmp_path / "tpl.pptx", w_mm=100.0, h_mm=100.0)
    # Two distinct hi-res PNGs (vertical red vs horizontal blue) + one unique green hi-res PNG
    hi_v = tmp_path / "hi_v.png"
    hi_h = tmp_path / "hi_h.png"
    hi_u = tmp_path / "hi_u.png"
    im_v = Image.new("RGB", (400, 400), (200, 40, 40))
    im_h = Image.new("RGB", (400, 400), (40, 80, 200))
    im_u = Image.new("RGB", (400, 400), (40, 180, 80))
    im_v.save(hi_v)
    im_h.save(hi_h)
    im_u.save(hi_u)

    pptx_path = tmp_path / "two_page.pptx"
    run_deck(
        tpl, pptx_path,
        [
            ("p1", lambda ctx: (ctx.pic(hi_v, 10, 10, w=30), ctx.pic(hi_u, 50, 10, w=30))),
            ("p2", lambda ctx: ctx.pic(hi_h, 10, 10, w=30)),
        ],
        project_dir=tmp_path, layout=6, cli_args=["--fresh"],
    )

    # Synthesize a 2-page PDF where (10,10,30x30 mm) shares ONE low-res xref across pages 1 & 2,
    # while (50,10,30x30 mm) on page 1 has a unique low-res xref.
    pt_per_mm = 72.0 / 25.4
    r_shared = fitz.Rect(10 * pt_per_mm, 10 * pt_per_mm, 40 * pt_per_mm, 40 * pt_per_mm)
    r_unique = fitz.Rect(50 * pt_per_mm, 10 * pt_per_mm, 80 * pt_per_mm, 40 * pt_per_mm)
    lo_shared = tmp_path / "lo_shared.png"
    lo_unique = tmp_path / "lo_unique.png"
    Image.new("RGB", (60, 60), (120, 120, 120)).save(lo_shared)
    Image.new("RGB", (60, 60), (100, 100, 100)).save(lo_unique)

    pdf_path = tmp_path / "two_page.pdf"
    doc = fitz.open()
    doc.new_page(width=100 * pt_per_mm, height=100 * pt_per_mm)
    doc.new_page(width=100 * pt_per_mm, height=100 * pt_per_mm)
    xref_shared = doc[0].insert_image(r_shared, filename=str(lo_shared))
    doc[1].insert_image(r_shared, xref=xref_shared)
    doc[0].insert_image(r_unique, filename=str(lo_unique))
    doc.save(str(pdf_path))
    doc.close()

    replaced = restore_pdf_raster_images(pptx_path, pdf_path)
    assert replaced == 1

    with fitz.open(str(pdf_path)) as out_doc:
        p1_imgs = out_doc[0].get_images(full=True)
        p2_imgs = out_doc[1].get_images(full=True)
        assert sorted((i[2], i[3]) for i in p1_imgs) == [(60, 60), (400, 400)]
        assert sorted((i[2], i[3]) for i in p2_imgs) == [(60, 60)]
        # Verify restored unique image on page 1 actually has green pixels from hi_u
        hi_xref = next(i[0] for i in p1_imgs if i[2] == 400)
        restored_im = Image.open(io.BytesIO(out_doc.extract_image(hi_xref)["image"]))
        assert restored_im.getpixel((200, 200)) == (40, 180, 80)
