"""Fast offline unit tests for sci-deck (no PowerPoint COM required)."""

from __future__ import annotations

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
