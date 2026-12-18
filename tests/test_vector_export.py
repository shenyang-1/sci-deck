"""Vector restoration tests without Office or COM."""

import fitz
import pytest
from pptx import Presentation
from pptx.util import Pt

from sci_deck import DEFAULT_THEME, SlideCanvas


def _panel(path, width):
    with fitz.open() as doc:
        page = doc.new_page(width=144, height=72)
        page.draw_line((14.4, 36), (129.6, 36), width=width)
        path.write_bytes(doc.tobytes())


def _fixture(folder, shared=False, ext="pdf"):
    source = folder / f"panel.{ext}"
    if ext == "svg":
        source.write_text('<svg xmlns="http://www.w3.org/2000/svg" width="144" height="72">'
                          '<path d="M14.4 36 H129.6" stroke="black" stroke-width="0.45"/></svg>')
    else:
        _panel(source, 0.45)
    pptx, pdf = folder / "slide.pptx", folder / "slide.pdf"
    prs = Presentation()
    prs.slide_width, prs.slide_height = Pt(288), Pt(180)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    ctx = SlideCanvas(prs, slide, "demo", folder, DEFAULT_THEME, unit="pt")
    pic = ctx.pic(source.name, 24, 36, w=144, role="panel")
    png = pic.image.blob
    prs.save(pptx)

    with fitz.open() as doc:
        page = doc.new_page(width=288, height=180)
        ref = page.insert_image(fitz.Rect(24, 36, 168, 108), stream=png)
        if shared:
            page.insert_image(fitz.Rect(192, 0, 264, 36), xref=ref)
        page.draw_line((24, 100), (55, 60), width=0.35)
        doc.save(pdf)
    return pptx, pdf


@pytest.mark.parametrize("ext", ["pdf", "svg"])
def test_vector_restores_stroke_and_keeps_overlay(tmp_path, ext):
    from sci_deck import restore_pdf_vector_images

    pptx, pdf = _fixture(tmp_path, ext=ext)
    before = pptx.read_bytes()
    assert restore_pdf_vector_images(pptx, pdf) == 1
    assert pptx.read_bytes() == before
    with fitz.open(pdf) as doc:
        assert len(doc) == 1
        assert not doc[0].get_images()
        strokes = [d for d in doc[0].get_drawings() if d["type"] == "s"]
        assert [d["width"] for d in strokes] == pytest.approx([0.45, 0.35], abs=0.001)
        assert tuple(strokes[0]["rect"]) == pytest.approx((38.4, 72, 153.6, 72), abs=0.01)
        # The unpainted portion of a transparent source must stay transparent.
        pix = doc[0].get_pixmap(alpha=True)
        assert pix.pixel(90, 55)[-1] == 0
        assert pix.pixel(90, 72)[-1] > 0


@pytest.mark.parametrize("reason", ["stale", "shared", "missing", "broken", "moved", "rotated"])
def test_vector_skips_unsafe_replacement(tmp_path, reason, capsys):
    from sci_deck import restore_pdf_vector_images

    pptx, pdf = _fixture(tmp_path, shared=reason == "shared")
    if reason == "stale":
        _panel(tmp_path / "panel.pdf", 0.8)  # Deck still embeds the earlier PNG.
    elif reason == "missing":
        (tmp_path / "panel.pdf").unlink()
    elif reason == "broken":
        (tmp_path / "panel.pdf").write_bytes(b"broken")
    elif reason in ("moved", "rotated"):
        prs = Presentation(pptx)
        shape = prs.slides[0].shapes[0]
        if reason == "moved":
            shape.left = Pt(33)
        else:
            shape.rotation = 90
        prs.save(pptx)
    before = pdf.read_bytes()
    assert restore_pdf_vector_images(pptx, pdf) == 0
    assert "Restored 0/1" in capsys.readouterr().out
    assert pdf.read_bytes() == before


def test_restore_total_includes_grouped_panel(tmp_path, capsys):
    from sci_deck import restore_pdf_vector_images

    pptx, pdf = _fixture(tmp_path)
    prs = Presentation(pptx)
    slide = prs.slides[0]
    ctx = SlideCanvas(prs, slide, "demo", tmp_path, DEFAULT_THEME, unit="pt")
    grouped = ctx.pic("panel.pdf", 180, 36, w=72, role="grouped")
    slide.shapes.add_group_shape([grouped])
    prs.save(pptx)
    assert restore_pdf_vector_images(pptx, pdf) == 1
    assert "Restored 1/2" in capsys.readouterr().out


def test_cropped_preview_retains_office_clip(tmp_path):
    from sci_deck import restore_pdf_vector_images

    pptx, pdf = _fixture(tmp_path)
    prs = Presentation(pptx)
    pic = prs.slides[0].shapes[0]
    pic.crop_left, pic.left, pic.width = 0.25, Pt(60), Pt(108)
    prs.save(pptx)
    with fitz.open(pdf) as doc:
        page = doc[0]
        stream = b"q 60 72 108 72 re W* n\n" + page.read_contents() + b"\nQ"
        ref = page.get_contents()[0]
        doc.update_stream(ref, stream)
        page.set_contents(ref)
        doc.saveIncr()
    assert restore_pdf_vector_images(pptx, pdf) == 1
    with fitz.open(pdf) as doc:
        assert doc[0].read_contents() == stream


@pytest.mark.parametrize("dpi", [None, 144])
def test_export_restores_before_render(tmp_path, monkeypatch, dpi):
    from sci_deck import export_outputs

    pptx, pdf = _fixture(tmp_path)
    commands = []
    monkeypatch.setattr("sci_deck.export.subprocess.run", lambda cmd, check: commands.append(cmd))
    export_outputs(pptx, tmp_path, [(1, "demo")], pdf_path=pdf, dpi=dpi)
    assert len(commands) == 1 and "-Specs" not in commands[0] and "-PdfPath" in commands[0]
    with fitz.open(pdf) as doc:
        assert doc[0].get_drawings()[-2]["width"] == pytest.approx(0.45, abs=0.001)
        if dpi:
            png = fitz.Pixmap(str(tmp_path / "01_demo_144dpi.png"))
            assert png.samples == doc[0].get_pixmap(dpi=dpi).samples
