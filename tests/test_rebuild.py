"""Incremental rebuilds must preserve hand-edited layers and live media."""

from zipfile import ZipFile

import pytest
from PIL import Image
from pptx import Presentation
from pptx.util import Mm

from sci_deck.deck import build_slides


def test_rebuild_keeps_manual_layers_and_reclaims_unused_media(tmp_path):
    template, out = tmp_path / "template.pptx", tmp_path / "slide.pptx"
    Presentation().save(template)
    png, svg = tmp_path / "image.png", tmp_path / "plot.svg"
    Image.new("RGB", (40, 30), "blue").save(png)
    svg.write_text('<svg xmlns="http://www.w3.org/2000/svg" width="20" height="20">'
                   '<circle cx="10" cy="10" r="8"/></svg>')

    def draw(ctx):
        ctx.pic(png, 0, 0, w=20, role="photo")
        ctx.pic(svg, 25, 0, w=20, role="plot")

    def rebuild(fn):
        build_slides(template, out, [("S1", fn)], project_dir=tmp_path, layout=6)

    rebuild(draw)
    prs = Presentation(out)
    shapes = prs.slides[0].shapes
    photo, plot = shapes
    group = shapes.add_group_shape()
    group.name = "background"
    group.shapes.add_picture(str(png), 0, 0, Mm(20))
    photo._element.addprevious(group._element)
    for name in ("between", "arrow", "label"):
        shape = shapes.add_textbox(0, 0, Mm(10), Mm(10))
        shape.name = name
        if name == "between":
            plot._element.addprevious(shape._element)
    prs.save(out)

    Image.new("RGB", (40, 30), "red").save(png)

    def expanded(ctx):
        draw(ctx)
        ctx.label(0, 0, 10, 10, "test", role="extra")

    rebuild(expanded)
    rebuild(expanded)
    shapes = Presentation(out).slides[0].shapes
    assert [sh.name for sh in shapes] == [
        "background", "scideck:S1:photo", "between", "scideck:S1:plot",
        "scideck:S1:extra", "arrow", "label",
    ]
    assert shapes[0].shapes[0].image.blob != shapes[1].image.blob
    with ZipFile(out) as package:
        assert not any(n.endswith(".svg") for n in package.namelist())
        assert len([n for n in package.namelist() if n.startswith("ppt/media/")]) == 3


def test_unknown_target_does_not_replace_deck(tmp_path):
    template, out = tmp_path / "template.pptx", tmp_path / "slide.pptx"
    Presentation().save(template)
    out.write_bytes(b"existing output")
    with pytest.raises(SystemExit, match="No matching slides"):
        build_slides(template, out, [("S1", {})], project_dir=tmp_path,
                     fresh=True, target_ids={"typo"})
    assert out.read_bytes() == b"existing output"
