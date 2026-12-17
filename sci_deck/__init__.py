"""sci-deck: lightweight bidirectional toolkit for scientific .pptx decks & figures."""

from .canvas import SlideCanvas, compute_boxes, render_spec_slide
from .cli import run_deck
from .deck import export_layout_json, refresh_images_in_pptx
from .export import export_outputs, restore_pdf_raster_images
from .media import pull_images_from_pptx
from .text import DEFAULT_THEME, parse_rich_text, rgb, write_rich_text

from .vector import restore_pdf_vector_images

__all__ = [
    "DEFAULT_THEME",
    "SlideCanvas",
    "compute_boxes",
    "export_layout_json",
    "export_outputs",
    "parse_rich_text",
    "pull_images_from_pptx",
    "refresh_images_in_pptx",
    "render_spec_slide",
    "restore_pdf_raster_images",
    "restore_pdf_vector_images",
    "rgb",
    "run_deck",
    "write_rich_text",
]
