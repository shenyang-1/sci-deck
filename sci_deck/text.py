"""Neutral theme defaults and native OpenXML rich-text (sup/sub/symbols) helpers."""

from __future__ import annotations

import re

from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Pt

# Minimal, neutral defaults (template styling belongs to your .pptx master & project theme).
DEFAULT_THEME: dict[str, str | None] = {
    "font_en": "Arial",
    "font_zh": None,
    "title_color": "#1A1A1A",
    "ink": "#1A1A1A",
    "muted": "#666666",
    "blue": "#216386",
    "teal": "#147C73",
    "accent": "#B65636",
    "arrow": "#888888",
    "divider": "#E0E0E0",
    "ph_bg": "#F9FAFB",
    "ph_bd": "#B8C4CC",
}

SYMBOLS = {
    "rightleftharpoons": "⇌",
    "Delta": "Δ",
    "alpha": "α",
    "beta": "β",
    "gamma": "γ",
    "delta": "δ",
    "rho": "ρ",
    "tau": "τ",
    "omega": "ω",
    "mu": "μ",
    "pm": "±",
    "times": "×",
    "to": "→",
    "le": "≤",
    "ge": "≥",
    "approx": "≈",
    "cdot": "·",
}

ALIGNS = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}
SCRIPT_RE = re.compile(r"(\^\{[^}]+\}|_\{[^}]+\})")
SYMBOL_RE = re.compile(r"\\([A-Za-z]+)(?:\{\})?")


def rgb(color: str, theme: dict | None = None) -> RGBColor:
    val = (theme or DEFAULT_THEME).get(color, color)
    return RGBColor.from_string(str(val).lstrip("#"))


def parse_rich_text(text: str) -> list[tuple[str, str | None]]:
    """Expand light TeX symbols and ^{sup} / _{sub} into (chunk, script) runs."""
    expanded = SYMBOL_RE.sub(lambda m: SYMBOLS.get(m.group(1), m.group(0)), str(text))
    runs: list[tuple[str, str | None]] = []
    for part in SCRIPT_RE.split(expanded):
        if not part:
            continue
        if part.startswith("^{") and part.endswith("}"):
            runs.append((part[2:-1], "sup"))
        elif part.startswith("_{") and part.endswith("}"):
            runs.append((part[2:-1], "sub"))
        else:
            runs.append((part, None))
    return runs or [("", None)]


def set_east_asian_font(rPr, typeface: str) -> None:
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = OxmlElement("a:ea")
        latin = rPr.find(qn("a:latin"))
        if latin is not None:
            latin.addnext(ea)
        else:
            rPr.append(ea)
    ea.set("typeface", typeface)


def write_rich_text(
    tf, text: str, theme: dict, size: float, color: str, bold: bool = False,
    align: str = "left", font_en: str | None = None,
) -> None:
    tf.word_wrap = True
    tf.clear()
    font_zh = theme.get("font_zh")
    for idx, line in enumerate(str(text).split("\n")):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = ALIGNS.get(align, PP_ALIGN.LEFT)
        for chunk, script in parse_rich_text(line):
            run = p.add_run()
            run.text = chunk
            run.font.name = font_en or theme["font_en"] or "Arial"
            run.font.size = Pt(size)
            run.font.bold = bold
            run.font.color.rgb = rgb(color, theme)
            rPr = run._r.get_or_add_rPr()
            if font_zh:
                set_east_asian_font(rPr, font_zh)
            if script == "sup":
                rPr.set("baseline", "30000")
            elif script == "sub":
                rPr.set("baseline", "-25000")
