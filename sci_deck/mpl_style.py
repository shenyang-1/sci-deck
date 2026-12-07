"""Optional Nature/JACS-inspired matplotlib style defaults for presentation plots."""

from __future__ import annotations

from pathlib import Path
import sys
import matplotlib as mpl
import matplotlib.font_manager as fm

PALETTE = {
    "ink": "#222222",
    "muted": "#555555",
    "blue": "#4C78A8",
    "orange": "#E08234",
    "teal": "#147C73",
    "accent": "#B65636",
    "purple": "#660874",
    "gray": "#D5DCE0",
}

_ARIAL_PATHS = (
    Path("C:/Windows/Fonts/arial.ttf"),
    Path("/System/Library/Fonts/Supplemental/Arial.ttf"),
    Path("/usr/share/fonts/truetype/msttcorefonts/Arial.ttf"),
)


def apply_style(font_size: float = 9.5, rc: dict | None = None) -> None:
    """Apply restrained journal-ready matplotlib defaults (freely overridable via rc)."""
    if "matplotlib.pyplot" not in sys.modules:
        mpl.use("Agg")

    font_name = "sans-serif"
    for candidate in _ARIAL_PATHS:
        if candidate.exists():
            fm.fontManager.addfont(str(candidate))
            font_name = fm.FontProperties(fname=candidate).get_name()
            break

    ink = PALETTE["ink"]
    params = {
        "font.family": font_name,
        "font.sans-serif": [font_name, "Arial", "DejaVu Sans"],
        "font.size": font_size,
        "font.weight": "normal",
        "text.color": ink,
        "axes.labelcolor": ink,
        "axes.edgecolor": ink,
        "axes.linewidth": 0.85,
        "axes.labelsize": font_size + 0.5,
        "axes.labelweight": "normal",
        "axes.titlesize": font_size + 1.0,
        "axes.titleweight": "normal",
        "axes.grid": False,
        "axes.spines.top": False,
        "axes.spines.right": False,
        "axes.unicode_minus": False,
        "xtick.color": ink,
        "ytick.color": ink,
        "xtick.major.width": 0.8,
        "ytick.major.width": 0.8,
        "xtick.major.size": 3.5,
        "ytick.major.size": 3.5,
        "legend.frameon": False,
        "legend.fontsize": font_size - 0.5,
        "figure.facecolor": "white",
        "axes.facecolor": "white",
        "savefig.facecolor": "white",
        "pdf.fonttype": 42,
        "svg.fonttype": "none",
        "mathtext.default": "regular",
    }
    if rc:
        params.update(rc)
    mpl.rcParams.update(params)


def clean_axes(ax, hide_spines: tuple[str, ...] = ("top", "right")) -> None:
    """Remove visual clutter from an Axes while keeping clean data framing."""
    for spine in hide_spines:
        if spine in ax.spines:
            ax.spines[spine].set_visible(False)
    ax.grid(False)
    ax.tick_params(direction="out")


def save_fig(
    fig,
    out_stem: str | Path,
    dpi: int = 300,
    formats: tuple[str, ...] = ("png", "svg"),
) -> list[Path]:
    """Save figure with clean white background and tight margins."""
    stem = Path(out_stem)
    stem.parent.mkdir(parents=True, exist_ok=True)
    saved: list[Path] = []
    for ext in formats:
        out_path = stem.with_suffix(f".{ext.lstrip('.')}")
        kwargs = {"facecolor": "white", "bbox_inches": "tight", "pad_inches": 0.04}
        if ext.lower() in {"png", "jpg", "jpeg", "tif", "tiff"}:
            kwargs["dpi"] = dpi
        fig.savefig(out_path, **kwargs)
        saved.append(out_path)
    return saved
