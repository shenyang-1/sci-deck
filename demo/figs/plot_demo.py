"""Minimal Stage-1 demo figure script using shared journal_style."""

from __future__ import annotations

import csv
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT.parent))

import journal_style as js

js.apply_style(font_size=9.5)

import matplotlib.pyplot as plt
import numpy as np


def load_rows() -> list[dict]:
    with open(ROOT / "data" / "demo_metrics.csv", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def plot_context_bar(rows: list[dict]) -> None:
    labels = [r["context"] for r in rows]
    c4 = np.array([float(r["C4_pct"]) for r in rows])
    c2 = np.array([float(r["C2_pct"]) for r in rows])
    other = np.clip(100.0 - c4 - c2, 0.0, 100.0)
    y = np.arange(len(labels))[::-1]

    fig, ax = plt.subplots(figsize=(5.0, 3.2))
    ax.barh(y, c4, height=0.58, color=js.PALETTE["blue"], label="C4 state")
    ax.barh(y, c2, left=c4, height=0.58, color=js.PALETTE["orange"], label="C2 state")
    ax.barh(y, other, left=c4 + c2, height=0.58, color=js.PALETTE["gray"], label="Other")
    ax.axvline(50, color=js.PALETTE["muted"], lw=0.75, ls="--", alpha=0.6)
    ax.set_yticks(y)
    ax.set_yticklabels(labels)
    ax.set_xlim(0, 100)
    ax.set_xlabel("Population (%)")
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.15), ncol=3, handlelength=1.2)
    js.clean_axes(ax)
    js.save_fig(fig, ROOT / "build" / "figs" / "demo_context_bar")
    plt.close(fig)


def plot_dg_scatter(rows: list[dict]) -> None:
    x = np.array([float(r["dG_nmr"]) for r in rows])
    y = np.array([float(r["dG_md"]) for r in rows])
    labels = [r["context"].replace("5'-", "").replace("-3'", "") for r in rows]

    fig, ax = plt.subplots(figsize=(4.0, 3.2))
    ax.plot([-1.0, 1.1], [-1.0, 1.1], color=js.PALETTE["muted"], lw=0.8, ls="--", zorder=1)
    ax.scatter(x, y, s=48, color=js.PALETTE["teal"], edgecolors="white", linewidth=0.8, zorder=3)
    for xi, yi, lab in zip(x, y, labels):
        if yi > xi and xi < -0.5:
            dx, dy, ha = (0, 8, "center")
        elif yi > xi:
            dx, dy, ha = (-6, 5, "right")
        else:
            dx, dy, ha = (6, -8, "left")
        ax.annotate(lab, (xi, yi), xytext=(dx, dy), textcoords="offset points", ha=ha, fontsize=8.5, color=js.PALETTE["ink"])
    ax.set_xlim(-1.0, 1.1)
    ax.set_ylim(-1.0, 1.1)
    ax.set_xlabel(r"$\Delta G_{\mathrm{NMR}}$ (kcal/mol)")
    ax.set_ylabel(r"$\Delta G_{\mathrm{MD}}$ (kcal/mol)")
    js.clean_axes(ax)
    js.save_fig(fig, ROOT / "build" / "figs" / "demo_dg_scatter")
    plt.close(fig)


if __name__ == "__main__":
    data_rows = load_rows()
    plot_context_bar(data_rows)
    plot_dg_scatter(data_rows)
