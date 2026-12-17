"""CLI entry points: 5-subcommand `sci-deck` tool + `run_deck()` helper for Python deck scripts."""

from __future__ import annotations

import argparse
from pathlib import Path
from typing import Callable

import yaml
from pptx import Presentation

from .canvas import SlideCanvas
from .deck import (
    build_slides,
    export_layout_json,
    list_slides,
    refresh_images_in_pptx,
    run_fig_scripts,
    save_atomic,
)
from .export import export_outputs
from .media import pull_images_from_pptx


def _parse_ids(raw: str | None) -> set[str] | None:
    if not raw:
        return None
    return {s.strip() for s in raw.split(",") if s.strip()}


def _maybe_export(
    out: Path, updated: list[tuple[int, str]], preview_dir: Path | None,
    *, preview: bool, pdf: bool, dpi: int | None, project_dir: Path | None = None, trim_pdf: bool = False,
) -> None:
    if not (preview or pdf or dpi) or not updated:
        return
    pdir = preview_dir or (out.parent / "previews")
    pdf_out = out.with_suffix(".pdf") if pdf else None
    export_outputs(out, pdir if (preview or dpi) else None, updated,
                   preview=preview, pdf_path=pdf_out, dpi=dpi, trim_pdf=trim_pdf, project_dir=project_dir)
    if pdf_out:
        print(f"[export] PDF -> {pdf_out}")
    if preview or dpi:
        tag = f" @ {dpi} dpi" if dpi else ""
        print(f"[preview] Exported {len(updated)} slide(s){tag} -> {pdir}")


def run_deck(
    template: str | Path,
    output: str | Path,
    slides: list[tuple[str, dict | Callable[[SlideCanvas], None]]],
    *,
    project_dir: Path,
    layout: str | int = "仅标题",
    theme: dict | None = None,
    unit: str = "mm",
    figs_dir: Path | None = None,
    preview_dir: Path | None = None,
    cli_args: list[str] | None = None,
) -> Path:
    """Ergonomic single-script runner for Python deck/figure scripts."""
    ap = argparse.ArgumentParser(description="Build, refresh images, export, or inspect a scientific PPTX.")
    ap.add_argument("--slides", help="Comma-separated slide IDs to target")
    ap.add_argument("--figs", nargs="?", const="all", default=None, help="Run all or matching figure scripts")
    ap.add_argument("--refresh-images", action="store_true", help="Hot-swap linked images without touching layout")
    ap.add_argument("--export-layout", nargs="?", const="-", default=None, help="Export layout JSON (path or stdout)")
    ap.add_argument("--pull-images", type=Path, default=None, help="Extract embedded SVG/raster images into a folder")
    ap.add_argument("--preview", action="store_true", help="Export true-aspect PNG previews via PowerPoint")
    ap.add_argument("--pdf", action="store_true", help="Export lossless vector PDF (with full-res raster restore)")
    ap.add_argument("--dpi", type=int, default=None, help="Rasterize slides from vector PDF at exact DPI (e.g. 600)")
    ap.add_argument("--fresh", action="store_true", help="Re-clone fresh deck from read-only template")
    ap.add_argument("--reset-slide", action="store_true", help="Also clear manual shapes on updated slides")
    ap.add_argument("--output", type=Path, default=None, help="Optional override output PPTX path")
    args = ap.parse_args(cli_args)

    target_ids = _parse_ids(args.slides)
    out = Path(args.output or output)
    if not out.is_absolute():
        out = (project_dir / out).resolve()

    if args.export_layout is not None:
        if not out.exists():
            raise SystemExit(f"PPTX not found: {out}")
        export_layout_json(out, unit=unit, target_ids=target_ids, out_path=args.export_layout)
        return out

    if args.pull_images is not None:
        if not out.exists():
            raise SystemExit(f"PPTX not found: {out}")
        dst = args.pull_images if args.pull_images.is_absolute() else (project_dir / args.pull_images).resolve()
        pull_images_from_pptx(out, dst, target_ids=target_ids)
        return out

    if args.figs is not None:
        run_fig_scripts(project_dir, args.figs, figs_dir=figs_dir)

    if args.refresh_images:
        if not out.exists():
            raise SystemExit(f"PPTX not found for --refresh-images: {out}")
        prs = Presentation(str(out))
        updated, count = refresh_images_in_pptx(prs, project_dir, target_ids=target_ids)
        if count > 0:
            save_atomic(prs, out)
        print(f"[refresh] Replaced {count} image(s) in {out} | slides: {', '.join(sid for _, sid in updated) or 'none'}")
        export_targets = updated or list_slides(out, target_ids=target_ids)
        _maybe_export(out, export_targets, preview_dir, preview=args.preview, pdf=args.pdf, dpi=args.dpi, project_dir=project_dir, trim_pdf=bool(target_ids))
        return out

    tpl = Path(template)
    if not tpl.is_absolute():
        tpl = (project_dir / tpl).resolve()

    updated, fresh_build = build_slides(
        tpl, out, slides,
        project_dir=project_dir, layout=layout, theme=theme, unit=unit,
        target_ids=target_ids, fresh=args.fresh, reset_slide=args.reset_slide,
    )
    mode = "fresh" if fresh_build else "incremental"
    print(f"[deck] Saved ({mode}) -> {out} | updated: {', '.join(sid for _, sid in updated)}")
    _maybe_export(out, updated, preview_dir, preview=args.preview, pdf=args.pdf, dpi=args.dpi, project_dir=project_dir, trim_pdf=bool(target_ids))
    return out


def _load_yaml_target(yaml_path: Path):
    cfg = yaml.safe_load(yaml_path.read_text(encoding="utf-8"))
    project_dir = yaml_path.parent
    tpl = Path(cfg["template"])
    if not tpl.is_absolute():
        tpl = (project_dir / tpl).resolve()
    out = Path(cfg.get("output", "build/deck.pptx"))
    if not out.is_absolute():
        out = (project_dir / out).resolve()
    slides = [(str(spec["id"]), spec) for spec in cfg.get("slides", [])]
    return project_dir, tpl, out, slides, cfg


def main(argv: list[str] | None = None) -> None:
    ap = argparse.ArgumentParser(prog="sci-deck", description="Lightweight bidirectional toolkit for scientific .pptx decks & figures.")
    sub = ap.add_subparsers(dest="cmd", required=True)

    # 1) build
    p_build = sub.add_parser("build", help="Build or incrementally update a PPTX from deck.yaml")
    p_build.add_argument("deck_yaml", type=Path)
    p_build.add_argument("--slides", help="Comma-separated slide IDs")
    p_build.add_argument("--figs", nargs="?", const="all", default=None)
    p_build.add_argument("--preview", action="store_true")
    p_build.add_argument("--pdf", action="store_true")
    p_build.add_argument("--dpi", type=int, default=None)
    p_build.add_argument("--fresh", action="store_true")
    p_build.add_argument("--reset-slide", action="store_true")
    p_build.add_argument("--output", type=Path, default=None)

    # 2) refresh
    p_ref = sub.add_parser("refresh", help="Hot-swap linked images in place without touching PPTX layout")
    p_ref.add_argument("target", type=Path, help="Path to .pptx or deck.yaml")
    p_ref.add_argument("--slides", help="Comma-separated slide IDs")
    p_ref.add_argument("--figs", nargs="?", const="all", default=None)
    p_ref.add_argument("--project-dir", type=Path, default=None, help="Base dir for resolving relative image sources")
    p_ref.add_argument("--preview", action="store_true")
    p_ref.add_argument("--pdf", action="store_true")
    p_ref.add_argument("--dpi", type=int, default=None)

    # 3) export
    p_exp = sub.add_parser("export", help="Read-only export of vector PDF (full-res bitmaps) and/or PNGs")
    p_exp.add_argument("pptx", type=Path)
    p_exp.add_argument("--project-dir", type=Path, help="Base directory for native PDF panels")
    p_exp.add_argument("--slides", help="Comma-separated slide IDs (default: all)")
    p_exp.add_argument("--preview", action="store_true")
    p_exp.add_argument("--pdf", action="store_true")
    p_exp.add_argument("--dpi", type=int, default=None)
    p_exp.add_argument("--out-dir", type=Path, default=None, help="Output directory for PNG previews")

    # 4) inspect
    p_ins = sub.add_parser("inspect", help="Read-only export of all shapes' coordinates, text, and managed status")
    p_ins.add_argument("pptx", type=Path)
    p_ins.add_argument("--slides", help="Comma-separated slide IDs")
    p_ins.add_argument("--unit", choices=["mm", "pt"], default="mm")
    p_ins.add_argument("--out", default="-", help="Output JSON path (default: stdout)")

    # 5) pull
    p_pull = sub.add_parser("pull", help="Extract embedded SVG/raster images from a PPTX into a folder")
    p_pull.add_argument("pptx", type=Path)
    p_pull.add_argument("dst_dir", type=Path)
    p_pull.add_argument("--slides", help="Comma-separated slide IDs")

    args = ap.parse_args(argv)

    if args.cmd == "build":
        project_dir, tpl, out, slides, cfg = _load_yaml_target(args.deck_yaml.resolve())
        if args.output:
            out = args.output if args.output.is_absolute() else (project_dir / args.output).resolve()
        if args.figs is not None:
            run_fig_scripts(project_dir, args.figs)
        updated, fresh_build = build_slides(
            tpl, out, slides,
            project_dir=project_dir, layout=cfg.get("layout", "仅标题"),
            theme=cfg.get("theme"), unit=cfg.get("unit", "mm"),
            target_ids=_parse_ids(args.slides), fresh=args.fresh, reset_slide=args.reset_slide,
        )
        print(f"[deck] Saved ({'fresh' if fresh_build else 'incremental'}) -> {out} | updated: {', '.join(sid for _, sid in updated)}")
        _maybe_export(out, updated, None, preview=args.preview, pdf=args.pdf, dpi=args.dpi, project_dir=project_dir, trim_pdf=bool(_parse_ids(args.slides)))
        return

    if args.cmd == "refresh":
        target = args.target.resolve()
        if target.suffix.lower() in {".yml", ".yaml"}:
            project_dir, _, pptx_path, _, _ = _load_yaml_target(target)
        else:
            pptx_path = target
            project_dir = (args.project_dir or target.parent).resolve()
        if args.figs is not None:
            run_fig_scripts(project_dir, args.figs)
        if not pptx_path.exists():
            raise SystemExit(f"PPTX not found: {pptx_path}")
        target_ids = _parse_ids(args.slides)
        prs = Presentation(str(pptx_path))
        updated, count = refresh_images_in_pptx(prs, project_dir, target_ids=target_ids)
        if count > 0:
            save_atomic(prs, pptx_path)
        print(f"[refresh] Replaced {count} image(s) in {pptx_path} | slides: {', '.join(sid for _, sid in updated) or 'none'}")
        export_targets = updated or list_slides(pptx_path, target_ids=target_ids)
        _maybe_export(pptx_path, export_targets, None, preview=args.preview, pdf=args.pdf, dpi=args.dpi, project_dir=project_dir, trim_pdf=bool(target_ids))
        return

    if args.cmd == "export":
        pptx_path = args.pptx.resolve()
        project_dir = args.project_dir
        if not pptx_path.exists():
            raise SystemExit(f"PPTX not found: {pptx_path}")
        if not (args.preview or args.pdf or args.dpi):
            args.preview = True
        target_ids = _parse_ids(args.slides)
        slides = list_slides(pptx_path, target_ids=target_ids)
        _maybe_export(pptx_path, slides, args.out_dir, preview=args.preview, pdf=args.pdf, dpi=args.dpi, project_dir=project_dir, trim_pdf=bool(target_ids))
        return

    if args.cmd == "inspect":
        pptx_path = args.pptx.resolve()
        if not pptx_path.exists():
            raise SystemExit(f"PPTX not found: {pptx_path}")
        export_layout_json(pptx_path, unit=args.unit, target_ids=_parse_ids(args.slides), out_path=args.out)
        return

    if args.cmd == "pull":
        pptx_path = args.pptx.resolve()
        if not pptx_path.exists():
            raise SystemExit(f"PPTX not found: {pptx_path}")
        pull_images_from_pptx(pptx_path, args.dst_dir.resolve(), target_ids=_parse_ids(args.slides))
        return


if __name__ == "__main__":
    main()
