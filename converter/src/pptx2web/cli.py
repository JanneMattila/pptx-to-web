"""Command-line interface for pptx2web."""

from __future__ import annotations

import logging
import sys
from pathlib import Path
from typing import Optional

import typer

from .manifest import Manifest, slide_filename, write_manifest

app = typer.Typer(
    add_completion=False,
    no_args_is_help=True,
    help="Convert PowerPoint .pptx files to static PNG slides + index.json manifest.",
)


@app.command()
def convert(
    pptx: Path = typer.Argument(
        ...,
        exists=True,
        dir_okay=False,
        file_okay=True,
        readable=True,
        help="Source .pptx file.",
    ),
    out_dir: Path = typer.Option(
        ...,
        "--out",
        "-o",
        help="Output directory for rendered images and index.json.",
    ),
    prefix: str = typer.Option(
        "slides-",
        "--prefix",
        help="Filename prefix for rendered slide images.",
    ),
    width: int = typer.Option(1920, "--width", help="Output width in pixels."),
    height: int = typer.Option(1080, "--height", help="Output height in pixels."),
    image_format: str = typer.Option(
        "png", "--format", help="Image format passed to PowerPoint Export."
    ),
    verbose: bool = typer.Option(False, "--verbose", "-v", help="Verbose logging."),
) -> None:
    """Render every slide (and every click-step animation state) of PPTX."""
    logging.basicConfig(
        level=logging.DEBUG if verbose else logging.INFO,
        format="%(levelname)s %(name)s: %(message)s",
    )

    out_dir.mkdir(parents=True, exist_ok=True)
    out_dir = out_dir.resolve()
    pptx = pptx.resolve()
    fmt_upper = image_format.upper()
    ext = image_format.lower()

    # Two-pass approach: pass 1 enumerates effects so we know the total count
    # (needed for stable zero-padded filename widths), pass 2 renders.
    from . import ppt_com  # local import to avoid pywin32 import on non-Windows

    typer.echo(f"Inspecting {pptx} ...")
    snapshots = list(ppt_com.iter_slide_effect_snapshots(pptx))
    from .animations import count_click_steps

    total = sum(count_click_steps(es) + 1 for es in snapshots)
    typer.echo(f"Will render {total} image(s) across {len(snapshots)} slide(s).")

    counter = {"n": 0}

    def file_for(slide_idx: int, step_idx: int, total_idx: int) -> Path:
        counter["n"] = total_idx
        return out_dir / slide_filename(prefix, total_idx, total, ext=ext)

    typer.echo("Rendering ...")
    results = ppt_com.render_pptx(
        pptx,
        out_dir,
        width=width,
        height=height,
        file_for=file_for,
        image_format=fmt_upper,
    )

    manifest_path = write_manifest(
        out_dir, Manifest(count=len(results), name=prefix, title=pptx.stem)
    )
    typer.echo(f"Wrote {len(results)} image(s) and {manifest_path.name}.")


def main() -> None:  # pragma: no cover - thin wrapper
    try:
        app()
    except RuntimeError as exc:
        typer.secho(f"Error: {exc}", fg=typer.colors.RED, err=True)
        sys.exit(1)


if __name__ == "__main__":  # pragma: no cover
    main()
