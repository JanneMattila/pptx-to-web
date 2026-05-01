# pptx2web — Converter

Convert a PowerPoint deck into a sequence of static PNG images plus an
`index.json` manifest, suitable for hosting and viewing with the companion
[viewer](../viewer) PWA.

Click-triggered entrance animations are expanded into separate images so each
"build step" of a slide becomes its own static frame. Movement is collapsed to
the final position of each effect (end-state only).

## Requirements

- **Windows** with **Microsoft PowerPoint installed** (the converter drives
  PowerPoint via COM automation for highest fidelity rendering).
- Python ≥ 3.11.
- [`uv`](https://github.com/astral-sh/uv) for dependency management.

## Install

```powershell
cd converter
uv sync
```

## Usage

```powershell
uv run pptx2web path\to\deck.pptx -o ..\viewer\slides
```

Options:

| Flag | Default | Description |
| --- | --- | --- |
| `-o`, `--out` | `./out` | Output directory (created if missing). |
| `--prefix` | `slides-` | Filename prefix (also written to `index.json` as `name`). |
| `--width` | `1920` | Export width in pixels. |
| `--height` | `1080` | Export height in pixels. |
| `--format` | `png` | Image format (PowerPoint export type). |
| `-v`, `--verbose` | off | Print per-slide progress. |

## Output layout

```
out/
  index.json          # { "count": 38, "name": "slides-" }
  slides-001.png
  slides-002.png
  ...
```

Filenames are zero-padded to at least 3 digits (or wider if the deck has more
than 999 frames). The viewer mirrors this padding rule when constructing URLs.

## How animation steps work

For each slide, the converter:

1. Enumerates effects in `Slide.TimeLine.MainSequence`.
2. Counts the number of distinct **page-click** triggers (`N`).
3. Renders `N + 1` images: the slide before any clicks, and the slide after
   each successive click — including any `WithPrevious` / `AfterPrevious`
   followers that auto-play with each click.

Effects with shape-click or media-bookmark triggers are conservatively treated
as "not auto-played" and do not introduce extra steps.

## Development

```powershell
uv run pytest -q              # unit tests (no PowerPoint required)
uv run pytest -m integration  # integration tests (require Windows + PPT)
```

The pure animation-grouping logic lives in `src/pptx2web/animations.py` and is
fully covered by unit tests. The COM wrapper lives in `src/pptx2web/ppt_com.py`.

## Caveats

- The converter renders by driving the **actual PowerPoint slideshow** and
  capturing the slideshow window's pixels. The slideshow window will appear
  fullscreen on your primary monitor while the converter runs — don't lock
  the workstation, don't switch focus, and don't move the mouse over the
  window. Output is captured even if the window is partially occluded, but
  switching workspaces or locking the screen will produce blank frames.
- Read-only / sensitivity-labeled / "Marked as Final" decks are supported
  (the converter never edits the file's content or timing — it only opens
  it in slideshow mode).
- PowerPoint must not be in an interactive prompt (e.g., "do you want to save?")
  while the converter runs — close any open instances first.
- The original `.pptx` is never mutated; the converter operates on a temporary
  working copy.
- Movement / motion-path / emphasis animations are reduced to their end state.
