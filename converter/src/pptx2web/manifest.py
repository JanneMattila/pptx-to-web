"""JSON manifest writing for converted decks."""

from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path


@dataclass(frozen=True)
class Manifest:
    count: int
    name: str  # filename prefix, e.g. "slides-"
    title: str = ""  # presentation title shown as page title in viewer

    def to_dict(self) -> dict[str, object]:
        return {"count": self.count, "name": self.name, "title": self.title}


def slide_filename(prefix: str, index_one_based: int, total: int, ext: str = "png") -> str:
    """Return zero-padded slide filename, padded to width of total count.

    The minimum padding width is 3 so small decks still produce ``slides-001.png``.
    """
    width = max(3, len(str(total)))
    return f"{prefix}{index_one_based:0{width}d}.{ext}"


def write_manifest(out_dir: Path, manifest: Manifest) -> Path:
    """Write index.json into ``out_dir`` and return its path."""
    out_dir.mkdir(parents=True, exist_ok=True)
    target = out_dir / "index.json"
    target.write_text(
        json.dumps(manifest.to_dict(), indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )
    return target
