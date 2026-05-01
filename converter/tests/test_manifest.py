import json
from pathlib import Path

from pptx2web.manifest import Manifest, slide_filename, write_manifest


def test_manifest_to_dict():
    m = Manifest(count=38, name="slides-")
    assert m.to_dict() == {"count": 38, "name": "slides-", "title": ""}


def test_write_manifest_roundtrip(tmp_path: Path):
    p = write_manifest(tmp_path, Manifest(count=7, name="deck-"))
    assert p == tmp_path / "index.json"
    data = json.loads(p.read_text(encoding="utf-8"))
    assert data == {"count": 7, "name": "deck-", "title": ""}


def test_slide_filename_min_padding_three():
    assert slide_filename("slides-", 1, total=2) == "slides-001.png"
    assert slide_filename("slides-", 2, total=2) == "slides-002.png"


def test_slide_filename_pads_to_total_width():
    assert slide_filename("slides-", 5, total=1234) == "slides-0005.png"
    assert slide_filename("slides-", 1234, total=1234) == "slides-1234.png"


def test_slide_filename_custom_prefix_and_ext():
    assert slide_filename("deck_", 12, total=99, ext="jpg") == "deck_012.jpg"
