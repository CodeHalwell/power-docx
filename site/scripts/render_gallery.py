"""Regenerate the showcase gallery thumbnails used by the website.

Builds every document in ``examples/real_world/``, renders its pages with
power-docx's own headless renderer (LibreOffice + Poppler/pypdfium2), and
writes a WebP of one page per document into ``site/src/assets/gallery/`` plus
a ``site/src/data/gallery.json`` manifest of per-document stats. The first
page is used unless it is a near-empty cover page, in which case the richest
of the first three pages is shown instead.

Run from the repository root::

    uv run python site/scripts/render_gallery.py
    uv run python site/scripts/render_gallery.py 01 17   # selected prefixes only

The thumbnails are committed, so the website build itself never needs
LibreOffice. Re-run this after changing a showcase script.
"""

from __future__ import annotations

import io
import json
import sys
import tempfile
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[2]
for _p in (str(REPO_ROOT), str(REPO_ROOT / "src")):
    if _p not in sys.path:
        sys.path.insert(0, _p)

from PIL import Image  # noqa: E402

from examples.real_world.build_all import build_all  # noqa: E402
from power_docx.render import render_pages, renderer_available  # noqa: E402

ASSETS = REPO_ROOT / "site" / "src" / "assets" / "gallery"
MANIFEST = REPO_ROOT / "site" / "src" / "data" / "gallery.json"
THUMB_WIDTH = 720  # 2x the largest card width on the site
DPI = 120
# A first page with less ink than this is a cover page: show a richer page instead.
COVER_COVERAGE = 0.03


def _coverage(img: Image.Image) -> float:
    """Return the fraction of pixels that are not (near-)white paper."""
    hist = img.convert("L").histogram()
    return sum(hist[:235]) / sum(hist)


def _pick_page(pages: list[bytes]) -> int:
    """Return the index of the page to use as the thumbnail."""
    images = [Image.open(io.BytesIO(b)) for b in pages[:3]]
    scores = [_coverage(im) for im in images]
    if scores[0] >= COVER_COVERAGE:
        return 0
    # Page 0 is a sparse cover: show the first real content page after it.
    for i, score in enumerate(scores[1:], start=1):
        if score >= COVER_COVERAGE:
            return i
    return max(range(len(scores)), key=scores.__getitem__)


def main(argv: list[str]) -> int:
    if not renderer_available():
        print("LibreOffice and Poppler (or pypdfium2) are required to render pages.")
        return 2

    ASSETS.mkdir(parents=True, exist_ok=True)
    existing: dict[str, dict[str, object]] = {}
    if MANIFEST.exists():
        existing = {e["slug"]: e for e in json.loads(MANIFEST.read_text())}

    with tempfile.TemporaryDirectory(prefix="power-docx-gallery-") as tmp:
        records = build_all(argv or None, out_dir=Path(tmp))
        for rec in records:
            assert rec.output_path is not None
            if not rec.valid:
                print(f"{rec.name}: failed validation, skipping")
                continue
            pages = render_pages(rec.output_path, dpi=DPI, return_bytes=True)
            shown = _pick_page(pages)
            with Image.open(io.BytesIO(pages[shown])) as img:
                rgb = img.convert("RGB")
                height = round(rgb.height * THUMB_WIDTH / rgb.width)
                thumb = rgb.resize((THUMB_WIDTH, height), Image.Resampling.LANCZOS)
                thumb.save(ASSETS / f"{rec.name}.webp", "WEBP", quality=82, method=6)
            existing[rec.name] = {
                "slug": rec.name,
                "pages": len(pages),
                "page_shown": shown + 1,
                "sections": rec.sections,
                "tables": rec.tables,
                "images": rec.images,
                "comments": rec.comments,
            }
            print(f"{rec.name}: {len(pages)} page(s), thumbnail from page {shown + 1}")

    MANIFEST.parent.mkdir(parents=True, exist_ok=True)
    manifest = [existing[k] for k in sorted(existing)]
    MANIFEST.write_text(json.dumps(manifest, indent=2) + "\n")
    print(f"\nWrote {len(manifest)} entries to {MANIFEST.relative_to(REPO_ROOT)}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
