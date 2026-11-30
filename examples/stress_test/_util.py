"""Shared helpers for standalone stress-test scripts and the stress harness."""

from __future__ import annotations

import io
import sys
from pathlib import Path

from PIL import Image, ImageDraw

HERE = Path(__file__).parent
OUT = HERE / "_out"
REPO_ROOT = HERE.parents[1]


def ensure_repo_on_path() -> None:
    """Ensure the local source checkout takes precedence when running scripts directly."""
    for entry in (str(HERE), str(REPO_ROOT), str(REPO_ROOT / "src")):
        if entry not in sys.path:
            sys.path.insert(0, entry)


def make_png_bytes(
    width: int = 800,
    height: int = 320,
    *,
    bg: tuple[int, int, int] = (241, 245, 249),
    accent: tuple[int, int, int] = (29, 78, 216),
) -> bytes:
    """Create a deterministic in-memory PNG image using Pillow."""
    img = Image.new("RGB", (width, height), bg)
    draw = ImageDraw.Draw(img)
    draw.rectangle([2, 2, width - 3, height - 3], outline=accent, width=4)
    step = max(24, width // 8)
    for x in range(step, width - step, step):
        bar_h = ((x * 7) % max(40, height - 60)) + 30
        draw.rectangle([x, height - 24 - bar_h, x + step // 2, height - 24], fill=accent)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def make_jpeg_bytes(
    width: int = 640,
    height: int = 240,
    *,
    bg: tuple[int, int, int] = (254, 249, 195),
    accent: tuple[int, int, int] = (180, 83, 9),
) -> bytes:
    """Create a deterministic in-memory JPEG image using Pillow."""
    img = Image.new("RGB", (width, height), bg)
    draw = ImageDraw.Draw(img)
    draw.rectangle([4, 4, width - 5, height - 5], outline=accent, width=4)
    draw.ellipse([width // 4, height // 5, 3 * width // 4, 4 * height // 5], fill=accent)
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=88)
    return buf.getvalue()


def save_standalone(doc: object, script_file: str) -> Path:
    """Write a standalone script's built document into ``examples/stress_test/_out/``."""
    OUT.mkdir(parents=True, exist_ok=True)
    dest = OUT / f"{Path(script_file).stem}.docx"
    save_fn = getattr(doc, "save")
    save_fn(str(dest))
    return dest
