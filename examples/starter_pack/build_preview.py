"""Build preview .docx files for all starter pack builders and verify each passes validation."""

from __future__ import annotations

import sys
from pathlib import Path

_REPO_ROOT = Path(__file__).resolve().parents[2]
for _p in (str(_REPO_ROOT), str(_REPO_ROOT / "src")):
    if _p not in sys.path:
        sys.path.insert(0, _p)

from examples.starter_pack.letter import build_letter  # noqa: E402
from examples.starter_pack.memo import build_memo  # noqa: E402
from examples.starter_pack.report import build_report  # noqa: E402
from examples.starter_pack.tokens import STARTER_TOKENS  # noqa: E402
from power_docx import validate_document  # noqa: E402


def build_all_previews(out_dir: Path | None = None) -> list[Path]:
    """Generate starter pack preview documents into *out_dir* and assert validity."""
    target_dir = Path(__file__).parent / "_out" if out_dir is None else out_dir
    target_dir.mkdir(parents=True, exist_ok=True)

    written: list[Path] = []
    for name, tokens in STARTER_TOKENS.items():
        builders = [
            (f"memo_{name}.docx", build_memo(tokens=tokens)),
            (f"report_{name}.docx", build_report(tokens=tokens)),
            (f"letter_{name}.docx", build_letter(tokens=tokens)),
        ]
        for filename, doc in builders:
            dest = target_dir / filename
            doc.save(str(dest))
            result = validate_document(dest)
            if not result.is_valid:
                raise AssertionError(
                    f"{filename} failed validation: "
                    f"schema={result.schema_violations}, "
                    f"roundtrip={result.roundtrip_changed_parts}, "
                    f"errors={result.errors}"
                )
            written.append(dest)
    return written


def main() -> int:
    files = build_all_previews()
    for path in files:
        print(f"OK  {path.relative_to(_REPO_ROOT)}")
    print(f"Generated and validated {len(files)} starter pack documents.")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
