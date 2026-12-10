"""Run the code samples shown on the project website so they never go stale.

The "See it in code" tabs on the site render ``site/src/snippets/*.py``
verbatim. Each script is executed here, in order, inside one temporary
directory (``validate.py`` opens the ``review.docx`` that ``design.py`` saves),
and the values the samples print are checked against the comments shown
next to them.
"""

from __future__ import annotations

import runpy
import shutil
from pathlib import Path

import pytest
from PIL import Image

import power_docx.render

SNIPPETS = Path(__file__).resolve().parents[1] / "site" / "src" / "snippets"

# -- order matters: later samples read files earlier ones save --
ORDER = ("layout.py", "lint.py", "compose.py", "design.py", "validate.py")


def _no_renderer(*args: object, **kwargs: object) -> bool:
    return False


def it_runs_every_snippet_the_site_shows():
    assert sorted(p.name for p in SNIPPETS.glob("*.py")) == sorted(ORDER)


@pytest.mark.filterwarnings("ignore::power_docx.exceptions.FontMetricsWarning")
def it_runs_the_site_snippets_and_prints_what_they_claim(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch, capsys: pytest.CaptureFixture[str]
):
    for asset in SNIPPETS.glob("*.yaml"):
        shutil.copy(asset, tmp_path)
    Image.new("RGB", (3000, 1200), (37, 99, 235)).save(tmp_path / "chart.png")
    monkeypatch.chdir(tmp_path)
    # -- keep the unit test hermetic: never shell out to LibreOffice here --
    monkeypatch.setattr(power_docx.render, "renderer_available", _no_renderer)

    printed: dict[str, str] = {}
    for name in ORDER:
        runpy.run_path(str(SNIPPETS / name), run_name="__main__")
        printed[name] = capsys.readouterr().out

    assert printed["layout.py"].split("\n")[:2] == ["6.27 in", "9.69 in"]
    assert "Found 2 issue(s) (1 error(s), 1 warning(s), 0 info)." in printed["lint.py"]
    assert "TableTooWide" in printed["lint.py"]
    assert "OrphanHeading" in printed["lint.py"]
    assert printed["compose.py"].startswith("blocks[0].type\n")
    assert "(did you mean 'table'?)" in printed["compose.py"]
    assert printed["validate.py"].strip() == "2 True"
    for saved in ("summary.docx", "brief.docx", "review.docx"):
        assert (tmp_path / saved).is_file()
