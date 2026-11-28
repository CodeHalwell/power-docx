"""Unit tests for the Phase 4 font registry (:mod:`power_docx.text.fonts`)."""

from __future__ import annotations

import os
import pickle
import shutil
from pathlib import Path
from typing import Iterator

import pytest

from power_docx.text.fonts import (
    FONT_DIRS_ENV,
    CollectionFace,
    FontFiles,
    clear_registered_fonts,
    drawing_family,
    find_font_file,
    font_face_family,
    font_is_installed,
    installed_font_families,
    register_font_dir,
    register_font_family,
    registered_font_dirs,
    registered_font_files,
    resolve_weight,
)


@pytest.fixture(autouse=True)
def reset_font_registry(monkeypatch: pytest.MonkeyPatch) -> Iterator[None]:
    monkeypatch.delenv(FONT_DIRS_ENV, raising=False)
    clear_registered_fonts()
    yield
    clear_registered_fonts()


def _pick_system_ttf() -> tuple[str, str]:
    """Return ``(family_name, font_file_path)`` for any real installed ``.ttf``/``.otf``."""
    for family in installed_font_families():
        path = find_font_file(family)
        if path is not None and not isinstance(path, CollectionFace):
            ext = os.path.splitext(path)[1].lower()
            if ext in (".ttf", ".otf") and os.path.isfile(path):
                return family, path
    pytest.skip("No standalone .ttf/.otf font installed on this test host")


class DescribeFontDiscovery:
    def it_lists_installed_families_and_checks_availability(self):
        families = installed_font_families()
        assert isinstance(families, tuple)
        assert list(families) == sorted(families)

        assert font_is_installed("DefinitelyNotARealFontFamily_XYZ_999") is False
        assert find_font_file("DefinitelyNotARealFontFamily_XYZ_999") is None

        if families:
            sample = families[0]
            assert font_is_installed(sample) is True
            assert font_is_installed(sample.lower()) is True
            assert find_font_file(sample.upper()) is not None

    def it_resolves_numeric_and_named_weights_and_rejects_invalid_values(self):
        assert resolve_weight(None, bold=False) == 400
        assert resolve_weight(None, bold=True) == 700
        assert resolve_weight("medium") == 500
        assert resolve_weight("Semi-Bold") == 600
        assert resolve_weight("normal") == 400
        assert resolve_weight("heavy") == 900
        assert resolve_weight(300) == 300
        assert resolve_weight(700, bold=True) == 700

        with pytest.raises(ValueError, match="Unknown font weight"):
            resolve_weight("ultra-mega")
        with pytest.raises(ValueError, match="multiple of 100"):
            resolve_weight(450)
        with pytest.raises(ValueError, match="multiple of 100"):
            resolve_weight(True)
        with pytest.raises(ValueError, match="conflicts"):
            resolve_weight(500, bold=True)


class DescribeFontRegistration:
    def it_registers_a_font_directory_and_skips_malformed_files(self, tmp_path: Path):
        family, real_font = _pick_system_ttf()
        font_dir = tmp_path / "custom_fonts"
        font_dir.mkdir()
        copied = font_dir / os.path.basename(real_font)
        shutil.copyfile(real_font, copied)
        # Malformed font file must be skipped silently without breaking the scan.
        (font_dir / "corrupt.ttf").write_bytes(b"not-a-valid-ttf-file")

        register_font_dir(font_dir)
        register_font_dir(font_dir)  # idempotent
        assert registered_font_dirs() == (str(font_dir.resolve()),)

        found = find_font_file(family)
        assert found is not None
        assert os.path.abspath(found) == str(copied.resolve())

        clear_registered_fonts()
        assert registered_font_dirs() == ()

    def it_rejects_nonexistent_font_directory(self, tmp_path: Path):
        with pytest.raises(ValueError, match="does not exist"):
            register_font_dir(tmp_path / "missing_dir")

    def it_respects_POWER_DOCX_FONT_DIRS_env_var_and_invalidates_cache(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ):
        family, real_font = _pick_system_ttf()
        # Prime the index before setting the env var.
        _ = find_font_file(family)

        env_dir = tmp_path / "env_fonts"
        env_dir.mkdir()
        copied = env_dir / os.path.basename(real_font)
        shutil.copyfile(real_font, copied)
        missing_dir = tmp_path / "does_not_exist"

        monkeypatch.setenv(FONT_DIRS_ENV, os.pathsep.join([str(env_dir), str(missing_dir)]))
        assert registered_font_dirs() == (str(env_dir.resolve()),)

        # Cache must automatically invalidate when POWER_DOCX_FONT_DIRS changes.
        found = find_font_file(family)
        assert found is not None
        assert os.path.abspath(found) == str(copied.resolve())

    def it_registers_explicit_font_family_aliases_and_weights(self, tmp_path: Path):
        real_family, real_font = _pick_system_ttf()
        copied = tmp_path / "BrandRegular.ttf"
        shutil.copyfile(real_font, copied)

        register_font_family(
            "Brand Display",
            regular=copied,
            bold=copied,
            weights={"medium": copied},
        )
        assert font_is_installed("Brand Display") is True
        assert font_is_installed("brand display", bold=True) is True
        assert font_is_installed("Brand Display", weight="medium") is True
        assert find_font_file("Brand Display") == str(copied.resolve())
        assert str(copied.resolve()) in registered_font_files()

        # Alias maps back to the file's real OpenType family name.
        assert drawing_family("Brand Display", str(copied)) == real_family
        assert font_face_family(str(copied)) == real_family

        with pytest.raises(ValueError, match="family_name is required"):
            register_font_family("", regular=copied)
        with pytest.raises(ValueError, match="does not exist"):
            register_font_family("BadFont", regular=tmp_path / "missing.ttf")


class DescribeCollectionFace:
    def it_preserves_str_behavior_while_distinguishing_face_index(self):
        face0 = "/fonts/Noto.ttc"
        face1 = CollectionFace("/fonts/Noto.ttc", 1)
        face1_dup = CollectionFace("/fonts/Noto.ttc", 1)
        face2 = CollectionFace("/fonts/Noto.ttc", 2)

        assert isinstance(face1, str)
        assert str(face1) == "/fonts/Noto.ttc"
        assert face1.face_index == 1
        assert face1 == face1_dup
        assert hash(face1) == hash(face1_dup)
        assert face1 != face0
        assert face1 != face2
        assert "CollectionFace" in repr(face1)

        roundtripped = pickle.loads(pickle.dumps(face1))
        assert roundtripped == face1
        assert roundtripped.face_index == 1
        assert FontFiles is not None
