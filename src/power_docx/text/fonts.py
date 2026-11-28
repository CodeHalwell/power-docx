"""Font registry and system OpenType/TrueType font file lookup.

Ported from ``power-pptx`` and adapted for ``power-docx`` with the
``POWER_DOCX_FONT_DIRS`` environment variable and strict typing.

Typical usage::

    from power_docx.text.fonts import (
        font_is_installed,
        register_font_dir,
        register_font_family,
    )

    register_font_dir("assets/fonts")
    if font_is_installed("Inter", bold=True):
        ...
"""

from __future__ import annotations

import os
import sys
from struct import calcsize, unpack_from
from struct import error as struct_error
from typing import BinaryIO, Iterator, Mapping, cast

from power_docx.shared import lazyproperty

__all__ = [
    "CollectionFace",
    "FONT_DIRS_ENV",
    "FontFiles",
    "WEIGHT_NAMES",
    "clear_registered_fonts",
    "drawing_family",
    "find_font_file",
    "font_face_family",
    "font_is_installed",
    "installed_font_families",
    "register_font_dir",
    "register_font_family",
    "registered_font_dirs",
    "registered_font_files",
    "resolve_weight",
]

#: Environment variable holding extra font directories (``os.pathsep``
#: separated). They are searched with :func:`register_font_dir` folders and
#: take precedence over the operating-system font folders.
FONT_DIRS_ENV = "POWER_DOCX_FONT_DIRS"

#: CSS-style numeric weights and the face names conventionally used for them.
WEIGHT_NAMES: dict[int, str] = {
    100: "Thin",
    200: "ExtraLight",
    300: "Light",
    400: "Regular",
    500: "Medium",
    600: "SemiBold",
    700: "Bold",
    800: "ExtraBold",
    900: "Black",
}
_WEIGHT_ALIASES: dict[str, int] = {name.lower(): weight for weight, name in WEIGHT_NAMES.items()}
_WEIGHT_ALIASES.update({"normal": 400, "demibold": 600, "heavy": 900})

#: Extensions of the font files that are indexed; ``.ttc`` / ``.otc`` are
#: collections holding several faces.
_FONT_EXTENSIONS = (".otf", ".ttf", ".ttc", ".otc")

_FontStyleKey = tuple[str | None, bool, bool]
_FontFaceKey = tuple[str | None, int, bool]

_registered_dirs: list[str] = []
# Explicit per-style files from register_font_family(), keyed like the
# installed-font index; they win over anything found by scanning folders.
_registered_files: dict[tuple[str, bool, bool], str] = {}
_registered_faces: dict[tuple[str, int, bool], str] = {}


class FontFiles:
    """A class-based singleton serving as a lazy cache for system font details.

    Family names match case-insensitively (an exact match wins). The index is
    rebuilt when ``POWER_DOCX_FONT_DIRS`` changes, and on :meth:`clear_cache`.
    """

    _font_files: dict[_FontStyleKey, str] | None = None
    _font_faces: dict[_FontFaceKey, str] | None = None
    _folded_files: dict[_FontStyleKey, str] | None = None
    _folded_faces: dict[_FontFaceKey, str] | None = None
    # -- the POWER_DOCX_FONT_DIRS value the indexes were built with --
    _env: str | None = None

    @classmethod
    def find(cls, family_name: str, is_bold: bool, is_italic: bool) -> str:
        """Return the absolute path to an installed OpenType font.

        File is matched by `family_name` and the styles `is_bold` and `is_italic`.
        Files registered with :func:`register_font_family` win, then folders from
        :func:`register_font_dir` / ``POWER_DOCX_FONT_DIRS``, then system folders.
        A face inside a font collection other than its first comes back as a
        |CollectionFace|. Raises |KeyError| when no such font is available.
        """
        key = (family_name, is_bold, is_italic)
        registered = _lookup_style(_registered_files, key)
        if registered is not None:
            return registered
        fonts = cls._files_index()
        if key in fonts:
            return fonts[key]
        assert cls._folded_files is not None
        return cls._folded_files[_folded_style(key)]

    @classmethod
    def find_face(cls, family_name: str, weight: int, is_italic: bool) -> str:
        """Return the path to the face of `family_name` with numeric `weight`.

        Matches the typographic family (name ID 16, e.g. ``Inter``) or the legacy
        family (name ID 1, e.g. ``Inter Medium``) against the OS/2 weight class.
        Raises |KeyError| when no such face is available.
        """
        key = (family_name, weight, is_italic)
        registered = _lookup_face(_registered_faces, key)
        if registered is not None:
            return registered
        cls._check_environment()
        if cls._font_faces is None:
            cls._font_faces = cls._installed_faces()
            cls._folded_faces = {_folded_face(k): v for k, v in cls._font_faces.items()}
        if key in cls._font_faces:
            return cls._font_faces[key]
        assert cls._folded_faces is not None
        return cls._folded_faces[_folded_face(key)]

    @classmethod
    def clear_cache(cls) -> None:
        """Forget scanned fonts so the next lookup rescans every font folder."""
        cls._font_files = None
        cls._font_faces = None
        cls._folded_files = None
        cls._folded_faces = None
        cls._env = None

    @classmethod
    def _check_environment(cls) -> None:
        """Forget the indexes when ``POWER_DOCX_FONT_DIRS`` changed since they were built."""
        env = os.environ.get(FONT_DIRS_ENV, "")
        if env != cls._env:
            cls.clear_cache()
            cls._env = env

    @classmethod
    def _files_index(cls) -> dict[_FontStyleKey, str]:
        """The ``(family_name, is_bold, is_italic) -> path`` index, built on first use."""
        cls._check_environment()
        if cls._font_files is None:
            cls._font_files = cls._installed_fonts()
        if cls._folded_files is None:
            cls._folded_files = {_folded_style(k): v for k, v in cls._font_files.items()}
        return cls._font_files

    @classmethod
    def _installed_fonts(cls) -> dict[_FontStyleKey, str]:
        """Return a dict mapping ``(family_name, is_bold, is_italic)`` to font file path.

        Registered folders are scanned last so their files take precedence,
        and files registered with :func:`register_font_family` are indexed
        under their own family names after those.
        """
        fonts: dict[_FontStyleKey, str] = {}
        for d in [*cls._font_directories(), *registered_font_dirs()]:
            for key, path in cls._iter_font_files_in(d):
                fonts[key] = path
        for path in registered_font_files():
            for key, face in cls._iter_font_file(path):
                fonts[key] = face
        return fonts

    @classmethod
    def _installed_faces(cls) -> dict[_FontFaceKey, str]:
        """Return a ``(family, weight, is_italic) -> path`` index of every font file.

        Each file is indexed under both its typographic and legacy family names.
        """
        faces: dict[_FontFaceKey, str] = {}
        paths: list[str] = [
            path
            for d in [*cls._font_directories(), *registered_font_dirs()]
            for path in cls._iter_font_paths_in(d)
        ]
        paths += [face for path in registered_font_files() for face in _face_paths(path)]
        for path in paths:
            try:
                with _Font.open(path) as f:
                    families = {f.family_name, f.typographic_family_name, *f.family_aliases}
                    weight, italic = f.weight, f.is_italic
            except (OSError, KeyError, ValueError, struct_error):
                continue
            for family in families:
                if isinstance(family, str):
                    faces[(family, weight, italic)] = path
        return faces

    @classmethod
    def _iter_font_paths_in(cls, directory: str) -> Iterator[str]:
        """Generate the path of every font face in the font files under *directory*."""
        if not os.path.isdir(directory):
            return
        for root, _dirs, files in os.walk(directory):
            for filename in sorted(files):
                if os.path.splitext(filename)[1].lower() in _FONT_EXTENSIONS:
                    yield from _face_paths(os.path.abspath(os.path.join(root, filename)))

    @classmethod
    def _font_directories(cls) -> list[str]:
        """Return directory paths likely to contain fonts on the current platform."""
        if sys.platform.startswith("darwin"):
            return cls._os_x_font_directories()
        if sys.platform.startswith("win32"):
            return cls._windows_font_directories()
        if sys.platform.startswith("linux"):
            return cls._linux_font_directories()
        return []

    @classmethod
    def _iter_font_files_in(cls, directory: str) -> Iterator[tuple[_FontStyleKey, str]]:
        """Generate ``((family_name, is_bold, is_italic), path)`` pairs under *directory*."""
        if not os.path.isdir(directory):
            return
        for root, _dirs, files in os.walk(directory):
            for filename in sorted(files):
                file_ext = os.path.splitext(filename)[1]
                if file_ext.lower() not in _FONT_EXTENSIONS:
                    continue
                yield from cls._iter_font_file(os.path.abspath(os.path.join(root, filename)))

    @classmethod
    def _iter_font_file(cls, path: str) -> Iterator[tuple[_FontStyleKey, str]]:
        """Generate the index entries of the font file at *path*."""
        for face in _face_paths(path):
            try:
                with _Font.open(face) as f:
                    style = (f.is_bold, f.is_italic)
                    families: list[str | None] = [f.family_name, *f.family_aliases]
            except (OSError, KeyError, ValueError, struct_error):
                # Skip malformed or unreadable font files rather than aborting the scan.
                continue
            for family in families:
                yield ((family, style[0], style[1]), face)

    @classmethod
    def _os_x_font_directories(cls) -> list[str]:
        os_x_font_dirs = [
            "/Library/Fonts",
            "/Network/Library/Fonts",
            "/System/Library/Fonts",
        ]
        home = os.environ.get("HOME")
        if home is not None:
            os_x_font_dirs.extend(
                [os.path.join(home, "Library", "Fonts"), os.path.join(home, ".fonts")]
            )
        return os_x_font_dirs

    @classmethod
    def _windows_font_directories(cls) -> list[str]:
        return [r"C:\Windows\Fonts"]

    @classmethod
    def _linux_font_directories(cls) -> list[str]:
        linux_font_dirs = [
            "/usr/share/fonts",
            "/usr/local/share/fonts",
            "/usr/share/fonts/truetype",
        ]
        home = os.environ.get("HOME")
        if home is not None:
            linux_font_dirs.extend(
                [
                    os.path.join(home, ".fonts"),
                    os.path.join(home, ".local", "share", "fonts"),
                ]
            )
        return linux_font_dirs


class CollectionFace(str):
    """The path of a face inside a font collection (``.ttc``/``.otc``) other than its first.

    It is the collection file's path, so it can be opened as one, and
    `face_index` says which face of the file it is; Pillow loads it with
    ``ImageFont.truetype(path, size, index=path.face_index)``. It equals only
    the same face, never the plain path, which means the first face.
    """

    face_index: int

    def __new__(cls, path: str, face_index: int) -> CollectionFace:
        face = super().__new__(cls, path)
        face.face_index = face_index
        return face

    def __getnewargs__(self) -> tuple[str, int]:  # pyright: ignore[reportIncompatibleMethodOverride]
        return (str(self), self.face_index)

    def __eq__(self, other: object) -> bool:
        return (
            isinstance(other, str)
            and str(self) == str(other)
            and self.face_index == getattr(other, "face_index", 0)
        )

    def __ne__(self, other: object) -> bool:
        return not self == other

    def __hash__(self) -> int:
        return hash((str(self), self.face_index))

    def __repr__(self) -> str:
        return f"CollectionFace({str(self)!r}, {self.face_index})"


def _face_paths(path: str) -> list[str]:
    """The faces of the font file at `path`: `path` itself, then one per further face."""
    try:
        with open(path, "rb") as f:
            header = f.read(12)
    except OSError:
        return [path]
    if len(header) < 12 or header[:4] != b"ttcf":
        return [path]
    count = int(unpack_from(">L", header, 8)[0])
    return [path, *(CollectionFace(path, index) for index in range(1, min(count, 256)))]


def _folded_style(key: _FontStyleKey) -> _FontStyleKey:
    family, is_bold, is_italic = key
    return (family.casefold() if isinstance(family, str) else family, is_bold, is_italic)


def _folded_face(key: _FontFaceKey) -> _FontFaceKey:
    family, weight, is_italic = key
    return (family.casefold() if isinstance(family, str) else family, weight, is_italic)


def _lookup_style(
    index: dict[tuple[str, bool, bool], str], key: tuple[str, bool, bool]
) -> str | None:
    if key in index:
        return index[key]
    folded = _folded_style(key)
    for candidate, value in index.items():
        if _folded_style(candidate) == folded:
            return value
    return None


def _lookup_face(
    index: dict[tuple[str, int, bool], str], key: tuple[str, int, bool]
) -> str | None:
    if key in index:
        return index[key]
    folded = _folded_face(key)
    for candidate, value in index.items():
        if _folded_face(candidate) == folded:
            return value
    return None


class _Font:
    """Wrapper around an OTF/TTF font file stream to parse family name, style, and weight."""

    def __init__(self, stream: _Stream, offset: int = 0) -> None:
        self._stream = stream
        self._offset = offset

    def __enter__(self) -> _Font:
        return self

    def __exit__(
        self,
        exception_type: object,
        exception_value: object,
        exception_tb: object,
    ) -> None:
        self._stream.close()

    @property
    def is_bold(self) -> bool:
        """True if this font is marked as bold in its ``head`` table."""
        head = self._tables.get("head")
        if not isinstance(head, _HeadTable):
            return False
        return head.is_bold

    @property
    def is_italic(self) -> bool:
        """True if this font is marked as italic in its ``head`` table."""
        head = self._tables.get("head")
        if not isinstance(head, _HeadTable):
            return False
        return head.is_italic

    @property
    def weight(self) -> int:
        """The OS/2 ``usWeightClass`` (100–900), or 700/400 from the bold flag."""
        os2 = self._tables.get("OS/2")
        value = 0
        if isinstance(os2, _OS2Table):
            try:
                value = os2.weight_class
            except (KeyError, struct_error):
                value = 0
        if not 1 <= value <= 1000:
            return 700 if self.is_bold else 400
        return min(900, max(100, int(round(value / 100.0)) * 100))

    @property
    def typographic_family_name(self) -> str | None:
        """The typographic family name (name ID 16), falling back to the family name."""
        name_tbl = self._name_table
        return name_tbl.typographic_family_name or name_tbl.family_name

    @classmethod
    def open(cls, font_file_path: str) -> _Font:
        """Return a :class:`_Font` loaded from *font_file_path*."""
        stream = _Stream.open(font_file_path)
        if stream.read(0, 4) != b"ttcf":
            return cls(stream)
        index = int(getattr(font_file_path, "face_index", 0))
        count = int(cast("int", stream.read_fields(">L", 8)[0]))
        if not 0 <= index < count:
            stream.close()
            raise ValueError(f"{str(font_file_path)!r} has no face {index}")
        face_offset = int(cast("int", stream.read_fields(">L", 12 + 4 * index)[0]))
        return cls(stream, face_offset)

    @property
    def family_aliases(self) -> list[str]:
        """The family names in other languages, e.g. localized aliases."""
        return self._name_table.family_aliases

    @property
    def family_name(self) -> str | None:
        """The typeface family name, e.g. ``'Arial'``."""
        return self._name_table.family_name

    @property
    def _name_table(self) -> _NameTable:
        table = self._tables["name"]
        if not isinstance(table, _NameTable):
            raise KeyError("name")
        return table

    @lazyproperty
    def _fields(self) -> tuple[object, ...]:
        """5-tuple containing the fields read from the font file header."""
        return self._stream.read_fields(">4sHHHH", self._offset)

    def _iter_table_records(self) -> Iterator[tuple[str, int, int]]:
        count = self._table_count
        bufr = self._stream.read(offset=self._offset + 12, length=count * 16)
        tmpl = ">4sLLL"
        for i in range(count):
            offset = i * 16
            tag_bytes, _checksum, off, len_ = unpack_from(tmpl, bufr, offset)
            yield cast("bytes", tag_bytes).decode("utf-8"), int(off), int(len_)

    @lazyproperty
    def _tables(self) -> dict[str, _BaseTable]:
        return {
            tag: _table_factory(tag, self._stream, off, len_)
            for tag, off, len_ in self._iter_table_records()
        }

    @property
    def _table_count(self) -> int:
        return int(cast("int", self._fields[1]))


class _Stream:
    """A thin wrapper around a binary file that facilitates reading C-struct values."""

    def __init__(self, file: BinaryIO) -> None:
        self._file = file

    @classmethod
    def open(cls, path: str) -> _Stream:
        return cls(open(path, "rb"))

    def close(self) -> None:
        self._file.close()

    def read(self, offset: int, length: int) -> bytes:
        self._file.seek(offset)
        return self._file.read(length)

    def read_fields(self, template: str, offset: int = 0) -> tuple[object, ...]:
        self._file.seek(offset)
        bufr = self._file.read(calcsize(template))
        return unpack_from(template, bufr)


class _BaseTable:
    """Base class for OpenType font file table objects."""

    def __init__(self, tag: str, stream: _Stream, offset: int, length: int) -> None:
        self._tag = tag
        self._stream = stream
        self._offset = offset
        self._length = length


class _HeadTable(_BaseTable):
    """OpenType ``head`` table carrying ``macStyle`` bold/italic flags."""

    @property
    def is_bold(self) -> bool:
        return bool(self._macStyle & 1)

    @property
    def is_italic(self) -> bool:
        return bool(self._macStyle & 2)

    @lazyproperty
    def _fields(self) -> tuple[object, ...]:
        return self._stream.read_fields(">4s4sLLHHqqhhhhHHHHH", self._offset)

    @property
    def _macStyle(self) -> int:
        return int(cast("int", self._fields[12]))


class _OS2Table(_BaseTable):
    """OpenType ``OS/2`` table; reads ``usWeightClass``."""

    @property
    def weight_class(self) -> int:
        return int(cast("int", self._stream.read_fields(">HhH", self._offset)[2]))


class _NameTable(_BaseTable):
    """OpenType ``name`` table carrying font family names across platforms/languages."""

    @property
    def family_name(self) -> str | None:
        for key in ((0, 1), (1, 1), (3, 1)):
            value = self._names.get(key)
            if value is not None:
                return value
        return None

    @property
    def family_aliases(self) -> list[str]:
        primary = self.family_name
        aliases: list[str] = []
        for (_platform_id, name_id), name in self._iter_names():
            if name_id == 1 and name != primary and name not in aliases:
                aliases.append(name)
        return aliases

    @property
    def typographic_family_name(self) -> str | None:
        for key in ((3, 16), (0, 16), (1, 16)):
            value = self._names.get(key)
            if value is not None:
                return value
        return None

    @staticmethod
    def _decode_name(raw_name: bytes, platform_id: int, encoding_id: int) -> str | None:
        if platform_id == 1:
            if encoding_id != 0:
                return None
            return raw_name.decode("mac-roman", errors="replace")
        if platform_id in (0, 3):
            return raw_name.decode("utf-16-be", errors="replace")
        return None

    def _iter_names(self) -> Iterator[tuple[tuple[int, int], str]]:
        _table_format, count, strings_offset = self._table_header
        table_bytes = self._table_bytes
        records: list[tuple[int, int, int, int, str]] = []
        for idx in range(count):
            platform_id, name_id, name = self._read_name(table_bytes, idx, strings_offset)
            if name is None:
                continue
            lang_id = self._name_header(table_bytes, idx)[2]
            rank = _english_rank(platform_id, lang_id)
            records.append((rank, idx, platform_id, name_id, name))
        for _rank, _idx, platform_id, name_id, name in sorted(records):
            yield ((platform_id, name_id), name)

    @staticmethod
    def _name_header(bufr: bytes, idx: int) -> tuple[int, int, int, int, int, int]:
        name_hdr_offset = 6 + idx * 12
        values = unpack_from(">HHHHHH", bufr, name_hdr_offset)
        return (
            int(values[0]),
            int(values[1]),
            int(values[2]),
            int(values[3]),
            int(values[4]),
            int(values[5]),
        )

    @staticmethod
    def _raw_name_string(bufr: bytes, strings_offset: int, str_offset: int, length: int) -> bytes:
        offset = strings_offset + str_offset
        return cast("bytes", unpack_from(f"{length}s", bufr, offset)[0])

    def _read_name(
        self, bufr: bytes, idx: int, strings_offset: int
    ) -> tuple[int, int, str | None]:
        platform_id, enc_id, _lang_id, name_id, length, str_offset = self._name_header(bufr, idx)
        raw_name = self._raw_name_string(bufr, strings_offset, str_offset, length)
        name = self._decode_name(raw_name, platform_id, enc_id)
        return platform_id, name_id, name

    @lazyproperty
    def _table_bytes(self) -> bytes:
        return self._stream.read(self._offset, self._length)

    @property
    def _table_header(self) -> tuple[int, int, int]:
        values = unpack_from(">HHH", self._table_bytes)
        return int(values[0]), int(values[1]), int(values[2])

    @lazyproperty
    def _names(self) -> dict[tuple[int, int], str]:
        return dict(self._iter_names())


def _english_rank(platform_id: int, language_id: int) -> int:
    """Rank English name records highest so English names win over translations."""
    if platform_id == 3:
        if language_id == 0x0409:
            return 2
        return 1 if language_id & 0x3FF == 0x09 else 0
    if platform_id == 1:
        return 2 if language_id == 0 else 0
    return 1


def _table_factory(tag: str, stream: _Stream, offset: int, length: int) -> _BaseTable:
    table_cls: type[_BaseTable] = {
        "head": _HeadTable,
        "name": _NameTable,
        "OS/2": _OS2Table,
    }.get(tag, _BaseTable)
    return table_cls(tag, stream, offset, length)


def register_font_dir(path: str | os.PathLike[str]) -> None:
    """Search the fonts under `path` before the operating-system font folders.

    Lets a project measure with bundled font files (``assets/fonts/*.ttf``)
    without installing them system-wide, so ``strict=True`` works identically
    on a developer laptop, in Docker, and in CI::

        register_font_dir(Path(__file__).parent / "assets" / "fonts")

    The ``POWER_DOCX_FONT_DIRS`` environment variable (``os.pathsep``
    separated) adds folders the same way. Registering a folder twice is a
    no-op; the font index is rebuilt on the next lookup.
    """
    directory = os.path.abspath(str(os.fspath(path)))
    if not os.path.isdir(directory):
        raise ValueError(f"Font directory {directory!r} does not exist")
    if directory not in _registered_dirs:
        _registered_dirs.append(directory)
    FontFiles.clear_cache()


def register_font_family(
    family_name: str,
    *,
    regular: str | os.PathLike[str] | None = None,
    bold: str | os.PathLike[str] | None = None,
    italic: str | os.PathLike[str] | None = None,
    bold_italic: str | os.PathLike[str] | None = None,
    weights: Mapping[int | str, str | os.PathLike[str]] | None = None,
) -> None:
    """Map `family_name` styles to explicit font files.

    Use this when file names or OpenType name tables don't match the family
    name written in the document, or to pin exactly which file measures each
    style::

        register_font_family(
            "Inter",
            regular="fonts/Inter-Regular.ttf",
            bold="fonts/Inter-Bold.ttf",
            weights={"medium": "fonts/Inter-Medium.ttf", 600: "fonts/Inter-SemiBold.ttf"},
        )

    ``weights`` maps upright weights (``100``–``900`` or names such as
    ``"medium"``) to files. Explicit files take precedence over scanned folders.
    Each file is also indexed under its own family name; the rest of its folder
    is not searched.
    """
    if not family_name:
        raise ValueError("family_name is required")
    styles: dict[tuple[bool, bool], str | os.PathLike[str] | None] = {
        (False, False): regular,
        (True, False): bold,
        (False, True): italic,
        (True, True): bold_italic,
    }
    faces: dict[int, str | os.PathLike[str]] = {
        resolve_weight(w): f for w, f in (weights or {}).items()
    }
    for value in (*styles.values(), *faces.values()):
        if value is not None and not os.path.isfile(str(os.fspath(value))):
            raise ValueError(f"Font file {str(os.fspath(value))!r} does not exist")
    for (is_bold, is_italic), value in styles.items():
        if value is not None:
            path = os.path.abspath(str(os.fspath(value)))
            _registered_files[(family_name, is_bold, is_italic)] = path
            _registered_faces[(family_name, 700 if is_bold else 400, is_italic)] = path
    for weight, value in faces.items():
        path = os.path.abspath(str(os.fspath(value)))
        _registered_faces[(family_name, weight, False)] = path
        if weight in (400, 700):
            _registered_files[(family_name, weight == 700, False)] = path
    FontFiles.clear_cache()


def registered_font_dirs() -> tuple[str, ...]:
    """Return the extra font folders, ``POWER_DOCX_FONT_DIRS`` first.

    Folders named in the environment variable that don't exist are skipped.
    """
    env = [
        os.path.abspath(d)
        for d in os.environ.get(FONT_DIRS_ENV, "").split(os.pathsep)
        if d and os.path.isdir(d)
    ]
    return tuple(dict.fromkeys([*env, *_registered_dirs]))


def registered_font_files() -> tuple[str, ...]:
    """Return the font files registered with :func:`register_font_family`."""
    paths = [*_registered_files.values(), *_registered_faces.values()]
    return tuple(dict.fromkeys(str(path) for path in paths))


def clear_registered_fonts() -> None:
    """Forget every :func:`register_font_dir` folder and registered family."""
    _registered_dirs.clear()
    _registered_files.clear()
    _registered_faces.clear()
    FontFiles.clear_cache()


def resolve_weight(weight: int | str | None, bold: bool = False) -> int:
    """Return the numeric weight for `weight`, e.g. ``"semibold"`` → ``600``.

    ``None`` means 700 when `bold` is set and 400 otherwise. Numeric weights
    must be multiples of 100 between 100 and 900.
    """
    if weight is None:
        return 700 if bold else 400
    if isinstance(weight, str):
        key = weight.lower().replace("-", "").replace("_", "").replace(" ", "")
        if key not in _WEIGHT_ALIASES:
            raise ValueError(
                f"Unknown font weight {weight!r}; use one of {sorted(_WEIGHT_ALIASES)}"
            )
        value = _WEIGHT_ALIASES[key]
    elif isinstance(weight, bool) or weight not in WEIGHT_NAMES:
        raise ValueError("weight must be a multiple of 100 between 100 and 900, or a name")
    else:
        value = weight
    if bold and value != 700:
        raise ValueError("bold=True conflicts with a non-bold weight; pass only weight")
    return value


def find_font_file(
    family_name: str,
    bold: bool = False,
    italic: bool = False,
    *,
    weight: int | str | None = None,
) -> str | None:
    """Return the path to the installed font file for `family_name`, or ``None``.

    Non-raising form of :meth:`FontFiles.find`. `family_name` matches
    case-insensitively and across language aliases. Faces inside ``.ttc``
    collections other than the first return a :class:`CollectionFace`.
    """
    value = resolve_weight(weight, bold)
    try:
        if value in (400, 700):
            return FontFiles.find(family_name, value == 700, italic)
        return FontFiles.find_face(family_name, value, italic)
    except (KeyError, OSError):
        return None


def drawing_family(family_name: str | None, font_file: str | None) -> str | None:
    """Return the family name a document should write so Word selects `font_file`."""
    if family_name is None or font_file is None:
        return family_name
    try:
        with _Font.open(font_file) as f:
            names = {f.family_name, f.typographic_family_name}
            legacy = f.family_name
    except (OSError, KeyError, ValueError, struct_error):
        return family_name
    if family_name in names or not isinstance(legacy, str):
        return family_name
    return legacy


def font_face_family(font_file: str) -> str | None:
    """Return the legacy family name (name ID 1) for `font_file`."""
    try:
        with _Font.open(font_file) as f:
            return f.family_name
    except (OSError, KeyError, ValueError, struct_error):
        return None


def font_is_installed(
    family_name: str,
    bold: bool = False,
    italic: bool = False,
    *,
    weight: int | str | None = None,
) -> bool:
    """Return ``True`` when `family_name` (in the given style) is available locally."""
    return find_font_file(family_name, bold, italic, weight=weight) is not None


def installed_font_families() -> tuple[str, ...]:
    """Return the sorted family names of every font indexed on this machine."""
    fonts = FontFiles._files_index()  # pyright: ignore[reportPrivateUsage]
    return tuple(sorted({family for family, _, _ in fonts if isinstance(family, str)}))
