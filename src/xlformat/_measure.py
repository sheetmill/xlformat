"""Measure functions and the column model for the width decision (``ARCHITECTURE.md`` §8).

Character mode measures a text by its length and the budget is the width in characters. Excel mode
measures a text as the sum of its glyphs' whole advances in the device units of the cell's font: on
the Mac each glyph's ``u * size / E`` rounded half up to whole points, for the 27 families of
``_faces_mac`` (CAPTURING.md section 2 item 82); on Windows the whole pixels of ``_faces_windows``
at the size's ppem (item 85). The budget is the column's text area: Excel for Mac stores a column
of ``w`` units as ``round(MDW * w + P)`` points, MDW being the maximum digit width of the Normal
font (Calibri's is 6 points at 11 and 12) and ``P`` the padding of :func:`column_padding` (5 points
for a digit width up to 8, 7 for 9 to 12, 9 for 13), and compares text against those points less
the padding. Both modes feed the same seam in ``_assemble``: fit when ``measure(text) <= budget``,
``#`` and ``*`` counts by dividing the budget by the glyph's measure (CAPTURING.md section 2 items
24 and 25).
"""

from __future__ import annotations

import bisect
import math
import os
import warnings
from collections.abc import Callable, Iterable, Sequence
from dataclasses import dataclass, replace
from functools import cache, lru_cache

from xlformat import (
    _drawing_mac,
    _drawing_windows,
    _face_metrics,
    _faces_mac,
    _faces_windows,
    _hinted_windows,
    _kern_mac,
    _kern_windows,
    _small_windows,
    _substitutes,
    _wide_windows,
)
from xlformat._accounting_mac import ACCOUNTING_STYLES
from xlformat._line_feeds_windows import CARRIAGE_RETURNS, LINE_FEEDS
from xlformat._platform import _MAC, Platform, check_platform
from xlformat._rows_mac import SPLIT
from xlformat._rows_windows import WINDOWS_ROWS
from xlformat._rules_drawn import COURIER_GAP, DRAWN
from xlformat._screen_windows import WINDOWS_COURIER_GAP_STEPS, WINDOWS_INK, WINDOWS_RULES

Measure = Callable[[str], float]
"""Width of a text in the caller's units."""


@dataclass(frozen=True, slots=True)
class Font:
    """A font for Excel mode: family, size in points and style.

    Attributes:
        name: The family, such as ``"Calibri"``; matched without regard to case.
        size: The size in points.
        bold: Bold.
        italic: Italic.
        underline: ``None``, ``"single"``, ``"double"``, ``"single_accounting"`` or
            ``"double_accounting"``. Only :func:`row_metrics` and :func:`autofit_height` read
            it: an accounting underline makes a row taller. The file's spellings
            ``"singleAccounting"`` and ``"doubleAccounting"`` are deprecated: they still work,
            with a ``DeprecationWarning``, and are stored as the snake-case value (removed in
            1.0).
        family: The font's family class as a file records it (``<family val>``: 1 Roman,
            2 Swiss, 3 Modern, 4 Script, 5 Decorative, 0 none), or ``None`` where it records
            none. Only :func:`fallback_font` reads it, on Windows.
        vert_align: ``None``, ``"superscript"`` or ``"subscript"``, as a file's ``<vertAlign>``
            names it. Only :func:`autofit_height` reads it: a script changes the row's height.
    """

    name: str
    size: float = 11
    bold: bool = False
    italic: bool = False
    underline: str | None = None
    family: int | None = None
    vert_align: str | None = None

    def __post_init__(self) -> None:
        if self.underline in _DEPRECATED_UNDERLINES:
            new = _DEPRECATED_UNDERLINES[self.underline]
            msg = f"underline={self.underline!r} is deprecated; use {new!r} (removed in 1.0)"
            warnings.warn(msg, DeprecationWarning, stacklevel=3)
            object.__setattr__(self, "underline", new)
        if self.underline not in _UNDERLINES:
            names = ", ".join(repr(u) for u in _UNDERLINES)
            msg = f"underline must be one of {names}, not {self.underline!r}"
            raise ValueError(msg)
        if self.family is not None and (
            isinstance(self.family, bool)
            or not isinstance(self.family, int)
            or not 0 <= self.family <= 14
        ):
            msg = f"family must be None or an int from 0 to 14, not {self.family!r}"
            raise ValueError(msg)
        if self.vert_align not in (None, "superscript", "subscript"):
            msg = f"vert_align must be None, 'superscript' or 'subscript', not {self.vert_align!r}"
            raise ValueError(msg)

    @property
    def style(self) -> str:
        """``"regular"``, ``"bold"``, ``"italic"`` or ``"bold_italic"``."""
        if self.bold and self.italic:
            return "bold_italic"
        return "bold" if self.bold else ("italic" if self.italic else "regular")

    @property
    def _table_style(self) -> str:
        """The style as the measured tables key it: ``"bold italic"`` with a space."""
        return "bold italic" if self.bold and self.italic else self.style


_UNDERLINES = (None, "single", "double", "single_accounting", "double_accounting")
# the file's spellings, accepted until 1.0
_DEPRECATED_UNDERLINES = {
    "singleAccounting": "single_accounting",
    "doubleAccounting": "double_accounting",
}
FontSpec = str | tuple[str, float] | Font
"""A font name, a name and a point size, or a :class:`Font`; the name alone means 11 points."""

DEFAULT_FONT = Font("Calibri", 11)
"""openpyxl's default workbook font; a reader of a workbook passes its Normal style instead."""

# Excel for Windows at 96 dpi: every face of _faces_windows.FACES in whole pixels per ppem
# (CAPTURING.md section 2 item 85)
_WINDOWS_FAMILIES = {family.lower(): family for family in _faces_windows.FACES}
# Excel for Mac: every face of _faces_mac.FACES at any size, by rule (CAPTURING.md section 2
# item 82)
_STYLES = ("regular", "bold", "italic", "bold italic")
_MAC_FAMILIES = {family.lower(): family for family in _faces_mac.FACES}
# the names Excel draws as another face (_substitutes.py, CAPTURING.md section 2 item 97)
_MAC_NAMED = {name.lower(): family for name, family in _substitutes.MAC.items()}
_WINDOWS_NAMED = {name.lower(): family for name, family in _substitutes.WINDOWS.items()}
# MS Sans Serif on the Mac, a face a style: drawn by the rule for a name the Mac lacks, and in
# italic with Helvetica's rows (item 141) but another overhang than its widths' (item 97)
_MAC_BY_STYLE = {
    "ms sans serif": {
        "regular": "Times New Roman",
        "bold": "Helvetica",
        "italic": "Helvetica",
        "bold italic": "Helvetica",
    }
}


def drawn_face(name: str, style: str, platform: Platform) -> str | None:
    """The family Excel draws for a font name, as this package spells it; None: not known.

    The one place a name is looked up, ignoring case: a face the platform measures, else a name
    Excel draws as one.
    """
    key = name.lower()
    if platform.name == "mac":
        families, named = _MAC_FAMILIES, _MAC_NAMED
        if key in _MAC_BY_STYLE:
            return _MAC_BY_STYLE[key][style]
    else:
        families, named = _WINDOWS_FAMILIES, _WINDOWS_NAMED
    return families.get(key) or families.get(named.get(key, "").lower())


def _spelled(asked: str, face: str, style: str = "") -> str:
    """A resolved face in a message: with the name asked for, where Excel draws it as that face."""
    own = asked.lower() == face.lower()
    return f"{face} {style}".rstrip() + ("" if own else f", which Excel draws for {asked}")


MAC_VERIFIED_SIZE = 192.0
"""The largest size at which every glyph of Excel for Mac's faces is captured: up to it each
glyph's advance is rounded to whole points (CAPTURING.md section 2 item 82). Larger sizes, to
Excel's 409 points, take the same advances; fit and ``#`` decisions round each glyph there
(digits and commas in Calibri and Arial at 194 to 318 points, item 88), and autofit sums an ASCII
text in the workbook's Normal font unrounded, Calibri from 286 points and every other
proportional face at 383 to 409, while a cell font rounds each glyph (item 95)."""
_DIGITS = "0123456789"


def _mac_size(size: float) -> float:
    """The size Excel for Mac measures a face at: a fractional size rounds half up (10.5 is 11)."""
    return float(math.floor(size + 0.5))


@cache
def _mac_face(family: str, style: str) -> tuple[int, dict[str, float]]:
    """A Mac face's units per em E and each glyph's advance in 1/E em."""
    entry = _faces_mac.FACES[family][style]
    while isinstance(entry, str):
        entry = _faces_mac.FACES[family][entry]
    e, numbers = entry
    return e, dict(zip(_faces_mac.GLYPHS, map(float, numbers.split()), strict=True))


@cache
def _mac_overhang(family: str, style: str, size: float) -> float:
    """An italic Mac face's overhang at a whole size: ``floor(a * S + b)`` (item 87); else 0."""
    rule = _faces_mac.OVERHANG.get((family, style))
    if rule is None:
        return 0.0
    a_num, a_den, b_num, b_den = rule
    return float((a_num * b_den * int(size) + b_num * a_den) // (a_den * b_den))


def column_padding(mdw: float) -> float:
    """Points Excel adds to ``MDW * width`` for a column, not available to text.

    ``2 * ceil(MDW / 4) + 1``: 5 for a maximum digit width of 5 to 8 points, 7 for 9 to 12, 9
    for 13 (Arial 24; CAPTURING.md section 2 items 48 and 55).
    """
    return 2.0 * math.ceil(mdw / 4) + 1.0


MAX_TEXT = 255  # Excel shows at most 255 characters: a longer filled text is a '#' run


def character_measure(text: str) -> float:
    """Character mode: one unit per character."""
    return float(len(text))


def general_cost(minus: float) -> Measure:
    """What ``General`` digit reduction counts against the column width in units.

    Excel reduces General by characters, not by glyph widths: one unit per character, and a
    leading minus sign costs its own advance in digits, ``minus`` (3 / 6 at Calibri 11:
    ``-12345678`` fits width 8.5, ``-1.2E+07`` needs 8), while the exponent's minus is a full
    unit (``-2E-07`` needs 6; CAPTURING.md section 2 items 25 and 27). In character mode
    ``minus`` is 1 and the cost is ``len``.
    """

    def cost(text: str) -> float:
        # rounded like the budget it meets: 4 / 7 of a minus ties a width of x.57 exactly
        return round(len(text) - (1.0 - minus if text.startswith("-") else 0.0), 9)

    return cost


def column_units(
    column_width: float, font: FontSpec | None = None, platform: Platform = _MAC
) -> float:
    """The column width Excel keeps after snapping to whole device units (8.43 becomes 8.5)."""
    return _units(column_points(column_width, font, platform), _mdw(font, platform))


_RESOLVED: dict[tuple[object, Platform], Font] = {}
_RESOLVED_MAX = 4096  # distinct (font, platform) pairs kept; past that, resolved each time


def resolve_font(font: FontSpec | None, platform: Platform = _MAC) -> Font:
    """The canonical :class:`Font`; raises LookupError for a font, style or size not covered.

    A name Excel resolves by name to a measured face (``_substitutes.MAC`` and ``WINDOWS``,
    CAPTURING.md section 2 item 97) resolves to that face; any other unmeasured name raises
    (:func:`fallback_font` gives the face Excel draws for it). On the Mac every size is measured
    by the rule (every glyph captured to :data:`MAC_VERIFIED_SIZE` points).
    """
    try:
        return _RESOLVED[(font, platform)]
    except KeyError:
        resolved = _resolve_font(font, platform)  # a LookupError is raised, never kept
        if len(_RESOLVED) < _RESOLVED_MAX:
            _RESOLVED[(font, platform)] = resolved
        return resolved
    except TypeError:  # a spec that cannot be a key, such as a list
        return _resolve_font(font, platform)


def _resolve_font(font: FontSpec | None, platform: Platform) -> Font:
    """``resolve_font`` without the memo."""
    if font is None:
        return DEFAULT_FONT
    if isinstance(font, str):
        font = Font(font, 11.0)
    elif not isinstance(font, Font):
        font = Font(font[0], float(font[1]))
    elif type(font.size) is float:  # canonical already, as between this module's functions
        faces = _faces_mac.FACES if platform.name == "mac" else _faces_windows.FACES
        if font._table_style in faces.get(font.name, ()):
            return font
    display = drawn_face(font.name, font._table_style, platform)
    if platform.name == "mac":
        if display is None:
            msg = (
                f"no glyph advances for font {font.name!r}; measured: {', '.join(_faces_mac.FACES)}"
            )
            raise LookupError(msg)
        if font.italic and font.name.lower() in _MAC_BY_STYLE:
            msg = (
                f"no glyph advances for {_spelled(font.name, display, font._table_style)}: it "
                "takes another overhang there, not measured"
            )
            raise LookupError(msg)
        return Font(display, float(font.size), font.bold, font.italic, font.underline)
    if display is None:
        bundled = ", ".join(_faces_windows.FACES)
        msg = f"no glyph table for Excel for Windows for font {font.name!r}; measured: {bundled}"
        raise LookupError(msg)
    resolved = Font(display, float(font.size), font.bold, font.italic, font.underline)
    if resolved._table_style not in _faces_windows.FACES[display]:
        msg = (
            f"no glyph table for Excel for Windows for "
            f"{_spelled(font.name, display, resolved._table_style)}; measured: "
            f"{', '.join(_faces_windows.FACES[display])}"
        )
        raise LookupError(msg)
    return resolved


def _table(font: FontSpec | None, platform: Platform = _MAC) -> dict[str, float]:
    f = resolve_font(font, platform)
    return _whole_advances(f.name, f.size, f._table_style, platform.name)


@lru_cache(maxsize=128)
def _whole_advances(name: str, size: float, style: str, kind: str = "mac") -> dict[str, float]:
    """The advances every Excel-mode decision sums: whole points (pixels on Windows).

    On the Mac each glyph's advance ``u * size / E`` rounded half up (CAPTURING.md section 2
    item 82). On Windows the whole pixels measured at the size's ppem (item 85). A line feed and
    a tab take the space's advance on the Mac and that of the face's box for a character it lacks
    on Windows; a carriage return the same in most faces and none in five (items 51 and 129).
    """
    if kind == "mac":
        e, units = _mac_face(name, style)
        size = _mac_size(size)
        whole = {c: float(math.floor(u * size / e + 0.5)) for c, u in units.items()}
        whole["\n"] = whole["\t"] = whole[" "]
        whole["\r"] = float(math.floor(_mac_return(name, style) * size / e + 0.5))
    else:
        whole = dict(_advances(name, size, style))
        feeds = LINE_FEEDS[name, style]
        whole["\n"] = whole["\t"] = _windows_break(feeds, size)
        whole["\r"] = _windows_break(CARRIAGE_RETURNS.get((name, style), feeds), size)
    # the narrow no-break space of some half days: Calibri's own is its no-break space, and in the
    # faces without one it is about a fifth of an em (item 175)
    em = size if kind == "mac" else _windows_ppem(size)
    whole["\u202f"] = whole["\xa0"] if name == "Calibri" else float(math.floor(em / 5 + 0.5))
    # a glyph outside the table: the widest digit (at least a point: a column unit divides by it)
    whole[""] = max(1.0, *(whole[d] for d in _DIGITS))
    return whole


def _windows_ppem(size: float) -> int:
    """The ppem a size draws at in Excel for Windows at 96 dpi, a half pixel rounded up."""
    return math.floor(size * 4 / 3 + 0.5)


@cache
def _windows_data() -> bytes:
    """The packed Windows advances (``_faces_windows.bin``), read on first use."""
    try:
        with open(os.path.join(os.path.dirname(__file__), _faces_windows.DATA), "rb") as f:
            return f.read()
    except OSError:  # a package not on a file system (a zip): through the import system
        from importlib.resources import files

        return files(__package__).joinpath(_faces_windows.DATA).read_bytes()


@lru_cache(maxsize=256)
def _windows_glyphs(family: str, style: str, ppem: int) -> dict[str, float]:
    """A Windows face's whole-pixel advances at one measured ppem, decoded on first use."""
    entry = _faces_windows.FACES[family][style]
    if isinstance(entry, str):  # a style with the same advances
        entry = _faces_windows.FACES[family][entry]
    assert isinstance(entry, int)
    count = len(_faces_mac.GLYPHS)
    start = entry + _faces_windows.PPEMS.index(ppem) * count
    advances = _windows_data()[start : start + count]
    return dict(zip(_faces_mac.GLYPHS, map(float, advances), strict=True))


# faces without a bold file, which Excel for Windows draws a pixel wider than the regular one at
# every ppem, and a style drawn with another's widths (CAPTURING.md section 2 item 132)
_WINDOWS_EMBOLDENED = frozenset({"Calibri Light", "Haettenschweiler", "Impact", "Lucida Console"})
_WINDOWS_LARGE_STYLE = {("Garamond", "bold italic"): "bold"}


# below the first of PPEMS (sizes under 8 points) Excel for Windows measures every family alike, in
# advances of its own (_small_windows.py, CAPTURING.md section 2 item 144)
_SMALL_PPEMS = range(1, _faces_windows.PPEMS[0])


def _small_advances(style: str, ppem: int) -> dict[str, float]:
    """The pixels of each glyph under 8 points, in any family; bold is a pixel wider."""
    row = _small_windows.ADVANCES[ppem - 1]
    regular = zip(_faces_mac.GLYPHS, (float(int(d, 16)) for d in row), strict=True)
    if "bold" not in style:
        return dict(regular)
    # below 5 points a character past ASCII without a width has none in bold either
    return {c: a + 1 if a or c.isascii() else 0.0 for c, a in regular}


def _small_overhang(style: str, ppem: int) -> float:
    return float(("italic" in style) * _small_windows.OVERHANG[ppem - 1] + ("bold" in style))


@lru_cache(maxsize=128)
def _advances(name: str, size: float, style: str = "regular") -> dict[str, float]:
    """A Windows face at ``size``: its measured ppem, or the rule and what was captured off it."""
    ppem = _windows_ppem(size)
    if ppem in _faces_windows.PPEMS:
        return _windows_glyphs(name, style, ppem)
    if ppem in _SMALL_PPEMS:
        return _small_advances(style, ppem)
    found = _rule_advances(name, style, ppem)
    for pixels, glyphs in _wide_windows.ADVANCES.get((name, style), {}).get(ppem, {}).items():
        for glyph in glyphs:
            found[glyph] += pixels
    return found


def _rule_advances(name: str, style: str, ppem: int) -> dict[str, float]:
    """A Windows face's advances past the ppems of its tables, by rule.

    Exact in some faces and most glyphs of the others; ``_wide_windows`` holds the captured rest.
    """
    if name in _faces_mac.FACES:
        # the units recovered on the Mac, at the ppem, to a 64th of a pixel and then to a whole
        # one, a half up (CAPTURING.md section 2 item 132)
        bolder = 1.0 if "bold" in style and name in _WINDOWS_EMBOLDENED else 0.0
        e, units = _mac_face(name, _WINDOWS_LARGE_STYLE.get((name, style), style))
        return {
            c: (math.floor(u * ppem * 64 / e + 0.5) + 32) // 64 + bolder for c, u in units.items()
        }
    # For the two faces the Mac lacks, past the measured ppems: the nearest measured one scaled
    # and each advance rounded to whole pixels, an approximation.
    nearest = min(_faces_windows.PPEMS, key=lambda measured: (abs(measured - ppem), -measured))
    base = _windows_glyphs(name, style, nearest)
    return {ch: float(round(adv * ppem / nearest)) for ch, adv in base.items()}


# the faces in which Excel for Mac gives a carriage return no width (item 129)
_NO_RETURN = frozenset({"Aptos", "Aptos Narrow", "Calibri", "Calibri Light", "Consolas"})


def _mac_return(name: str, style: str) -> float:
    """The advance Excel for Mac gives a carriage return in the face's units: a space's or 0."""
    if name in _NO_RETURN:
        return 0.0
    if name == "Candara":  # its italics' is the regular face's
        style = "regular"
    return _mac_face(name, style)[1][" "]


def _windows_break(row: str, size: float) -> float:
    """The pixels Excel for Windows gives a line break, of its face's row by ppem."""
    ppem = _windows_ppem(size)
    ppems = _faces_windows.PPEMS
    nearest = min(ppems, key=lambda measured: (abs(measured - ppem), -measured))
    measured = int(row.split()[ppems.index(nearest)])
    return float(measured if nearest == ppem else round(measured * ppem / nearest))


def overhang(font: FontSpec | None = None, *, platform: str | Platform | None = None) -> float:
    """Points an italic face reaches past its advances on each side; 0 for upright faces.

    The text area of a cell in that font is this much smaller: an italic Calibri 11 cell holds
    one fill space fewer than a regular one. On the Mac one rule per face, ``floor(a * S + b)``
    points at the whole size S (a half size rounds half up), captured to hold at every whole size
    from 6 to 192 and at 383, 397 and 409 (CAPTURING.md section 2 items 87 and 95); the other
    sizes take the same rule, not captured there. On Windows measured at every ppem from 11 to 32
    (sizes 8 to 24 and the half sizes between); a larger size follows a line fitted to each face
    (289 of 304 overhangs captured to 200 points, the others a pixel off, held to 72 points: items
    136 and 171). Under 8 points every family has the same overhang there, and bold one of a pixel
    (item 144).
    """
    p = check_platform(platform, "overhang", windows=True)
    return font_overhang(font, p) / p.scale


def font_overhang(font: FontSpec | None, platform: Platform = _MAC) -> float:
    """:func:`overhang` in the platform's device units."""
    f = resolve_font(font, platform)
    return _overhang(f.name, f.size, f._table_style, platform.name)


@lru_cache(maxsize=128)
def _overhang(name: str, size: float, style: str, kind: str = "mac") -> float:
    if kind == "mac":
        return _mac_overhang(name, style, _mac_size(size))
    return _windows_overhang(name, style, _windows_ppem(size))


def _windows_overhang(name: str, style: str, ppem: int) -> float:
    """An italic face's overhang in pixels at a ppem; 0 for an upright one.

    Measured at ``PPEMS``, above them the face's line through those and the overhangs captured to
    ppem 267 (CAPTURING.md section 2 item 136), below them every family's, bold's pixel included
    (item 144).
    """
    if ppem in _SMALL_PPEMS:
        return _small_overhang(style, ppem)
    values = _faces_windows.OVERHANG.get((name, style))
    if values is None:
        return 0.0
    table = [int(v) for v in values.split()]
    if ppem > _faces_windows.PPEMS[-1]:
        captured = _wide_windows.OVERHANGS.get((name, style), {}).get(ppem)
        return _rule_overhang(name, style, ppem) if captured is None else float(captured)
    return float(table[_faces_windows.PPEMS.index(ppem)])


def _rule_overhang(name: str, style: str, ppem: int) -> float:
    """An italic face's overhang past the ppems of its table, by its line."""
    slope, start = _faces_windows.OVERHANG_LINE[name, style]
    return float(math.floor(slope * ppem + start))


def fitted_font(font: FontSpec | None, platform: Platform) -> Font:
    """The font whose advances decide what a cell shows.

    The cell's, but on the Mac below 6 points Times New Roman, as under autofit (items 96 and 142).
    """
    return _autofit_font(resolve_font(font, platform), platform)


def glyph_measure(font: FontSpec | None = None, platform: Platform = _MAC) -> Measure:
    """Excel mode: the sum of whole glyph advances in device units (points on the Mac).

    A line feed and a tab measure as a space on the Mac and as a box of the face's own on Windows
    (a carriage return as either or as nothing, by the face), and a glyph outside the table (beyond
    the cp1252 characters and U+202F) as the widest digit (the maximum digit width, which is what a
    column width unit is).
    """
    try:
        return _MEASURES[(font, platform)]
    except KeyError:
        measure = _glyph_measure(font, platform)  # a LookupError is raised, never kept
        if len(_MEASURES) < _RESOLVED_MAX:
            _MEASURES[(font, platform)] = measure
        return measure
    except TypeError:  # a spec that cannot be a key, such as a list
        return _glyph_measure(font, platform)


class _Advances(dict[str, float]):
    """A face's whole advances; a character outside them measures as the widest digit."""

    __slots__ = ("digit",)
    digit: float

    def __missing__(self, char: str) -> float:
        return self.digit


_MEASURES: dict[tuple[object, Platform], Measure] = {}


def _glyph_measure(font: FontSpec | None, platform: Platform) -> Measure:
    """``glyph_measure`` without the memo: the sum over a prepared table, in the text's order."""
    whole = _table(font, platform)
    advances = _Advances(whole)
    advances.digit = whole[""]
    advance = advances.__getitem__

    def measure(text: str) -> float:
        return sum(map(advance, text))

    return measure


LAYOUTS = ("cell", "drawing")


def _drawing(layout: str, kerning: float | None) -> bool:
    """Whether a width is asked for in a drawing; checks the two keywords together."""
    if layout not in LAYOUTS:
        msg = f"layout must be 'cell' or 'drawing', not {layout!r}"
        raise ValueError(msg)
    if kerning is not None and layout != "drawing":
        msg = "kerning applies to layout='drawing' only: Excel does not kern text in cells"
        raise ValueError(msg)
    return layout == "drawing"


@cache
def _kerns(family: str, style: str, kind: str) -> dict[str, float] | None:
    """A face's kerned pairs in its units per em, or None where kerning is not measured."""
    table = (_kern_mac if kind == "mac" else _kern_windows).KERNS.get((family, style))
    if table is None:
        return None
    return {
        pair: float(units) for pair, _, units in (c.rpartition(":") for c in table.split("\t") if c)
    }


def _drawing_advances(
    text: str, font: FontSpec | None, platform: Platform, kerning: float | None
) -> list[float]:
    """Each character's advance as Excel lays out text in a shape, in points (:func:`text_width`).

    The units of ``_faces_mac.FACES`` times the size, unrounded; with ``kerning`` at or below the
    size each kerned pair's kern (``_kern_mac.KERNS``) is added to its first character.
    """
    if any(c in _BREAKS for c in text):
        msg = "a line break or tab in a shape's text: measure each line, and a tab, apart"
        raise ValueError(msg)
    f = resolve_font(font, platform)
    style = f._table_style
    if f.name not in _faces_mac.FACES:
        msg = f"the widths of {f.name} in shapes are not captured"
        raise LookupError(msg)
    e, units = _mac_face(f.name, style)
    scale = f.size / e
    fallback = max(units[d] for d in _DIGITS)
    out = [units.get(c, fallback) * scale for c in text]
    if "\u202f" in text:
        # a fifth of an em, captured in Calibri on the Mac alone; the rest is assumed from cells,
        # where Calibri's is its no-break space (item 177)
        own = f.name == "Calibri" and platform.name == "windows"
        narrow = units["\xa0"] * scale if own else f.size / 5
        out = [narrow if c == "\u202f" else width for c, width in zip(text, out, strict=True)]
    if kerning and f.size >= kerning:  # kern="0" kerns nothing (item 145)
        kerns = _kerns(f.name, style, platform.name)
        if kerns is None:
            msg = (
                "kerning is measured in Calibri, Aptos, Arial and Times New Roman in four "
                "styles and in Aptos Narrow, Arial Narrow, Cambria, Tahoma, Verdana, Georgia "
                f"and Courier New, regular and bold, not in {f.name} {style}"
            )
            raise LookupError(msg)
        for i in range(len(text) - 1):
            out[i] += kerns.get(text[i : i + 2], 0.0) * scale
    return out


def text_width(
    text: str,
    font: FontSpec | None = None,
    *,
    platform: str | Platform | None = None,
    layout: str = "cell",
    kerning: float | None = None,
) -> float:
    """The width of ``text`` in points as Excel measures it in ``font`` on ``platform``.

    ``layout="drawing"`` gives the width as Excel lays out text in a shape or text box (DrawingML)
    instead, on both platforms: each glyph's unrounded advance at the size given, the units of the
    Mac's tables times the size, by which a wrapped shape breaks its lines to a tenth of a point; a
    line of several runs is the sum of its runs' widths, and the space at a line break takes no room
    (CAPTURING.md section 2 items 145 and 150; on Windows every face of the Mac's tables but MS Sans
    Serif, which raises ``LookupError``). A character outside the tables measures as the widest
    digit, as in cells, except the narrow no-break space of some half days (U+202F), a fifth of an
    em, captured in Calibri on the Mac and assumed elsewhere (on Windows Calibri's no-break space,
    as in cells; item 177). ``kerning`` is the run's ``kern`` attribute in points (``kern="1200"``
    is 12; ``kern="0"`` is 0, no kerning), for ``"drawing"`` only: from that size up Excel kerns
    each pair of characters, measured for letters, digits, punctuation (the space among them) and
    ``+%$/`` in Calibri, Aptos, Arial and Times New Roman in four styles, and in Aptos Narrow, Arial
    Narrow, Cambria, Tahoma, Verdana, Georgia and Courier New, regular and bold (items 146, 158 and
    161; Georgia, Courier New, and Tahoma and Verdana in bold, kern no pair). On Windows the same,
    but that Windows kerns no pair with a hyphen in Calibri and Cambria, nor one ending in a
    semicolon in Arial, Arial Narrow, Times New Roman, Tahoma and Verdana (items 150, 158 and 161).
    A pair with any other character is not kerned; any other face or style raises ``LookupError``
    when the kerning applies, so a caller can fall back to unkerned text and say so.

    In cells (the default ``layout="cell"``): the sum of the whole glyph advances, the measure
    every Excel-mode decision uses (fit,
    ``#`` count, fill count). A line feed and a tab measure as a space on the Mac and, on Windows,
    as the box each face has for a character it lacks; so does a carriage return in most faces,
    and in Aptos, Calibri and Consolas it measures nothing. A glyph beyond the cp1252 characters
    measures as the widest digit, but U+202F as the no-break space in Calibri and a fifth of an em
    in the other faces (item 175). Like reportlab's ``stringWidth``, but whole points as Excel
    rounds them. Below 6 points Excel for Mac decides what fits a cell by Times New Roman's widths,
    which the format functions follow; this gives the face's own (CAPTURING.md section 2 item 142).
    Excel's autofit alone measures differently: a text holding a non-ASCII glyph
    unrounded, and a long text a point or more wider.

    Raises:
        LookupError: A font, style or size xlformat has no advances for
            (:func:`measured_fonts`); with ``layout="drawing"``, also a face without widths in
            shapes and a ``kerning`` that applies to a face or style without kerning measured.
        ValueError: An unknown ``layout``; ``kerning`` with ``"cell"``; a line break or tab with
            ``"drawing"``.
    """
    p = check_platform(platform, "text_width", windows=True)
    if _drawing(layout, kerning):
        return sum(_drawing_advances(text, font, p, kerning))
    return glyph_measure(font, p)(text) / p.scale


MAC_AUTOFIT_UNROUNDED = {"Calibri": 286.0}
"""Per face, the size in points from which Excel for Mac's autofit sums an ASCII text in the
workbook's Normal font unrounded (CAPTURING.md section 2 items 82 and 95): Calibri from 286
(the switch captures); every other proportional face at 383 points and above, its smallest
size captured as the Normal font (:data:`MAC_AUTOFIT_UNROUNDED_OTHERS`)."""
MAC_AUTOFIT_UNROUNDED_OTHERS = 383.0
MAC_AUTOFIT_SMALLEST = 6.0
"""The size in points below which Excel for Mac's autofit measures every face as Times New Roman
in the cell's style (CAPTURING.md section 2 item 96)."""
# faces whose ASCII glyphs all have one advance: their Normal-font text rounds each glyph at
# every size captured (item 95)
_MONOSPACED = frozenset({"Consolas", "Courier", "Courier New", "Lucida Console"})


_MAC_WHOLE_BELOW = min(MAC_AUTOFIT_UNROUNDED.values())  # points: below, every row's glyph is whole

_BREAKS = "\r\n\t"
_NO_BREAKS = dict.fromkeys(map(ord, _BREAKS))


def header_advances(text: str, font: Font, platform: Platform) -> float:
    """What Show Details' header pass counts of a header, in device units.

    Autofit's sum with each line break taken as nothing (CAPTURING.md section 2 item 129).
    """
    return _autofit_advances(text, font, font, platform, breaks=False)


def _autofit_advances(
    text: str,
    font: Font,
    normal: Font,
    platform: Platform,
    *,
    breaks: bool = True,
    whole_points: bool = False,
) -> float:
    """A text's advances as Excel's autofit sums them, in device units.

    Without ``breaks`` a line break or a tab has no width. With ``whole_points`` the Mac's are
    summed as its fitted rows sum them: each glyph rounded, whatever the text holds (item 165).
    """
    whole = _table(font, platform)
    broken = "\n" in text or "\t" in text or "\r" in text
    if broken and not breaks:
        text = text.translate(_NO_BREAKS)
    if platform.name != "mac":
        return sum(whole.get(c, whole[""]) for c in text)  # whole pixels, every glyph
    size = _mac_size(font.size)
    # an ASCII text rounds each glyph, unless it is in the Normal font at a large size (a cell
    # font other than the Normal font rounds at every size captured; item 95)
    in_normal = (font.name, font.size, font._table_style) == (
        normal.name,
        normal.size,
        normal._table_style,
    )
    unrounded_from = (
        MAC_AUTOFIT_UNROUNDED.get(font.name, MAC_AUTOFIT_UNROUNDED_OTHERS)
        if in_normal and font.name not in _MONOSPACED
        else math.inf
    )
    if text.isascii() and size < unrounded_from and not broken:  # with a break unrounded (item 51)
        return sum(whole.get(c, whole[""]) for c in text)
    if whole_points and size < unrounded_from:
        return sum(_row_advance(c, whole, font, size) for c in text)
    # one glyph at a time in double precision, as Excel adds them (ten Haettenschweiler 10 '‰',
    # 5.05 points each, sum to 50.49999999999999: 50), rounded half up
    e, units = _mac_face(font.name, font._table_style)
    total = 0.0
    for c in text:
        if c == "\r":
            total += _mac_return(font.name, font._table_style) * size / e
            continue
        c = " " if c in _BREAKS else c
        total += units[c] * size / e if c in units else whole.get(c, whole[""])
    return float(math.floor(total + 0.5))


def _row_advance(char: str, whole: dict[str, float], font: Font, size: float) -> float:
    """A glyph's whole points in a line of a fitted row on the Mac: a tab is a space there."""
    if char == "\r":
        e, _ = _mac_face(font.name, font._table_style)
        return float(math.floor(_mac_return(font.name, font._table_style) * size / e + 0.5))
    return whole.get(" " if char in _BREAKS else char, whole[""])


def autofit_bonus(reach: float, normal_digit: float, platform: Platform) -> int:
    """Autofit's long-text bonus in device units for a text reaching ``reach`` device units."""
    step = 5 if platform.name == "mac" else 4
    return max(0, math.floor(reach / normal_digit / step) - 2)


def autofit_width(
    text: str,
    font: FontSpec | None = None,
    *,
    normal_font: FontSpec | None = None,
    platform: str | Platform | None = None,
    drop_down: bool = False,
    general_number: bool = False,
    wrap_at: float | None = None,
) -> float:
    """The width in points Excel's autofit gives a cell of ``font`` holding ``text``.

    For a cell with Wrap Text on, pass ``wrap_at``, its column's current width: Excel fits such a
    cell's widest line as wrapped at that width. Without ``wrap_at`` the cell does not wrap,
    Excel's default, and the whole text is one line, so a text with line breaks gives a column
    wide enough for all its lines end to end.

    The column width autofit sets for the text (:func:`column_metrics_from_points` turns it
    into Column Width dialog units): the text's advances, the padding ``2 * ceil(d / 4) + 3``
    (d the cell font's widest digit), twice the italic overhang, and a long-text bonus counted
    on the advances and one overhang in widths of the Normal font's widest digit D:

    - On the Mac, in whole points: ``max(0, floor(W / D / 5) - 2)``, a point from 15 widths
      and one more every 5. Autofit sums an ASCII text's whole advances, but in the workbook's
      Normal font from 286 points in Calibri and from 383 points (the smallest size captured)
      in every other face but the monospaced ones (Consolas, Courier, Courier New, Lucida
      Console) unrounded; and a text holding any other glyph unrounded, rounding the total
      half up, so it can differ from :func:`text_width`. Verified at every size from 6
      to 192 points in every measured face and from 193 to 320 in Calibri, Arial, Times New
      Roman, Verdana, Candara and Georgia, to 55 widths of the Normal digit (CAPTURING.md
      section 2 item 82), and at 383, 397 and 409 points in every face (item 95); longer texts
      and sizes from 321 to 382 points take the same rule, unverified (there a Normal-font text in
      a face other than Calibri rounds each glyph, not captured). Below 6 points Excel measures
      every face as Times New Roman in the cell's style, and so does this function: every text
      captured from 1 to 5.5 points in 27 faces matches (item 96), and the format functions fit
      a cell so too (item 142); :func:`text_width` still measures the cell's own face.
    - On Windows, in whole pixels: ``max(0, floor(W / D / 4) - 2)``, a pixel from 12 widths
      and one more every 4. Verified in 13 Normal fonts (digits of 6 to 17 pixels) at every
      pixel to 45 widths, with italic and other-size cell fonts (item 90), and in every
      measured face at 8 to 24 points and the half sizes between, to 15.7 widths (item 85).
      Past 24 points Excel's own widths are used at the sizes :func:`measured_fonts` lists, and
      the face's units at the others; by those units alone 1,717 of 2,060 texts captured to 200
      points were exact and 1,962 within 1% (item 132). Texts past 45 widths are
      unverified. Under 8 points every family has the same widths (item 144): an italic or
      bold text's overhang is counted once, not on both sides, when it holds a character past
      ASCII, and the bonus counts the advances alone.

    Args:
        text: The cell's text (for a formatted cell, its ``autofit_text``). On one line a line
            feed, a tab and a carriage return count the width Excel gives them (CAPTURING.md
            section 2 item 129). An empty text gives 0.0.
        font: The cell's font.
        normal_font: The workbook's Normal font, whose digit counts the bonus.
        platform: ``"mac"``, ``"windows"`` or a :class:`Platform`.
        drop_down: The cell draws a drop-down button: an AutoFilter header, a table's
            (ListObject's) header, or a pivot table's ``Row Labels`` or ``Column Labels`` cell.
            Autofit adds the button's width to the text's, 16 pixels on Windows (12 points) and
            15 points on the Mac, whatever the fonts; a column is then its widest cell's
            (CAPTURING.md section 2 items 115 and 120: AutoFilter headers, tables and pivot
            tables under four Normal fonts on both platforms). A table's header is measured in
            bold, as its style draws it, and so are a pivot table's header rows and grand total
            row: pass the bold font. Only a text makes room for the button: for a number or a
            date, wrapped or not, leave it out (item 133). An empty text with a button is not
            captured.
        general_number: ``text`` is a number shown under the plain ``General`` format. Excel
            then counts each digit and the decimal separator as the font's widest digit, and an
            exponent's minus as a plus; left out, such a number with a decimal point gets a
            column narrower than Excel's (3 pixels under Calibri 11). Not for text, nor for a
            number under any other format, ``0.00`` and ``General" kg"`` included, whose
            characters keep their own widths (CAPTURING.md section 2 item 124: ten Normal fonts
            on both platforms). Such a number takes no button's room, whatever ``drop_down``, and
            in a cell with Wrap Text on its characters keep their own widths too, on one line:
            pass any ``wrap_at`` (item 133).
        wrap_at: The cell has Wrap Text on, and this is its column's current width, in Column
            Width dialog units as :func:`wrap_lines` takes it. The result is the widest line
            Excel makes of the text at that width (``wrap_lines(..., autofit=True)``), plus the
            button with ``drop_down``. ``None``, the default: the cell does not wrap. Excel wraps
            text only: for a number or a date under any format but ``General``, leave ``wrap_at``
            out, wrapped cell or not.

    Raises:
        LookupError: A font, style or size xlformat has no advances for
            (:func:`measured_fonts`).
        ValueError: ``wrap_at`` is not positive, or the platform is unknown.
    """
    p = check_platform(platform, "autofit_width", windows=True)
    f, normal = resolve_font(font, p), resolve_font(normal_font, p)
    if wrap_at is not None and not wrap_at > 0:
        msg = f"wrap_at must be positive, not {wrap_at!r}"
        raise ValueError(msg)
    if general_number:  # a number takes no button's room, and in a wrapped cell its own widths
        return autofit_unbroken(text, f, normal, p, general_number=wrap_at is None)
    if wrap_at is not None:
        from xlformat._autofit_rows import wrap_lines  # it measures through this module

        lines = wrap_lines(text, wrap_at, f, normal_font=normal, platform=p, autofit=True)
        button = _DROP_DOWN[p.name] / p.scale if drop_down else 0.0
        return max(line.width for line in lines) + button
    return autofit_unbroken(text, f, normal, p, drop_down=drop_down)


def autofit_unbroken(
    text: str,
    font: Font,
    normal: Font,
    p: Platform,
    *,
    drop_down: bool = False,
    general_number: bool = False,
    wrapped: bool = False,
    whole_points: bool = False,
) -> float:
    """:func:`autofit_width` of a text Excel fits whole, on one line, its line breaks among it.

    What an unwrapped cell takes, and Show Details' values and headers (item 129). With
    ``whole_points`` the Mac's advances are a fitted row's (item 165).
    """
    f = _autofit_font(font, p)
    button = _DROP_DOWN[p.name] / p.scale if drop_down else 0.0
    if not text:
        return button
    if general_number:
        text = _as_general(text, f, p)
    over = font_overhang(f, p)
    reach = _autofit_advances(text, f, normal, p, whole_points=whole_points)
    pad = 2 * math.ceil(_mdw(f, p) / 4) + 3 + over
    if small_on_windows(f, p):  # one overhang past ASCII; the bonus counts it in a wrapped cell
        pad += over if text.isascii() else 0.0  # (item 144)
        reach_of_bonus = reach + (over if wrapped else 0.0)
    else:
        reach += over  # as autofit_advances
        reach_of_bonus = reach
    bonus = autofit_bonus(reach_of_bonus, _mdw(normal, p), p)
    return (reach + pad + bonus) / p.scale + button


class _RowAdvances(dict[str, float]):
    """Each glyph's advance in a fitted row, worked out when first asked for."""

    __slots__ = ("advance",)
    advance: Callable[[str], float]

    def __missing__(self, char: str) -> float:
        found = self[char] = self.advance(char)
        return found


@lru_cache(maxsize=256)
def row_advances(
    font: Font, normal: Font, p: Platform
) -> tuple[Callable[[str], float], Callable[[float], float]] | None:
    """A glyph's advance in a fitted row, and :func:`autofit_unbroken` of a line from their sum.

    For a caller that measures many parts of one text (``whole_points`` on the Mac): both in device
    units but the width, which is in points. ``None`` where a line's width is no sum of its glyphs'
    whole advances: a size below which another face or rule is measured, or the Mac's largest sizes.
    """
    mac = p.name == "mac"
    size = _mac_size(font.size) if mac else font.size
    if small_on_windows(font, p) or (mac and not MAC_AUTOFIT_SMALLEST <= size < _MAC_WHOLE_BELOW):
        return None
    whole = _table(font, p)
    widest = whole[""]
    advances = _RowAdvances()
    advances.advance = (
        (lambda char: _row_advance(char, whole, font, size))
        if mac
        else (lambda char: whole.get(char, widest))
    )
    over = font_overhang(font, p)
    pad = 2 * math.ceil(_mdw(font, p) / 4) + 3 + over
    digit = _mdw(normal, p)
    scale = p.scale

    def width(advance: float) -> float:
        reach = advance + over
        return (reach + pad + autofit_bonus(reach, digit, p)) / scale

    return advances.__getitem__, width


def _autofit_font(font: Font, platform: Platform) -> Font:
    """The font autofit measures: on the Mac below 6 points, Times New Roman (item 96)."""
    if platform.name == "mac" and font.size < MAC_AUTOFIT_SMALLEST:
        return Font("Times New Roman", font.size, font.bold, font.italic, font.underline)
    return font


def autofit_advances(text: str, font: Font, normal: Font, platform: Platform) -> float:
    """What autofit's long-text bonus counts of a text: its advances and one italic overhang."""
    f = _autofit_font(font, platform)
    over = 0.0 if small_on_windows(f, platform) else font_overhang(f, platform)
    return _autofit_advances(text, f, normal, platform) + over


def small_on_windows(font: Font, platform: Platform) -> bool:
    return platform.name != "mac" and _windows_ppem(font.size) in _SMALL_PPEMS


def _as_general(text: str, font: Font, platform: Platform) -> str:
    """The text whose advances are a General number's under autofit (item 124).

    The widest digit for each digit and the decimal separator, whichever it is (item 168), a plus
    for an exponent's minus.
    """
    whole = _table(font, platform)
    widest = max("0123456789", key=lambda c: whole.get(c, whole[""]))
    return "".join(c if c in "-+E" else widest for c in text).replace("E-", "E+")


# a drop-down button's width in device units (CAPTURING.md section 2 item 115)
_DROP_DOWN = {"windows": 16, "mac": 15}


def glyph_widths(
    text: str,
    font: FontSpec | None = None,
    *,
    platform: str | Platform | None = None,
    layout: str = "cell",
    kerning: float | None = None,
) -> tuple[float, ...]:
    """The advance of each character of ``text`` in whole points (in cells).

    For measuring runs of a text (words, spaces): ``text_width`` of a run is
    ``sum(glyph_widths(run))``, with the same ``layout`` and ``kerning``. With
    ``layout="drawing"`` the advances are unrounded, and a kerned pair's kern is in its first
    character's advance (:func:`text_width` gives the rules and what raises).
    """
    p = check_platform(platform, "glyph_widths", windows=True)
    if _drawing(layout, kerning):
        return tuple(_drawing_advances(text, font, p, kerning))
    whole = _table(font, p)
    return tuple(whole.get(c, whole[""]) / p.scale for c in text)


def digit_width(font: FontSpec | None = None, *, platform: str | Platform | None = None) -> float:
    """The maximum digit width (MDW) of ``font`` in points.

    One column unit of a workbook whose Normal font is ``font``, and one indent level.
    """
    p = check_platform(platform, "digit_width", windows=True)
    return _mdw(font, p) / p.scale


def measured_fonts(
    *, platform: str | Platform | None = None
) -> dict[str, dict[str, tuple[int, ...]]]:
    """The fonts xlformat measures text in: family, then style, then the sizes verified.

    The styles are :attr:`Font.style`'s: ``"regular"``, ``"bold"``, ``"italic"`` and
    ``"bold_italic"``.

    On the Mac every listed family and style is measured at any size by its glyph advances,
    recovered from Excel's autofit widths: captured to 192 points and at 383, 397 and 409 (Excel
    allows 409), the sizes between by the same rule (CAPTURING.md section 2 items 82, 88 and 95).
    Below 6 points Excel's autofit measures every face as Times New Roman, and so does
    :func:`autofit_width` (item 96). The sizes listed are those at which every glyph's width was
    captured.
    :func:`font_substitutes` lists names Excel for Mac measures as one of these. On Windows each
    listed family and style is measured in whole pixels at every ppem to 32 at 96 dpi: the sizes
    listed, 5 to 24, and the half sizes between, and 1 to 4.5 points, where Excel measures every
    family alike as it does to 7.5 (CAPTURING.md section 2 item 144, captured in four families
    below 5 points). Past 24 points it is measured at Excel's own font sizes, 26, 28, 36, 48 and 72,
    in some families at more, and these are listed too (item 171). At another size there the widths
    are an estimate by the face's own proportions (item 132), a pixel off in some glyphs; the seven
    families without such a glyph list every size to 72. So on Windows an answer is an estimate when
    ``font.size > 24`` and the size is not in ``measured_fonts()[font.name][font.style]``, for
    :func:`text_width`, :func:`autofit_width`, :func:`wrap_lines` and :func:`autofit_height` alike.
    Courier, as the capture machine draws it
    without a TrueType file, and MS Sans Serif, the face Excel draws for that name and Helv
    (item 98), are measured in their regular style only. Anything else raises
    ``LookupError``. A caller can test a workbook's fonts against this before choosing Excel
    mode. Text measurement and, on the Mac, :func:`text_insets` follow this list. Row heights
    and vertical placement (:func:`row_metrics`, :func:`vertical_metrics`) cover every listed
    family on both platforms; ink and rules cover fewer faces (each function says which).
    """
    p = check_platform(platform, "measured_fonts", windows=True)
    if p.name == "mac":
        return {
            family: dict.fromkeys(map(_public_style, _STYLES), _faces_mac.VERIFIED_SIZES[family])
            for family in _faces_mac.FACES
        }
    return {
        family: dict.fromkeys(
            map(_public_style, styles), tuple(s for s in range(5, 73) if measured_at(family, s))
        )
        for family, styles in _faces_windows.FACES.items()
    }


# past the width tables: the families whose advances are the rule's of item 132 (every captured
# one, except Aptos Narrow bold's middle dot from 60 points and Candara's dagger), so that every
# size to 72 points is Excel's; and those whose widths no rule gives, known at the captured sizes
# alone (item 171)
_BY_RULE = frozenset(
    {"Aptos Narrow", "Arial Black", "Calibri", "Candara", "Consolas", "Lucida Console", "Tahoma"}
)
_WITHOUT_RULE = frozenset({"Courier", "MS Sans Serif"})
WIDEST_PPEM = 96  # 72 points


def measured_at(name: str, size: float) -> bool:
    """Whether a Windows family's widths at a size are Excel's, not an estimate by rule."""
    ppem = _windows_ppem(size)
    if ppem <= _faces_windows.PPEMS[-1]:
        return True
    return ppem <= WIDEST_PPEM and (name in _BY_RULE or ppem in _wide_windows.PPEMS[name])


def has_widths(name: str, size: float) -> bool:
    """Whether a Windows family's widths at a size are Excel's or within a pixel or so a glyph."""
    return name not in _WITHOUT_RULE or measured_at(name, size)


def _public_style(style: str) -> str:
    """A measured table's style key as :attr:`Font.style` spells it."""
    return style.replace(" ", "_")


def font_substitutes(*, platform: str | Platform | None = None) -> dict[str, str]:
    """Font names Excel resolves by name to another face this package measures, and that face.

    The names drawn as one face in every style. MS Sans Serif on the Mac is known too, a face a
    style: Times New Roman in the regular style, Helvetica in bold and italic (its rows alone in
    italic, whose widths are not measured).

    Every function here that takes ``font=`` measures these names so (CAPTURING.md section 2
    item 97, autofit captures of eight names on both platforms): on the Mac Helv as Helvetica and
    Arial MT as Arial, in every style. Any other name the platform has no face for raises
    ``LookupError`` there; :func:`fallback_font` gives the face Excel draws for it.
    """
    p = check_platform(platform, "font_substitutes", windows=True)
    named = _substitutes.MAC if p.name == "mac" else _substitutes.WINDOWS
    families = _MAC_FAMILIES if p.name == "mac" else _WINDOWS_FAMILIES
    return {name: face for name, face in named.items() if face != name and face.lower() in families}


def fallback_font(font: FontSpec, *, platform: str | Platform | None = None) -> Font:
    """The font Excel draws for ``font``: the measured face, by name and then by Excel's rule.

    A measured face is itself, and a name Excel resolves by name is that face
    (:func:`font_substitutes`). Any other name is drawn by the rule Excel follows for a name it
    has no face for (CAPTURING.md section 2 item 97):

    - On the Mac by its style, whatever the family class: Times New Roman in the regular style,
      Helvetica in bold. Italic and bold italic draw Helvetica's advances with a wider overhang
      at some sizes, so they raise ``LookupError``. Geneva, which macOS has, is drawn as itself
      and raises, as Segoe UI does.
    - On Windows by ``Font.family``: 1 (Roman) Times New Roman, 3 (Modern) Courier New,
      0, 2, 4 and 5 Arial, in the font's own style. MS Sans Serif and Helv are drawn as MS Sans
      Serif, measured in its regular style only. A font without a family class, or with one
      above 5, is taken as 0, a choice of this package that no capture covers. Excel also
      reads the font's charset, which :class:`Font` does not carry: a symbol (2) or Shift-JIS
      (128) charset draws a face not measured here, where this rule gives Arial. A name the
      captures show drawn otherwise under one family value is drawn so: CG Times without a
      family class as Times New Roman.

    The result keeps the size, style, underline and family class. Pass it to any function that
    takes ``font=``.

    Raises:
        LookupError: Excel draws a face this package does not measure.
    """
    p = check_platform(platform, "fallback_font", windows=True)
    if isinstance(font, str):
        f = Font(font, 11.0)
    elif isinstance(font, Font):
        f = font
    else:
        f = Font(font[0], float(font[1]))
    key = f.name.lower()
    if p.name == "mac":
        families, named = _MAC_FAMILIES, _MAC_NAMED
        rule: str | None = _substitutes.MAC_FALLBACK[f._table_style]
    else:
        families, named = _WINDOWS_FAMILIES, _WINDOWS_NAMED
        family = f.family if f.family is not None and f.family <= 5 else 0
        rule = _substitutes.WINDOWS_BY_FAMILY.get((f.name, family))
        rule = rule or _substitutes.WINDOWS_FALLBACK[family]
    face = families.get(key) or named.get(key) or rule
    if face is None or face.lower() not in families:
        drawn = f"{f.name} {f._table_style}" if face is None else face
        msg = f"Excel for {p.name} draws {drawn!r} for {f.name!r}, a face not measured here"
        raise LookupError(msg)
    drawn_font = replace(f, name=families[face.lower()])
    if p.name == "windows" and drawn_font._table_style not in _faces_windows.FACES[drawn_font.name]:
        msg = (
            f"Excel for windows draws {drawn_font.name!r} {drawn_font._table_style}, "
            "not measured here"
        )
        raise LookupError(msg)
    return drawn_font


def column_budget(
    column_width: float, font: FontSpec | None = None, platform: Platform = _MAC
) -> float:
    """Device units available to a number or date in a column of ``column_width`` units."""
    return column_points(column_width, font, platform) - column_padding(_mdw(font, platform))


def column_points(
    column_width: float, font: FontSpec | None = None, platform: Platform = _MAC
) -> float:
    """A column's width in whole device units: points on the Mac, pixels on Windows.

    ``round(MDW * w + P)``, and below one unit ``round(w * (MDW + P))``, a half rounding up,
    ``P`` being
    :func:`column_padding` (CAPTURING.md section 2 items 28 and 48).
    """
    mdw = _mdw(font, platform)
    if column_width < 1:
        exact = column_width * (mdw + column_padding(mdw))
    else:
        exact = mdw * column_width + column_padding(mdw)
    # a half rounds up on both platforms: 12.5 points is 13 at Calibri 9 and width 1.5, 36.5
    # pixels 37 at a digit of 7 pixels and width 4.5 (CAPTURING.md section 2 items 66 and 67)
    return float(math.floor(exact + 0.5))


def _mdw(font: FontSpec | None, platform: Platform = _MAC) -> float:
    return _table(font, platform)[""]


def _units(points: float, mdw: float) -> float:
    """Dialog units of a column of ``points``, exact (Excel shows them to two decimals)."""
    pad = column_padding(mdw)
    if points < mdw + pad:
        return points / (mdw + pad)
    return (points - pad) / mdw


def file_points(
    file_width: float, font: FontSpec | None = None, platform: Platform = _MAC
) -> float:
    """Device units of a column whose ``<col width>`` is ``file_width``.

    ECMA-376 Part 1 section 18.3.1.13's pixel formula with the maximum digit width in points,
    the width first truncated to 1/256 as Excel stores it:
    ``trunc((256 * w + trunc(128 / MDW)) / 256 * MDW)`` (CAPTURING.md section 2 item 28).
    """
    mdw = _mdw(font, platform)
    w = math.trunc(file_width * 256) / 256
    return float(math.trunc((256 * w + math.trunc(128 / mdw)) / 256 * mdw))


def _file_width(device: float, mdw: float) -> float:
    """The ``<col width>`` Excel stores for a column ``device`` units wide (item 103).

    The width in digit widths, truncated to 1/256; ``file_points`` of it gives ``device`` back.
    Excel writes no ``<col>`` for a column at the default width.
    """
    return math.trunc(256 * device / mdw) / 256


@dataclass(frozen=True, slots=True)
class ColumnMetrics:
    """A column as Excel lays it out, in whole points on the Mac and whole pixels on Windows.

    Attributes:
        width: The width in Column Width dialog units, exact (Excel shows it to two decimals:
            8.43 becomes 8.5 at Calibri 11); pass it as ``column_width``, unless it is 0 (a
            column of no width, which ``column_width`` refuses with ``ValueError``).
        points: The column's width in points (53 for an openpyxl column without a width).
        budget: Points a number or date may take before it becomes a ``#`` run: ``points``
            less the column padding (5 points for a digit width up to 8, 7 for 9 to 12, 9 for
            13), and 0
            for a column narrower than that.
        left_inset: Where left-aligned text in the Normal font starts at zoom 100, from the
            cell's left boundary: the gridline there (one screen unit: a point on the Mac, a pixel
            on Windows) and ``ceil(digit_width / 4)`` screen units of clear space, as
            :func:`text_insets` gives it for that font.
        right_inset: Where right-aligned text ends, before the cell's right boundary: the clear
            space alone, ``ceil(digit_width / 4)`` screen units (the gridline there is the next
            cell's).
        digit_width: The maximum digit width of the Normal font: one column unit, one indent
            level.
        file_width: The ``<col width>`` Excel stores for this column when it saves the file:
            the width in digit widths, truncated to 1/256 (``trunc(256 * D / MDW) / 256``, ``D``
            and ``MDW`` in device units: points on the Mac, pixels on Windows), which
            :func:`file_column_metrics` reads back as this column (CAPTURING.md section 2 item
            103). Excel writes no ``<col>`` for a column at the default width; a ``<col>`` with
            this width there reads the same.

    The insets and the gridline between them make the column padding: a text in the Normal font
    fits the column when its width is at most ``points`` less the padding (CAPTURING.md section
    2 item 81). A cell in another font has its own insets (:func:`text_insets`).
    """

    width: float
    points: float
    budget: float
    left_inset: float
    right_inset: float
    digit_width: float
    file_width: float


def _metrics(device: float, font: FontSpec | None, platform: Platform = _MAC) -> ColumnMetrics:
    """The column ``device`` units wide, reported in points."""
    mdw = _mdw(font, platform)
    scale = platform.scale
    return ColumnMetrics(
        width=_units(device, mdw),
        points=device / scale,
        budget=max(device - column_padding(mdw), 0.0) / scale,
        left_inset=(1 + math.ceil(mdw / 4)) / scale,
        right_inset=math.ceil(mdw / 4) / scale,
        digit_width=mdw / scale,
        file_width=_file_width(device, mdw),
    )


def _normal_font_argument(normal_font: FontSpec | None, font: FontSpec | None) -> FontSpec | None:
    """The Normal font a column function was given, warning on the deprecated ``font``."""
    if font is None:
        return normal_font
    if normal_font is not None:
        msg = "pass normal_font or the deprecated font, not both"
        raise ValueError(msg)
    warnings.warn(
        "font is deprecated here and will be removed in 1.0: pass normal_font, the workbook's "
        "Normal font (in the format functions, font is the cell's font)",
        DeprecationWarning,
        stacklevel=3,
    )
    return font


def column_metrics(
    column_width: float,
    normal_font: FontSpec | None = None,
    *,
    font: FontSpec | None = None,
    platform: str | Platform | None = None,
) -> ColumnMetrics:
    """The column of ``column_width`` dialog units in the workbook's Normal font.

    Args:
        column_width: The width in Column Width dialog units.
        normal_font: The workbook's Normal font, whose digit width sets the column's units.
        font: Deprecated name of ``normal_font``, removed in 1.0.
        platform: Where the sheet is viewed: ``"mac"``, ``"windows"`` or a :class:`Platform`;
            ``None`` means the default, ``"windows"``. Excel for Windows is measured at 96 dpi;
            another resolution raises ``LookupError``. Results are in points on both.

    Raises:
        ValueError: ``column_width`` is not positive, or both font arguments were passed.
    """
    p = check_platform(platform, "column_metrics", windows=True)
    normal_font = _normal_font_argument(normal_font, font)
    if column_width <= 0:
        msg = f"column_width must be positive, not {column_width!r}"
        raise ValueError(msg)
    return _metrics(column_points(column_width, normal_font, p), normal_font, p)


def column_metrics_from_points(
    points: float, normal_font: FontSpec | None = None, *, platform: str | Platform | None = None
) -> ColumnMetrics:
    """The column ``points`` wide, in the workbook's Normal font.

    For a merged cell, pass the sum of its columns' ``points``: Excel formats it as one column of
    that width, with a single padding (CAPTURING.md section 2 item 40), and a hidden column counts
    as 0. The result's ``width`` is what ``column_width`` takes, unless it is 0.

    Raises:
        ValueError: ``points`` is negative.
    """
    p = check_platform(platform, "column_metrics_from_points", windows=True)
    if points < 0:
        msg = f"points must not be negative, not {points!r}"
        raise ValueError(msg)
    return _metrics(float(points) * p.scale, normal_font, p)


def file_column_metrics(
    file_width: float | None = None,
    *,
    base_col_width: float = 8,
    default_col_width: float | None = None,
    normal_font: FontSpec | None = None,
    font: FontSpec | None = None,
    platform: str | Platform | None = None,
) -> ColumnMetrics:
    """The column a file describes: ``<col width>``, or ``None`` for a column without one.

    A column without ``<col>`` takes ``<sheetFormatPr defaultColWidth>`` as a file width, and
    without that ``baseColWidth`` characters plus the padding: ``baseColWidth * MDW + P``
    points, ``P`` being ``2 * ceil(MDW / 4) + 1`` (5 for a digit width up to 8, 7 for 9 to 12, 9
    for 13);
    53 at Calibri 11 for the ``baseColWidth="8"`` openpyxl writes, which the dialog shows as 8
    (not 8.43). ``normal_font`` is the workbook's Normal font (CAPTURING.md section
    2 item 28); ``font`` is its deprecated name, removed in 1.0, and passing both raises
    ``ValueError``.
    """
    p = check_platform(platform, "file_column_metrics", windows=True)
    normal_font = _normal_font_argument(normal_font, font)
    if file_width is None:
        if default_col_width is None:
            mdw = _mdw(normal_font, p)
            # Windows rounds it up to a multiple of 8 pixels (default_column_step)
            device = base_col_width * mdw + column_padding(mdw)
            step = p.default_column_step
            if step > 1:
                device = float(math.ceil(device / step) * step)
            return _metrics(device, normal_font, p)
        file_width = default_col_width
    if file_width < 0:
        msg = f"file_width must not be negative, not {file_width!r}"
        raise ValueError(msg)
    return _metrics(file_points(file_width, normal_font, p), normal_font, p)


# --- the row model (CAPTURING.md section 2 items 44, 55 and 57) --------------------------------

# family (lower case) -> a: from 7.5 points a face's height (the row Excel fits to it alone, in
# any style) is floor(a * ceil(size) + 1.5); each slope is the middle of the window that every
# captured size from 7.5 to 72 allows (font_height.layout.tsv; from Aptos on,
# font_height_more.layout.tsv, CAPTURING.md section 2 item 91)
_SLOPE: dict[str, float] = {
    "calibri": 1.2689,
    "aptos narrow": 1.2815,
    "arial": 1.2122,
    "times new roman": 1.2162,
    "courier new": 1.3007,
    "georgia": 1.2190,
    "aptos": 1.2815,
    "arial narrow": 1.2122,
    "book antiqua": 1.282,
    "bookman old style": 1.2319,
    "calibri light": 1.2689,
    "cambria": 1.2223,
    "century gothic": 1.2203,
    "courier": 1.3007,
    "garamond": 1.2632,
    "helvetica": 1.2299,
    "lucida console": 1.211,
    "rockwell": 1.2285,
    "tahoma": 1.2068,
    "trebuchet ms": 1.2223,
    "verdana": 1.2098,
}
_DISPLAY = {
    "calibri": "Calibri",
    "aptos narrow": "Aptos Narrow",
    "arial": "Arial",
    "times new roman": "Times New Roman",
    "courier new": "Courier New",
    "georgia": "Georgia",
    "aptos": "Aptos",
    "arial narrow": "Arial Narrow",
    "book antiqua": "Book Antiqua",
    "bookman old style": "Bookman Old Style",
    "calibri light": "Calibri Light",
    "cambria": "Cambria",
    "century gothic": "Century Gothic",
    "courier": "Courier",
    "garamond": "Garamond",
    "helvetica": "Helvetica",
    "lucida console": "Lucida Console",
    "rockwell": "Rockwell",
    "tahoma": "Tahoma",
    "trebuchet ms": "Trebuchet MS",
    "verdana": "Verdana",
    "arial black": "Arial Black",
    "candara": "Candara",
    "comic sans ms": "Comic Sans MS",
    "consolas": "Consolas",
    "haettenschweiler": "Haettenschweiler",
    "impact": "Impact",
}
_SMALL = 7.5  # below this size the heights follow no slope: the captured ones, per half point
# 1 to 5.5 points alike in every face captured; 6, 6.5 and 7 per face
_SMALL_COMMON: dict[float, float] = {
    1: 4, 1.5: 7, 2: 7, 2.5: 7, 3: 7, 3.5: 8, 4: 8, 4.5: 9, 5: 9, 5.5: 10,
}  # fmt: skip
_SMALL_HEIGHT: dict[str, dict[float, float]] = {
    "calibri": {6: 9, 6.5: 10, 7: 10},
    "aptos narrow": {6: 9, 6.5: 10, 7: 10},
    "arial": {6: 10, 6.5: 11, 7: 11},
    "times new roman": {6: 10, 6.5: 10, 7: 10},
    "courier new": {6: 9, 6.5: 10, 7: 10},
    "georgia": {6: 10, 6.5: 10, 7: 10},
    "aptos": {6: 9, 6.5: 10, 7: 10},
    "arial narrow": {6: 10, 6.5: 11, 7: 11},
    "book antiqua": {6: 9, 6.5: 10, 7: 10},
    "bookman old style": {6: 10, 6.5: 10, 7: 10},
    "calibri light": {6: 9, 6.5: 10, 7: 10},
    "cambria": {6: 10, 6.5: 10, 7: 10},
    "century gothic": {6: 10, 6.5: 10, 7: 10},
    "courier": {6: 9, 6.5: 10, 7: 10},
    "garamond": {6: 9, 6.5: 10, 7: 10},
    "helvetica": {6: 10, 6.5: 10, 7: 10},
    "lucida console": {6: 10, 6.5: 11, 7: 11},
    "rockwell": {6: 10, 6.5: 10, 7: 10},
    "tahoma": {6: 10, 6.5: 11, 7: 11},
    "trebuchet ms": {6: 10, 6.5: 10, 7: 10},
    "verdana": {6: 10, 6.5: 11, 7: 11},
}
_LARGEST = 72.0  # the largest size captured


def _font_height(key: str, size: float) -> float:
    """The face's height: the row Excel fits to it alone."""
    if key in SPLIT:  # captured at every half size (CAPTURING.md section 2 item 92)
        return SPLIT[key][math.ceil(size * 2) / 2][0]
    if size < _SMALL:
        half = math.ceil(size * 2) / 2
        return float(_SMALL_HEIGHT[key].get(half, _SMALL_COMMON.get(half, 0.0)))
    return float(math.floor(_SLOPE[key] * math.ceil(size) + 1.5))


# family (lower case) -> post.underlineThickness / unitsPerEm. An accounting underline adds its
# line's thickness and its double's gap to the row and to each wrapped line (CAPTURING.md section
# 2 items 58 and 63): the thickness max(1, floor(size * this)), the gap two thicknesses, except
# where the drawn double is wider (Times New Roman from 37 to 40 points, Courier New always)
_ACCOUNTING_THICKNESS: dict[str, float] = {
    "calibri": 134 / 2048,
    "aptos narrow": 50 / 2048,
    "arial": 150 / 2048,
    "times new roman": 100 / 2048,
    "georgia": 101 / 2048,
    "helvetica": 101 / 2048,
}
# Arial's double accounting lines, as drawn, are 1 point thick up to 35 points, then 2, then 3
# from 55 (thinner than its single underline's; CAPTURING.md section 2 item 62)
_ARIAL_DOUBLE_LINE = ((55, 3), (36, 2), (0, 1))


def _accounting(key: str, size: float, underline: str | None, style: str = "regular") -> float:
    """Points an accounting underline adds to each line of the face; LookupError if not known."""
    if underline not in ("single_accounting", "double_accounting"):
        return 0.0
    whole = math.ceil(size)
    known = (key in _ACCOUNTING_THICKNESS or key == "courier new") and 6 <= whole <= _LARGEST
    if not known:
        msg = f"no accounting underline rows for {_DISPLAY[key]} {size:g}"
        raise LookupError(msg)
    steps = ACCOUNTING_STYLES.get((key, style, underline))
    if steps is not None:  # captured at every size (item 143)
        return float(next(points for start, points in reversed(steps) if whole >= start))
    if key == "courier new":
        return max(1, math.floor(whole * 84 / 2048)) + COURIER_GAP[whole]
    line = max(1, math.floor(whole * _ACCOUNTING_THICKNESS[key]))
    if key == "arial" and underline == "double_accounting":
        line = next(t for start, t in _ARIAL_DOUBLE_LINE if whole >= start)
    wide = key == "times new roman" and _TIMES_WIDE_GAP[0] <= whole <= _TIMES_WIDE_GAP[1]
    return float(line + (3 if wide else 2) * line)


def _ascent(key: str, size: float) -> float:
    """The face's ascent, in points.

    ``ceil(size) + 1`` from 7.5 points, captured per size for the split faces; below 7.5 points
    the height less a descent of at most 2 (CAPTURING.md section 2 item 92).
    """
    if key in SPLIT:
        return SPLIT[key][math.ceil(size * 2) / 2][1]
    ascent = math.ceil(size) + 1.0
    if size < _SMALL:
        height = _font_height(key, size)
        return height - min(height - ascent, 2.0)
    return ascent


def _bottom(key: str, size: float) -> float:
    """B, the face's descent: its height less its ascent."""
    return _font_height(key, size) - _ascent(key, size)


@dataclass(frozen=True, slots=True)
class RowMetrics:
    """A row as Excel fits it when it opens a file, in points.

    Whole points on the Mac, whole pixels on Windows (0.75 points at 96 dpi).

    Attributes:
        height: The row's height: what Excel gives a row without a stored height (no ``ht``)
            holding the fonts and wrapped text given.
        font_height: The Normal font's height: a row in the Normal font alone, and the sheet's
            standard height.
        line_height: What each wrapped line in the Normal font takes: on the Mac
            ``font_height`` plus 1, so one wrapped line is a point taller than the row without
            it; on Windows ``font_height``.
        accounting_height: What the accounting underlines of the row's fonts add to
            ``height``: the difference from the same row without them (0 without one).
        file_descent: The ``x14ac:dyDescent`` Excel stores on the row's ``<row>`` when it saves
            the file, for a program that writes the row as Excel does: the row's largest part
            below the baseline, the Normal font's included, in twentieths of a device unit. On
            Windows a face's descent D in pixels, ``D / 20`` (Calibri 11 0.25, Calibri 24 0.5);
            on the Mac a face's height less its ascent, in points, plus the point below them,
            ``(D + 1) / 20`` (Aptos Narrow 12 0.2, Calibri 24 0.35), an accounting underline
            adding its part to its font's. A wrapped cell's font counts as one line of it: the
            number of lines does not change the value, nor does a stored height. The Normal font
            alone gives the sheet's own value (``<sheetFormatPr x14ac:dyDescent>``). Excel for
            Mac stores no ``x14ac:dyDescent`` at all, on any row or on the sheet, in a workbook
            whose cells use a font below 6 points: a program writing for the Mac checks the
            sizes of the fonts its cells use and writes none when one is below 6 (a font listed
            in the file but used by no cell was not captured). Excel for Windows stores it in
            every workbook. CAPTURING.md section 2 item 107: every captured row the row model
            measures, 2,523 on the Mac (ten faces from 6 to 72 points, half sizes, bold, italic
            and every underline style) and 2,992 on Windows.
    """

    height: float
    font_height: float
    line_height: float
    accounting_height: float = 0.0
    file_descent: float = 0.0


def _row_face(font: FontSpec | None) -> tuple[str, float]:
    """(family key, size) of a face the row model has measured; LookupError otherwise.

    A name Excel for Mac draws as another face (:func:`drawn_face`) has that face's rows (item 141).
    """
    if font is None:
        f = DEFAULT_FONT
    elif isinstance(font, str):
        f = Font(font, 11.0)
    elif isinstance(font, Font):
        f = font
    else:
        f = Font(font[0], float(font[1]))
    key = (drawn_face(f.name, f._table_style, _MAC) or f.name).lower()
    if key not in _SLOPE and key not in SPLIT:
        measured = ", ".join(_DISPLAY.values())
        msg = f"no row heights for font {f.name!r}; measured: {measured}"
        raise LookupError(msg)
    if not 1.0 <= f.size <= _LARGEST:
        msg = f"no row heights for {_DISPLAY[key]} {f.size:g}; measured sizes: 1 to 72"
        raise LookupError(msg)
    return key, float(f.size)


def _windows_key(font: FontSpec | None) -> tuple[str, Font]:
    """(family key, font) of a font on Windows, for its lines and insets.

    Matched by name ignoring case; a name Excel for Windows resolves by name (Helv) is that face.
    Not the Mac's substitutes: Windows draws MS Sans Serif, not Times New Roman.
    """
    if font is None:
        f = DEFAULT_FONT
    elif isinstance(font, str):
        f = Font(font, 11.0)
    elif isinstance(font, Font):
        f = font
    else:
        f = Font(font[0], float(font[1]))
    key = (drawn_face(f.name, f._table_style, Platform.WINDOWS) or f.name).lower()
    if not 1.0 <= f.size <= _LARGEST:
        name = _WINDOWS_FAMILIES.get(key, f.name)
        msg = f"no metrics for {name} {f.size:g} on Windows; covered sizes: 1 to 72"
        raise LookupError(msg)
    return key, f


def row_metrics(
    normal_font: FontSpec | None = None,
    *,
    cell_fonts: Iterable[FontSpec] = (),
    wrapped: Iterable[tuple[FontSpec | None, int]] = (),
    platform: str | Platform | None = None,
    thick_top: bool = False,
    thick_bottom: bool = False,
    row_font: FontSpec | None = None,
) -> RowMetrics:
    """The height Excel gives a row without a stored height, in the workbook's Normal font.

    A row holds its fonts' largest ascent and largest descent, rounded up: the Normal font and every
    cell's font in the row, an empty cell styled with a font included. Faces of one family split
    their heights alike, so the row is as tall as its tallest font; Arial's descent is smaller, so
    Arial 11 (14 points) beside Calibri 10 (14 points) makes a row of 15. Wrapped text of ``lines``
    lines in a face takes ``lines * (height + 1)`` points of that face, plus, when the Normal font
    or another cell's font in the row has a larger line inset, the difference of the insets
    (CAPTURING.md section 2 items 44, 55 and 57). A face's height is ``floor(a * ceil(size) +
    1.5)`` from 7.5 points, ``a`` its slope, and captured below that; its ascent is ``ceil(size) +
    1`` from 7.5 points, and below that its height less a descent of at most 2 points (the
    smaller of 2 and ``height - ceil(size) - 1``; rows cannot tell a descent of 2 from a smaller
    one, item 92); its descent and line inset follow. Bold and italic change nothing.
    Measured on the Mac, from 1 to 72 points: Calibri, Aptos Narrow, Arial, Times New Roman,
    Courier New, Georgia, Aptos, Arial Narrow, Book Antiqua, Bookman Old Style, Calibri Light,
    Cambria, Century Gothic, Courier, Garamond, Helvetica, Lucida Console, Rockwell, Tahoma,
    Trebuchet MS and Verdana (CAPTURING.md section 2 items 57 and 91); and Arial Black, Candara,
    Comic Sans MS, Consolas, Haettenschweiler and Impact, which follow no one slope, by a height
    and an ascent captured at every half size (item 92, the regular style). MS Sans Serif takes
    Times New Roman's rows. A face's name matches ignoring case. Any other face or size raises
    ``LookupError``.

    An accounting underline (``Font.underline``) adds its line's thickness and its double's gap
    to the row and to each wrapped line, at the whole size ``ceil(size)`` from 6 to 72 points
    (CAPTURING.md section 2 items 58, 61 and 63): mostly three thicknesses, a thickness being
    ``max(1, floor(size * underlineThickness / em))`` and Arial's double accounting taking its
    thinner double lines; 4 points in Times New Roman from 36.5 to 40, where its double is three
    thicknesses wide; in Courier New its captured gap and its thickness.

    Several cells with wrapped text in one row are each computed this way and the row takes the
    tallest; that combination has not been captured.

    Args:
        normal_font: The workbook's Normal font.
        cell_fonts: The fonts of the row's cells that are not the Normal font and do not wrap.
        wrapped: One ``(font, lines)`` per cell with wrapped text: its font (``None`` for the
            Normal font) and its number of lines, as the caller broke them.
        platform: Where the sheet is viewed: ``"mac"``, ``"windows"`` or a :class:`Platform`;
            ``None`` means the default, ``"windows"``. Excel for Windows is measured at 96 dpi in
            every face :func:`measured_fonts` lists for it and in MS Sans Serif and Courier as
            the capture machine draws them, four styles each, at every ppem from 1 to 96: every
            size from 1 to 72 points, half sizes included (a size takes its ppem's height,
            CAPTURING.md section 2 items 86, 89 and 91), accounting underlines in the faces
            :func:`rule_metrics` measures there (item 135); anything
            else raises ``LookupError`` there. The height is the model's: Excel stops a fitted
            row at 409.5 points, which the caller applies.
        thick_top: The row is marked ``thickTop`` in the file: one device unit (a point on the
            Mac, a pixel on Windows) is added to ``height``.
        thick_bottom: The row is marked ``thickBot``: one device unit more, which
            ``file_descent`` takes too (0.05 more; a ``thickTop`` mark adds none: CAPTURING.md
            section 2 item 118). Excel fits a row so marked one unit taller per mark, whatever
            its fonts and wrapped lines (CAPTURING.md section 2 item 114). Excel marks a row
            from its borders: a thick or double edge marks both rows beside it (a bottom edge
            its row ``thickBot`` and the row below ``thickTop``; a top edge its row ``thickTop``
            and the row above ``thickBot``), a medium edge only the row above it (``thickBot``),
            a thin one neither. On opening a file Excel fits by the marks it stores, not by the
            borders.
        row_font: The font of the row's own style, for a row that has one (``<row s>`` with
            ``customFormat``): its cells without a record take it, so it counts in the Normal
            font's place and the row can be lower than the sheet's default row (CAPTURING.md
            section 2 item 117). ``None``: the row has no style of its own. A wrapped cell
            given as ``(None, lines)`` is still in the Normal font.

    Raises:
        LookupError: A font or size the row model has not measured.
        ValueError: A number of lines below 1.
    """
    p = check_platform(platform, "row_metrics", windows=True)
    if row_font is not None:
        normal = DEFAULT_FONT if normal_font is None else normal_font
        wrapped = [(normal if f is None else f, n) for f, n in wrapped]
        normal_font = row_font
    if p.name == "windows":
        row = _windows_row(normal_font, cell_fonts, wrapped, p)
    else:
        cell_fonts, wrapped = list(cell_fonts), list(wrapped)
        mac = _mac_row(normal_font, cell_fonts, wrapped, accounting=True)
        plain = _mac_row(normal_font, cell_fonts, wrapped, accounting=False)
        row = replace(mac, accounting_height=mac.height - plain.height)
    if thick_top or thick_bottom:
        row = replace(row, height=row.height + (thick_top + thick_bottom) / p.scale)
    if thick_bottom:  # its unit is stored below the baseline too, a twentieth of it
        row = replace(row, file_descent=round(row.file_descent + 0.05, 2))
    return row


def _mac_row(
    normal_font: FontSpec | None,
    cell_fonts: list[FontSpec],
    wrapped: list[tuple[FontSpec | None, int]],
    *,
    accounting: bool,
) -> RowMetrics:
    """Excel for Mac's row; ``accounting`` False leaves accounting underlines out."""
    normal = _row_face(normal_font)
    font_height = _font_height(*normal)

    def line(font: FontSpec | None, face: tuple[str, float]) -> float:
        if not accounting or not isinstance(font, Font) or font.underline is None:
            return 0.0
        return _accounting(*face, font.underline, font._table_style)

    # a row holds its fonts' largest ascent (_ascent) and largest descent B; the largest line
    # inset (B - 2) of its unwrapped fonts lifts wrapped text in a face with a smaller one
    ascent = _ascent(*normal)
    own = line(normal_font, normal)
    descent = _bottom(*normal) + own
    # the part below the baseline Excel stores, in points: height less ascent, plus one
    below = _font_height(*normal) - ascent + 1.0 + own
    top_inset = _bottom(*normal) - 2.0
    for font in cell_fonts:
        key, size = _row_face(font)
        ascent = max(ascent, _ascent(key, size))
        extra = line(font, (key, size))
        descent = max(descent, _bottom(key, size) + extra)
        below = max(below, _font_height(key, size) - _ascent(key, size) + 1.0 + extra)
        top_inset = max(top_inset, _bottom(key, size) - 2.0)
    wraps = []
    for wrap_font, lines in wrapped:
        if lines < 1:
            msg = f"wrapped text has at least one line, not {lines!r}"
            raise ValueError(msg)
        key, size = normal if wrap_font is None else _row_face(wrap_font)
        extra = line(normal_font if wrap_font is None else wrap_font, (key, size))
        wraps.append((key, size, lines, extra))
        # the wrapped cell's font is in the row too: one line of Aptos Narrow 9 under Arial 11
        # makes the row 15 points, as the two faces unwrapped do
        ascent = max(ascent, _ascent(key, size))
        descent = max(descent, _bottom(key, size) + extra)
        below = max(below, _font_height(key, size) - _ascent(key, size) + 1.0 + extra)
    height = ascent + descent
    for key, size, lines, extra in wraps:
        # an accounting underline adds its points to every wrapped line
        inset = max(0.0, top_inset - (_bottom(key, size) - 2.0))
        height = max(height, lines * (_font_height(key, size) + 1.0 + extra) + inset)
    return RowMetrics(
        height=height,
        font_height=font_height,
        line_height=font_height + 1.0,
        file_descent=round(below / 20, 2),
    )


def _windows_row_font(font: FontSpec) -> Font:
    """The font a row on Windows is in: the face Excel draws for its name (item 141)."""
    if isinstance(font, str):
        font = Font(font, 11.0)
    elif not isinstance(font, Font):
        font = Font(font[0], float(font[1]))
    name = drawn_face(font.name, font._table_style, Platform.WINDOWS) or font.name
    return Font(name, float(font.size), font.bold, font.italic, font.underline)


def _windows_face(font: FontSpec | None) -> tuple[int, int]:
    """(H, D) in pixels of a face Excel for Windows' rows were captured in; LookupError else."""
    f = DEFAULT_FONT if font is None else _windows_row_font(font)
    by_ppem = _windows_rows_by_ppem(f.name.lower(), f._table_style)
    found = by_ppem.get(_windows_ppem(f.size))
    if found is None:
        if not by_ppem:
            measured = ", ".join(_WINDOWS_FAMILIES.get(k, k) for k in WINDOWS_ROWS)
            msg = f"no row heights for Excel for Windows for font {f.name!r}; measured: {measured}"
        else:
            sizes = list(WINDOWS_ROWS[f.name.lower()][f._table_style])
            msg = (
                f"no row heights for Excel for Windows for {f.name} {f.size:g}; measured: "
                f"{min(sizes):g} to {max(sizes):g} points"
            )
        raise LookupError(msg)
    return found


@cache
def _windows_rows_by_ppem(family: str, style: str) -> dict[int, tuple[int, int]]:
    """A Windows row face's (H, D) per ppem.

    Every size drawn at one ppem has the same pair (CAPTURING.md section 2 items 86 and 89).
    """
    return {
        _windows_ppem(size): hd for size, hd in WINDOWS_ROWS.get(family, {}).get(style, {}).items()
    }


# from this ppem Courier New's single underline is drawn on its double's first line (item 137)
_COURIER_HANGS = 16


def _courier_gap(p: int) -> int:
    """The pixels from Courier New's first double underline to its second on Windows at ppem ``p``.

    The second is at the font's underline position. No formula was found: the ppems the gap grows
    at are captured (CAPTURING.md section 2 item 137).
    """
    return 2 + bisect.bisect_right(WINDOWS_COURIER_GAP_STEPS, p)


def windows_accounting(font: FontSpec | None, platform: Platform) -> float:
    """The points an accounting underline adds to each line of a row on Windows.

    Its line's thickness and the gap of a double's lines, two thicknesses in every face but
    Courier New (CAPTURING.md section 2 items 135 and 137). LookupError for a face whose lines are
    not measured there.
    """
    underline = font.underline if isinstance(font, Font) else None
    if underline not in ("single_accounting", "double_accounting"):
        return 0.0
    lines = rule_metrics(font, platform=platform)
    if underline == "double_accounting":
        return lines.double_thickness + lines.double_gap
    gap = 2 * lines.underline_thickness
    if _windows_key(font)[0] == "courier new":
        gap = _courier_gap(_windows_ppem(font.size)) * _PX  # type: ignore[union-attr]
    return lines.underline_thickness + gap


def _windows_pixels(cells: list[tuple[tuple[int, int], int]]) -> int:
    """``max(lines * H - D) + max D`` over ``((H, D), lines)`` cells."""
    return max(lines * h - d for (h, d), lines in cells) + max(d for (_, d), _ in cells)


def _windows_row(
    normal_font: FontSpec | None,
    cell_fonts: Iterable[FontSpec],
    wrapped: Iterable[tuple[FontSpec | None, int]],
    platform: Platform,
) -> RowMetrics:
    """Excel for Windows' row: ``max(lines * H - D) + max D`` pixels over its cells.

    The Normal font is a one-line cell among them; H and D per face (CAPTURING.md section 2
    item 69), each with three of an accounting underline's lines added (item 135).
    """
    accounting = False

    def face(font: FontSpec | None) -> tuple[int, int]:
        nonlocal accounting
        h, d = _windows_face(font)
        extra = 0
        if isinstance(font, Font) and font.underline is not None:
            extra = round(windows_accounting(font, platform) * platform.scale)
            accounting = accounting or extra > 0
        return h + extra, d + extra

    cell_fonts, wrapped = list(cell_fonts), list(wrapped)
    normal = face(normal_font)
    plain = _windows_face(normal_font) if accounting else normal
    cells = [(normal, 1), *((face(f), 1) for f in cell_fonts)]
    for font, lines in wrapped:
        if lines < 1:
            msg = f"wrapped text has at least one line, not {lines!r}"
            raise ValueError(msg)
        cells.append((normal if font is None else face(font), lines))
    pixels = _windows_pixels(cells)
    without = pixels
    if accounting:
        without = _windows_pixels(
            [(plain, 1), *((_windows_face(f), 1) for f in cell_fonts)]
            + [(plain if f is None else _windows_face(f), n) for f, n in wrapped]
        )
    scale = platform.scale
    font_height = plain[0] / scale
    return RowMetrics(
        height=pixels / scale,
        accounting_height=(pixels - without) / scale,
        font_height=font_height,
        line_height=font_height,
        file_descent=round(max(d for (_, d), _ in cells) / 20, 2),
    )


# --- vertical placement (CAPTURING.md section 2 item 47) ----------------------------------------

# family (lower case) -> size -> (cap height, descender): the ink of "H" above the baseline and of
# "g" below it, as Excel draws them at zoom 100 on a 2x display (half points)
_INK: dict[str, dict[int, tuple[float, float]]] = {
    "calibri": {
        9: (6.0, 1.5), 10: (6.5, 2.0), 11: (7.0, 2.0), 12: (8.0, 2.0), 13: (8.5, 2.5),
        14: (9.0, 2.5), 15: (9.5, 2.5), 16: (10.5, 3.0), 17: (11.0, 3.0), 18: (11.5, 3.0),
        20: (13.0, 3.5), 22: (14.0, 4.0), 24: (15.5, 4.5),
    },
    "aptos narrow": {
        9: (6.0, 1.5), 10: (6.5, 2.0), 11: (7.5, 2.0), 12: (8.0, 2.0), 13: (8.5, 2.5),
        14: (9.5, 2.5), 15: (10.0, 3.0), 16: (10.5, 3.0), 17: (11.5, 3.0), 18: (12.0, 3.5),
        20: (13.5, 3.5), 22: (14.5, 4.0), 24: (16.0, 4.5),
    },
    "arial": {
        9: (6.5, 2.0), 10: (7.5, 2.0), 11: (8.0, 2.5), 12: (9.0, 2.5), 14: (10.0, 3.0),
        16: (11.5, 3.0), 18: (13.0, 4.0), 20: (14.5, 4.0), 24: (17.5, 5.0),
    },
    "times new roman": {
        9: (6.0, 2.0), 10: (7.0, 2.0), 11: (7.5, 2.5), 12: (8.0, 2.5), 14: (9.5, 3.0),
        16: (11.0, 3.0), 18: (12.0, 4.0), 20: (13.5, 4.0), 24: (16.0, 5.0),
    },
    "courier new": {
        9: (5.5, 1.5), 10: (6.0, 2.0), 11: (6.5, 2.0), 12: (7.0, 2.5), 14: (8.0, 2.5),
        16: (9.5, 3.0), 18: (10.5, 3.5), 20: (11.5, 4.0), 24: (14.0, 4.5),
    },
    "georgia": {
        9: (6.5, 2.0), 10: (7.0, 2.0), 11: (8.0, 2.5), 12: (8.5, 2.5), 14: (10.0, 3.0),
        16: (11.5, 3.5), 18: (12.5, 4.0), 20: (14.0, 4.0), 24: (17.0, 5.0),
    },
}  # fmt: skip


@dataclass(frozen=True, init=False)
class VerticalMetrics:
    """Where Excel draws a face's text in a cell, in sheet points (whole pixels on Windows).

    Every field is a distance Excel's screen shows, not a split of one by convention: the top
    inset and the ascent are seen only as their sum, ``baseline_from_top``, and the descent and
    the bottom inset as ``baseline_from_bottom``.

    Attributes:
        baseline_from_top: The baseline's distance below the row's top for top-aligned text: on
            the Mac the face's size in points plus 1; on Windows ``H - D + 1`` pixels, the face's
            height and descent of :func:`row_metrics`. A row's top is the top of the gridline
            above it, which the row's own fill covers.
        baseline_from_bottom: The baseline's distance above the row's bottom for bottom-aligned
            text (Excel's default). It is at least the Normal font's own, and includes that
            when :func:`vertical_metrics` is given ``normal_font``: on the Mac Calibri 9 and Arial
            9 to 11 have 2 points of their own and sit 3 up in a Calibri 11 or Aptos Narrow 11
            workbook, 2 in an Arial 10 one; on Windows it is ``max(D, D') - 1`` pixels, ``D'``
            the Normal font's descent. Centered text sits midway between the two placements, to
            half a point on the Mac; on Windows ``floor((R - H) / 2)`` pixels below top-aligned
            text, in a row of ``R`` pixels.
        font_height: The height of a row in this face alone (no stored height).
        line_height: What each wrapped line in this face adds to a row: on the Mac
            ``font_height`` plus 1, on Windows ``font_height`` (Calibri 11: 15 and 15 points).
        line_pitch: The distance between the baselines of wrapped lines: ``font_height``; the
            last line is placed as bottom-aligned text is.
        line_inset: The face's line inset, the ``p`` of the row model; on Windows ``D - 1``
            pixels. Wrapped text in this face, in a row whose Normal font or other cell fonts
            have a larger ``line_inset``, takes that difference more height (``row_metrics``)
            and sits that much higher, the extra lying below its last line.
        layout_line_pitch: With ``layout="drawing"``, the distance between a text box's lines at
            single spacing, unrounded, as zoom 400 and 200 show it; ``None`` for cells.
        layout_baseline_from_top: With ``layout="drawing"``, the first line's baseline below the
            box's top inset edge, unrounded, as zoom 400 and 200 show it; ``None`` for cells.
        layout_ascent: With ``layout="drawing"``, the face's ascent at its size, unrounded: the
            height Excel lays out above a line's baseline in drawings, the font
            file's typographic ascender where it asks for those (``USE_TYPO_METRICS``: Aptos,
            Aptos Narrow), else its Windows ascent (``usWinAscent``); ``None`` for cells.
        layout_descent: With ``layout="drawing"``, the face's descent at its size, unrounded,
            from the same numbers as ``layout_ascent``; ``None`` for cells.
        layout_line_gap: With ``layout="drawing"``, the face's line gap at its size, unrounded:
            ``layout_line_pitch`` less ascent and descent, 0 in most faces (Arial: 67 units of
            2,048; Times New Roman: 0 on the Mac, 87 on Windows, whose file differs); ``None``
            for cells. A text box places the gap above each line: its first baseline at zoom
            100 is the ascent and the gap below the top.

    With ``layout="drawing"`` (text in a shape or text box) only the layout values are given:
    ``baseline_from_top``, ``baseline_from_bottom`` and ``line_pitch`` are ``None``, because at
    zoom 100 Excel places each line on the screen's grid by itself, so the gaps vary down a box
    and with where the box lies (:func:`drawing_baselines` gives the places). ``font_height`` and
    ``line_height`` are what a line adds to a box Excel fits to its text, the layout pitch times
    1.0097 (a fitted box is stored that much larger than its text), and ``line_inset`` is 0.

    The ink of the text, which is measured rather than given by a rule, is
    :func:`ink_metrics`'s; ``cap_height`` and ``descender`` here are deprecated and forward to it.
    """

    # Slots, with one that is not a field: the font the deprecated ink properties read, set by
    # vertical_metrics after construction (not in __init__, fields(), asdict(), repr or
    # equality). A VerticalMetrics made otherwise, directly or by dataclasses.replace, has none.
    __slots__ = (
        "_font",
        "baseline_from_bottom",
        "baseline_from_top",
        "font_height",
        "layout_ascent",
        "layout_baseline_from_top",
        "layout_descent",
        "layout_line_gap",
        "layout_line_pitch",
        "line_height",
        "line_inset",
        "line_pitch",
    )  # fmt: skip

    baseline_from_top: float | None
    baseline_from_bottom: float | None
    font_height: float
    line_height: float
    line_pitch: float | None
    line_inset: float
    layout_line_pitch: float | None
    layout_baseline_from_top: float | None
    layout_ascent: float | None
    layout_descent: float | None
    layout_line_gap: float | None

    def __init__(
        self,
        baseline_from_top: float | None,
        baseline_from_bottom: float | None,
        font_height: float,
        line_height: float,
        line_pitch: float | None,
        line_inset: float,
        layout_line_pitch: float | None = None,
        layout_baseline_from_top: float | None = None,
        layout_ascent: float | None = None,
        layout_descent: float | None = None,
        layout_line_gap: float | None = None,
    ) -> None:
        # written out so that the layout fields can default to None beside the slots
        for name, value in (
            ("baseline_from_top", baseline_from_top),
            ("baseline_from_bottom", baseline_from_bottom),
            ("font_height", font_height),
            ("line_height", line_height),
            ("line_pitch", line_pitch),
            ("line_inset", line_inset),
            ("layout_line_pitch", layout_line_pitch),
            ("layout_baseline_from_top", layout_baseline_from_top),
            ("layout_ascent", layout_ascent),
            ("layout_descent", layout_descent),
            ("layout_line_gap", layout_line_gap),
        ):
            object.__setattr__(self, name, value)

    def __getstate__(self) -> dict[str, object]:
        return {name: getattr(self, name) for name in self.__slots__ if hasattr(self, name)}

    def __setstate__(self, state: dict[str, object]) -> None:
        for name, value in state.items():
            object.__setattr__(self, name, value)

    @property
    def cap_height(self) -> float:
        """Deprecated (removed in 1.0); use ``ink_metrics(font).cap_height``."""
        return self._ink("cap_height").cap_height

    @property
    def descender(self) -> float:
        """Deprecated (removed in 1.0); use ``ink_metrics(font).descender``."""
        return self._ink("descender").descender

    def _ink(self, name: str) -> InkMetrics:
        warnings.warn(
            f"VerticalMetrics.{name} is deprecated and will be removed in 1.0: use "
            f"ink_metrics(font).{name}",
            DeprecationWarning,
            stacklevel=3,
        )
        font = getattr(self, "_font", None)
        if font is None:
            msg = (
                f"this VerticalMetrics does not know its font, so it has no {name}: use "
                f"ink_metrics(font).{name}"
            )
            raise LookupError(msg)
        return ink_metrics(font, platform=_MAC)  # only the Mac's vertical_metrics knows its font


@dataclass(frozen=True, slots=True)
class InkMetrics:
    """The ink Excel draws for a face at zoom 100, in sheet points.

    To half a point on the Mac's 2x display, to a pixel (0.75 points) on Windows at 96 dpi.

    Attributes:
        cap_height: The ink of "H" above the baseline.
        descender: The ink of "g" below the baseline. On the Mac, Arial 11 and 16, Times New
            Roman 11, 16 and 20 and Georgia 11 and 20 draw it half a point longer or shorter by
            where the baseline falls on the display's pixels.
    """

    cap_height: float
    descender: float


def ink_metrics(
    font: FontSpec | None = None, *, platform: str | Platform | None = None
) -> InkMetrics:
    """The measured ink of ``font``'s "H" and "g" (CAPTURING.md section 2 items 47, 55 and 59).

    Measured: Calibri, Aptos Narrow, Arial, Times New Roman, Courier New and Georgia at 9, 10, 11,
    12, 14, 16, 18, 20 and 24 points, and Calibri and Aptos Narrow at 13, 15, 17 and 22, in every
    style alike (styles captured for the first three). Times New Roman, Courier New and Georgia,
    and the sizes 13, 15, 17 and 22, come from item 59; the rest from items 47 and 55.

    With ``platform="windows"`` (96 dpi, item 74): Calibri, Aptos Narrow and Arial at 9, 10, 11,
    12, 14, 16, 18, 20 and 24 points, and bold, italic and bold italic at 11, 12 and 20, each
    style as measured, in whole pixels; ink is measured from window pictures, so other faces and
    sizes raise there although :func:`row_metrics` and :func:`vertical_metrics` cover them.

    Raises:
        LookupError: A face or size not measured.
    """
    _platform = check_platform(platform, "ink_metrics", windows=True)
    if _platform.name == "windows":
        return _windows_ink(font)
    key, size = _row_face(font)
    ink = _INK.get(key, {}).get(int(size)) if size == int(size) else None
    if ink is None:
        *rest, last = (_DISPLAY[k] for k in _INK)
        faces = f"{', '.join(rest)} and {last}"
        msg = (
            f"no ink measured for {_DISPLAY[key]} {size:g}; measured: {faces} at 9, 10, 11, 12, "
            "14, 16, 18, 20 and 24, and Calibri and Aptos Narrow at 13, 15, 17 and 22"
        )
        raise LookupError(msg)
    return InkMetrics(cap_height=ink[0], descender=ink[1])


def _windows_ink(font: FontSpec | None) -> InkMetrics:
    f = DEFAULT_FONT if font is None else resolve_font(font, Platform.WINDOWS)
    ink = WINDOWS_INK.get((_DISPLAY.get(f.name.lower(), f.name), f._table_style, int(f.size)))
    if ink is None or f.size != int(f.size):
        msg = (
            f"no ink measured on Excel for Windows for {f.name} {f.size:g} {f._table_style}; "
            "measured: "
            "Calibri, Aptos Narrow and Arial at 9, 10, 11, 12, 14, 16, 18, 20 and 24, and bold, "
            "italic and bold italic at 11, 12 and 20"
        )
        raise LookupError(msg)
    return InkMetrics(cap_height=ink[0] * _PX, descender=ink[1] * _PX)


_PX = 0.75  # points a device pixel at 96 dpi and zoom 100


def _windows_vertical(font: FontSpec | None, normal_font: FontSpec | None) -> VerticalMetrics:
    """Excel for Windows' placement in whole pixels from the face's H and D.

    CAPTURING.md section 2 items 74 and 76: the H stems' last ink row is ``H - D`` below a
    top-aligned row's top and ``max(D, D')`` above a bottom-aligned row's bottom, the baseline
    the edge below that row.
    """
    for f in (font, normal_font):
        if isinstance(f, Font) and f.underline in ("single_accounting", "double_accounting"):
            msg = f"no text placement under an accounting underline on Windows ({f.name})"
            raise LookupError(msg)
    h, d = _windows_face(font)
    below = d if normal_font is None else max(d, _windows_face(normal_font)[1])
    return VerticalMetrics(
        baseline_from_top=(h - d + 1) * _PX,
        baseline_from_bottom=(below - 1) * _PX,
        font_height=h * _PX,
        line_height=h * _PX,
        line_pitch=h * _PX,
        line_inset=(d - 1) * _PX,
    )


def vertical_metrics(
    font: FontSpec | None = None,
    *,
    normal_font: FontSpec | None = None,
    platform: str | Platform | None = None,
    layout: str = "cell",
    zoom: float = 100,
) -> VerticalMetrics:
    """Where Excel draws text in ``font`` within a cell (CAPTURING.md section 2 items 47 and 55).

    Bold and italic place as the regular face does. The workbook's Normal font moves text in two
    cases. Bottom-aligned text sits at least the Normal font's own ``baseline_from_bottom`` up:
    with ``normal_font`` given, ``baseline_from_bottom`` already includes this (Calibri 9 has 2
    points of its own and 3 under a Calibri 11 Normal font). Wrapped text in a face with a smaller
    ``line_inset`` than the row's other fonts sits that difference higher; that is left to the
    caller, because it depends on every unwrapped font in the row, not only the Normal font, and
    applies to wrapped text alone (see :class:`VerticalMetrics` and :func:`row_metrics`).
    The placement follows from the face's height and ascent (:func:`row_metrics`): top-aligned
    text has its baseline the ascent below the row's top (``ceil(size) + 1`` from 7.5 points) and
    bottom-aligned text its descent ``B`` above its bottom, and the line inset is ``B - 2``; for
    Arial Black, Candara, Comic Sans MS, Consolas, Haettenschweiler and Impact, and below 7.5
    points, the ascent and descent come from the rows (item 92), and the screen agrees to half a
    point but for Candara centered at 6 to 9 points, a point lower (item 94). Supported: the faces
    :func:`row_metrics` measures on the Mac, from 1 to 72 points; any other face or size raises
    ``LookupError``.

    ``layout="drawing"`` gives the layout of a shape's or text box's lines instead (see
    :class:`VerticalMetrics` for the fields), in every face of the platform's tables at any size,
    in every style (bold, italic and bold italic place as regular, item 157): each face's line
    pitch and first baseline in proportion to the size (``layout_line_pitch``,
    ``layout_baseline_from_top``; CAPTURING.md section 2 items 145, 147, 148 and 154 on the Mac,
    149 to 151 and 154 on Windows, where Times New Roman's lines are 3.8% further apart). Where
    the lines fall on the screen is :func:`drawing_baselines`'s.

    Args:
        font: The cell's font; default ``("Calibri", 11)``.
        normal_font: The workbook's Normal font; default ``None``, the cell's own font, which
            gives the face's own placement (a cell in the Normal font).
        platform: Where the sheet is viewed: ``"mac"``, ``"windows"`` or a :class:`Platform`;
            ``None`` means the default, ``"windows"``. On ``"windows"`` (96 dpi) the placement is
            in whole pixels from the face's H and D, the height and descent of
            :func:`row_metrics` (CAPTURING.md section 2 items 74 and 76): the baseline ``H - D
            + 1`` pixels below a top-aligned row's top, ``max(D, D') - 1`` above a
            bottom-aligned row's bottom (``D'`` the Normal font's), centered text ``floor((R -
            H) / 2)`` pixels lower than top-aligned text in a row of ``R`` pixels; wrapped
            lines ``H`` apart, the last raised by the difference of ``line_inset`` (``D - 1``)
            as on the Mac. Windows covers what :func:`row_metrics` does there: every face it
            has rows for, in four styles at every size from 1 to 72 points, half sizes
            included.
        layout: ``"cell"`` (the default) or ``"drawing"``, text in a shape or text box; with
            ``"drawing"`` ``normal_font`` is not used.
        zoom: The view's zoom in percent; for cells only 100 is captured. For a drawing the
            zoom changes nothing: its layout values are the same at every zoom, and where its
            lines fall on the screen is :func:`drawing_baselines`' alone.

    Raises:
        LookupError: A font or size not measured; for cells, a zoom other than 100; with
            ``layout="drawing"``, a face without lines measured.
        ValueError: An unknown ``layout``.
    """
    _platform = check_platform(platform, "vertical_metrics", windows=True)
    if layout not in LAYOUTS:
        msg = f"layout must be 'cell' or 'drawing', not {layout!r}"
        raise ValueError(msg)
    if layout == "drawing":  # layout values: the same at every zoom
        return _drawing_vertical(font, _platform)
    if zoom != 100:
        msg = f"vertical placement is captured at zoom 100, not {zoom:g}"
        raise LookupError(msg)
    if _platform.name == "windows":
        return _windows_vertical(font, normal_font)
    key, size = _row_face(font)
    height = _font_height(key, size)
    from_bottom = _bottom(key, size)
    if normal_font is not None:
        from_bottom = max(from_bottom, _bottom(*_row_face(normal_font)))
    metrics = VerticalMetrics(
        baseline_from_top=_ascent(key, size),
        baseline_from_bottom=from_bottom,
        font_height=height,
        line_height=height + 1.0,
        line_pitch=height,
        line_inset=_bottom(key, size) - 2.0,
    )
    object.__setattr__(metrics, "_font", Font(_DISPLAY[key], size))
    return metrics


_STORED = 1.0097  # a box fitted to its text is stored this much larger (items 145 and 154)


def _drawing_lines(font: FontSpec | None, platform: Platform) -> tuple[Font, tuple[float, ...]]:
    """The font and its text box line values over the size (``_drawing_mac.LINES``).

    Every style places as regular (CAPTURING.md section 2 items 145, 147, 149 and 157).
    """
    f = resolve_font(font, platform)
    table = _drawing_mac.LINES if platform.name == "mac" else _drawing_windows.LINES
    entry = table.get(f.name)
    if entry is None:
        where = "" if platform.name == "mac" else " on Windows"
        msg = f"the lines of {f.name} in shapes are not captured{where}"
        raise LookupError(msg)
    return f, entry


def _drawing_vertical(font: FontSpec | None, platform: Platform) -> VerticalMetrics:
    """A text box's layout values; where its lines are drawn is ``drawing_baselines``'s."""
    f, (pitch, first, _) = _drawing_lines(font, platform)
    fitted = pitch * f.size * _STORED
    table = _face_metrics.MAC if platform.name == "mac" else _face_metrics.WINDOWS
    units, ascent, descent, gap = table[f.name]
    scale = f.size / units
    return VerticalMetrics(
        baseline_from_top=None,
        baseline_from_bottom=None,
        font_height=fitted,
        line_height=fitted,
        line_pitch=None,
        line_inset=0.0,
        layout_line_pitch=pitch * f.size,
        layout_baseline_from_top=first * f.size,
        layout_ascent=ascent * scale,
        layout_descent=descent * scale,
        layout_line_gap=gap * scale,
    )


# a device pixel at zoom 100 (the Mac's display at scale 2) and the grid lines are placed on
_DRAWING_PIXEL = {"mac": 0.5, "windows": _PX}
_DRAWING_GRID = {"mac": 1.0, "windows": _PX}
_EPSILON = 1e-9  # a size times a table value may land a hair off a grid line


def drawing_baselines(
    font: FontSpec | None,
    lines: int,
    *,
    platform: str | Platform | None = None,
    zoom: float = 100,
    top: float = 0.0,
) -> tuple[float, ...]:
    """Where Excel draws the baselines of a text box's lines on the screen, in sheet points.

    Two steps place them (CAPTURING.md section 2 items 156 and 159). The box's top inset edge,
    ``top`` points below the sheet's top, goes to the nearest device pixel, a half down (toward
    the sheet's top: positions grow down the sheet; a pixel is half a point on the Mac's display
    at scale 2, three quarters of a point on Windows at 96 dpi). Then line ``k`` (from 0) has its
    baseline on the grid line nearest ``A + k * P`` below that top, a half up, the grid a whole
    point on the Mac and a pixel on Windows: ``P``
    is the line pitch, ``layout_line_pitch`` of
    ``vertical_metrics(font, layout="drawing")``, and ``A`` the face's first baseline at zoom 100,
    a constant times the size fitted to the captures, about 1.5% of the size lower than the first
    baseline zoom 400 and 200 show (``layout_baseline_from_top``). So the gaps between lines vary
    by a grid step down a box (Calibri 11 on the Mac: 13 and 14 points), and a box placed a
    fraction of a point lower moves all its lines together, by a pixel at a time.

    The rule places 1,902 of the 1,910 baselines captured on the Mac at zoom 100 (items 147, 148
    and 154 to 157: 27 faces from 6 to 72 points, ten lines in eight, boxes up to 0.875 points
    below the grid) and 13,808 of 14,114 on Windows (items 149 and 151 to 157: 26 faces at
    every whole and half point from 1.5 to 72 and at every pixel an em to 96); the others are
    known deviations, a grid step off, 235 of them Comic Sans MS, which on Windows lies a pixel
    either way of the rule with no pattern by size. Bold, italic and bold italic place as regular
    (item 157: 628 of 630 italic baselines on the Mac, 636 of 640 on Windows, by the values
    fitted to upright text). Those captures measure from a rectangle at the window's top edge,
    which Excel draws a grid step lower against the text; under a sheet gridline (item 159) a
    shape at a row's top starts on the gridline's first pixel row, as the row's fill does, and the
    rule places 90 of 90 baselines so measured on the Mac and 89 of 90 on Windows. The baselines
    are those of an unwrapped box at single spacing anchored at the top, measured as the edge
    below the last ink row of an "H".

    Args:
        font: The text's font; default ``("Calibri", 11)``.
        lines: How many lines (at least 1).
        platform: ``"mac"``, ``"windows"`` or a :class:`Platform`; ``None`` means the default,
            ``"windows"``.
        zoom: The view's zoom in percent; only 100 is captured.
        top: The box's top inset edge below the sheet's top, in points (the box's top plus its
            top inset), in the sheet's frame: a row's top is the first pixel row of the gridline
            above it, where Excel draws the row's fill and a shape anchored at the row's top.

    Returns:
        Each line's baseline below the sheet's top, in points, on the screen's device pixels.

    Raises:
        LookupError: A face without lines measured, or a zoom other than 100.
        ValueError: ``lines`` less than 1.
    """
    _platform = check_platform(platform, "drawing_baselines", windows=True)
    if zoom != 100:
        msg = f"a text box's lines are captured at zoom 100, not {zoom:g}"
        raise LookupError(msg)
    if lines < 1:
        msg = f"a text box has at least one line, not {lines}"
        raise ValueError(msg)
    f, (pitch, _, first) = _drawing_lines(font, _platform)
    pixel = _DRAWING_PIXEL[_platform.name]
    grid = _DRAWING_GRID[_platform.name]
    snapped = math.ceil(top / pixel - 0.5 - _EPSILON) * pixel
    first *= f.size
    pitch *= f.size
    return tuple(
        snapped + math.floor((first + k * pitch) / grid + 0.5 + _EPSILON) * grid
        for k in range(lines)
    )


# --- rules: underlines and strikethrough (CAPTURING.md section 2 item 60) ------------------------

# family (lower case) -> (post.underlinePosition, post.underlineThickness, OS/2.yStrikeoutPosition,
# OS/2.yStrikeoutSize, OS/2.usWinDescent), in units of 2048 an em (capture/font_tables.py)
_RULE_TABLES: dict[str, tuple[int, int, int, int, int]] = {
    "calibri": (-232, 134, 512, 134, 550),
    "aptos narrow": (-100, 50, 731, 102, 563),
    "arial": (-217, 150, 530, 102, 434),
    "times new roman": (-223, 100, 530, 102, 443),
    "georgia": (-181, 101, 594, 101, 449),
    "courier new": (-477, 84, 530, 102, 615),
    "helvetica": (-155, 101, 512, 102, 475),  # macOS's, in every style (item 141)
}
# what the captured strikethroughs under a name Excel for Mac draws as another face add to the
# face's own position, in 2048ths of an em: they are drawn to half screen points (item 141)
_NAMED_STRIKE = 2
# faces whose rules only Excel for Windows is captured drawing (CAPTURING.md section 2 item 101)
_WINDOWS_ONLY_RULE_TABLES: dict[str, tuple[int, int, int, int, int]] = {
    "arial narrow": (-217, 150, 530, 102, 431),
    "tahoma": (-170, 130, 689, 130, 423),
    "verdana": (-180, 120, 679, 120, 430),
}
# Times New Roman's double underline lies three line thicknesses apart at screen sizes 37 to 40
# (36.5 included, which rounds to 37), where its accounting rows add 4 points (CAPTURING.md
# section 2 item 63)
_TIMES_WIDE_GAP = (37, 40)


@dataclass(frozen=True, slots=True)
class RuleMetrics:
    """Where Excel draws a face's rules at a zoom, in sheet points from the baseline.

    On Windows each value is a whole number of device pixels at the zoom (``0.75 * 100 / zoom``
    points a pixel). A line may reach past the row's bottom: Excel draws it on into the row
    below, under that row's top gridline (CAPTURING.md section 2 item 80); a caller that draws
    within the row cuts it there.

    On the Mac each value is a whole number of screen points (half points above about 80 screen
    points, on the display of scale 2 it was captured on) at the screen size ``size * zoom /
    100``, divided back to sheet points.

    Attributes:
        underline_top: The top of a single underline, below the baseline.
        underline_thickness: The thickness of a single underline and of a single accounting one.
        double_gap: How far a double underline's second line lies below its first (both kinds).
        accounting_top: The top of an accounting underline (the first line of a double one),
            below the baseline.
        strikethrough_top: The top of a strikethrough, above the baseline.
        strikethrough_thickness: The thickness of a strikethrough.
        double_top: The top of a double underline's first line, below the baseline (negative:
            above it).
        double_thickness: The thickness of each line of a double underline, accounting or not.
    """

    underline_top: float
    underline_thickness: float
    double_gap: float
    accounting_top: float
    strikethrough_top: float
    strikethrough_thickness: float
    double_top: float
    double_thickness: float


_WINDOWS_RULE_FACES = {"calibri": "Calibri", "arial": "Arial", "aptos narrow": "Aptos Narrow"}
# faces whose Windows lines are the rule alone, the accounting underline at the hinted descent
_WINDOWS_RULE_ONLY = (
    "times new roman",
    "arial narrow",
    "tahoma",
    "verdana",
    "georgia",
    "courier new",
)
_CALIBRI_HIGHER = 171  # from this ppem Calibri's lines lie a pixel higher (item 79, item 80)


def _windows_double(top: int, line: int, accounting: int) -> tuple[int, int]:
    """A Windows double underline's first line (top, thickness), item 101.

    From the single underline's and the accounting underline's top: the single's line where
    three of its thicknesses fit above the accounting top, else lines a quarter of that top
    thick, centered in the room above it (half a pixel lower), or flush with it without room.
    """
    if top + 3 * line <= accounting:
        return top, line
    thick = max(1, accounting // 4)
    room = accounting - 3 * thick
    return (room if room < 0 else (room + 1) // 2), thick


def _hinted_descent(key: str, p: int, descent: int) -> int:
    """The descent Excel for Windows draws an accounting underline at (item 101).

    The face's ``VDMX`` where it has one at the ppem, below 255, else ``usWinDescent`` rounded (at
    least a pixel). The files' tables reach 255, where Excel draws Courier New's and Arial's
    without them (item 137).
    """
    hinted = _hinted_windows.HINTED_DESCENT.get(key)
    if hinted is not None and p < 255 and 0 <= p - hinted[0] < len(hinted[1]):
        return hinted[1][p - hinted[0]]
    return max(1, math.floor(p * descent / 2048 + 0.5))


# the ppems bold and italic lines are captured at on Windows (item 104)
_STYLED_PPEMS = (12, 192)
# family and style -> the captured ppems where Excel's lines in it follow no rule (item 104)
_WINDOWS_STYLE_MISSES = {
    "arial bold italic": (15, 16, 25),
    "arial narrow bold italic": (44,),
    "times new roman bold": (15, 16),
    "tahoma italic": (56, 72, 96),
    "tahoma bold italic": (69, 96),
}
_WINDOWS_RULE_LIST = (
    "Calibri, Aptos Narrow, Arial, Times New Roman, Arial Narrow, Tahoma, Verdana, Georgia "
    "and Courier New"
)


def _windows_rules(key: str, font: Font, zoom: float) -> RuleMetrics:
    """Excel for Windows' lines at 96 dpi (CAPTURING.md section 2 items 75, 77 to 80, 101, 104)."""
    face, size = _WINDOWS_RULE_FACES.get(key), font.size
    styled = f"{key} {font._table_style}" if font._table_style != "regular" else key
    if face is None and key not in _WINDOWS_RULE_ONLY:
        msg = (
            "no rule positions on Excel for Windows for "
            f"{_spelled(font.name, _WINDOWS_FAMILIES.get(key, font.name))}; measured: "
            f"{_WINDOWS_RULE_LIST}"
        )
        raise LookupError(msg)
    if styled != key and styled not in _hinted_windows.STYLE_RULE_TABLES:
        msg = (
            f"no rule positions on Excel for Windows for {_DISPLAY[key]} {font._table_style}: its "
            "lines are not captured"
        )
        raise LookupError(msg)
    if zoom != int(zoom) or not 10 <= zoom <= 400:
        msg = f"Excel for Windows draws at whole zooms from 10 to 400, not {zoom:g}"
        raise LookupError(msg)
    p = math.floor(size * 4 / 3 * zoom / 100 + 0.5)  # the ppem: pixels an em at 96 dpi
    if p < 1:
        msg = f"{_DISPLAY[key]} {size:g} at zoom {zoom:g} is under one pixel an em: not captured"
        raise LookupError(msg)

    if styled != key and not _STYLED_PPEMS[0] <= p <= _STYLED_PPEMS[1]:
        lowest, highest = _STYLED_PPEMS
        msg = (
            f"no rule positions on Excel for Windows for {_DISPLAY[key]} {font._table_style} "
            "at ppem "
            f"{p}: its lines are captured at ppem {lowest} to {highest}"
        )
        raise LookupError(msg)
    if p in _WINDOWS_STYLE_MISSES.get(styled, ()):
        msg = (
            f"no rule positions on Excel for Windows for {_DISPLAY[key]} {font._table_style} "
            "at ppem "
            f"{p}: the lines captured there follow no rule (CAPTURING.md section 2 item 104)"
        )
        raise LookupError(msg)

    def rounded(units: int) -> int:
        return math.floor(p * units / 2048 + 0.5)

    units = (
        _hinted_windows.STYLE_RULE_TABLES.get(styled)
        or _RULE_TABLES.get(key)
        or _WINDOWS_ONLY_RULE_TABLES[key]
    )
    position, thickness, strike_position, strike_size, descent = units
    line, top, accounting = max(1, rounded(thickness)), rounded(-position), rounded(descent)
    strike, strike_line = rounded(strike_position), max(1, rounded(strike_size))
    if face is None or (styled != key and key != "calibri"):
        # the rule, and the regular style's captured lines up to ppem 11 (items 101 and 104)
        accounting = _hinted_descent(styled, p, descent)
        first, double_line = _windows_double(top, line, accounting)
        gap = None
        if key == "courier new" and top + line <= accounting:  # else the double centered as above
            gap = _courier_gap(p)
            first, double_line = top - gap, line
        drawn = WINDOWS_RULES.get((_DISPLAY[key], p), (None,) * 8) if styled == key else (None,) * 8
        if key == "courier new":  # the single hangs at the gap too, from ppem 16
            top = top - _courier_gap(p) if p >= _COURIER_HANGS else top if gap else first
        own = (top, line, first, double_line, gap, accounting, strike, strike_line)
        w = [r if t is None else t for r, t in zip(own, drawn, strict=True)]
        if w[4] is None:
            w[4] = 2 * w[3]  # type: ignore[operator]
        return _windows_points(w, zoom)  # type: ignore[arg-type]
    if key == "calibri" and p >= _CALIBRI_HIGHER:
        top, accounting, strike = top - 1, accounting - 1, strike + 1
    table = WINDOWS_RULES.get((face, p), (None,) * 8)
    if table[5] is not None:
        accounting = table[5]
    double: tuple[int | None, int | None] = (
        _windows_double(top, line, accounting) if key == "aptos narrow" else (table[2], table[3])
    )
    rule = (top, line, double[0], double[1], None, accounting, strike, strike_line)
    v = [r if t is None else t for r, t in zip(rule, table, strict=True)]
    if v[4] is None:
        v[4] = 2 * v[3]  # type: ignore[operator]
    return _windows_points(v, zoom)  # type: ignore[arg-type]


def _windows_points(v: Sequence[int], zoom: float) -> RuleMetrics:
    """Lines in device pixels as sheet points: 0.75 a pixel at zoom 100."""
    u_top, u_thick, d_top, d_thick, gap, acc, s_top, s_thick = (x * 75 / zoom for x in v)
    return RuleMetrics(
        underline_top=u_top,
        underline_thickness=u_thick,
        double_gap=gap,
        accounting_top=acc,
        strikethrough_top=s_top,
        strikethrough_thickness=s_thick,
        double_top=d_top,
        double_thickness=d_thick,
    )


def _courier_rule(q: int) -> tuple[int, ...]:
    """Courier New's lines at the whole screen size ``q``, in screen points."""
    gap = COURIER_GAP.get(q)
    if gap is None:
        lowest, highest = min(COURIER_GAP), max(COURIER_GAP)
        msg = (
            f"no rule positions for Courier New at screen size {q}: its double underline's "
            f"gap is measured at screen sizes {lowest} to {highest}"
        )
        raise LookupError(msg)
    g = int(gap)
    line = max(1, math.floor(q * 84 / 2048))
    top = math.floor(q * 477 / 2048)
    first = top - g + (1 if q == 12 else 0)  # the double alone is drawn a point lower at 12
    accounting = math.floor(q * 615 / 2048 + 0.5)
    single = top if g == 2 * line else first
    strike = (math.floor(q * 530 / 2048 + 0.5), max(1, math.floor(q * 102 / 2048 + 0.5)))
    return (single, line, first, line, g, accounting, *strike)


def _drawn_as_another(font: FontSpec | None) -> bool:
    """Whether Excel for Mac draws the font's name as a face macOS does not map it to itself.

    It does map Helv to Helvetica, whose lines a Helv cell has.
    """
    if font is None:
        return False
    name = font if isinstance(font, str) else font.name if isinstance(font, Font) else font[0]
    return name.lower() == "arial mt" or name.lower() in _MAC_BY_STYLE


def rule_metrics(
    font: FontSpec | None = None, *, zoom: float = 100, platform: str | Platform | None = None
) -> RuleMetrics:
    """Where Excel draws underlines and a strikethrough in ``font`` at ``zoom`` percent.

    Excel draws the lines at the nearest whole screen size, ``P = round(size * zoom / 100)``
    (a half rounds up), and at a whole screen size they depend on ``P`` alone (CAPTURING.md
    section 2 items 62 and 63). Where the face and ``P`` were captured, each value is the line
    Excel drew: Calibri, Aptos Narrow, Arial, Times New Roman and Georgia at every ``P`` from 9
    to 36, every even one to 72 and 80 to 144 in steps of 8; Courier New at every ``P`` from 6
    to 144. Elsewhere, and for a line not read there, the value comes from the font's tables in
    whole screen points (item 60): an underline's top ``floor(P * -underlinePosition / em)``
    below the baseline and its thickness ``max(1, floor(P * underlineThickness / em))``; an
    accounting underline's top ``round(P * usWinDescent / em)``; a strikethrough's top
    ``round(P * yStrikeoutPosition / em)`` above the baseline, ``max(1, round(P *
    yStrikeoutSize / em))`` thick. A double underline's lines are ``max(1, floor(P *
    min(underlineThickness, yStrikeoutSize) / em))`` thick and two thicknesses apart; its first
    line starts at the single underline's top and steps up a thickness at a time until the
    double (three thicknesses) ends at or above the accounting underline's top.

    Where the double's gap is wider than two thicknesses, the double hangs up from the single's
    table position instead (its second line there, its first the gap above) and the single
    moves onto its first line: Times New Roman at ``P`` 37 to 40, three thicknesses apart, and
    Courier New, whose gap is a captured table with no closed form (2 up to ``P`` 17, then 3,
    rising to 19 at 144; at ``P`` 12 the double is drawn a point lower). A double accounting
    underline's second line lies the gap below its first.

    Known misses (QUIRKS.md): the rule misses some doubles at whole screen sizes not captured
    (Arial at most from 29, Times New Roman at some from 46, Calibri from 80, Georgia at 128
    and 144), and at a screen size that is not whole, Excel draws a line a screen point off
    in some rows (23 of 400 captured; Courier New's lines there also differ by zoom).

    With ``platform="windows"`` (96 dpi; Calibri, Aptos Narrow, Arial, Times New Roman, Arial
    Narrow, Tahoma, Verdana, Georgia and Courier New, at any whole zoom from 10 to 400) the lines
    are drawn at the ppem ``P = round(size * 4/3 * zoom / 100)`` (a half rounds up) and depend on
    ``P`` alone (CAPTURING.md section 2 items 77 to 80 and 101). In whole pixels, every rounding
    half up: an underline's top ``round(P * -underlinePosition / em)`` below the baseline, its
    thickness ``max(1, round(P * underlineThickness / em))``; an accounting underline's top ``A``,
    the face's hinted descent: the font's ``VDMX`` descent at ``P`` where it has one (Arial, Times
    New Roman, Arial Narrow, Verdana, Georgia and Courier New from ``P`` 8 to 254), else ``max(1,
    round(P * usWinDescent / em))``; a strikethrough's top ``round(P * yStrikeoutPosition / em)``
    above the baseline, ``max(1, round(P * yStrikeoutSize / em))`` thick; Calibri from ``P`` 171
    draws these three a pixel higher. A double underline's lines are two thicknesses apart. Where
    the single underline's line fits three times above ``A`` (its top plus three thicknesses at most
    ``A``), the double's first line is the single's; otherwise its lines are ``max(1, A // 4)``
    thick and the double is centered in the room above ``A`` (the extra pixel of an odd room above
    it), or ends at ``A`` where there is no room. Courier New's double has its second line at its
    underline's position and its first a gap above it, captured at every ``P`` to 384, where that
    fits above ``A``, and its single is drawn on that first line from ``P`` 16 (item 137). Calibri's
    and Arial's doubles, and Arial's accounting underline, are a captured table at every ``P`` from
    1 to 384, and so is every value of the nine faces up to ``P`` 11, where the lines follow no
    rule. Bold and italic take their own file's numbers and ``VDMX`` (item 104), Calibri's its
    tabled double and its lines a pixel higher from ``P`` 171; every style of Calibri, Aptos Narrow,
    Arial, Times New Roman, Arial Narrow, Tahoma and Verdana is answered at ``P`` 12 to 192, where
    captured, but at the captured ``P`` where its lines follow no rule (Arial bold italic at 15, 16
    and 25, Arial Narrow bold italic at 44, Times New Roman bold at 15 and 16, Tahoma italic at 56,
    72 and 96 and bold italic at 69 and 96); a ``P`` not captured may miss as well. A line may reach
    past the row (see :class:`RuleMetrics`).

    Raises:
        LookupError: A face without its rule, a size outside 1 to 72, or Courier New at a
            screen size outside 6 to 144, where its gap is not measured; on Windows, a face
            other than the nine, a zoom that is not whole or outside 10 to 400, a size and
            zoom under one pixel an em, or a bold or italic style of Georgia or Courier New,
            or one outside ``P`` 12 to 192 or at
            a ``P`` where its captured lines follow no rule.
    """
    _platform = check_platform(platform, "rule_metrics", windows=True)
    if _platform.name == "windows":
        wkey, wfont = _windows_key(font)
        return _windows_rules(wkey, wfont, zoom)
    key, size = _row_face(font)
    if key not in _RULE_TABLES:
        msg = (
            f"no rule positions for {_DISPLAY[key]}; measured: Calibri, Aptos Narrow, Arial, "
            "Times New Roman and Georgia"
        )
        raise LookupError(msg)
    position, thickness, strike_position, strike_size, descent = _RULE_TABLES[key]
    exact = size * zoom / 100
    p = math.floor(exact + 0.5)  # Excel draws the lines at the nearest whole screen size

    def floored(units: int) -> int:
        return math.floor(p * units / 2048)

    def rounded(units: int) -> int:
        return math.floor(p * units / 2048 + 0.5)

    # the rule, in screen points
    top, line, accounting = floored(-position), max(1, floored(thickness)), rounded(descent)
    strike = (rounded(strike_position), max(1, rounded(strike_size)))
    if key == "courier new":
        rule = _courier_rule(p)
    elif key == "times new roman" and _TIMES_WIDE_GAP[0] <= p <= _TIMES_WIDE_GAP[1]:
        # a gap wider than two thicknesses: the double hangs up from the single's position, and
        # the single moves onto its first line
        wide = 3 * line
        rule = (top - wide, line, top - wide, line, wide, accounting, *strike)
    else:
        double = max(1, floored(min(thickness, strike_size)))
        first = top
        while first + 3 * double > accounting:
            first -= double
        rule = (top, line, first, double, 2 * double, accounting, *strike)
    # the captured lines, in half screen points, where read
    drawn = DRAWN.get((key, float(p)))
    half = [2 * v for v in rule] if drawn is None else [
        2 * v if d is None else d for d, v in zip(drawn, rule, strict=True)
    ]  # fmt: skip
    if _drawn_as_another(font):  # its strikethrough to half screen points
        half[6] = math.floor(2 * p * (strike_position + _NAMED_STRIKE) / 2048 + 0.5)
        half[7] = max(1, math.floor(2 * p * strike_size / 2048 + 0.5))
    k = 2 * zoom / 100  # half screen points per sheet point
    u_top, u_thick, d_top, d_thick, gap, acc, s_top, s_thick = (v / k for v in half)
    return RuleMetrics(
        underline_top=u_top,
        underline_thickness=u_thick,
        double_gap=gap,
        accounting_top=acc,
        strikethrough_top=s_top,
        strikethrough_thickness=s_thick,
        double_top=d_top,
        double_thickness=d_thick,
    )


# --- text insets (CAPTURING.md section 2 item 81) -----------------------------------------------

# family (lower case) -> the advance of the widest digit in units of 2048 an em
# (capture/font_tables.py; Times New Roman, Arial Narrow, Tahoma and Verdana as _faces_mac.py
# recovers them, CAPTURING.md section 2 item 99)
_DIGIT_ADVANCE = {
    "calibri": 1038,
    "aptos narrow": 1038,
    "arial": 1139,
    "times new roman": 1024,
    "arial narrow": 934,
    "tahoma": 1118,
    "verdana": 1302,
}
# (family, ppem) -> the digit width Excel for Windows hints there, where it is not the rounded one:
# Times New Roman's half-em digit rounds down at every odd ppem of its glyph tables (item 99)
_WINDOWS_DIGIT = {
    ("calibri", 72): 37,
    ("aptos narrow", 72): 37,
    **{("times new roman", p): p // 2 for p in (13, 15, 19, 23, 25, 29)},
    ("georgia", 13): 9,  # its glyph tables' digit (item 100)
    ("calibri light", 72): 37,  # as Calibri's (item 100)
}
# families without a Mac face whose Windows digit is their width tables' at the measured ppems
# alone (item 102): above them it steps unevenly
_WINDOWS_TABLE_DIGIT = frozenset({"courier", "ms sans serif"})
# the pixels right-aligned text of those two families ends further in when italic, at each of
# _faces_windows.PPEMS; Windows draws their bold with a digit and an overhang a pixel wider
# (item 140)
_WINDOWS_DRAWN_OVERHANG = {
    "courier": (6,) * 5 + (7,) * 4 + (9,) * 5 + (12,) * 7 + (15,),
    "ms sans serif": (
        *(6, 6, 7, 7, 7, 9, 9, 11, 11, 12, 12, 12, 14, 14, 14, 15, 15, 15, 15, 17, 17, 18),
    ),
}
# the other families whose Windows insets are captured (item 100): their digit is the Mac's
# recovered widest digit, every face's units scaled to 2048 an em
_WINDOWS_INSET_FACES = frozenset(
    {
        "aptos", "arial black", "book antiqua", "bookman old style", "calibri light", "cambria",
        "candara", "century gothic", "comic sans ms", "consolas", "courier new", "garamond",
        "georgia", "haettenschweiler", "impact", "lucida console", "rockwell", "trebuchet ms",
    }
)  # fmt: skip


@cache
def _inset_digit_advance(key: str) -> float | None:
    """The widest digit's advance in 2048ths of an em, for a face with Windows insets."""
    if key in _DIGIT_ADVANCE:
        return float(_DIGIT_ADVANCE[key])
    if key not in _WINDOWS_INSET_FACES:
        return None
    e, units = _mac_face(_MAC_FAMILIES[key], "regular")
    return max(units[d] for d in _DIGITS) * 2048 / e


@dataclass(frozen=True, slots=True)
class TextInsets:
    """Where a cell's text starts and ends, in sheet points from the cell's boundaries.

    The left boundary's gridline counts on the left: one screen unit (a point on the Mac, two
    device pixels on its 2x display; a pixel on Windows). The right boundary's belongs to the
    next cell.

    Attributes:
        left: From the cell's left boundary to left-aligned text: the gridline and the clear
            space.
        right: From right-aligned text to the cell's right boundary: the clear space, and for
            an italic face also its overhang at the screen size (the text ends that much
            earlier; an underline under it too).
        accounting_left: ``left`` for a cell with an accounting underline, whose line spans the
            cell between the two; the same as ``left`` on both platforms.
        accounting_right: ``right`` for such a cell: where its text ends. The accounting line
            itself ends at the clear space in an italic face too.
    """

    left: float
    right: float
    accounting_left: float
    accounting_right: float


def text_insets(
    font: FontSpec | None = None,
    *,
    normal_font: FontSpec | None = None,
    zoom: float = 100,
    platform: str | Platform | None = None,
) -> TextInsets:
    """Where Excel starts and ends the text of a cell in ``font`` (CAPTURING.md items 81-84).

    The text starts after the left gridline (one screen unit) and ``ceil(D / 4)`` screen units of
    clear space, and ends that clear space before the right boundary, ``D`` the width of the
    widest digit of the cell's font at its screen size: on the Mac, screen points at
    ``S = round(size * zoom / 100)``, ``D = round(S * u / E)`` from the face's recovered
    advances; on Windows (96 dpi), device pixels at the ppem ``round(size * 4/3 * zoom / 100)``,
    ``D = round(ppem * digit advance / em)`` as the font hints it (a half rounds up). Right-aligned
    italic text ends its overhang at the screen size further in. The same rule
    makes the Normal font's ``left + right`` the column padding, ``2 * ceil(mdw / 4) + 1``. It
    depends on the cell's font alone: the workbook's Normal font (``normal_font``, accepted for
    symmetry with :func:`vertical_metrics`) does not move it, and the zoom changes it only
    through the screen size, so in sheet points it varies with the zoom. A cell with an
    accounting underline places its text as a plain one.

    Coverage: on the Mac every face :func:`measured_fonts` lists, from 1 to 72 points;
    captured at zoom 100 and 150 for Calibri, Arial and Aptos Narrow from 9 to 72 points under
    two Normal fonts, and for Times New Roman, Verdana, Georgia and Courier New and the italics
    of Verdana, Calibri, Aptos Narrow and Arial at 11, 36 and 72 points, every row by this rule
    but two (an italic overhang at a screen size where it is not measured); carried over to the
    other faces and italics. On Windows every family it measures widths in, every captured row
    by this rule (items 81, 99, 100 and 102), and six faces' italics at 11, 20, 36 and 72
    points, whose overhang past ppem 32 follows a line fitted to them (item 136; the other
    italics' within 2 pixels of their autofit overhangs); Courier and MS Sans Serif (Helv too),
    which have no Mac face, take the digit of their Windows width tables and only at the ppems
    those measure, to 32, since above them Excel's digit steps unevenly. Under ppem 11 every
    family has one digit and one overhang a style (item 144: 208 rows from 5 to 8.5 points).
    Windows draws Courier and MS Sans Serif in bold with a digit a pixel wider and an overhang of
    one pixel, and in italic with an overhang of their own, captured at every ppem
    from 11 to 32 (item 140).

    Raises:
        LookupError: A face not covered, a size outside 1 to 72, a size and zoom under one
            screen unit an em, or on Windows Courier or MS Sans Serif past ppem 32.
    """
    p = check_platform(platform, "text_insets", windows=True)
    windows = p.name == "windows"
    if windows:
        key, wfont = _windows_key(font)
        size = wfont.size
        if normal_font is not None:
            _windows_key(normal_font)
        name = _WINDOWS_FAMILIES.get(key, wfont.name)
        advance = _inset_digit_advance(key)
        if advance is None and key not in _WINDOWS_TABLE_DIGIT:
            msg = (
                f"no text insets for {name} on Windows; measured: every family Windows measures "
                "widths in"
            )
            raise LookupError(msg)
        units, em = {"0": float(advance or 0)}, 2048
    else:  # every face Excel for Mac measures, by its widest digit
        f = resolve_font(font, p)
        if normal_font is not None:
            resolve_font(normal_font, p)
        name, size = f.name, f.size
        if not 1.0 <= size <= _LARGEST:
            msg = f"no text insets for {name} {size:g}; covered sizes: 1 to 72"
            raise LookupError(msg)
        em, units = _mac_face(f.name, f._table_style)
    per_point = 4 / 3 if windows else 1.0  # screen units a point at zoom 100
    screen = math.floor(size * per_point * zoom / 100 + 0.5)
    if screen < 1:
        msg = f"{name} {size:g} at zoom {zoom:g} is under one screen unit an em"
        raise LookupError(msg)
    digit = max(math.floor(screen * units[d] / em + 0.5) for d in _DIGITS if d in units)
    if windows and screen in _SMALL_PPEMS:  # every family alike (item 144)
        advances = _small_advances(wfont._table_style, screen)
        digit = int(max(advances[d] for d in _DIGITS))
    elif windows and key in _WINDOWS_TABLE_DIGIT:
        if screen > _faces_windows.PPEMS[-1]:
            highest = _faces_windows.PPEMS[-1]
            msg = (
                f"no text insets for {name} on Windows at ppem {screen}: its digit is measured "
                f"to ppem {highest}"
            )
            raise LookupError(msg)
        digit = int(max(_windows_glyphs(name, "regular", screen)[d] for d in _DIGITS))
        digit += wfont.bold
    elif windows:
        digit = _WINDOWS_DIGIT.get((key, screen), digit)
    clear = math.ceil(digit / 4)
    step = 75 if windows else 100  # sheet points a screen unit, times the zoom
    left, right = (1 + clear) * step / zoom, clear * step / zoom
    if not windows and f.italic:
        # right-aligned italic text ends its overhang at the screen size further in (the
        # accounting line still runs to the clear space; insets_faces.layout.tsv)
        right += _overhang(f.name, float(screen), f._table_style) * step / zoom
    elif windows and screen in _SMALL_PPEMS:
        right += _small_overhang(wfont._table_style, screen) * step / zoom
    elif windows and key in _WINDOWS_TABLE_DIGIT:  # screen_insets_drawn.layout.tsv
        over = int(wfont.bold)
        if wfont.italic:
            over += _WINDOWS_DRAWN_OVERHANG[key][_faces_windows.PPEMS.index(screen)]
        right += over * step / zoom
    elif windows and wfont.italic:  # the same on Windows (screen_insets_italics.layout.tsv)
        style = "bold italic" if wfont.bold else "italic"
        if (name, style) not in _faces_windows.OVERHANG:
            msg = f"no text insets for {name} {style} on Windows: its overhang is not measured"
            raise LookupError(msg)
        right += _windows_overhang(name, style, screen) * step / zoom
    return TextInsets(left=left, right=right, accounting_left=left, accounting_right=right)
