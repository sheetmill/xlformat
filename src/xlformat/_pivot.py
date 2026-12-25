"""The columns Excel fits to a pivot table's labels and to the sheet Show Details makes.

``show_details_widths`` and ``ShowDetailsWidths`` (CAPTURING.md section 2 items 120 to 123), and
``pivot_label_width`` (item 125): AutoFit's measure (:func:`xlformat.autofit_width`) with what each
command adds to it.
"""

from __future__ import annotations

import dataclasses
import math
from collections.abc import Iterable, Sequence
from dataclasses import dataclass

from xlformat._measure import (
    Font,
    FontSpec,
    autofit_advances,
    autofit_bonus,
    autofit_unbroken,
    autofit_width,
    digit_width,
    header_advances,
    resolve_font,
    row_metrics,
    text_width,
)
from xlformat._platform import Platform, RegionalSettings, check_platform, check_regional
from xlformat._typed import AUTOFIT_EXTRA, widened

# the header pass's room past the bold text: the filter button, a cell padding of 5 and 1, in
# device units (item 123)
_HEADER_ROOM = {"windows": 22, "mac": 21}
_LEAST_BUTTON = 9
_SMALL_ROW = 16  # pixels: a lower row's button is 8 on Windows
_MAC_FROM = 8  # points: the smallest size captured
_MAC_RULE_FROM = 14  # points: from here the Mac's button follows the row's height
# the expand button Excel for Mac leaves room for, in points, under each face at 8, 9, 10, 11,
# 12 and 13 points, as captured: no rule was found (item 125)
MAC_BUTTONS: dict[str, tuple[int, ...]] = {
    "aptos": (5, 5, 6, 7, 7, 9),
    "aptos narrow": (3, 5, 6, 7, 7, 7),
    "arial": (5, 5, 6, 7, 8, 9),
    "arial black": (6, 7, 8, 9, 9, 9),
    "arial narrow": (5, 5, 6, 7, 8, 9),
    "book antiqua": (5, 5, 6, 7, 8, 9),
    "bookman old style": (5, 5, 6, 7, 8, 9),
    "calibri": (5, 6, 7, 7, 8, 9),
    "calibri light": (5, 6, 7, 7, 8, 9),
    "cambria": (5, 6, 7, 7, 8, 9),
    "candara": (4, 5, 5, 5, 6, 6),
    "century gothic": (5, 6, 7, 8, 9, 9),
    "comic sans ms": (6, 7, 8, 9, 9, 9),
    "consolas": (4, 5, 5, 5, 6, 7),
    "courier": (5, 5, 5, 6, 7, 8),
    "courier new": (5, 5, 5, 6, 7, 8),
    "garamond": (5, 5, 6, 6, 7, 8),
    "georgia": (5, 5, 6, 7, 8, 9),
    "haettenschweiler": (3, 5, 6, 7, 7, 7),
    "helvetica": (5, 6, 7, 8, 9, 9),
    "impact": (3, 6, 7, 7, 7, 7),
    "lucida console": (4, 5, 5, 6, 6, 7),
    "rockwell": (5, 6, 6, 7, 8, 9),
    "tahoma": (5, 6, 7, 8, 9, 9),
    "times new roman": (5, 5, 6, 7, 8, 9),
    "trebuchet ms": (5, 5, 6, 7, 8, 9),
    "verdana": (5, 6, 7, 8, 9, 9),
}
# and from 14 points where it is not the rule's; Candara and Consolas follow no rule there either
_MAC_LARGE: dict[str, dict[int, int]] = {
    "candara": {14: 7, 15: 8, 16: 9, 18: 9, 20: 10, 24: 13},
    "consolas": {14: 7, 15: 8, 16: 9, 18: 9, 20: 11, 24: 13},
    "courier": {16: 9},
    "courier new": {16: 9},
    "haettenschweiler": {14: 7},
    "impact": {14: 7},
    "lucida console": {14: 8},
}
_MAC_NO_RULE = ("candara", "consolas")
# the button under small sizes of four faces on Windows, by pixels an em, where it is not the rule's
_WINDOWS_SMALL: dict[str, dict[int, int]] = {
    "consolas": {12: 8},
    "courier": {11: 8, 12: 8, 13: 8, 14: 8, 15: 8},
    "garamond": {11: 7},
    "lucida console": {11: 6, 12: 7, 13: 8, 14: 8},
}


@dataclass(frozen=True, slots=True)
class ShowDetailsWidths:
    """What Show Details makes of its table's columns for their headers.

    Attributes:
        fits_table: A header or a value makes Excel fit the whole table (it marks every column
            ``bestFit``). When false, Excel widens columns for their headers alone.
        widths: Each column's width in points, in the headers' order. When ``fits_table`` is
            false, ``None`` is a column that stays at the sheet's default.
    """

    fits_table: bool
    widths: tuple[float | None, ...]


def show_details_widths(
    headers: Iterable[str],
    normal_font: FontSpec | None = None,
    *,
    default_points: float,
    values: Sequence[Iterable[tuple[object, str]]] | None = None,
    platform: str | Platform | None = None,
    regional_settings: RegionalSettings | None = None,
) -> ShowDetailsWidths:
    """The columns Excel's Show Details gives its table, as its headers and values decide them.

    For the sheet a double-click on a pivot value makes; for an ordinary table, call
    :func:`autofit_width` for each cell, its headers in bold with ``drop_down=True``.

    Show Details puts a pivot value's records on a new sheet as a table, its header row bold with
    filter buttons, and sizes the columns in one of two ways. It widens a column whose header
    needs it to the bold header and a constant (22 pixels on Windows, 21 points on the Mac). Or,
    when a header or a value still needs all the room its column then has, it fits the whole
    table: each column to its bold header with the button and to its values, never below the
    default width and a device unit. Headers and values are taken in the Normal font, as Excel
    writes them.

    A text or a date needs all the room when its autofit width, less two device units, reaches
    its column's; a number when :func:`typed_width` would widen the column, so ``123456789012``
    makes Excel fit the table and ``1234567.891``, which shows rounded, does not.

    Texts and headers may hold line breaks: Excel measures such a text whole, on one line, each
    break as :func:`text_width` does (CAPTURING.md section 2 item 129).

    Args:
        headers: The table's headers.
        normal_font: The workbook's Normal font; default ``("Calibri", 11)``.
        default_points: The new sheet's default column width in points
            (:func:`file_column_metrics`' ``points``). A sheet Excel for Windows makes has
            columns of eight characters (``baseColWidth`` 8), one Excel for Mac makes of ten.
        values: The records' values, for each header its column's ``(value, number_format)``
            pairs, under the formats the new sheet gives them: the short date (built-in format
            14), a date with a time (22), a time (19, or 21 where the region's time has no
            ``AM/PM``), and ``General`` for everything else, whatever the source's format. The date
            formats are the platform's and the region's own (:func:`builtin_format`). ``None``: the
            headers alone decide, for values known to be short.
        platform: ``"mac"``, ``"windows"`` or a :class:`Platform`; ``None`` means the default,
            ``"windows"``.
        regional_settings: The viewer's :class:`RegionalSettings`, by whose separators and names the
            values are shown; ``None`` means en-US. Headers are measured as given.

    Captured on both platforms: 3,542 tables by their headers under 66 Normal fonts of 8 to 20
    points and 2,536 by their values under 22, the choice and every width (CAPTURING.md section
    2 items 121 to 123, 126 and 129).

    Raises:
        LookupError: A font, style or size xlformat has no advances for
            (:func:`measured_fonts`).
        TypeError: ``headers`` is one string.
        ValueError: ``values`` does not have one entry a header, or the platform is unknown.
    """
    if isinstance(headers, str):
        msg = "headers is the table's headers, not one string"
        raise TypeError(msg)
    p = check_platform(platform, "show_details_widths", windows=True)
    regional = check_regional(regional_settings, p)
    unit = 1 / p.scale
    normal = resolve_font(normal_font, p)
    bold = dataclasses.replace(normal, bold=True)
    names = list(headers)
    columns = [list(column) for column in values] if values is not None else [[] for _ in names]
    if len(columns) != len(names):
        msg = f"values has {len(columns)} columns for {len(names)} headers"
        raise ValueError(msg)
    fitted: list[float | None] = []
    passed: list[float | None] = []
    fits_table = False
    for header, column in zip(names, columns, strict=True):
        width = autofit_unbroken(header, bold, normal, p, drop_down=True)
        # the header pass counts a line break as nothing (item 129)
        alone = (header_advances(header, bold, p) + _HEADER_ROOM[p.name]) * unit
        room = max(default_points, alone)
        fits_table |= width - AUTOFIT_EXTRA * unit >= room
        fits_table |= any(
            widened(v, code, normal, normal, room, p, regional) is not None for v, code in column
        )
        needs = (
            widened(v, code, normal, normal, default_points, p, regional) for v, code in column
        )
        fitted.append(max(width, default_points + unit, *(x for x in needs if x is not None)))
        passed.append(alone if alone > default_points else None)
    return ShowDetailsWidths(fits_table, tuple(fitted if fits_table else passed))


def pivot_label_width(
    text: str,
    font: FontSpec | None = None,
    *,
    level: int = 0,
    subtotal: bool = False,
    normal_font: FontSpec | None = None,
    platform: str | Platform | None = None,
    regional_settings: RegionalSettings | None = None,
) -> float:
    """The width in points Excel fits a column to for a pivot table's label.

    For a compact pivot table with two row fields or more; with one, or for any other cell, call
    :func:`autofit_width`.

    The label's autofit width and the room Excel leaves on its left: the cell padding of the
    label's own font, the expand button, and for each level down three spaces of the Normal font
    and half the button. The long-text bonus counts the label and its spaces, so the room can't
    be added to :func:`autofit_width` afterwards. The column is then its widest cell's.

    For a row label of a compact table with two row fields or more (the number past two plays no
    part), and, at level 0, for a label of the outer of two column fields. A table with one row
    field leaves no room, nor does a column field's total: those are ``autofit_width`` alone, as
    are the header cells, with ``drop_down=True``.

    The button's size follows the Normal font, captured from 8 to 24 points in every measured face
    (CAPTURING.md section 2 item 125: 2,382 columns a platform under 348 fonts). On Windows it has
    a rule, but for small sizes of Consolas, Courier, Garamond and Lucida Console, which are as
    captured. On the Mac it has one from 14 points; below that the sizes are the captured ones,
    and a half size takes the next whole one's.

    Args:
        text: The label, one line.
        font: The label's font as drawn; ``None`` means the Normal font. A pivot style that
            draws outer labels bold measures them bold: pass the bold font.
        level: How many row fields are outside the label's: 0 for the outermost.
        subtotal: A subtotal at the bottom of its group, which takes its spaces and no button.
        normal_font: The workbook's Normal font; default ``("Calibri", 11)``.
        platform: ``"mac"``, ``"windows"`` or a :class:`Platform`; ``None`` means the default,
            ``"windows"``.
        regional_settings: Taken as the other functions take it, and without effect: ``text`` is
            the label as shown, its group's name already the viewer's.

    Raises:
        LookupError: A font, style or size xlformat has no advances for
            (:func:`measured_fonts`), or, on the Mac, a Normal font whose button is not captured:
            one under 8 points (7.5 counts as 8), and Candara or Consolas from 14 points at a
            size other than 14, 15, 16, 18, 20 and 24 (a subtotal needs no button).
        ValueError: ``level`` is negative, ``text`` holds a carriage return, line feed or tab, or
            the platform is unknown.
    """
    if level < 0:
        msg = f"level counts from 0, the outermost row field, not {level}"
        raise ValueError(msg)
    if any(c in text for c in "\r\n\t"):
        msg = "pivot_label_width measures a label of one line, without CR, LF or tab"
        raise ValueError(msg)
    p = check_platform(platform, "pivot_label_width", windows=True)
    check_regional(regional_settings, p)
    normal = resolve_font(normal_font, p)
    own = normal if font is None else resolve_font(font, p)
    spaces = level * 3 * text_width(" ", normal, platform=p)
    base = autofit_width(text, own, normal_font=normal, platform=p)
    advances = autofit_advances(text, own, normal, p)  # with the italic overhang
    digit = digit_width(normal, platform=p) * p.scale
    bonus = autofit_bonus(advances + spaces * p.scale, digit, p) - autofit_bonus(advances, digit, p)
    width = base + spaces + bonus / p.scale
    if subtotal:
        return width
    button = _expand_button(normal, p)
    padding = 2 * math.ceil(digit_width(own, platform=p) * p.scale / 4) + 1
    return width + (padding + button + level * math.ceil(button / 2)) / p.scale


def _expand_button(normal: Font, p: Platform) -> int:
    """The expand button's room in device units, by the Normal font (item 125)."""
    face = normal.name.lower()
    if p.name == "mac":
        points = math.floor(normal.size + 0.5)  # a half size takes the next whole one's
        large = _MAC_LARGE.get(face, {})
        problem = None
        if points < _MAC_FROM:
            problem = f"is captured from {_MAC_FROM} points"
        elif points < _MAC_RULE_FROM:
            return MAC_BUTTONS[face][points - _MAC_FROM]
        elif points in large:
            return large[points]
        elif face in _MAC_NO_RULE:
            sizes = ", ".join(str(n) for n in large)
            problem = f"follows no rule in this face, and is captured at 8 to 13, {sizes} points"
        if problem is not None:
            msg = (
                f"no pivot label width on the Mac under the Normal font {normal.name} "
                f"{normal.size:g}: the room Excel leaves for the expand button {problem}"
            )
            raise LookupError(msg)
    else:
        em = math.floor(normal.size * p.scale + 0.5)
        if em in _WINDOWS_SMALL.get(face, {}):
            return _WINDOWS_SMALL[face][em]
    row = round(row_metrics(normal, platform=p).height * p.scale)
    size = max(_LEAST_BUTTON, row // 2 - 1)
    if p.name == "mac":
        return size
    spaces = 3 * round(text_width(" ", normal, platform=p) * p.scale)
    if spaces <= _LEAST_BUTTON:
        return spaces - 1
    return _LEAST_BUTTON - 1 if row < _SMALL_ROW else min(size, spaces)
