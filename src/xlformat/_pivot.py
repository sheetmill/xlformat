"""The columns Excel fits to a pivot table's labels and to the sheet Show Details makes.

``show_details_widths`` and ``ShowDetailsWidths`` (CAPTURING.md section 2 items 120 to 123), and
``pivot_label_width`` (item 125): AutoFit's measure (:func:`xlformat.autofit_width`) with what each
command adds to it.
"""

from __future__ import annotations

import dataclasses
import math
from collections.abc import Iterable
from dataclasses import dataclass

from xlformat._measure import (
    Font,
    FontSpec,
    autofit_advances,
    autofit_bonus,
    autofit_width,
    digit_width,
    resolve_font,
    row_metrics,
    text_width,
)
from xlformat._platform import Platform, check_platform

# the header pass's room past the bold text: the filter button, a cell padding of 5 and 1, in
# device units (item 123)
_HEADER_ROOM = {"windows": 22, "mac": 21}
# autofit's padding past the cell's own: a header needs autofit's width less this (item 123)
_AUTOFIT_EXTRA = 2

_LEAST_BUTTON = 9
_SMALL_ROW = 16  # pixels: a lower row's button is 8 on Windows
_MAC_RULE_FROM = 14.0  # points: from here the Mac's button follows the row's height
# the expand button Excel for Mac leaves room for where no rule was found, in points by the Normal
# font's size, as captured (item 125)
MAC_BUTTONS: dict[str, dict[float, int]] = {
    "aptos narrow": {8: 3, 9: 5, 10: 6, 11: 7, 12: 7, 13: 7},
    "arial": {8: 5, 9: 5, 10: 6, 11: 7, 12: 8, 13: 9},
    "arial narrow": {8: 5, 9: 5, 10: 6, 11: 7, 12: 8, 13: 9},
    "calibri": {8: 5, 9: 6, 10: 7, 11: 7, 12: 8, 13: 9},
    "cambria": {8: 5, 9: 6, 10: 7, 11: 7, 12: 8, 13: 9},
    "courier new": {8: 5, 9: 5, 10: 5, 11: 6, 12: 7, 13: 8, 16: 9},
    "georgia": {11: 7},
    "tahoma": {9: 6},
    "times new roman": {8: 5, 9: 5, 10: 6, 11: 7, 12: 8, 13: 9},
    "verdana": {8: 5, 9: 6, 10: 7, 11: 8, 12: 9, 13: 9},
}


@dataclass(frozen=True, slots=True)
class ShowDetailsWidths:
    """What Show Details makes of its table's columns for their headers.

    Attributes:
        fits_table: The headers make Excel fit the whole table (it marks every column
            ``bestFit``). When false, Excel widens columns for their headers alone, unless a
            value calls for the fit.
        widths: Each column's width in points, in the headers' order. When ``fits_table`` is
            true, the least its header gives it: the column is the widest of this and its
            values' autofit widths. When false, the width it is widened to, or ``None`` for a
            column that stays at the sheet's default.
    """

    fits_table: bool
    widths: tuple[float | None, ...]


def show_details_widths(
    headers: Iterable[str],
    normal_font: FontSpec | None = None,
    *,
    default_width: float,
    platform: str | Platform | None = None,
) -> ShowDetailsWidths:
    """The columns Excel's Show Details gives its table, as its headers decide them.

    Show Details puts a pivot value's records on a new sheet as a table, its header row bold with
    filter buttons, and sizes the columns in one of two ways. It widens a column whose header
    needs it to the bold header and a constant (22 pixels on Windows, 21 points on the Mac). Or,
    when a header still needs all the room its column then has, it fits the whole table: each
    column to its bold header with the button and to its values, never below the default width
    and a device unit. The headers are taken in the Normal font, as Excel writes them.

    Values can call for the fit too, which this function does not see: a text, a date or a long
    number whose autofit width, less two device units, reaches its column's (CAPTURING.md section
    2 item 126). For such a table the widths are those of
    ``fits_table``: ``autofit_width(header, bold, normal_font=..., drop_down=True)``, at least the
    default width and a device unit.

    Args:
        headers: The table's headers, one line each.
        normal_font: The workbook's Normal font; default ``("Calibri", 11)``.
        default_width: The new sheet's default column width in points
            (:func:`file_column_metrics`' ``points``). A sheet Excel for Windows makes has
            columns of eight characters (``baseColWidth`` 8), one Excel for Mac makes of ten.
        platform: ``"mac"``, ``"windows"`` or a :class:`Platform`; ``None`` means the default,
            ``"windows"``.

    Captured on both platforms: 3,542 tables under 66 Normal fonts of 8 to 20 points, the choice
    and every width (CAPTURING.md section 2 items 121 to 123).

    Raises:
        LookupError: A font, style or size xlformat has no advances for
            (:func:`measured_fonts`).
        TypeError: ``headers`` is one string.
        ValueError: A header holds a carriage return, line feed or tab, or the platform is
            unknown.
    """
    if isinstance(headers, str):
        msg = "headers is the table's headers, not one string"
        raise TypeError(msg)
    p = check_platform(platform, "show_details_widths", windows=True)
    unit = 1 / p.scale
    normal = resolve_font(normal_font, p)
    bold = dataclasses.replace(normal, bold=True)
    fitted: list[float | None] = []
    widened: list[float | None] = []
    fits_table = False
    for header in headers:
        width = autofit_width(header, bold, normal_font=normal, platform=p, drop_down=True)
        alone = text_width(header, bold, platform=p) + _HEADER_ROOM[p.name] * unit
        fits_table |= width - _AUTOFIT_EXTRA * unit >= max(default_width, alone)
        fitted.append(max(width, default_width + unit))
        widened.append(alone if alone > default_width else None)
    return ShowDetailsWidths(fits_table, tuple(fitted if fits_table else widened))


def pivot_label_width(
    text: str,
    font: FontSpec | None = None,
    *,
    level: int = 0,
    subtotal: bool = False,
    normal_font: FontSpec | None = None,
    platform: str | Platform | None = None,
) -> float:
    """The width in points Excel fits a column to for a pivot table's label.

    The label's autofit width and the room Excel leaves on its left: the cell padding of the
    label's own font, the expand button, and for each level down three spaces of the Normal font
    and half the button. The long-text bonus counts the label and its spaces, so the room can't
    be added to :func:`autofit_width` afterwards. The column is then its widest cell's.

    For a row label of a compact table with two row fields or more (the number past two plays no
    part), and, at level 0, for a label of the outer of two column fields. A table with one row
    field leaves no room, nor does a column field's total: those are ``autofit_width`` alone, as
    are the header cells, with ``drop_down=True``.

    The button's size follows the Normal font. On Windows it has a rule, captured from 8 to 24
    points. On the Mac the rule holds from 14 points; below that Excel's sizes follow none found,
    and only these captured fonts are known: Aptos Narrow, Arial, Arial Narrow, Calibri, Cambria,
    Courier New, Times New Roman and Verdana at each whole size from 8 to 13 points, Georgia 11
    and Tahoma 9 (CAPTURING.md section 2 item 125: 1,632 columns a platform under 98 fonts).

    Args:
        text: The label, one line.
        font: The label's font as drawn; ``None`` means the Normal font. A pivot style that
            draws outer labels bold measures them bold: pass the bold font.
        level: How many row fields are outside the label's: 0 for the outermost.
        subtotal: A subtotal at the bottom of its group, which takes its spaces and no button.
        normal_font: The workbook's Normal font; default ``("Calibri", 11)``.
        platform: ``"mac"``, ``"windows"`` or a :class:`Platform`; ``None`` means the default,
            ``"windows"``.

    Raises:
        LookupError: A font, style or size xlformat has no advances for
            (:func:`measured_fonts`), or, on the Mac, a Normal font under 14 points whose button
            is not captured (a subtotal needs none).
        ValueError: ``level`` is negative, ``text`` holds a carriage return, line feed or tab, or
            the platform is unknown.
    """
    if level < 0:
        msg = f"level counts from 0, the outermost row field, not {level}"
        raise ValueError(msg)
    p = check_platform(platform, "pivot_label_width", windows=True)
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
    if p.name == "mac":
        captured = MAC_BUTTONS.get(normal.name.lower(), {})
        if normal.size in captured:
            return captured[normal.size]
        if normal.size < _MAC_RULE_FROM:
            known = "; ".join(
                f"{name.title()} {', '.join(f'{size:g}' for size in sizes)}"
                for name, sizes in MAC_BUTTONS.items()
            )
            msg = (
                f"no pivot label width on the Mac under the Normal font {normal.name} "
                f"{normal.size:g}: the room Excel leaves for the expand button is not captured for "
                f"it. Under 14 points it is captured for: {known}"
            )
            raise LookupError(msg)
    row = round(row_metrics(normal, platform=p).height * p.scale)
    size = max(_LEAST_BUTTON, row // 2 - 1)
    if p.name == "mac":
        return size
    spaces = 3 * round(text_width(" ", normal, platform=p) * p.scale)
    if spaces <= _LEAST_BUTTON:
        return spaces - 1
    return _LEAST_BUTTON - 1 if row < _SMALL_ROW else min(size, spaces)
