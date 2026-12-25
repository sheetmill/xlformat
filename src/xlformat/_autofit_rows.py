"""The height Excel fits a row to on opening a file: ``autofit_height`` and ``RowCell``.

The rule (CAPTURING.md section 2 items 105 and 106; ARCHITECTURE.md section 11, beside
:func:`row_metrics`): every counted cell's font sets the row's largest
ascent and largest part below the baseline, a superscript or subscript by its own parts; wrapped
text is broken again by autofit's measure and takes the row model's lines; text turned to 90
degrees fits the row to its autofit width; the row is at least the Normal font's and at most
409.5 points. Accepted against the captures listed in ``tests/test_autofit_height.py``.
"""

from __future__ import annotations

import math
import re
from collections.abc import Callable
from dataclasses import dataclass, replace
from functools import lru_cache, partial
from itertools import accumulate
from typing import NamedTuple

from xlformat import _faces_windows
from xlformat._measure import (
    DEFAULT_FONT,
    Font,
    FontSpec,
    VerticalMetrics,
    autofit_unbroken,
    autofit_width,
    column_metrics,
    digit_width,
    glyph_measure,
    overhang,
    resolve_font,
    row_advances,
    row_metrics,
    small_on_windows,
    vertical_metrics,
    windows_accounting,
)
from xlformat._platform import Platform, check_platform

TALLEST_ROW = 409.5  # Excel stops a fitted row here
# Past the ppems of the Windows width tables, the families whose advances are the rule's of item 132
# (every captured one, but Aptos Narrow bold's middle dot from 60 points), and the largest ppem
# wrapped lines are captured at, 72 points (CAPTURING.md item 170)
_WIDE_FAMILIES = frozenset(
    {"Aptos Narrow", "Arial Black", "Calibri", "Candara", "Consolas", "Lucida Console", "Tahoma"}
)
_WIDEST_PPEM = 96
_ACCOUNTING = ("single_accounting", "double_accounting")

# A Calibri superscript's part of the row above the shared baseline, in points by whole size on
# the Mac and in pixels by ppem on Windows (the Mac's table read by ppem, carried on to ppem 53):
# captured in sheetmosaic's row_height_fitted (both platforms), groups styled and scripts
_SUPERSCRIPT_ABOVE = {
    10: 13, 11: 14, 12: 16, 13: 17, 14: 18, 15: 19, 16: 20, 17: 20, 18: 22, 19: 23, 20: 24,
    21: 25, 22: 27, 23: 27, 24: 29, 25: 30, 26: 31, 27: 32, 28: 34, 29: 34, 30: 36, 31: 37,
    32: 39, 33: 40, 34: 42, 35: 42, 36: 44, 37: 45, 38: 46, 39: 47, 40: 49,
}  # fmt: skip
_WINDOWS_SUPERSCRIPT_ABOVE = {
    **_SUPERSCRIPT_ABOVE,
    41: 49, 42: 51, 43: 52, 44: 53, 45: 54, 46: 56, 47: 56, 48: 57, 49: 58, 50: 59, 51: 60,
    52: 62, 53: 63,
}  # fmt: skip
# a Calibri subscript's part below the baseline on Windows at ppem 15, in pixels (the rule gives 5)
_WINDOWS_SUBSCRIPT_BELOW = {15: 6}


@dataclass(frozen=True, slots=True)
class RowCell:
    """One cell of a row, as :func:`autofit_height` fits the row to it.

    Attributes:
        text: The text the cell shows (a number as formatted); ``""`` for an empty cell, whose
            font still counts.
        font: The cell's font; ``None`` means the workbook's Normal font.
        wrap: Whether the text wraps (Excel's wrap flag; justified and distributed alignment
            wrap too, and a caller passes ``True`` for them).
        rotation: The text's angle in degrees, from -90 to 90 (a file's ``textRotation`` above
            90 is ``90 - value``); 0 for horizontal text.
        column_width: The column's width in Column Width dialog units, which a wrapped cell
            needs; ``None`` otherwise.
    """

    text: str = ""
    font: FontSpec | None = None
    wrap: bool = False
    rotation: float = 0
    column_width: float | None = None


def _font(spec: FontSpec | None, normal: Font) -> Font:
    if spec is None:
        return normal
    if isinstance(spec, Font):
        return spec
    if isinstance(spec, str):
        return Font(spec, 11.0)
    return Font(spec[0], float(spec[1]))


def _ascent(metrics: VerticalMetrics) -> float:
    """A cell's baseline below the row's top; only a drawing's is ``None``."""
    assert metrics.baseline_from_top is not None
    return metrics.baseline_from_top


@lru_cache(maxsize=1024)
def _face(font: Font, platform: Platform) -> tuple[float, float, float, float]:
    """(height, ascent, part below the baseline, accounting addition) of a plain font's row."""
    plain = replace(font, underline=None, vert_align=None)
    if platform.name == "windows":
        found = vertical_metrics(plain, platform=platform)
        height, ascent = found.font_height, _ascent(found)
        return height, ascent, height - ascent, windows_accounting(font, platform)
    rows = row_metrics(font, platform=platform)
    ascent = _ascent(vertical_metrics(plain, platform=platform))
    return (
        rows.height - rows.accounting_height,
        ascent,
        rows.font_height - ascent,
        (rows.accounting_height),
    )


def _ppem_size(em: int) -> float:
    """The smallest whole or half point size whose ppem is ``em``."""
    return math.ceil((em - 0.5) * 1.5) / 2


def _parts(font: Font, platform: Platform) -> tuple[float, float]:
    """(ascent, part below the baseline with any accounting addition) of a font in a row."""
    if font.vert_align is None:
        _, ascent, below, extra = _face(font, platform)
        return ascent, below + extra
    windows = platform.name == "windows"
    if windows:  # the Mac's rule in pixels, by ppem
        s = math.floor(font.size * 4 / 3 + 0.5)
        unit, whole_size = 0.75, _ppem_size(s)
    else:
        s, unit = math.ceil(font.size), 1.0
        whole_size = float(s)
    drawn, raised, lowered = math.floor(2 * s / 3 + 0.5), s // 2, s // 5
    drawn_size = _ppem_size(drawn) if windows else float(drawn)
    _, ascent, below, extra = _face(replace(font, size=whole_size, vert_align=None), platform)
    small = _face(replace(font, size=drawn_size, vert_align=None, underline=None), platform)
    calibri = font.name.lower() == "calibri"
    if font.vert_align == "superscript":
        table = _WINDOWS_SUPERSCRIPT_ABOVE if windows else _SUPERSCRIPT_ABOVE
        above = unit * table[s] if calibri and s in table else unit * raised + small[1]
        return above, below + extra
    if windows and calibri and s in _WINDOWS_SUBSCRIPT_BELOW:
        under = unit * _WINDOWS_SUBSCRIPT_BELOW[s]
    else:
        under = unit * lowered + small[2]
    return ascent + under - below, under + extra


@dataclass(frozen=True, slots=True)
class WrappedLine:
    """One line of a wrapped text, as :func:`wrap_lines` breaks it.

    Attributes:
        text: The line, without the spaces it was broken at or that end the text.
        width: The line's :func:`autofit_width` in points: the column AutoFit gives a cell whose
            widest line this is; 0.0 for an empty line.
    """

    text: str
    width: float


# only a space ends a word: a tab or a carriage return is a character of it (CAPTURING.md item 131)
_WORD = re.compile(r"[^ ]+")


class _Rule(NamedTuple):
    """What wrapping needs of a font under a Normal font, in points but for ``period``."""

    unit: float  # a device unit
    period: int  # the device units between two steps of the long-text bonus
    lean: float  # an italic font's overhang: a line breaks on autofit_width less one (item 110)
    summed: tuple[Callable[[str], float], Callable[[float], float]] | None
    shown: Callable[[str], float]  # a text's advances in device units


@lru_cache(maxsize=256)
def _rule(font: Font, normal: Font, platform: Platform) -> _Rule:
    step, unit = (4, 0.75) if platform.name == "windows" else (5, 1.0)  # digits a bonus step takes
    return _Rule(
        unit,
        round(digit_width(normal, platform=platform) / unit) * step,
        overhang(font, platform=platform),
        row_advances(font, normal, platform),
        glyph_measure(font, platform),
    )


@lru_cache(maxsize=1024)
def _column_points(column_width: float, normal: Font, platform: Platform) -> float:
    return column_metrics(column_width, normal, platform=platform).points


def _wrap(
    text: str,
    budget: float,
    font: Font,
    normal: Font,
    platform: Platform,
    *,
    whole_points: bool,
    autofit: bool = False,
) -> list[tuple[str, float | None]]:
    """The lines Excel wraps ``text`` into in a column of ``budget`` points.

    By autofit's measure (``autofit_width``: advances, padding and the long-text bonus), a line
    kept while it is at most the column's points, the bonus taken only strictly past a step; a
    word joins a line when the line up to the word fits, the spaces after it not counted, and
    spaces ending a paragraph never start a line; a word wider than the column is broken between
    characters. An italic font's line counts one of its two overhangs, on both platforms. A tab
    and a carriage return are characters of their word, with the widths autofit gives them.

    On the Mac a fitted row counts every glyph in whole points (``whole_points``), where AutoFit's
    own lines sum a text holding a tab, a carriage return or a character outside ASCII unrounded,
    as ``autofit_width`` does (CAPTURING.md item 165).

    Each line comes with its :func:`autofit_width` where the sums below give it, or ``None``.
    """
    unit, period, lean, summed, shown = _rule(font, normal, platform)
    scale = platform.scale
    windows = platform.name == "windows"

    def width(line: str) -> float:
        found = autofit_unbroken(line, font, normal, platform, whole_points=whole_points)
        if autofit or line.isascii() or not small_on_windows(font, platform):
            found -= lean  # a row under 8 points keeps a line past ASCII's one (item 144)
        counted = round((shown(line) / scale + lean) / unit)
        if counted >= 3 * period and counted % period == 0:  # exactly on a step
            found -= unit
        return found

    # a line's width is a sum over its glyphs, but for AutoFit's own lines on the Mac: a running
    # sum gives any part of a paragraph at once
    if not (whole_points or windows):
        summed = None
    # the sum is autofit_width's too, but for the Mac's texts that it adds up unrounded
    exact = summed is not None and (
        windows or (text.isascii() and "\t" not in text and "\r" not in text)
    )
    lines: list[tuple[str, float | None]] = []
    for paragraph in text.split("\n"):
        paragraph = paragraph.rstrip(" ")
        if summed is None:
            part_wide: Callable[[int, int], bool] = partial(_wider_by, width, paragraph, budget)
            lines += [(paragraph[a:b], None) for a, b in _spans(paragraph, part_wide)]
            continue
        glyph, points = summed
        sums = [0.0, *accumulate(map(glyph, paragraph))]
        wide = _wider(paragraph, sums, budget, points, scale, unit, period, lean, shown)
        lines += [
            (paragraph[a:b], points(sums[b] - sums[a]) if exact and b > a else None)
            for a, b in _spans(paragraph, wide)
        ]
    return lines


def _spans(paragraph: str, wide: Callable[[int, int], bool]) -> list[tuple[int, int]]:
    """Where each line of a paragraph starts and ends, ``wide`` telling a part too wide."""
    spans = []
    start = end = 0  # the line so far is paragraph[start:end]
    for word in _WORD.finditer(paragraph):
        word_start, word_end = word.span()
        if end > start and wide(start, word_end):
            spans.append((start, end))
            start = word_start
        elif end == start:
            start = word_start
        end = word_end
        while end - start > 1 and wide(start, end):
            cut = end - start - 1
            while cut > 1 and wide(start, start + cut):
                cut -= 1
            spans.append((start, start + cut))
            start += cut
    spans.append((start, end))
    return spans


def _wider_by(width: Callable[[str], float], paragraph: str, budget: float, a: int, b: int) -> bool:
    return width(paragraph[a:b]) > budget


def _wider(
    paragraph: str,
    fitted: list[float],
    budget: float,
    points: Callable[[float], float],
    scale: float,
    unit: float,
    period: int,
    lean: float,
    shown: Callable[[str], float],
) -> Callable[[int, int], bool]:
    """Whether a part of the paragraph is wider than the column, from its running sums."""
    # most parts are far from the budget: past what a line without a bonus could be, or below what
    # one with the largest could
    bare = points(0) - lean
    surely_wide = (budget - bare + unit) * scale + 1
    surely_fits = (budget - bare) * scale * period / (period + 1) - 1

    def wide(a: int, b: int) -> bool:
        advances = fitted[b] - fitted[a]
        if advances > surely_wide:
            return True
        if advances <= surely_fits:
            return False
        found = points(advances) - lean
        counted = round((shown(paragraph[a:b]) / scale + lean) / unit)
        if counted >= 3 * period and counted % period == 0:  # exactly on a step
            found -= unit
        return found > budget

    return wide


def wrap_lines(
    text: str,
    column_width: float,
    font: FontSpec | None = None,
    *,
    normal_font: FontSpec | None = None,
    platform: str | Platform | None = None,
    autofit: bool = False,
) -> tuple[WrappedLine, ...]:
    """The lines Excel wraps ``text`` into in a column ``column_width`` wide, and their widths.

    A word joins a line when the line up to the word, measured as :func:`autofit_width` measures it,
    is at most the column's points (on the Mac every glyph counts in whole points here, while
    :func:`autofit_width` sums a text holding a tab, a carriage return or a character outside ASCII
    unrounded: CAPTURING.md section 2 item 165); the spaces at a break and at the end of the text
    belong to no line; an explicit line break starts a line (an empty one between two breaks); a
    word wider than the column is broken between characters. An italic line is measured with one of
    the two overhangs :func:`autofit_width` adds. :func:`autofit_height` fits a wrapped cell's row
    to as many lines as this gives. Each line's ``width`` is its :func:`autofit_width`: Excel's
    AutoFit gives a wrapped cell's column its widest line as wrapped at the column's current width
    (a row Excel has not refitted since the width changed keeps the lines of the width it was fitted
    at). With ``autofit=True`` the lines are those AutoFit lays out, by :func:`autofit_width`
    itself: at the column's width, or, when they would need a row taller than Excel's 409.5-point
    maximum, at the narrowest width at which they fit under it; AutoFit's width is then their widest
    line. CAPTURING.md section 2 items 109 and 110: every captured row and AutoFit width on both
    platforms but the three groups QUIRKS.md lists: a column of two characters or fewer (one Mac
    check), AutoFit of an upright Calibri 11 cell whose row would pass the maximum (a pixel or two
    wider in Excel on Windows, a few points narrower on the Mac), and the Mac's rows within a few
    points of the maximum.

    Args:
        text: The cell's text (for a formatted cell, its ``autofit_text``); carriage returns
            and tabs count in a line's width as :func:`autofit_width` measures them
            elsewhere, are no place to break, and are left out of the lines' ``text`` (a tab is
            a space there).
        column_width: The column's width in Column Width dialog units.
        font: The cell's font; ``None`` is the Normal font.
        normal_font: The workbook's Normal font; default ``("Calibri", 11)``.
        platform: ``"mac"``, ``"windows"`` or a :class:`Platform`; ``None`` means the default,
            ``"windows"``.
        autofit: The lines as Excel's AutoFit lays them out, widened past the column when the
            row would pass 409.5 points.

    Raises:
        LookupError: A font xlformat has no advances for (:func:`measured_fonts`), or on Windows
            a font over 72 points, or over 24 in a family other than Aptos Narrow, Arial Black,
            Calibri, Candara, Consolas, Lucida Console and Tahoma (item 170).
        ValueError: A ``column_width`` that is not positive.
    """
    p = check_platform(platform, "wrap_lines", windows=True)
    if not column_width > 0:
        msg = f"column_width must be positive, not {column_width!r}"
        raise ValueError(msg)
    normal = _font(normal_font, DEFAULT_FONT)
    f = _font(font, normal)
    _measured_widths(f, p)
    f, normal = resolve_font(f, p), resolve_font(normal, p)  # the faces, for an alias
    budget = _column_points(column_width, normal, p)
    lines = _wrap(text, budget, f, normal, p, whole_points=not autofit, autofit=autofit)
    if autofit:
        lines = _under_the_cap(text, budget, lines, f, normal, p)
    return tuple(
        WrappedLine(
            _shown(line),
            points
            if points is not None
            else autofit_unbroken(line, f, normal, p, wrapped=True)
            if line
            else 0.0,
        )
        for line, points in lines
    )


def _shown(line: str) -> str:
    return line.replace("\r", "").replace("\t", " ").strip(" ")


def _under_the_cap(
    text: str,
    budget: float,
    lines: list[tuple[str, float | None]],
    font: Font,
    normal: Font,
    platform: Platform,
) -> list[tuple[str, float | None]]:
    """The lines AutoFit lays out (CAPTURING.md item 110).

    Those at ``budget`` points, or, when they would need a row past 409.5 points, those at the
    narrowest column, in whole device units, whose row fits.
    """
    one = autofit_height([RowCell("x", font, wrap=True, column_width=255)], normal_font=normal,
                         platform=platform)  # fmt: skip
    two = autofit_height([RowCell("x\nx", font, wrap=True, column_width=255)],
                         normal_font=normal, platform=platform)  # fmt: skip

    def fits(count: int) -> bool:
        return one + (count - 1) * (two - one) <= TALLEST_ROW

    if fits(len(lines)):
        return lines

    def wrap(units: int) -> list[tuple[str, float | None]]:
        return _wrap(text, units * unit, font, normal, platform, whole_points=False)

    unit = 1 / platform.scale  # a device unit in points
    low = round(budget / unit)  # in device units: too narrow
    paragraphs = text.split("\n")
    widest = max(
        autofit_unbroken(part, font, normal, platform) for part in paragraphs if part.strip()
    )
    high = max(low + 1, math.ceil(widest / unit))  # one line a paragraph
    if not fits(len(wrap(high))):
        return wrap(high)
    while high - low > 1:
        middle = (low + high) // 2
        if fits(len(wrap(middle))):
            high = middle
        else:
            low = middle
    return wrap(high)


def _measured_widths(font: Font, platform: Platform) -> None:
    """On Windows a cell measured by its width needs advances that are Excel's to the pixel.

    To the width tables' last ppem every family's are; past it those of ``_WIDE_FAMILIES``.
    """
    if platform.name != "windows":
        return
    ppem = math.floor(font.size * 4 / 3 + 0.5)
    highest = _faces_windows.PPEMS[-1]
    if ppem <= highest:
        return
    known = resolve_font(font, platform).name in _WIDE_FAMILIES
    if not known or ppem > _WIDEST_PPEM:
        msg = (
            f"no row fit on Windows for wrapped or turned text in {font.name} {font.size:g} "
            f"(ppem {ppem}): its lines are captured to ppem {_WIDEST_PPEM if known else highest}"
        )
        raise LookupError(msg)


def autofit_height(
    cells: list[RowCell] | tuple[RowCell, ...],
    *,
    normal_font: FontSpec | None = None,
    platform: str | Platform | None = None,
    thick_top: bool = False,
    thick_bottom: bool = False,
    row_font: FontSpec | None = None,
) -> float:
    """The height Excel fits a row holding ``cells`` to, in points.

    What Excel gives a row without a stored height when it opens the file (the AutoFit command
    is not captured): the Normal font's row at least, every cell's font (an empty cell's too) by
    its largest ascent and its largest part below the baseline, a superscript or subscript by
    its own parts, wrapped text in the row model's lines (:func:`row_metrics`) after breaking it
    again by autofit's measure, and text turned to 90 degrees by its autofit width; at most
    409.5 points. Whole points on the Mac, whole pixels on Windows (CAPTURING.md section 2 item
    105, from sheetmosaic's captures).

    Wrapping breaks at spaces and explicit line breaks: a line stays while its
    :func:`autofit_width` is at most the column's points (the long-text bonus taken only
    strictly past a step, and on the Mac every glyph in whole points, those outside ASCII too:
    item 165), a word joins a line when the line up to the word fits (the space
    after it is not counted), and a word wider than the column is broken between characters.
    Text turned to 90 or -90 degrees on one line counts by its width alone, its own font not;
    wrapped turned text counts by its font alone.

    The caller decides which cells count, as Excel does: a cell merged across rows counts in no
    row; one merged across columns counts its font and not its lines (pass ``wrap=False``); a
    hidden column's cell does not count. A cell without a record takes the row's style if the
    row has one (``row_font``), else its column's style if the column has one, else the Normal
    font: pass each styled column the row has no cell in as an empty cell in the column's font
    when the row has no style, wherever the column is (CAPTURING.md section 2 item 119). A row
    with a style of its own counts the style's font (``row_font``) where a row without one counts
    the Normal font, so it can fit lower than the default row (item 117). Whether a row is
    fitted at all (a stored height with ``customHeight``) is the caller's too.

    Args:
        cells: The row's cells.
        normal_font: The workbook's Normal font; default ``("Calibri", 11)``.
        platform: ``"mac"``, ``"windows"`` or a :class:`Platform`; ``None`` means the
            default, ``"windows"``.
        thick_top: The row is marked ``thickTop`` in the file: one device unit (a point on the
            Mac, a pixel on Windows) more, as :func:`row_metrics` says.
        thick_bottom: The row is marked ``thickBot``: one device unit more.
        row_font: The font of the row's own style, for a row that has one (``<row s>`` with
            ``customFormat``): it takes the Normal font's place in the row's height, while
            column widths, wrapping and a cell whose ``font`` is ``None`` stay in the Normal
            font. ``None``: the row has no style of its own.

    Raises:
        LookupError: A font or size the row model has not measured, text at an angle other
            than 0, 90 and -90 degrees (Excel's fit there is not captured to the point), or on
            Windows wrapped or turned text in a font over 72 points, or over 24 in a family
            :func:`wrap_lines` does not list.
        ValueError: A wrapped cell with text but without a positive ``column_width``.
    """
    p = check_platform(platform, "autofit_height", windows=True)
    normal = _font(normal_font, DEFAULT_FONT)
    floor = normal if row_font is None else _font(row_font, normal)  # the row's absent cells
    height = row_metrics(_plain(floor, p), platform=p).height
    ascent, below = _parts(floor, p)
    cell_fonts: list[Font] = []
    wrapped: list[tuple[Font, int]] = []
    lined = 0.0
    for cell in cells:
        font = _font(cell.font, normal)
        turned = cell.rotation != 0
        if turned and abs(cell.rotation) != 90:
            msg = f"no row fit for text at {cell.rotation:g} degrees: captured at 0, 90 and -90"
            raise LookupError(msg)
        if turned and cell.text and not cell.wrap:  # its width alone
            _measured_widths(font, p)
            found = autofit_width(cell.text.replace("\t", " "), font, normal_font=normal,
                                  platform=p)  # fmt: skip
            height = max(height, min(TALLEST_ROW, found))
            continue
        a, b = _parts(font, p)
        ascent, below = max(ascent, a), max(below, b)
        if cell.wrap and cell.text and not turned:
            if cell.column_width is None or cell.column_width <= 0:
                msg = "a wrapped cell needs a positive column_width"
                raise ValueError(msg)
            _measured_widths(font, p)
            budget = column_metrics(cell.column_width, normal, platform=p).points
            faces = resolve_font(font, p), resolve_font(normal, p)  # for an alias
            count = len(_wrap(cell.text, budget, *faces, p, whole_points=True))
            wrapped.append((font, count))
            face_height, _, _, extra = _face(font, p)
            leading = 0.0 if p.name == "windows" else 1.0
            one = face_height + extra  # a line; several add the leading each
            lined = max(lined, one if count == 1 else count * (one + leading))
        else:
            cell_fonts.append(font)
    height = max(height, ascent + below, lined)
    if wrapped:
        model = row_metrics(
            _plain(floor, p),
            cell_fonts=[_plain(f, p) for f in cell_fonts],
            wrapped=[(_plain(f, p), n) for f, n in wrapped],
            platform=p,
        )
        height = max(height, model.height)
    # each mark a device unit (CAPTURING.md section 2 item 114); the maximum still holds
    height += (thick_top + thick_bottom) / p.scale
    return min(height, TALLEST_ROW)


def _plain(font: Font, platform: Platform) -> Font:
    """The font as the row model takes it: no script, and on Windows no accounting underline."""
    if platform.name == "windows" and font.underline in _ACCOUNTING:
        return replace(font, underline=None, vert_align=None)
    return replace(font, vert_align=None)
