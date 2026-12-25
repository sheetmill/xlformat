"""Turn render pieces into text and a ``FormattedCell``, applying the width decision.

``ARCHITECTURE.md`` section 8: both width modes are a measure function plus a width in its
units. A ``*`` fill repeats its character until the text measures the width (the last fill in a
section wins); ``_x`` pads measure as one space; ``General`` reduces its digits before it
overflows; numbers, dates and booleans that still do not fit become a run of ``#`` that fills
the width, text never does.
"""

from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal
from typing import Literal

from xlformat._measure import MAX_TEXT, Measure, character_measure, general_cost
from xlformat._number import GENERAL_SMALL, general_fallback, general_text_fitting
from xlformat._parser import Piece

Align = Literal["left", "right", "center"]


@dataclass(frozen=True, slots=True)
class FormattedCell:
    """What Excel shows for one cell: the text and the display information around it.

    Attributes:
        text: What the cell shows under the given width.
        full_text: The width-less rendering; always set. It is what copy and paste gives, except
            that a Buddhist-year code shows the Buddhist year here, as the sheet does, where
            Excel's clipboard gives the plain year.
        color: Section color, ``'Red'`` ... ``'Color56'``, or ``None``.
        align: Excel's default horizontal alignment: by value kind, and ``left`` for a number
            through a format with only a text section (``@``).
        fill: ``(index, char)`` of a ``*`` fill in ``text``, or ``None``.
        overflow: True when ``text`` is a run of ``#``.
        autofit_text: The text Excel's autofit measures, for :func:`autofit_width`:
            ``full_text`` with each space that stands for another character written as it, and
            fills left out: an ``_x`` pad as ``x``, the blank of a ``?`` as ``0`` (the separator
            blank beside one as a comma), and a fraction ``# ?/?`` leaves blank as the ``0/1`` it
            hides. The same as ``full_text`` for a format without pads or blanks.
    """

    text: str
    full_text: str
    color: str | None
    align: Align
    fill: tuple[int, str] | None
    overflow: bool
    autofit_text: str


_ZERO_BELOW = Decimal("0.5")
_ZERO_UNDER = Decimal(10000)
_LEADING_DIGIT_LIMIT = Decimal(5)
OVERFLOW_WIDTH = 255  # Excel's widest column; the clipboard shows this many '#'


def _hashes(width: float | None, measure: Measure, general: bool = False) -> str:
    """As many ``#`` as fit, at most 255.

    None in a column too narrow for one, except that General always shows one
    (``column_narrow``, ``limits``; CAPTURING.md section 2 item 28).
    """
    if width is None:
        return "#" * OVERFLOW_WIDTH
    # a `#` is at least a unit wide: at 1 point a column of 8 shows 8 (tiny_normal suites)
    count = min(max(int(width // (measure("#") or 1.0)), 0), MAX_TEXT)
    return "#" * max(count, 1 if general else 0)


def _zero_without_room(a: Decimal) -> bool:
    """Whether a General with less than one character left shows ``0`` rather than nothing.

    Zero; from 0.0001 to under 0.5; and from 1 to under 10,000 with a leading digit under 5, so
    ``( General )`` with -1.5 or -0.05 at 2.67 units is ``( 0 )``, with -5 or -0.5 a ``#`` run.
    """
    if a == 0:
        return True
    if a < 1:
        return GENERAL_SMALL <= a < _ZERO_BELOW
    return a < _ZERO_UNDER and a.scaleb(-a.adjusted()) < _LEADING_DIGIT_LIMIT


def overflow(
    color: str | None,
    width: float | None = None,
    full_text: str | None = None,
    measure: Measure = character_measure,
    general: bool = False,
    autofit_text: str | None = None,
) -> FormattedCell:
    """A value the section cannot show: a ``#`` run filling the width (255 without a width)."""
    text = _hashes(width, measure, general)
    # full_text is always the width-less rendering: 255 '#' for a value the section cannot show
    full = _hashes(None, measure) if full_text is None else full_text
    autofit = full if autofit_text is None else autofit_text
    return FormattedCell(text, full, color, "right", None, True, autofit)


def _join(pieces: list[Piece], general: str | None) -> tuple[str, tuple[int, str] | None]:
    """Text with pads as one space and fills left out; the last fill's position and character.

    An unfilled ``?`` is a pad too (``_number.BLANK``).
    """
    parts: list[str] = []
    position = 0
    fill: tuple[int, str] | None = None
    for kind, text in pieces:
        if kind == "pad":
            parts.append(" ")
            position += 1
        elif kind == "fill":
            fill = (position, text)  # Excel honors the last fill in a section
        else:
            piece = general if (kind == "general" and general is not None) else text
            parts.append(piece)
            position += len(piece)
    return "".join(parts), fill


def _join_full(pieces: list[Piece]) -> tuple[str, str, tuple[int, str] | None]:
    """``_join`` without a General text, and the text autofit measures, in one pass.

    The second text has each pad as its character (CAPTURING.md section 2 item 108).
    """
    parts: list[str] = []
    position = 0
    fill: tuple[int, str] | None = None
    pads: list[tuple[int, str]] | None = None
    for kind, text in pieces:
        if kind == "pad":
            if pads is None:
                pads = []
            pads.append((len(parts), text))
            parts.append(" ")
            position += 1
        elif kind == "fill":
            fill = (position, text)  # Excel honors the last fill in a section
        else:
            parts.append(text)
            position += len(text)
    full = "".join(parts)
    if pads is None:
        return full, full, fill
    for index, char in pads:
        parts[index] = char
    return full, "".join(parts), fill


def assemble(
    pieces: list[Piece],
    color: str | None,
    align: Align,
    *,
    width: float | None = None,
    measure: Measure = character_measure,
    overflows: bool = True,
    general_value: Decimal | None = None,
    units: float | None = None,
    general_format: bool = False,
    cap_fill: bool = False,
    point: str = ".",
) -> FormattedCell:
    """Join pieces and apply the width decision.

    ``general_value`` is the number behind a ``general`` piece, for digit reduction, which
    Excel does by characters against the column width in ``units`` (``general_cost``), not by
    glyph widths; ``overflows`` is False for text, which never becomes a ``#`` run.
    ``general_format`` is True for the plain format ``General`` itself, as opposed to a General
    section (colored, among others or among literals) or a number through a text format.
    ``cap_fill`` stops a fill at 255 characters in all (Excel for Windows) where the Mac shows a
    ``#`` run. ``point`` is the decimal separator a ``general`` piece shows.
    """
    if point != "." and general_value is not None:
        pieces = [(k, t.replace(".", point)) if k == "general" else (k, t) for k, t in pieces]
    full_text, autofit, fill = _join_full(pieces)
    if overflows and len(full_text) > MAX_TEXT:
        # Excel shows at most 255 characters: 1E+300 under '0' is 301 digits and shows a run of
        # 255 '#' without a width as well as in any column (limits)
        return overflow(color, width, None, measure, general=general_value is not None)
    if width is None:
        return FormattedCell(full_text, full_text, color, align, fill, False, autofit)
    general: str | None = None
    one_kept = False  # the General format kept one character with less than one left
    has_general = general_value is not None and any(k == "general" for k, _ in pieces)
    if has_general:
        assert general_value is not None
        # The General token's budget is the column width in units less what the literals (and
        # the sign) take, in digit units of this measure: '( ' and ' )' cost 1.67 in Excel mode
        # and 4 in character mode. The number itself is counted by characters (general_cost).
        total_units = width if units is None else units
        digit = measure("0") or 1.0  # at least a unit, as the column's
        rest, _ = _join([p for p in pieces if p[0] != "general"], None)
        # rounded: 8.17 units less ' units' (25 / 6) is 4.0, not 3.999..., and fits '3.14'
        budget = round(total_units - measure(rest) / digit, 9)
        a = abs(general_value)
        if general_format and budget < 1 and (a == 0 or a >= GENERAL_SMALL):
            # the General format keeps one character with less than one left: 1 and 0.5 show
            # '1' in a 1-point column, 12 and -1 are '#' (column_narrow); a value below 0.0001
            # gets no form (1E-05 in a Calibri 14 cell at width 1 is '#', general_cell_font)
            budget = 1.0
            one_kept = True
        cost = general_cost(measure("-") / digit)
        if budget < 1:
            # not one character left: zero or nothing, by the magnitude (general_sign_narrow)
            general = "0" if _zero_without_room(a) else None
        else:
            general = general_text_fitting(general_value, budget, cost)
        if general is None:
            # nothing fits by characters: the shortest form shows if its glyphs fit the column
            # (1E+06 at 4.67 units, -1E+05x at 6), else the '#' run (general_points suites);
            # the General format keeps the integer on a tie, a General section the scientific
            general = general_fallback(general_value, prefer_integer=general_format)
            general = general.replace(".", point)
            text, _ = _join(pieces, general)
            if measure(text) > width:
                return overflow(
                    color, width, full_text, measure, general=general_format, autofit_text=autofit
                )
        if not general_format and general.strip("-") == "0":
            # a negative whose General reduced to zero drops its sign, and a '-' literal just
            # before the General: General"x" with -0.001 at width 6 shows "0x"
            # (numeric_core_width), General;-General with -0.05 at width 1 shows "0"
            # (general_literals_points), [Red]General and @ show "0" (cell_font_numeric); the
            # General format keeps "-0" (width_general)
            general = "0"
            k = next(i for i, p in enumerate(pieces) if p[0] == "general")
            pieces = [
                p
                for i, p in enumerate(pieces)
                if p[0] != "sign" and not (i == k - 1 and p == ("lit", "-"))
            ]
        general = general.replace(".", point)
    text, fill = _join(pieces, general)
    if fill is not None:
        advance = measure(fill[1])
        # a character without a width fills nothing (CAPTURING.md section 2 item 142)
        count = int((width - measure(text)) // advance) if advance > 0 else 0
        if count > 0:
            position, char = fill
            if cap_fill:
                count = min(count, MAX_TEXT - len(text))
            text = text[:position] + char * count + text[position:]
            if len(text) > MAX_TEXT:
                # more than 255 characters with the fill: a '#' run, text too (limits)
                return overflow(
                    color, width, full_text, measure, general=general_format, autofit_text=autofit
                )
        else:
            fill = None
    # Every General text must fit by glyph width too ('0 units' at width 1 is '#'; 1E+06 in
    # Arial 10 at 5 units is 31 points of 30, '#####', column_file_arial10), except the one
    # character the General format keeps ('1' shows in a 1-point column)
    if overflows and not (has_general and one_kept) and measure(text) > width:
        return overflow(
            color, width, full_text, measure, general=general_format, autofit_text=autofit
        )
    return FormattedCell(text, full_text, color, align, fill, False, autofit)
