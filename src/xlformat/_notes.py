"""Where Excel puts a note's box when it adds a note: ``note_metrics`` and ``NoteMetrics``.

The rule (CAPTURING.md section 2 item 111): a box of a fixed size in device units (pixels on
Windows, points on the Mac), its left edge 15 units past the cell's right edge and its top 10 units
above the cell's top, at least 2 from the sheet's top; past the sheet's last column it goes left of
the cell, and near its last row it moves up. Its anchor walks the sheet's columns and rows in
device units.
"""

from __future__ import annotations

import bisect
import math
from collections.abc import Iterable, Mapping
from dataclasses import dataclass

from xlformat._measure import DEFAULT_FONT, Font, FontSpec, file_column_metrics, row_metrics
from xlformat._platform import Platform, check_platform

LAST_COLUMN = 16384
LAST_ROW = 1048576
# the box's size, its gap from the cell, how far above the cell's top it starts, the least top,
# in device units (CAPTURING.md section 2 item 111)
_BOX = {"windows": (144, 79), "mac": (104, 69)}
_GAP, _ABOVE, _TOP = 15, 10, 2


@dataclass(frozen=True, slots=True)
class NoteMetrics:
    """Where Excel puts a note's box, in the order ``xlio.edit.NoteBox`` takes them.

    Attributes:
        anchor: The 8 numbers of the note's ``x:Anchor``: the left column and the offset into it,
            the top row and its offset, the right column and its offset, the bottom row and its
            offset. Columns and rows count from 0 here, as the file stores them; offsets are in
            device units (pixels on Windows, points on the Mac).
        left: The box's left edge, in points from the sheet's left.
        top: The box's top edge, in points from the sheet's top.
        width: The box's width in points.
        height: The box's height in points.
    """

    anchor: tuple[int, int, int, int, int, int, int, int]
    left: float
    top: float
    width: float
    height: float


class _Axis:
    """The columns or rows of a sheet in device units: a default size and the sizes that differ."""

    def __init__(self, default: float, sizes: dict[int, float], count: int) -> None:
        self.default, self.count = default, count
        self.indexes = sorted(sizes)  # 0-based
        self.sizes = [sizes[i] for i in self.indexes]
        self.extra: list[float] = []  # the sizes' differences from the default, summed
        total = 0.0
        for size in self.sizes:
            total += size - default
            self.extra.append(total)

    def start(self, index: int) -> float:
        """Where the 0-based ``index`` starts."""
        k = bisect.bisect_left(self.indexes, index)
        return index * self.default + (self.extra[k - 1] if k else 0.0)

    def size(self, index: int) -> float:
        k = bisect.bisect_left(self.indexes, index)
        found = k < len(self.indexes) and self.indexes[k] == index
        return self.sizes[k] if found else self.default

    def locate(self, position: float) -> tuple[int, int]:
        """(index, offset) of ``position``: the first index with a size whose span holds it."""
        low, high = 0, self.count - 1
        while low < high:  # the last index starting at or before the position
            middle = (low + high + 1) // 2
            if self.start(middle) <= position:
                low = middle
            else:
                high = middle - 1
        index = low
        while self.size(index) == 0 and index > 0:  # a hidden one holds nothing
            index -= 1
        return index, round(position - self.start(index))


def _row_units(height: float, platform: Platform) -> float:
    """A row's height in device units: whole pixels on Windows, whole points (cut) on the Mac."""
    if platform.name == "windows":
        return round(height * platform.scale)
    return float(math.floor(height))


def _font(spec: FontSpec | None) -> Font:
    if spec is None:
        return DEFAULT_FONT
    if isinstance(spec, Font):
        return spec
    if isinstance(spec, str):
        return Font(spec, 11.0)
    return Font(spec[0], float(spec[1]))


def note_metrics(
    row: int,
    column: int,
    *,
    column_widths: Mapping[int, float] | None = None,
    row_heights: Mapping[int, float] | None = None,
    hidden_columns: Iterable[int] = (),
    hidden_rows: Iterable[int] = (),
    base_col_width: float = 8,
    default_col_width: float | None = None,
    default_row_height: float | None = None,
    normal_font: FontSpec | None = None,
    platform: str | Platform | None = None,
) -> NoteMetrics:
    """Where Excel puts the box of a note it adds to the cell at ``row`` and ``column``.

    Excel draws a new note's box at a fixed size in device units (144 by 79 pixels on Windows at
    96 dpi, 108 by 59.25 points; 104 by 69 points on the Mac), whatever the workbook's fonts. Its
    left edge is 15 device units past the cell's right edge and its top 10 units above the cell's
    top, but at least 2 below the sheet's top; when the box would pass the sheet's last column it
    goes left of the cell instead, its right edge 15 units before the cell's left, and when it
    would pass the last row it moves up. Its anchor counts the columns and rows it starts and
    ends in, hidden ones taking no space. For a merged area, pass its first row and its last
    column: Excel measures the box from the area's top and right edges (CAPTURING.md section 2
    item 111, both platforms).

    Args:
        row: The cell's row, counting from 1.
        column: The cell's column, counting from 1.
        column_widths: The stored widths (``<col width>``) of the columns that have one, by column
            counting from 1; the others take the sheet's default.
        row_heights: The stored heights (``ht``, in points) of the rows that have one, by row
            counting from 1; the others take the sheet's default.
        hidden_columns: The hidden columns, counting from 1.
        hidden_rows: The hidden rows, counting from 1.
        base_col_width: The sheet's ``baseColWidth``, as :func:`file_column_metrics` takes it.
        default_col_width: The sheet's ``defaultColWidth``, or ``None`` for none.
        default_row_height: The sheet's default row height in points, or ``None`` for the Normal
            font's row (:func:`row_metrics`).
        normal_font: The workbook's Normal font; default ``("Calibri", 11)``.
        platform: ``"mac"``, ``"windows"`` or a :class:`Platform`; ``None`` means the default,
            ``"windows"``.

    Returns:
        The note's anchor, whose columns and rows count from 0 as the file stores them, and its
        box in points.

    Raises:
        ValueError: A row or column outside the sheet.
        LookupError: A Normal font the column or row model has not measured.
    """
    p = check_platform(platform, "note_metrics", windows=True)
    if not (1 <= row <= LAST_ROW and 1 <= column <= LAST_COLUMN):
        msg = f"no cell at row {row}, column {column}"
        raise ValueError(msg)
    normal = _font(normal_font)
    scale = p.scale

    def column_units(width: float | None) -> float:
        found = file_column_metrics(width, base_col_width=base_col_width,
                                    default_col_width=default_col_width,
                                    normal_font=normal, platform=p)  # fmt: skip
        return round(found.points * scale)

    default_height = (
        row_metrics(normal, platform=p).height if default_row_height is None else default_row_height
    )
    widths = {c - 1: column_units(w) for c, w in (column_widths or {}).items()}
    heights = {r - 1: _row_units(h, p) for r, h in (row_heights or {}).items()}
    widths.update({c - 1: 0.0 for c in hidden_columns})
    heights.update({r - 1: 0.0 for r in hidden_rows})
    columns = _Axis(column_units(None), widths, LAST_COLUMN)
    rows = _Axis(_row_units(default_height, p), heights, LAST_ROW)

    box_width, box_height = _BOX[p.name]
    left = columns.start(column) + _GAP  # past the cell's right edge
    if left + box_width > columns.start(LAST_COLUMN):
        left = columns.start(column - 1) - _GAP - box_width
    cell_top = rows.start(row - 1)
    top = max(cell_top - _ABOVE, _TOP)
    if top + box_height > rows.start(LAST_ROW):  # past the sheet's bottom: the box goes up
        bottom = min(cell_top + _ABOVE, rows.start(LAST_ROW - 1) + 8)
        top = bottom - box_height
    left_column, left_offset = columns.locate(left)
    top_row, top_offset = rows.locate(top)
    right_column, right_offset = columns.locate(left + box_width)
    bottom_row, bottom_offset = rows.locate(top + box_height)
    anchor = (left_column, left_offset, top_row, top_offset,
              right_column, right_offset, bottom_row, bottom_offset)  # fmt: skip
    return NoteMetrics(
        anchor=anchor,
        left=left / scale,
        top=top / scale,
        width=box_width / scale,
        height=box_height / scale,
    )
