"""Where Excel puts a note's box when it adds a note: ``note_metrics`` and ``NoteMetrics``.

The rule (CAPTURING.md section 2 item 111): a box of a fixed size in device units (pixels on
Windows, points on the Mac), its left edge 15 units past the cell's right edge and its top 10 units
above the cell's top, at least 2 from the sheet's top; past the sheet's last column it goes left of
the cell, and near its last row it moves up. Its anchor walks the sheet's columns and rows in
device units.
"""

from __future__ import annotations

from collections.abc import Iterable, Mapping
from dataclasses import dataclass

from xlformat._grid import LAST_COLUMN, LAST_ROW, SheetGrid
from xlformat._measure import FontSpec
from xlformat._platform import Platform, check_platform

# the box's size, its gap from the cell, how far above the cell's top it starts, the least top,
# in device units (CAPTURING.md section 2 item 111)
_BOX = {"windows": (144, 79), "mac": (104, 69)}
_GAP, _ABOVE, _TOP = 15, 10, 2


@dataclass(frozen=True, slots=True)
class NoteMetrics:
    """Where Excel puts a note's box, in the order ``xlio.edit.NoteBox`` takes them.

    ``NoteBox`` is xlio's (`its definition
    <https://github.com/sheetmill/xlio/blob/7e7bab51f74a5077bd510d3127c05b32efdc4822/src/xlio/_notes_write.py#L79>`__).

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
    grid = SheetGrid(
        column_widths=column_widths, row_heights=row_heights, hidden_columns=hidden_columns,
        hidden_rows=hidden_rows, base_col_width=base_col_width,
        default_col_width=default_col_width, default_row_height=default_row_height,
        normal_font=normal_font, platform=p,
    )  # fmt: skip
    columns, rows, scale = grid._columns, grid._rows, p.scale
    box_width, box_height = _BOX[p.name]
    left = columns.start(column) + _GAP  # past the cell's right edge
    if left + box_width > columns.start(LAST_COLUMN):
        left = columns.start(column - 1) - _GAP - box_width
    cell_top = rows.start(row - 1)
    top = max(cell_top - _ABOVE, _TOP)
    if top + box_height > rows.start(LAST_ROW):  # past the sheet's bottom: the box goes up
        bottom = min(cell_top + _ABOVE, rows.start(LAST_ROW - 1) + 8)
        top = bottom - box_height
    left_column, left_offset = columns.locate(left, 1)
    top_row, top_offset = rows.locate(top, 1)
    right_column, right_offset = columns.locate(left + box_width, 1)
    bottom_row, bottom_offset = rows.locate(top + box_height, 1)
    anchor = (left_column, left_offset, top_row, top_offset,
              right_column, right_offset, bottom_row, bottom_offset)  # fmt: skip
    return NoteMetrics(
        anchor=anchor,
        left=left / scale,
        top=top / scale,
        width=box_width / scale,
        height=box_height / scale,
    )
