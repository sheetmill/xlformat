"""A sheet's columns and rows in each platform's device units: ``SheetGrid`` and ``DrawingAnchor``.

Excel places a drawing (a picture, a note's box) by walking the sheet's columns and rows in
device units: pixels on Windows, points on the Mac. A column is ``file_column_metrics``' width in
whole device units; a row is its height cut to whole device units; a hidden column or row takes
no space (CAPTURING.md section 2 items 111 to 113).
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
_EMU_PER_INCH = 914400
_EMU_PER_POINT = 12700


@dataclass(frozen=True, slots=True)
class DrawingAnchor:
    """Where a drawing is, in the units of a drawing part: its two-cell anchor and its box.

    Attributes:
        from_: The top-left corner: ``(column, column_offset, row, row_offset)``, the column and
            row counting from 0 as the file stores them, the offsets in EMUs into them.
        to: The bottom-right corner, in the same form.
        left: The drawing's left edge, in EMUs from the sheet's left (``a:off x``).
        top: Its top edge, in EMUs from the sheet's top (``a:off y``).
        width: Its width in EMUs (``a:ext cx``).
        height: Its height in EMUs (``a:ext cy``).
    """

    from_: tuple[int, int, int, int]
    to: tuple[int, int, int, int]
    left: int
    top: int
    width: int
    height: int


class _Axis:
    """The columns or rows of a sheet in device units: a default size and the sizes that differ."""

    __slots__ = ("count", "default", "extra", "indexes", "sizes")

    def __init__(self, default: int, sizes: Mapping[int, int], count: int) -> None:
        self.default, self.count = default, count
        self.indexes = sorted(i for i in sizes if 0 <= i < count)  # 0-based
        self.sizes = [sizes[i] for i in self.indexes]
        self.extra: list[int] = []  # the sizes' differences from the default, summed
        total = 0
        for size in self.sizes:
            total += size - default
            self.extra.append(total)

    def start(self, index: int) -> int:
        """Where the 0-based ``index`` starts, in device units."""
        k = bisect.bisect_left(self.indexes, index)
        return index * self.default + (self.extra[k - 1] if k else 0)

    def size(self, index: int) -> int:
        k = bisect.bisect_left(self.indexes, index)
        found = k < len(self.indexes) and self.indexes[k] == index
        return self.sizes[k] if found else self.default

    def end(self) -> int:
        return self.start(self.count)

    def locate(self, position: int, unit: int) -> tuple[int, int]:
        """(index, offset) of ``position``, in ``unit`` parts of a device unit.

        The index is found from the position cut to whole device units: the index that whole
        position falls in, or on a boundary the first index starting there, hidden or not; at the
        end the last index at its full size. The offset is the exact remainder, so a position less
        than a device unit past a hidden index's start lies in the hidden index, past its size.
        """
        whole = position // unit
        low, high = 0, self.count - 1
        while low < high:  # the last index starting at or before the whole position
            middle = (low + high + 1) // 2
            if self.start(middle) <= whole:
                low = middle
            else:
                high = middle - 1
        while low > 0 and self.start(low - 1) == whole:  # hidden ones start there too
            low -= 1
        return low, position - self.start(low) * unit

    def onto_hidden(self, position: int, unit: int) -> int:
        """``position``, or the start of the hidden index it lies in (:meth:`locate`)."""
        index, offset = self.locate(position, unit)
        return position - offset if self.size(index) == 0 else position


def _font(spec: FontSpec | None) -> Font:
    if spec is None:
        return DEFAULT_FONT
    if isinstance(spec, Font):
        return spec
    if isinstance(spec, str):
        return Font(spec, 11.0)
    return Font(spec[0], float(spec[1]))


class SheetGrid:
    """A sheet's columns and rows as Excel walks them to place a drawing; built once per sheet.

    The arguments are a sheet's own, as its XML stores them: ``<col width hidden>`` for
    ``column_widths`` and ``hidden_columns``, ``<row ht hidden>`` for ``row_heights`` and
    ``hidden_rows``, ``<sheetFormatPr baseColWidth defaultColWidth defaultRowHeight>`` for the
    defaults, and the workbook's Normal style's font. A grid is not changed once built.

    Args:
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

    Raises:
        LookupError: A Normal font the column or row model has not measured.
    """

    __slots__ = ("_columns", "_emu", "_platform", "_rows", "_scale")

    def __init__(
        self,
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
    ) -> None:
        p = check_platform(platform, "SheetGrid", windows=True)
        normal = _font(normal_font)
        scale = p.scale

        def column_units(width: float | None) -> int:
            found = file_column_metrics(width, base_col_width=base_col_width,
                                        default_col_width=default_col_width,
                                        normal_font=normal, platform=p)  # fmt: skip
            return round(found.points * scale)

        def row_units(height: float) -> int:  # whole device units, cut
            return math.floor(height * scale + 1e-9)

        if default_row_height is None:
            default_row_height = row_metrics(normal, platform=p).height
        widths = {c - 1: column_units(w) for c, w in (column_widths or {}).items()}
        heights = {r - 1: row_units(h) for r, h in (row_heights or {}).items()}
        widths.update(dict.fromkeys((c - 1 for c in hidden_columns), 0))
        heights.update(dict.fromkeys((r - 1 for r in hidden_rows), 0))
        self._columns = _Axis(column_units(None), widths, LAST_COLUMN)
        self._rows = _Axis(row_units(default_row_height), heights, LAST_ROW)
        self._platform = p
        self._scale = scale
        # EMUs per device unit: 9525 a pixel at 96 dpi, 12700 a point
        self._emu = _EMU_PER_INCH // p.dpi if p.dpi is not None else _EMU_PER_POINT

    def column_left(self, column: int) -> float:
        """The left edge of ``column`` (counting from 1), in points from the sheet's left."""
        _check(1, column)
        return self._columns.start(column - 1) / self._scale

    def row_top(self, row: int) -> float:
        """The top edge of ``row`` (counting from 1), in points from the sheet's top."""
        _check(row, 1)
        return self._rows.start(row - 1) / self._scale

    def anchor(
        self,
        row: int,
        column: int,
        width: float,
        height: float,
        *,
        column_offset: float = 0.0,
        row_offset: float = 0.0,
    ) -> DrawingAnchor:
        """Where Excel puts a drawing it inserts at the cell at ``row`` and ``column``.

        The drawing starts at the cell's corner plus the offsets; one that would pass the sheet's
        last column or row moves back to end there. Each corner lies in the column and row its
        position falls in, cut to whole device units: on a line's start, the first line starting
        there, hidden or not, and at the sheet's end the last line at its full size; its offsets
        are exact, so a corner less than a device unit past a hidden line's start lies in that
        line, past its size. Excel for Mac moves a drawing whose top-left corner is so placed
        back to the hidden line's start (``left`` or ``top`` and the ``to`` corner move with it);
        Windows keeps it (CAPTURING.md section 2 items 112 and 113).

        Args:
            row: The top-left cell's row, counting from 1.
            column: The top-left cell's column, counting from 1.
            width: The drawing's width in points.
            height: The drawing's height in points.
            column_offset: How far right of the cell's left edge the drawing starts, in points.
            row_offset: How far below the cell's top edge the drawing starts, in points.

        Returns:
            The drawing's anchor and box, in EMUs.

        Raises:
            ValueError: A cell outside the sheet, or a negative size or offset.
        """
        _check(row, column)
        if min(width, height, column_offset, row_offset) < 0:
            msg = "a drawing's size and offsets are not negative"
            raise ValueError(msg)
        emu = self._emu
        cx, cy = round(width * _EMU_PER_POINT), round(height * _EMU_PER_POINT)
        x = self._columns.start(column - 1) * emu + round(column_offset * _EMU_PER_POINT)
        y = self._rows.start(row - 1) * emu + round(row_offset * _EMU_PER_POINT)
        # a drawing that would pass the sheet's last column or row moves back to end there
        x = max(0, min(x, self._columns.end() * emu - cx))
        y = max(0, min(y, self._rows.end() * emu - cy))
        if self._platform.name == "mac":
            # the Mac moves a drawing that starts less than a point past a hidden line's start
            # back to that start (Windows keeps it, its offset past the line's size)
            x, y = self._columns.onto_hidden(x, emu), self._rows.onto_hidden(y, emu)
        return DrawingAnchor(
            from_=self._corner(x, y),
            to=self._corner(x + cx, y + cy),
            left=x,
            top=y,
            width=cx,
            height=cy,
        )

    def _corner(self, x: int, y: int) -> tuple[int, int, int, int]:
        column, column_offset = self._columns.locate(x, self._emu)
        row, row_offset = self._rows.locate(y, self._emu)
        return (column, column_offset, row, row_offset)


def _check(row: int, column: int) -> None:
    if not (1 <= row <= LAST_ROW and 1 <= column <= LAST_COLUMN):
        msg = f"no cell at row {row}, column {column}"
        raise ValueError(msg)
