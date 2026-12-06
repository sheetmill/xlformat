"""``SheetGrid`` against ``picture_anchor``, ``picture_offsets`` and ``picture_hidden``
(CAPTURING.md items 112 and 113).

Each picture was inserted by Excel at a cell of a sheet of the case's sizes, hidden columns and
rows and ``<sheetFormatPr>``, and saved; the saved sheet's XML goes in, as a caller reads it
(``capture.picture_anchor.grid_arguments``), and every picture's anchor and box must come out.
"""

from __future__ import annotations

import re
import struct
from pathlib import Path

import pytest
from capture.picture_anchor import grid_arguments

from xlformat import Font, SheetGrid

CAPTURES = Path(__file__).parent / "captures"
PLACEMENT = re.compile(r"([A-Z]+)(\d+) ([\d.]+)x([\d.]+)(?:\+([\d.]+)\+([\d.]+))?")


def _single(value: float) -> float:
    return float(struct.unpack("f", struct.pack("f", value))[0])


def _column(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


COUNTS = {
    ("mac", "picture_anchor"): 276,
    ("windows", "picture_anchor"): 234,
    ("mac", "picture_offsets"): 204,
    ("windows", "picture_offsets"): 204,
    ("windows", "picture_hidden"): 36,
}


@pytest.mark.parametrize(("platform", "name"), list(COUNTS))
def test_every_picture_is_excels(platform: str, name: str) -> None:
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    lines = (folder / f"{name}.layout.tsv").read_text(encoding="utf-8").splitlines()
    rows = [x.split("\t") for x in lines if x and not x.startswith("#")][1:]
    grids = {}
    for normal, kind, _, fmt, cols, sized, *_ in (r for r in rows if r[2] == "sheet"):
        face, size = normal.rsplit(" ", 1)
        grids[normal, kind] = SheetGrid(
            **grid_arguments(fmt, cols, sized), normal_font=Font(face, float(size)),
            platform=platform,
        )  # fmt: skip
    count = 0
    for normal, kind, placement, anchor, box, cell, kept in (r for r in rows if r[2] != "sheet"):
        m = PLACEMENT.fullmatch(placement)
        assert m is not None
        grid, row, column = grids[normal, kind], int(m[2]), _column(m[1])
        dx, dy = float(m[5] or 0), float(m[6] or 0)
        # Excel's object model takes a place as a Single number, and on the Mac a picture it
        # resized moved by up to an EMU (the place it reports then)
        x = _single(grid.column_left(column) + dx)
        y = _single(grid.row_top(row) + dy)
        if platform == "mac":
            assert tuple(map(float, cell.split())) == (grid.column_left(column), grid.row_top(row))
            left, top = map(float, kept.split()[:2])
            x, y = (left if abs(left - x) < 0.001 else x), (top if abs(top - y) < 0.001 else y)
        while x < grid.column_left(column):  # rounded down: the same place, from a line before
            column -= 1
        while y < grid.row_top(row):
            row -= 1
        dx, dy = x - grid.column_left(column), y - grid.row_top(row)
        found = grid.anchor(row, column, float(m[3]), float(m[4]),
                            column_offset=dx, row_offset=dy)  # fmt: skip
        numbers = tuple(int(x) for x in anchor.split()[:8])
        assert (*found.from_, *found.to) == numbers, (normal, kind, placement)
        assert (found.left, found.top, found.width, found.height) == tuple(
            int(x) for x in box.split()
        ), (normal, kind, placement)
        count += 1
    assert count == COUNTS[platform, name]
