"""``note_metrics`` against ``note_box`` and ``note_box_more`` (CAPTURING.md item 111).

Each note was added by Excel to a sheet of the case's sizes, hidden columns and rows, merges and
``<sheetFormatPr>``, and saved; the saved sheet's stored sizes go in, as a caller has them, and
every note's anchor and box must come out.
"""

from __future__ import annotations

import re
from pathlib import Path

import pytest
from capture.note_box import ALL_KINDS

from xlformat import Font, note_metrics

CAPTURES = Path(__file__).parent / "captures"


def _column(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def _cell(ref: str) -> tuple[int, int]:
    m = re.fullmatch(r"([A-Z]+)(\d+)", ref)
    assert m is not None
    return int(m[2]), _column(m[1])


def _attrs(text: str) -> dict[str, str]:
    return dict(re.findall(r'([\w:]+)="([^"]*)"', text))


def _points(value: str) -> float:
    # Excel writes a large margin in inches
    return float(value[:-2]) * (72 if value.endswith("in") else 1)


@pytest.mark.parametrize("platform", ["mac", "windows"])
@pytest.mark.parametrize("name", ["note_box", "note_box_more"])
def test_every_note_box_is_excels(name: str, platform: str) -> None:
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    lines = (folder / f"{name}.layout.tsv").read_text(encoding="utf-8").splitlines()
    rows = [x.split("\t") for x in lines if x and not x.startswith("#")][1:]
    sheets = {(r[0], r[1]): r for r in rows if r[2] == "sheet"}
    count = 0
    for normal, kind, ref, anchor, *box in (r for r in rows if r[2] != "sheet"):
        sheet = sheets[normal, kind]
        fmt = _attrs(sheet[3])
        widths, hidden_columns = {}, []
        for col in re.findall(r"<col ([^>]*)/>", sheet[4]):
            a = _attrs(col)
            for c in range(int(a["min"]), int(a["max"]) + 1):
                if a.get("hidden") == "1":
                    hidden_columns.append(c)
                else:
                    widths[c] = float(a["width"])
        heights, hidden_rows = {}, []
        for row in re.findall(r"<row ([^>]*)>", sheet[5]):
            a = _attrs(row)
            if a.get("hidden") == "1":
                hidden_rows.append(int(a["r"]))
            elif "ht" in a:
                heights[int(a["r"])] = float(a["ht"])
        r, c = _cell(ref)
        for merge in ALL_KINDS[kind].merges:  # a merged area: its first row and last column
            first, last = (_cell(x) for x in merge.split(":"))
            if (r, c) == first:
                c = last[1]
        face, size = normal.rsplit(" ", 1)
        found = note_metrics(
            r, c, column_widths=widths, row_heights=heights, hidden_columns=hidden_columns,
            hidden_rows=hidden_rows, base_col_width=float(fmt.get("baseColWidth", 8)),
            default_col_width=float(fmt["defaultColWidth"]) if "defaultColWidth" in fmt else None,
            default_row_height=float(fmt["defaultRowHeight"]),
            normal_font=Font(face, float(size)), platform=platform,
        )  # fmt: skip
        assert found.anchor == tuple(int(x) for x in anchor.split(",")), (normal, kind, ref)
        assert (found.left, found.top, found.width, found.height) == tuple(map(_points, box))
        count += 1
    assert count == (276 if name == "note_box" else 60)


def test_rows_and_columns_count_from_one() -> None:
    found = note_metrics(1, 1, platform="windows")
    assert found.anchor == (1, 15, 0, 2, 3, 31, 4, 1)
    assert (found.left, found.top, found.width, found.height) == (59.25, 1.5, 108.0, 59.25)
    with pytest.raises(ValueError, match="no cell"):
        note_metrics(0, 1)
