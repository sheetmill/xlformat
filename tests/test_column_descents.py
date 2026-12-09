"""Rows under columns with a style of their own: ``column_descents`` (CAPTURING.md item 119).

A cell without a record takes the row's style if the row has one, else its column's style if
the column has one, else the Normal font, and a row fits (its height and its stored descent) by
every cell's font so taken: an unstyled row counts each styled column it has no cell in as an
empty cell in the column's font, wherever the column is; a styled row does not. The sheet's
default row is the Normal font's with every styled column's. Both platforms, rows as opened and
after AutoFit Row Height.
"""

from __future__ import annotations

import re
from pathlib import Path

import pytest
from capture.cases import CellFont
from capture.column_descents import CASES, ROW_STYLE, TEXT, row_of, sheet_specs

from xlformat import Font, RowCell, autofit_height, row_metrics

CAPTURES = Path(__file__).parent / "captures"
COLUMN = {"B": 2, "C": 3, "Z": 26}


def _rows(platform: str) -> list[list[str]]:
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    lines = (folder / "column_descents.layout.tsv").read_text(encoding="utf-8").splitlines()
    return [x.split("\t") for x in lines if x and not x.startswith("#")][1:]


def _font(font: CellFont) -> Font:
    return Font(font.name, font.size)


def _columns(normal_label: str, sheet: str) -> list[tuple[int, Font]]:
    face, size = normal_label.rsplit(" ", 1)
    specs = dict(sheet_specs(CellFont(face, float(size))))
    return [(COLUMN[letter], _font(f)) for letter, f in specs[sheet.rsplit("_", 1)[0]]]


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_every_row_is_excels(platform: str) -> None:
    rows = _rows(platform)
    defaults = {}
    for normal_label, sheet, what, value, *_ in rows:
        if what == "format":
            found = re.search(r'defaultRowHeight="([\d.]+)" x14ac:dyDescent="([\d.]+)"', value)
            assert found is not None
            defaults[normal_label, sheet] = float(found[1]), float(found[2])
    heights = descents = 0
    for normal_label, sheet, row, _, ht, _, descent in rows:
        if row == "format":
            continue
        face, size = normal_label.rsplit(" ", 1)
        normal = Font(face, float(size))
        case = {row_of(k): c for k, c in enumerate(CASES)}.get(int(row))
        columns = _columns(normal_label, sheet)
        style = Font(face, ROW_STYLE) if case and case.styled else None
        present: dict[int, Font] = {}
        if case is not None and case.cell == "D":
            present[4] = style or normal
        elif case is not None:
            present[2] = columns[0][1] if case.cell == "B column" else normal
        cells = [RowCell(TEXT, f) for f in present.values()]
        if style is None:  # each styled column without a cell here: an empty cell in its font
            cells += [RowCell("", f) for c, f in columns if c not in present]
        found = autofit_height(cells, normal_font=normal, platform=platform, row_font=style)
        stored = float(ht) if ht != "-" else defaults[normal_label, sheet][0]
        assert found == stored, (platform, normal_label, sheet, row)
        heights += 1
        if descent != "-":
            fonts = [c.font for c in cells if isinstance(c.font, Font)]
            model = row_metrics(normal, cell_fonts=fonts, platform=platform, row_font=style)
            assert model.file_descent == float(descent), (platform, normal_label, sheet, row)
            descents += 1
    assert (heights, descents) == (828, 216)  # two Normal fonts, 18 sheets, 23 rows each


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_the_default_row_counts_every_styled_column(platform: str) -> None:
    checked = 0
    for normal_label, sheet, what, value, *_ in _rows(platform):
        if what != "format":
            continue
        face, size = normal_label.rsplit(" ", 1)
        normal = Font(face, float(size))
        fonts = [f for _, f in _columns(normal_label, sheet)]
        found = re.search(r'defaultRowHeight="([\d.]+)" x14ac:dyDescent="([\d.]+)"', value)
        assert found is not None
        cells = [RowCell("", f) for f in fonts]
        assert autofit_height(cells, normal_font=normal, platform=platform) == float(found[1])
        model = row_metrics(normal, cell_fonts=fonts, platform=platform)
        assert model.file_descent == float(found[2]), (platform, normal_label, sheet)
        checked += 1
    assert checked == 36
