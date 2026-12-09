"""Rows with a style of their own: ``row_styles`` (CAPTURING.md item 118).

Wrapped cells in a styled row fit by ``autofit_height`` with the style's font as ``row_font`` and
the column's width converted in the Normal font; a styled row without any cell fits by its
style's font. A cell without a record takes the row's style, else its column's (item 119): under
a styled column an unstyled row counts the column's font, a styled row does not. Each row's
stored descent is ``row_metrics(...).file_descent`` with the same fonts, a ``thickBot`` mark
included; a row without a stored height has the sheet's default. Both platforms, rows as opened
and after AutoFit Row Height.
"""

from __future__ import annotations

import re
from pathlib import Path

import pytest
from capture.row_styles import SHORT, Case, row_of, sheets

from xlformat import Font, RowCell, autofit_height, file_column_metrics, row_metrics

CAPTURES = Path(__file__).parent / "captures"
SHEETS = {title: (column, cases) for title, column, cases in sheets()}


def _rows(platform: str) -> list[list[str]]:
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    lines = (folder / "row_styles.layout.tsv").read_text(encoding="utf-8").splitlines()
    return [x.split("\t") for x in lines if x and not x.startswith("#")][1:]


def _row(
    normal: Font, case: Case | None, column: float | None, platform: str
) -> tuple[list[RowCell], Font | None]:
    """The row's cells (in an unstyled row, column B's without a record too) and its style."""
    if case is None:
        return ([] if column is None else [RowCell("", Font(normal.name, column))]), None
    style = None if case.style is None else Font(normal.name, case.style)
    if style is None and column is not None:  # B has no record: it takes the column's style
        cells, _ = _row(normal, Case(None, case.cell), None, platform)
        return [*cells, RowCell("", Font(normal.name, column))], None
    if case.cell in ("style", "normal"):
        width = file_column_metrics(None, normal_font=normal, platform=platform).width
        font = style if case.cell == "style" else normal
        return [RowCell(case.text, font, wrap=True, column_width=width)], style
    if case.cell == "text":
        return [RowCell(SHORT, style or normal)], style
    return [], style


def _default(sheet_format: str) -> float:
    """The sheet's default row height, from its ``<sheetFormatPr>``."""
    found = re.search(r'defaultRowHeight="([\d.]+)"', sheet_format)
    assert found is not None
    return float(found[1])


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_every_row_is_excels(platform: str) -> None:
    count = descents = 0
    rows = _rows(platform)
    defaults = {(r[0], r[1]): _default(r[3]) for r in rows if r[2] == "format"}
    for normal_label, sheet, row, _, ht, _, top, bottom, descent in rows:
        if row == "format":
            continue
        face, size = normal_label.rsplit(" ", 1)
        normal = Font(face, float(size))
        column, cases = SHEETS[sheet]
        case = {row_of(k): c for k, c in enumerate(cases)}.get(int(row))
        cells, style = _row(normal, case, column, platform)
        marks = {"thick_top": top == "1", "thick_bottom": bottom == "1"}
        found = autofit_height(
            cells, normal_font=normal, platform=platform, row_font=style, **marks
        )
        stored = float(ht) if ht != "-" else defaults[normal_label, sheet]
        assert found == stored, (platform, normal_label, sheet, row)
        count += 1
        if descent == "-":
            continue
        fonts = [c.font or normal for c in cells]
        model = row_metrics(
            normal, cell_fonts=fonts, platform=platform, row_font=style, **marks
        ).file_descent
        assert model == float(descent), (platform, normal_label, sheet, row)
        descents += 1
    assert (count, descents) == (612, 176)  # two Normal fonts: 306 rows, 88 with a <row>
