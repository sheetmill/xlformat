"""Rows with a style of their own: ``row_styles`` (CAPTURING.md item 118).

Wrapped cells in a styled row fit by ``autofit_height`` with the style's font as ``row_font`` and
the column's width converted in the Normal font; a styled row without any cell fits by its
style's font; a styled column adds nothing to a row whose cell in it has no record. Each row's
stored descent is ``row_metrics(...).file_descent`` with the same fonts, a ``thickBot`` mark
included; the one exception, a styled column's font in an unstyled row's descent, is counted.
Both platforms, rows as opened and after AutoFit Row Height.
"""

from __future__ import annotations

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


def _row(normal: Font, case: Case | None, platform: str) -> tuple[list[RowCell], Font | None]:
    """The row's cells and its style's font."""
    if case is None:
        return [], None
    style = None if case.style is None else Font(normal.name, case.style)
    if case.cell in ("style", "normal"):
        width = file_column_metrics(None, normal_font=normal, platform=platform).width
        font = style if case.cell == "style" else normal
        return [RowCell(case.text, font, wrap=True, column_width=width)], style
    if case.cell == "text":
        return [RowCell(SHORT, style or normal)], style
    return [], style


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_every_row_is_excels(platform: str) -> None:
    count = descents = column_descents = 0
    for normal_label, sheet, row, _, ht, _, top, bottom, descent in _rows(platform):
        if row == "format":
            continue
        face, size = normal_label.rsplit(" ", 1)
        normal = Font(face, float(size))
        column, cases = SHEETS[sheet]
        case = {row_of(k): c for k, c in enumerate(cases)}.get(int(row))
        cells, style = _row(normal, case, platform)
        marks = {"thick_top": top == "1", "thick_bottom": bottom == "1"}
        found = autofit_height(
            cells, normal_font=normal, platform=platform, row_font=style, **marks
        )
        stored = (
            float(ht) if ht != "-" else autofit_height([], normal_font=normal, platform=platform)
        )
        assert found == stored, (platform, normal_label, sheet, row)
        count += 1
        if descent == "-":
            continue
        fonts = [c.font or normal for c in cells]
        if style is None and column is not None:  # counted in the descent, not the height
            fonts.append(Font(face, column))
            column_descents += column > normal.size
        model = row_metrics(
            normal, cell_fonts=fonts, platform=platform, row_font=style, **marks
        ).file_descent
        assert model == float(descent), (platform, normal_label, sheet, row)
        descents += 1
    # two Normal fonts: 306 rows, 88 with a <row> element; one styled-column row a sheet
    assert (count, descents, column_descents) == (612, 176, 4)
