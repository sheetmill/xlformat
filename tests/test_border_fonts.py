"""Marked rows whose fonts fit lower than the Normal font's row: ``border_fonts`` (CAPTURING.md
item 117).

A cell's row is ``autofit_height`` of its cell under the Normal font, with the row's stored marks.
A whole row with a style of its own counts the style's font where a row without one counts the
Normal font (its cells without a record take it), so it can be shorter than the sheet's default
row; its marks add a device unit each as on any row. Both platforms, all three sheets.
"""

from __future__ import annotations

from pathlib import Path

import pytest
from capture.border_fonts import TEXT, cases, marks, row_of
from capture.cases import CellFont

from xlformat import Font, RowCell, autofit_height, row_metrics

CAPTURES = Path(__file__).parent / "captures"
DESCENTS = 600  # rows with a <row> element: 300 a Normal font


def _rows(platform: str) -> list[list[str]]:
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    lines = (folder / "border_fonts.layout.tsv").read_text(encoding="utf-8").splitlines()
    return [x.split("\t") for x in lines if x and not x.startswith("#")][1:]


def _font(font: CellFont) -> Font:
    return Font(font.name, font.size, bold=font.bold)


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_every_row_is_excels(platform: str) -> None:
    count = styled = descents = 0
    for normal_label, sheet, row, _, ht, _, top, bottom, descent in _rows(platform):
        if row == "format":
            continue
        face, size = normal_label.rsplit(" ", 1)
        normal = Font(face, float(size))
        r = int(row)
        by_row = {row_of(k): c for k, c in enumerate(cases(CellFont(face, float(size))))}
        case = by_row.get(r)
        cells = [RowCell(TEXT, _font(case.font))] if case else []
        # a styled row's cells without a record take the style's font, not the Normal font
        row_font = _font(case.font) if case and case.scope == "row" else None
        found = autofit_height(
            cells, normal_font=normal, platform=platform, row_font=row_font,
            thick_top=top == "1", thick_bottom=bottom == "1",
        )  # fmt: skip
        if row_font is not None:  # row_metrics agrees
            metrics = row_metrics(
                normal, cell_fonts=[row_font], platform=platform, row_font=row_font,
                thick_top=top == "1", thick_bottom=bottom == "1",
            )  # fmt: skip
            assert metrics.height == found, (platform, normal_label, sheet, r)
        stored = (
            float(ht) if ht != "-" else autofit_height([], normal_font=normal, platform=platform)
        )
        assert found == stored, (platform, normal_label, sheet, r)
        count += 1
        styled += case is not None and case.scope == "row"
        if descent != "-":  # a thickBot mark's unit is stored below the baseline, thickTop's not
            model = row_metrics(
                normal, cell_fonts=[c.font for c in cells if c.font], platform=platform,
                row_font=row_font, thick_top=top == "1", thick_bottom=bottom == "1",
            )  # fmt: skip
            assert model.file_descent == float(descent), (platform, normal_label, sheet, r)
            descents += 1
    assert (count, styled) == (1110, 180)  # two Normal fonts, three sheets: 185 rows, 30 styled
    assert descents == DESCENTS


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_the_marks_follow_the_border(platform: str) -> None:
    """A row style's border marks the rows as a cell's does (item 114)."""
    stored = {
        (n, s, int(r)): (t == "1", b == "1") for n, s, r, _, _, _, t, b, _ in _rows(platform)
        if r != "format"
    }  # fmt: skip
    for normal_label in {n for n, _, _ in stored}:
        face, size = normal_label.rsplit(" ", 1)
        for sheet in ("set", "fit", "open"):
            for k, case in enumerate(cases(CellFont(face, float(size)))):
                want = marks(case.style)
                for offset in (-1, 0, 1):
                    got = stored[normal_label, sheet, row_of(k) + offset]
                    assert got == want.get(offset, (False, False)), (
                        platform, normal_label, sheet, case.label, offset,
                    )  # fmt: skip
