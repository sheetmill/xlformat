"""``FormattedCell.autofit_text`` against the padding suites (CAPTURING.md item 108).

Excel's autofit measures a pad ``_x`` as ``x`` where the cell shows a space: every autofit
width of ``padding`` and ``padding_aptos_narrow``, on both platforms, is the ``autofit_width``
of ``autofit_text``.
"""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

from xlformat import Font, autofit_width, format_cell

CAPTURES = Path(__file__).parent / "captures"
SUITES = {"padding": Font("Calibri", 11), "padding_aptos_narrow": Font("Aptos Narrow", 12)}


@pytest.mark.parametrize("platform", ["mac", "windows"])
@pytest.mark.parametrize("suite", sorted(SUITES))
def test_autofit_measures_autofit_text(suite: str, platform: str) -> None:
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    lines = (folder / f"{suite}.measure.tsv").read_text(encoding="utf-8").splitlines()
    rows = [x.split("\t") for x in lines if x and not x.startswith("#")]
    header, rows = rows[0], rows[1:]
    normal = SUITES[suite]
    differs = 0
    for fields in rows:
        row = dict(zip(header, fields, strict=True))
        cell = format_cell(ast.literal_eval(row["value_repr"]), ast.literal_eval(row["format"]))
        found = autofit_width(cell.autofit_text, normal, normal_font=normal, platform=platform)
        assert found == float(row["autofit_points"]), (row["format"], row["value_repr"])
        differs += cell.autofit_text != cell.full_text
    assert (len(rows), differs) == (86, 81)  # a pad of a space, `_` or a digit reads alike


def test_autofit_text_writes_each_pad_as_its_character() -> None:
    cell = format_cell(1234.5, "#,##0.00_);(#,##0.00)")
    assert (cell.full_text, cell.autofit_text) == ("1,234.50 ", "1,234.50)")
    cell = format_cell("abc", "_W@*-")
    assert (cell.full_text, cell.autofit_text) == (" abc", "Wabc")
    assert format_cell(7, "0.00").autofit_text == "7.00"
