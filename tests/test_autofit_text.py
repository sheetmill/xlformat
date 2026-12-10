"""``FormattedCell.autofit_text`` against the padding suites (CAPTURING.md item 108).

Excel's autofit measures a pad ``_x`` as ``x`` where the cell shows a space: every autofit
width of ``padding`` and ``padding_aptos_narrow``, on both platforms, is the ``autofit_width``
of ``autofit_text``. So it does the blank of a ``?`` as a ``0``, and a fraction left blank as the
zero fraction it hides (the ``blanks`` suites, item 128).
"""

from __future__ import annotations

import ast
from pathlib import Path

import pytest
from capture.cases import BLANK_FONTS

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


def _font(label: str) -> Font:
    words = label.split()
    styles = [w for w in words if w in ("bold", "italic")]
    face, size = " ".join(words[: len(words) - len(styles)]).rsplit(" ", 1)
    return Font(face, float(size), bold="bold" in styles, italic="italic" in styles)


@pytest.mark.parametrize("platform", ["mac", "windows"])
@pytest.mark.parametrize("suite", sorted(BLANK_FONTS))
def test_autofit_measures_a_blank_as_a_zero(suite: str, platform: str) -> None:
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    lines = (folder / f"{suite}.measure.tsv").read_text(encoding="utf-8").splitlines()
    rows = [x.split("\t") for x in lines if x and not x.startswith("#")]
    header, rows = rows[0], rows[1:]
    normal = Font(*BLANK_FONTS[suite])
    for fields in rows:
        row = dict(zip(header, fields, strict=True))
        font = _font(row["cell_font"]) if row["cell_font"] else normal
        cell = format_cell(ast.literal_eval(row["value_repr"]), ast.literal_eval(row["format"]))
        found = autofit_width(cell.autofit_text, font, normal_font=normal, platform=platform)
        assert found == float(row["autofit_points"]), row
    assert len(rows) == 184


def test_autofit_text_writes_each_blank_as_a_zero() -> None:
    def texts(value: float, code: str) -> tuple[str, str]:
        cell = format_cell(value, code)
        return cell.full_text, cell.autofit_text

    assert texts(0, '_(* "-"??_)') == (" -   ", "(-00)")
    assert texts(7, "?,??0.0?") == ("    7.0 ", "0,007.00")
    assert texts(12.25, "# ??/??") == ("12  1/4 ", "12 01/40")
    assert texts(5, "# ?/?") == ("5    ", "5 0/1")
    assert texts(5, "# ??/16") == ("5      ", "5 00/16")


def test_autofit_text_writes_each_pad_as_its_character() -> None:
    cell = format_cell(1234.5, "#,##0.00_);(#,##0.00)")
    assert (cell.full_text, cell.autofit_text) == ("1,234.50 ", "1,234.50)")
    cell = format_cell("abc", "_W@*-")
    assert (cell.full_text, cell.autofit_text) == (" abc", "Wabc")
    assert format_cell(7, "0.00").autofit_text == "7.00"
