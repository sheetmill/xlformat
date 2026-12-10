"""Excel for Windows' twins of the Mac's layout captures (``capture/windows_layouts.py``).

Angled rows, alignment in the PDF export, section colors and the formats Excel refuses in a file
(CAPTURING.md section 2 item 134), and rows under accounting underlines (item 135). The Mac's are in
``test_angled_formats``, ``test_alignment``, ``test_palette``, ``test_repair`` and
``test_font_heights``.
"""

from __future__ import annotations

import csv
import json
from ast import literal_eval
from pathlib import Path

import pytest

from xlformat import (
    ExcelError,
    Font,
    FormatError,
    NumberFormat,
    RowCell,
    autofit_height,
    file_column_metrics,
    format_cell,
    format_value,
    row_metrics,
    rule_metrics,
    section_rgb,
    text_width,
)

CAPTURES = Path(__file__).parent / "captures"


def _rows(name: str, *, platform: str = "windows") -> list[dict[str, str]]:
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    with (folder / f"{name}.layout.tsv").open(encoding="utf-8", newline="") as f:
        lines = [line for line in f if not line.startswith("#")]
    quoting = csv.QUOTE_MINIMAL if name.startswith("alignment") else csv.QUOTE_NONE
    return list(csv.DictReader(lines, dialect="excel-tab", quoting=quoting))


def test_angled_rows_follow_the_width_less_text() -> None:
    rows = _rows("angled_formats")
    assert len(rows) == 128
    by_width: dict[tuple[int, float], set[float]] = {}
    for row in rows:
        text = format_value(literal_eval(row["value"]), row["format"])
        angle, height = abs(int(row["angle"])), float(row["row_height"])
        by_width.setdefault((angle, text_width(text)), set()).add(height)
        if angle == 90:
            assert height == text_width(text) + 7 * 0.75, row
    assert all(len(heights) == 1 for heights in by_width.values()), by_width


@pytest.mark.excel
def test_alignment_matches_the_pdf_export() -> None:
    width = file_column_metrics(40).width
    rows = _rows("alignment_pdf")
    mac = _rows("alignment", platform="mac")
    assert [r["align"] for r in rows] == [r["align"] for r in mac]
    for row in rows:
        value: object = literal_eval(row["value_repr"])
        if row["value_type"] == "error":
            assert isinstance(value, str)
            value = ExcelError(value)
        cell = format_cell(value, literal_eval(row["format"]), column_width=width)
        if cell.overflow or cell.fill is not None:
            continue  # the print's own advances: more dashes or fewer than the sheet shows
        assert cell.text.replace(" ", "") == row["text"].replace(" ", ""), row
        assert not row["align"] or cell.align == row["align"], row


@pytest.mark.excel
def test_the_formats_excel_refuses_in_a_file() -> None:
    width = file_column_metrics().width  # the workbooks set no column widths
    rows = _rows("refused_formats")
    assert [sum(r["open"] == k for r in rows) for k in ("refused", "opened")] == [29, 10]
    for row in rows:
        fmt = literal_eval(row["format"])
        if row["open"] == "refused":
            with pytest.raises(FormatError):
                NumberFormat.parse(fmt)
            continue
        shown = [format_value(v, fmt, column_width=width) for v in (1234.5678, -0.5, 0, "abc")]
        assert shown == json.loads(row["texts"]), fmt


def test_section_colors_under_a_workbook_palette() -> None:
    names = ("Black", "White", "Red", "Green", "Blue", "Yellow", "Magenta", "Cyan")
    rows = _rows("palette")
    assert len(rows) == 128
    custom = [""] * 64
    for row in rows:
        tag = row["tag"]
        if row["palette"] == "custom":
            entry = names.index(tag) if tag in names else int(tag[5:]) + 7
            found = dict(c.split("=") for c in row["candidates (rgb:distance)"].split())
            custom[entry] = found["workbook"].split(":")[0]
    for row in rows:
        want = section_rgb(row["tag"], custom if row["palette"] == "custom" else None)
        assert row["measured"] == want, row


def test_rows_under_each_underline() -> None:
    rows = _rows("underline_height")
    assert len(rows) == 2946
    heights = {r["tag"]: float(r["row_height"]) for r in rows}
    normal = Font("Calibri", 1)
    styles = {"singleAccounting": "single_accounting", "doubleAccounting": "double_accounting"}
    matched = unmeasured = 0
    for tag, height in heights.items():
        family, size, underline, lines = tag.rsplit(" ", 3)
        n = int(lines)
        style = styles.get(underline, None if underline == "none" else underline)
        font = Font(family, float(size), underline=style)
        try:
            rule_metrics(font)
        except LookupError:
            if underline in styles:  # a face whose lines are not measured on Windows
                unmeasured += 1
                with pytest.raises(LookupError):
                    row_metrics(normal, cell_fonts=[font])
                continue
        if n == 1:
            found = row_metrics(normal, cell_fonts=[font])
            assert autofit_height([RowCell("H", font)], normal_font=normal) == height, tag
        else:
            found = row_metrics(normal, wrapped=[(font, n)])
        assert found.height == height, tag
        assert found.accounting_height == height - heights[f"{family} {size} none {n}"], tag
        matched += 1
    assert (matched, unmeasured) == (2676, 210)
