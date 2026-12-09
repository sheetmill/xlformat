"""Columns fitted under tables' header buttons, and Show Details' widened columns (CAPTURING.md
items 120 and 121).

``table_buttons``: AutoFit Column Width over a table's (ListObject's) header fits the header in
bold, as the table style draws it, plus its drop-down button, ``autofit_width(..., bold,
drop_down=True)``, on both platforms, for tables written in the file or made by Excel; an
AutoFilter's header is measured in its own font plus the button (item 115); the control without
buttons is the plain fit. ``drill_widths`` (Windows): Show Details' table columns, fitted as
AutoFit fits a table's, are never narrower than the default width plus a pixel.
"""

from __future__ import annotations

import re
from pathlib import Path

import pytest
from capture.drill_widths import HEADERS as DRILL_HEADERS
from capture.drill_widths import LONG, RECORDS
from capture.table_buttons import FIRST, HEADERS

from xlformat import Font, autofit_width, column_metrics_from_points, file_column_metrics

CAPTURES = Path(__file__).parent / "captures"
# Excel for Mac left column B of the AutoFilter sheet unfitted (no <col>) under these two Normal
# fonts while fitting every other column; its other Normal fonts fit B as the rule says
MAC_FILTER_UNFITTED = {("Calibri 11", "Region"), ("Calibri 14", "Region")}


def _layout(path: Path) -> list[list[str]]:
    lines = path.read_text(encoding="utf-8").splitlines()
    return [x.split("\t") for x in lines if x and not x.startswith("#")][1:]


def _widths(value: str) -> dict[int, float]:
    out = {}
    for first, last, width in re.findall(r'<col min="(\d+)" max="(\d+)" width="([\d.]+)"', value):
        for k in range(int(first), int(last) + 1):
            out[k] = float(width)
    return out


def _file_width(points: float, normal: Font, platform: str) -> float:
    return column_metrics_from_points(points, normal_font=normal, platform=platform).file_width


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_a_table_header_fits_bold_with_its_button(platform: str) -> None:
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    checked = 0
    for normal_label, sheet, what, value in _layout(folder / "table_buttons.layout.tsv"):
        if what != "cols":
            continue
        face, size = normal_label.rsplit(" ", 1)
        normal, bold = Font(face, float(size)), Font(face, float(size), bold=True)
        fit = {"normal_font": normal, "platform": platform}
        widths = _widths(value)
        data = max(autofit_width(t, normal, **fit) for t in ("3", "4"))
        for k, header in enumerate(HEADERS):
            if sheet == "plain":
                head = autofit_width(header, normal, **fit)
            elif sheet == "filter":
                head = autofit_width(header, normal, **fit, drop_down=True)
            else:
                head = autofit_width(header, bold, **fit, drop_down=True)
            got = widths.get(FIRST + k)
            if (
                platform == "mac"
                and sheet == "filter"
                and (normal_label, header) in (MAC_FILTER_UNFITTED)
            ):
                assert got is None
                continue
            assert _file_width(max(head, data), normal, platform) == got, (
                platform, normal_label, sheet, header,
            )  # fmt: skip
            checked += 1
    sheets = 5 if platform == "windows" else 4
    assert checked == 4 * len(HEADERS) * sheets - (2 if platform == "mac" else 0)


def test_show_details_fits_its_table_but_not_below_the_default_and_a_pixel() -> None:
    path = CAPTURES / "windows" / "drill_widths.layout.tsv"
    checked = 0
    for normal_label, _, what, value in _layout(path):
        if what != "cols":
            continue
        face, size = normal_label.rsplit(" ", 1)
        normal, bold = Font(face, float(size)), Font(face, float(size), bold=True)
        fit = {"normal_font": normal, "platform": "windows"}
        default = file_column_metrics(None, normal_font=normal, platform="windows")
        least = default.points + 0.75  # a pixel
        widths = _widths(value)
        for k, header in enumerate(DRILL_HEADERS, start=1):
            if header == "Note":
                values = [LONG]
            elif header == "x":
                values = [str(x) for x, _ in RECORDS]
            else:
                values = [t for _, t in RECORDS]
            data = max(autofit_width(v, normal, **fit) for v in values)
            head = autofit_width(header, bold, **fit, drop_down=True)
            want = _file_width(max(head, data, least), normal, "windows")
            assert want == widths.get(k), (normal_label, header)
            checked += 1
    assert checked == 4 * len(DRILL_HEADERS)


def _drill_layouts(name: str) -> list[tuple[Font, str, dict[int, float]]]:
    out = []
    for normal_label, _, what, value in _layout(CAPTURES / "windows" / f"{name}.layout.tsv"):
        if what == "cols":
            face, size = normal_label.rsplit(" ", 1)
            out.append((Font(face, float(size)), value, _widths(value)))
    return out


def _fitted(normal: Font, header: str, values: list[str]) -> float:
    """Show Details' fitted route: the table's AutoFit, at least the default width and a pixel."""
    fit = {"normal_font": normal, "platform": "windows"}
    bold = Font(normal.name, normal.size, bold=True)
    data = max(autofit_width(v, normal, **fit) for v in values)
    least = file_column_metrics(None, **fit).points + 0.75
    return _file_width(max(autofit_width(header, bold, **fit, drop_down=True), data, least),
                       normal, "windows")  # fmt: skip


def test_show_details_header_pass_is_the_bold_autofit_less_a_pixel() -> None:
    """``drill_pass`` and ``drill_headers`` (item 122): short values; a sheet Excel marks
    ``bestFit`` follows the fitted route, any other widens a column only for its header, to the
    bold header's AutoFit with the button less a pixel, when that is wider than the column."""
    from capture.cases import CellFont
    from capture.drill_headers import HEADERS as LONG_HEADERS
    from capture.drill_pass import columns

    routes = {"fitted": 0, "header": 0}
    for name in ("drill_headers", "drill_pass"):
        for normal, value, widths in _drill_layouts(name):
            fit = {"normal_font": normal, "platform": "windows"}
            default = file_column_metrics(None, **fit)
            headers = (
                LONG_HEADERS if name == "drill_headers"
                else columns(CellFont(normal.name, normal.size))
            )  # fmt: skip
            for k, header in enumerate(headers, start=1):
                values = ["3", "4"] if header == "x" else ["a", "b"]
                if "bestFit" in value:
                    assert _fitted(normal, header, values) == widths.get(k), (normal, header)
                    routes["fitted"] += 1
                    continue
                bold = Font(normal.name, normal.size, bold=True)
                points = autofit_width(header, bold, **fit, drop_down=True) - 0.75
                want = _file_width(points, normal, "windows") if points > default.points else None
                assert want == widths.get(k), (normal, header)
                routes["header"] += 1
    assert routes == {"fitted": 180 + 99, "header": 121}
