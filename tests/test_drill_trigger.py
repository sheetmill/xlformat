"""When Show Details fits its whole table: ``drill_trigger`` (CAPTURING.md item 123).

The Mac's inputs under ``tests/files/`` (``drill_trigger/``, ``drill_edge/``, ``drill_sizes/``) are
the Windows jobs' built copies (pivot tables made, nothing drilled), Excel's saved paths and names
removed.

:func:`show_details_widths` is the rule: the header pass gives a column its header's bold text and
a constant; when a header then still needs all its column's room, with its bold digit's cell
padding and AutoFit's long-text bonus, Excel fits every column instead.
"""

from __future__ import annotations

import math
import re
import zipfile
from pathlib import Path

import pytest
from capture.drill_trigger import read_layout

from xlformat import (
    Font,
    autofit_width,
    column_metrics_from_points,
    digit_width,
    file_column_metrics,
    text_width,
)

FILES = Path(__file__).parent / "files"


@pytest.mark.parametrize(
    ("folder", "count"),
    [
        ("drill_trigger", 8),
        ("drill_edge", 16),
        ("drill_sizes", 14),
        ("pivot_labels", 6),
        ("pivot_labels_more", 6),
        ("pivot_label_sizes", 96),
    ],
)
def test_the_committed_workbooks_carry_no_path_or_name(folder: str, count: int) -> None:
    books = sorted((FILES / folder).glob("*.xlsx"))
    assert len(books) == count
    for book in books:
        with zipfile.ZipFile(book) as z:
            for name in z.namelist():
                text = z.read(name).decode("utf-8", "replace")
                assert "absPath" not in text, (book, name)
                assert "lastModifiedBy" not in text, (book, name)
                assert not re.search(r"/Users/|[A-Za-z]:\\\\|\\\\Users\\\\", text), (book, name)
                for who in re.findall(r'refreshedBy="([^"]*)"', text):
                    assert who == "xlformat", (book, name)


CAPTURES = Path(__file__).parent / "captures"
UNIT = {"windows": 0.75, "mac": 1.0}  # a device unit in points
BUTTON = {"windows": 16, "mac": 15}  # the filter button, in device units (item 115)


def show_details_widths(
    headers: list[str], normal: Font, default: float, platform: str
) -> tuple[bool, list[float | None]]:
    """Whether Show Details fits its whole table for its headers, and each column's points.

    ``default`` is the sheet's default column in points; every value is short. ``None``: the
    column stays at the default.
    """
    unit = UNIT[platform]
    bold = Font(normal.name, normal.size, bold=True)
    digit = round(digit_width(bold, platform=platform) / unit)
    padding = 2 * math.ceil(digit / 4) + 1  # the bold digit's cell padding: 5, 7 or 9

    def extra(text: str) -> float:
        """What AutoFit adds to the text's width."""
        fitted = autofit_width(text, bold, normal_font=normal, platform=platform)
        return fitted - text_width(text, bold, platform=platform)

    fits_whole = False
    passed: list[float | None] = []
    for header in headers:
        text = text_width(header, bold, platform=platform)
        widened = text + (BUTTON[platform] + 6) * unit
        bonus = extra(header) - extra("H")  # AutoFit's long-text bonus, none in one letter
        needed = text + bonus + (BUTTON[platform] + padding) * unit
        fits_whole |= needed >= max(default, widened)
        passed.append(widened if widened > default else None)
    if not fits_whole:
        return False, passed
    fit = {"normal_font": normal, "platform": platform, "drop_down": True}
    return True, [max(autofit_width(h, bold, **fit), default + unit) for h in headers]  # type: ignore[arg-type]


@pytest.mark.parametrize(
    ("platform", "tables", "passed"), [("windows", 2082, 668), ("mac", 1460, 1056)]
)
def test_show_details_chooses_its_route_by_its_headers(
    platform: str, tables: int, passed: int
) -> None:
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    routes = {True: 0, False: 0}
    for path in sorted(folder.glob("drill_*.layout.tsv*")):
        if path.name.split(".")[0] not in ("drill_trigger", "drill_groups", "drill_edge",
                                           "drill_sizes"):  # fmt: skip
            continue
        for label, sheet, kinds in read_layout(path):
            face, size = label.rsplit(" ", 1)
            normal = Font(face, float(size))
            default = file_column_metrics(None, normal_font=normal, platform=platform).points
            if platform == "mac":  # a sheet Excel for Mac makes: ten characters, not eight
                assert 'baseColWidth="10"' in kinds["format"]
                default += 2 * digit_width(normal, platform=platform)
            widths: dict[int, float] = {}
            for first, last, width in re.findall(
                r'<col min="(\d+)" max="(\d+)" width="([\d.]+)"', kinds["cols"]
            ):
                widths |= dict.fromkeys(range(int(first), int(last) + 1), float(width))
            whole, points = show_details_widths(
                kinds["headers"].split("|"), normal, default, platform
            )
            where = (path.name, label, sheet, kinds["headers"])
            assert whole == ("bestFit" in kinds["cols"]), where
            for column, found in enumerate(points, start=1):
                want = None if found is None else column_metrics_from_points(
                    found, normal_font=normal, platform=platform
                ).file_width  # fmt: skip
                assert want == widths.get(column), (*where, column)
            routes[whole] += 1
    assert routes == {True: tables - passed, False: passed}
