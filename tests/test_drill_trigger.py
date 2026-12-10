"""When Show Details fits its whole table: ``drill_trigger`` (CAPTURING.md item 123).

The Mac's inputs under ``tests/files/`` (``drill_trigger/``, ``drill_edge/``, ``drill_sizes/``) are
the Windows jobs' built copies (pivot tables made, nothing drilled), Excel's saved paths and names
removed.

``show_details_widths`` gives every table's route and widths.
"""

from __future__ import annotations

import dataclasses
import re
import zipfile
from pathlib import Path

import pytest
from capture.drill_trigger import read_layout

from xlformat import (
    Font,
    column_metrics_from_points,
    digit_width,
    file_column_metrics,
    show_details_widths,
)

FILES = Path(__file__).parent / "files"


@pytest.mark.parametrize(
    ("folder", "count"),
    [
        ("drill_trigger", 8),
        ("drill_edge", 16),
        ("drill_sizes", 14),
        ("drill_values", 6),
        ("drill_values_more", 6),
        ("drill_lines", 4),
        ("drill_breaks", 6),
        ("pivot_labels", 6),
        ("pivot_labels_more", 6),
        ("pivot_label_sizes", 96),
        ("pivot_label_buttons", 124),
        ("pivot_label_large", 126),
    ],
)
def test_the_committed_workbooks_carry_no_path_or_name(folder: str, count: int) -> None:
    books = sorted((FILES / folder).glob("*.xlsx"))
    if not books:
        pytest.skip("the sdist leaves the workbooks out")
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
            whole, points = dataclasses.astuple(
                show_details_widths(
                    kinds["headers"].split("|"), normal, default_points=default, platform=platform
                )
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


def test_show_details_takes_the_headers_not_one_string() -> None:
    with pytest.raises(TypeError, match="not one string"):
        show_details_widths("Region", default_points=48.0)
    assert show_details_widths([], default_points=48.0).widths == ()
