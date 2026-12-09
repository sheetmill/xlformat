"""Columns Excel fits under drop-down buttons: ``drop_down`` (CAPTURING.md item 115).

The workbooks under ``tests/files/drop_down/`` are the Windows job's saved copies, the Mac's
input: they carry no saved path, no ``lastModifiedBy`` and no refresher's name.
"""

from __future__ import annotations

import re
import zipfile
from collections import defaultdict
from pathlib import Path

import pytest
from capture.drop_down import CONTROL, FILTERED, HEADERS, LONG_DATA, SOURCE

from xlformat import Font, autofit_width, column_metrics_from_points

FILES = Path(__file__).parent / "files" / "drop_down"


def test_the_committed_workbooks_carry_no_path_or_name() -> None:
    books = sorted(FILES.glob("*.xlsx"))
    assert len(books) == 4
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


def _layout(platform: str) -> list[list[str]]:
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    lines = (folder / "drop_down.layout.tsv").read_text(encoding="utf-8").splitlines()
    return [x.split("\t") for x in lines if x and not x.startswith("#")][1:]


def _widths(value: str) -> dict[int, float]:
    found = re.findall(r'<col min="(\d+)" max="\d+" width="([\d.]+)"', value)
    return {int(a): float(b) for a, b in found}


def _file_width(points: float, normal: Font, platform: str) -> float:
    return column_metrics_from_points(points, normal_font=normal, platform=platform).file_width


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_an_autofilter_header_fits_its_button(platform: str) -> None:
    checked = unmatched = 0
    for normal_label, sheet, what, value in _layout(platform):
        if (sheet, what) != ("filter", "cols"):
            continue
        face, size = normal_label.rsplit(" ", 1)
        normal = Font(face, float(size))
        widths = _widths(value)
        for k, header in enumerate(HEADERS):
            texts = ["3", "4", "5"] + ([LONG_DATA] if k == len(HEADERS) - 1 else [])
            data = max(autofit_width(t, normal, platform=platform) for t in texts)
            plain = autofit_width(header, normal, platform=platform)
            control = _file_width(max(plain, data), normal, platform)
            if control != widths[CONTROL + k]:  # autofit itself differs here, not the button
                unmatched += 1
                continue
            button = autofit_width(header, normal, platform=platform, drop_down=True)
            assert _file_width(max(button, data), normal, platform) == widths[FILTERED + k], (
                platform, normal_label, header,
            )  # fmt: skip
            checked += 1
    assert (checked, unmatched) == (21, 3)


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_a_pivot_tables_label_cells_fit_their_buttons(platform: str) -> None:
    cells: dict[tuple[str, str], dict[str, str]] = defaultdict(dict)
    widths: dict[tuple[str, str], dict[int, float]] = {}
    for normal_label, sheet, what, value in _layout(platform):
        if sheet not in SOURCE:
            continue
        if what == "cols":
            widths[normal_label, sheet] = _widths(value)
        else:
            cells[normal_label, sheet][what] = value.rsplit("|s=", 1)[0]
    count = 0
    for (normal_label, sheet), found in cells.items():
        face, size = normal_label.rsplit(" ", 1)
        normal = Font(face, float(size))
        last = max(int(ref[1:]) for ref in found)
        widest: dict[int, float] = defaultdict(float)
        for ref, text in found.items():
            if not text:
                continue
            row = int(ref[1:])
            bold = row <= 4 or row == last  # the default style's header rows and grand total
            width = autofit_width(
                text, Font(face, float(size), bold=bold), normal_font=normal, platform=platform,
                drop_down=text in ("Row Labels", "Column Labels"),
            )  # fmt: skip
            column = ord(ref[0]) - 64
            widest[column] = max(widest[column], width)
        for column, points in widest.items():
            assert _file_width(points, normal, platform) == widths[normal_label, sheet][column]
            count += 1
    assert count == 32
