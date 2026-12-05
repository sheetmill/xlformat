"""``wrap_lines`` against ``wrap_lines`` (CAPTURING.md item 109).

Each case is one wrapped cell alone in its row and column, its column set to a width, then wrap
turned on so that Excel refits the row at that width (the lines), then the column autofitted
(the widest line). Every row is ``autofit_height`` of the cell, which counts ``wrap_lines``, and
every AutoFit width the widest line's ``width``, but the deviations below.
"""

from __future__ import annotations

from pathlib import Path

import pytest
from capture.wrap_fit import line_cases

from xlformat import Font, RowCell, autofit_height, wrap_lines

CAPTURES = Path(__file__).parent / "captures"


def _rows(platform: str) -> list[dict[str, str]]:
    name = "wrap_lines.layout.tsv" if platform == "mac" else "windows/wrap_lines.layout.tsv"
    lines = [
        x
        for x in (CAPTURES / name).read_text(encoding="utf-8").splitlines()
        if x and not x.startswith("#")
    ]
    header = lines[0].split("\t")
    return [dict(zip(header, x.split("\t"), strict=True)) for x in lines[1:]]


def misses(platform: str) -> tuple[int, list[tuple[str, str, float, str, str]]]:
    """(rows matched, the misses as (what, Normal font, width, cell font, text))."""
    matched, found = 0, []
    for row in _rows(platform):
        name, size = row["normal_font"].rsplit(" ", 1)
        normal = Font(name, float(size))
        case = line_cases()[int(row["case"])]
        font = (
            None
            if case.font is None
            else Font(case.font.name, case.font.size, case.font.bold, case.font.italic)
        )
        cell = RowCell(case.text, font, wrap=True, column_width=case.width)
        height = autofit_height([cell], normal_font=normal, platform=platform)
        lines = wrap_lines(case.text, case.width, font, normal_font=normal, platform=platform)
        fit = max(line.width for line in lines)
        key = (row["normal_font"], case.width, case.label, case.text[:20])
        for what, ok in (("lines", height == float(row["row_height"])),
                         ("autofit", fit == float(row["fit_points"]))):  # fmt: skip
            if ok:
                matched += 1
            else:
                found.append((what, *key))
    return matched, found


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_wrap_lines_are_excels(platform: str) -> None:
    matched, found = misses(platform)
    narrow = [m for m in found if m[2] <= 2.0]  # a column of two characters or fewer
    italic = [m for m in found if m[2] > 2.0 and "italic" in m[3]]
    assert [m for m in found if m not in narrow and m not in italic] == []
    assert (matched, len(narrow), len(italic)) == EXPECTED[platform]


# (checks matched, misses in columns of two characters or fewer, misses in italic text)
EXPECTED = {"mac": (377, 3, 8), "windows": (365, 2, 21)}
