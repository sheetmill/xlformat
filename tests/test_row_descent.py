"""The ``x14ac:dyDescent`` Excel stores for a row, against ``row_fit`` (CAPTURING.md item 107).

Each row of a ``descent`` sheet holds one or more cells in a font (an empty one too, a stored
height, a wrapped cell); Excel saved the workbook and its ``<row>`` gave the value.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from xlformat import Font
from xlformat._measure import _row_descent
from xlformat._platform import check_platform

CAPTURES = Path(__file__).parent / "captures"
FILES = {
    "mac": ("row_fit", "row_fit_descent", "row_fit_ranges", "row_fit_faces"),
    "windows": ("windows/row_fit", "windows/row_fit_faces"),
}
# rows matched, and rows in fonts the row model has not measured (sizes above 72 points)
EXPECTED = {"mac": (2299, 160), "windows": (2796, 200)}


def _font(label: str) -> Font:
    parts = label.split(" ")
    bold = italic = False
    while parts[-1] in ("bold", "italic", "theme"):
        word = parts.pop()
        bold |= word == "bold"
        italic |= word == "italic"
    return Font(" ".join(parts[:-1]), float(parts[-1]), bold=bold, italic=italic)


def _rows(name: str) -> list[dict[str, str]]:
    lines = [
        x
        for x in (CAPTURES / f"{name}.layout.tsv").read_text(encoding="utf-8").splitlines()
        if x and not x.startswith("#")
    ]
    header = lines[0].split("\t")
    return [dict(zip(header, x.split("\t"), strict=True)) for x in lines[1:]]


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_every_stored_descent_is_the_rule(platform: str) -> None:
    p = check_platform(platform, "autofit_height", windows=True)
    matched = unmeasured = 0
    for name in FILES[platform]:
        for row in _rows(name):
            if row["sheet"] != "descent":
                continue
            if not row["dy_descent"]:
                # Excel for Mac stores none in a workbook holding a font below 6 points
                assert platform == "mac", row
                assert name in ("row_fit", "row_fit_descent") or row["range"] == "small"
                continue
            normal = _font(row["normal_font"])
            labels = [cell.split(":", 1)[0] for cell in row["cells"].split("|")]
            fonts = [normal if label == "Normal" else _font(label) for label in labels]
            try:
                found = _row_descent(normal, fonts, p)
            except LookupError:
                unmeasured += 1
                continue
            assert found == float(row["dy_descent"]), (name, row["normal_font"], row["cells"])
            matched += 1
    assert (matched, unmeasured) == EXPECTED[platform]
