"""``RowMetrics.file_descent``, the ``x14ac:dyDescent`` Excel stores for a row, against
``row_fit`` (CAPTURING.md item 107).

Each row of a ``descent`` sheet holds one or more cells in a font (an empty one too, a stored
height, a wrapped cell, an underline style); Excel saved the workbook and its ``<row>`` gave the
value.
"""

from __future__ import annotations

from pathlib import Path

import pytest
from capture.cases import font_underline

from xlformat import Font, row_metrics

CAPTURES = Path(__file__).parent / "captures"
FILES = {
    "mac": ("row_fit", "row_fit_descent", "row_fit_ranges", "row_fit_faces", "row_fit_accounting"),
    "windows": ("windows/row_fit", "windows/row_fit_faces", "windows/row_fit_accounting"),
}
# rows matched, and rows the row model does not answer: sizes above 72 points, and on Windows
# accounting underlines (single accounting adds three underline thicknesses there, double
# accounting less from 16 points: not modeled)
EXPECTED = {"mac": (2523, 160), "windows": (2908, 312)}


def _font(label: str, underline: str | None = None) -> Font:
    parts = label.split(" ")
    bold = italic = False
    while parts[-1] in ("bold", "italic", "theme"):
        word = parts.pop()
        bold |= word == "bold"
        italic |= word == "italic"
    return Font(
        " ".join(parts[:-1]), float(parts[-1]), bold=bold, italic=italic, underline=underline
    )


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
            cells = row["cells"].split("|")
            underline = None
            if cells[-1].startswith("underline:"):
                underline = font_underline(cells.pop().removeprefix("underline:"))
            labels = [cell.split(":", 1)[0] for cell in cells]
            fonts = [normal if label == "Normal" else _font(label, underline) for label in labels]
            try:
                found = row_metrics(normal, cell_fonts=fonts, platform=platform).file_descent
            except LookupError:
                unmeasured += 1
                continue
            assert found == float(row["dy_descent"]), (name, row["normal_font"], row["cells"])
            matched += 1
    assert (matched, unmeasured) == EXPECTED[platform]
