"""Rows beside thick, medium and double borders: ``border_rows`` (CAPTURING.md item 114).

Each saved row's height is ``autofit_height`` of its cell with the row's stored marks
(``thick_top``, ``thick_bottom``), on both platforms and in all three sheets (borders set by
Excel, set and fitted, or written in the file and fitted on opening); and the marks Excel stores
for a border it sets follow its style and edge.
"""

from __future__ import annotations

from pathlib import Path

import pytest
from capture.border_rows import STEP, TEXT, WRAP_TEXT, Case, cases, row_of

from xlformat import Font, RowCell, autofit_height, file_column_metrics

CAPTURES = Path(__file__).parent / "captures"


def _rows(platform: str) -> list[list[str]]:
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    lines = (folder / "border_rows.layout.tsv").read_text(encoding="utf-8").splitlines()
    return [x.split("\t") for x in lines if x and not x.startswith("#")][1:]


def _cells(case: Case | None, normal: Font, platform: str) -> list[RowCell]:
    if case is None:
        return []
    if case.content == "arial16":
        return [RowCell(TEXT, Font("Arial", 16))]
    if case.content == "wrap":
        width = file_column_metrics(None, normal_font=normal, platform=platform).width
        return [RowCell(WRAP_TEXT, None, wrap=True, column_width=width)]
    return [RowCell(TEXT, None)]


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_every_row_is_excels(platform: str) -> None:
    count = marked = 0
    for normal_label, sheet, row, _, ht, _, top, bottom in _rows(platform):
        if row == "format":
            continue
        face, size = normal_label.rsplit(" ", 1)
        normal = Font(face, float(size))
        r = int(row)
        by_row = {row_of(k): c for k, c in enumerate(cases(sheet))}
        found = autofit_height(
            _cells(by_row.get(r), normal, platform), normal_font=normal, platform=platform,
            thick_top=top == "1", thick_bottom=bottom == "1",
        )  # fmt: skip
        stored = (
            float(ht) if ht != "-" else autofit_height([], normal_font=normal, platform=platform)
        )
        assert found == stored, (platform, normal_label, sheet, r)
        count += 1
        marked += top == "1" or bottom == "1"
    assert (count, marked) == (1773, 648)  # three Normal fonts: 591 rows, 216 marked


def _expected_marks(case: Case) -> dict[int, str]:
    """The marks Excel stores for a border it sets, by row offset from the case's row."""
    if case.style in ("thick", "double"):
        return {0: "-B", 1: "T-"} if case.edge == "bottom" else {-1: "-B", 0: "T-"}
    if case.style == "medium":
        return {0: "-B"} if case.edge == "bottom" else {-1: "-B"}
    return {}


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_the_marks_follow_the_border(platform: str) -> None:
    marks = {
        (n, s, int(r)): ("T" if t == "1" else "-") + ("B" if b == "1" else "-")
        for n, s, r, _, _, _, t, b in _rows(platform)
        if r != "format"
    }
    normals = {n for n, _, _ in marks}
    for normal in normals:
        for sheet in ("set", "fit", "open"):
            for k, case in enumerate(cases(sheet)):
                r = row_of(k)
                if sheet == "open":  # the file's marks, as written, are kept
                    want = (
                        _expected_marks(Case("thick", case.edge, "cell", "")) if case.marks else {}
                    )
                else:
                    want = _expected_marks(case)
                for offset in range(-1, STEP - 1):
                    assert marks[normal, sheet, r + offset] == want.get(offset, "--"), (
                        platform, normal, sheet, case.label, offset,
                    )  # fmt: skip
