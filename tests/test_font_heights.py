"""``row_metrics`` against ``font_height.layout.tsv`` and ``wrapped_height.layout.tsv``.

The first holds, for six faces in workbooks whose Normal style is the face at 1 point, the row
Excel fits to a number in the face at every size from 1 to 72 in half steps, and to the face at
9, 11, 14 and 20 beside Calibri at 9 to 24. The second holds one to three wrapped lines of each
face at 9, 11, 14 and 20 under a Calibri 20 and a Calibri 9 Normal font (CAPTURING.md section 2
item 57).
"""

from __future__ import annotations

import gzip
import re
from pathlib import Path

import pytest
from capture.cases import font_underline

from xlformat import Font, row_metrics

CAPTURES = Path(__file__).parent / "captures"
_FACE = re.compile(r"(.+?) (\d+(?:\.5)?)")


def _rows(name: str) -> list[list[str]]:
    path = CAPTURES / name
    opener = gzip.open if path.suffix == ".gz" else open
    with opener(path, "rt", encoding="utf-8") as f:
        return [line.rstrip("\n").split("\t") for line in f if not line.startswith("#")][1:]


# font_height_more.layout.tsv (CAPTURING.md section 2 item 91): faces whose heights follow no one
# slope, and whose rows beside Calibri show an ascent other than ceil(size) + 1; their heights and
# ascents are captured per size (item 92, _rows_mac.py)
IRREGULAR = ("Arial Black", "Candara", "Comic Sans MS", "Consolas", "Haettenschweiler", "Impact")


@pytest.mark.parametrize(
    ("name", "faces"), [("font_height.layout.tsv", 6), ("font_height_more.layout.tsv", 22)]
)
def test_every_face_at_every_size_and_beside_calibri(name: str, faces: int) -> None:
    rows = _rows(name)
    assert len(rows) == faces * 179
    _assert_rows(rows)


def _assert_rows(rows: list[list[str]]) -> None:
    misses = []
    for face, tag, height in rows:
        if " beside " in tag:
            own, other = tag.split(" beside ")
            m, n = _FACE.fullmatch(own), _FACE.fullmatch(other)
            assert m, tag
            assert n, tag
            got = row_metrics(
                (face, 1.0), cell_fonts=[(m[1], float(m[2])), (n[1], float(n[2]))], platform="mac"
            ).height
        else:
            m = _FACE.fullmatch(tag)
            assert m, tag
            got = row_metrics((face, 1.0), cell_fonts=[(m[1], float(m[2]))], platform="mac").height
        if got != float(height):
            misses.append((face, tag, height, got))
    assert not misses, f"{len(misses)} rows differ: {misses[:10]}"


def test_wrapped_lines_of_every_face() -> None:
    rows = _rows("wrapped_height.layout.tsv")
    assert len(rows) == 144
    misses = []
    for normal, tag, height in rows:
        m = re.fullmatch(r"(.+?) (\d+) wrapped (\d)", tag)
        assert m, tag
        n = _FACE.fullmatch(normal)
        assert n, normal
        got = row_metrics(
            ("Calibri", float(n[2])), wrapped=[((m[1], float(m[2])), int(m[3]))], platform="mac"
        ).height
        if got != float(height):
            misses.append((normal, tag, height, got))
    assert not misses, f"{len(misses)} rows differ: {misses[:10]}"


def test_every_underlined_row() -> None:
    # underline_height.layout.tsv: every face at every whole size from 6 to 72 under each
    # underline style
    rows = _rows("underline_height.layout.tsv")
    assert len(rows) == 2814
    misses = []
    for tag, height in rows:
        m = re.fullmatch(r"(.+?) (\d+) (\w+) (\d)", tag)
        assert m, tag
        face, size, underline, lines = m[1], float(m[2]), m[3], int(m[4])
        font = Font(
            face, size, underline=None if underline == "none" else font_underline(underline)
        )
        if lines == 1:
            got = row_metrics(("Calibri", 1.0), cell_fonts=[font], platform="mac").height
        else:
            got = row_metrics(("Calibri", 1.0), wrapped=[(font, lines)], platform="mac").height
        if got != float(height):
            misses.append((tag, height, got))
    assert not misses, f"{len(misses)} rows differ: {misses[:10]}"


def test_underline_names() -> None:
    with pytest.raises(ValueError, match="underline must be one of"):
        Font("Calibri", 11, underline="accounting")


def test_underline_takes_snake_case_and_the_files_spelling_deprecated() -> None:
    for new, old in (
        ("single_accounting", "singleAccounting"),
        ("double_accounting", "doubleAccounting"),
    ):
        font = Font("Calibri", 11, underline=new)
        assert font.underline == new
        with pytest.warns(
            DeprecationWarning, match=f"underline={old!r} is deprecated; use {new!r}"
        ):
            deprecated = Font("Calibri", 11, underline=old)
        assert deprecated == font
        assert deprecated.underline == new
        assert row_metrics(deprecated, platform="mac") == row_metrics(font, platform="mac")


def test_times_new_roman_accounting_at_half_sizes() -> None:
    # accounting_height.layout.tsv: Times New Roman and Georgia at every half point from 36 to 41
    rows = _rows("accounting_height.layout.tsv")
    assert len(rows) == 132
    misses = []
    for tag, height in rows:
        m = re.fullmatch(r"(.+?) ([\d.]+) (\w+) (\d)", tag)
        assert m, tag
        face, size, underline, lines = m[1], float(m[2]), m[3], int(m[4])
        font = Font(
            face, size, underline=None if underline == "none" else font_underline(underline)
        )
        if lines == 1:
            got = row_metrics(("Calibri", 1.0), cell_fonts=[font], platform="mac").height
        else:
            got = row_metrics(("Calibri", 1.0), wrapped=[(font, lines)], platform="mac").height
        if got != float(height):
            misses.append((tag, height, got))
    assert not misses, f"{len(misses)} rows differ: {misses[:10]}"


@pytest.mark.parametrize("name", ["underline_height.layout.tsv", "accounting_height.layout.tsv"])
def test_accounting_height_is_what_the_underline_adds(name: str) -> None:
    # each accounting row's captured height less the same row's without an underline
    rows = dict(_rows(name))
    checked, misses = 0, []
    for tag, height in rows.items():
        m = re.fullmatch(r"(.+?) ([\d.]+) (\w+Accounting) (\d)", tag)
        if not m:
            continue
        face, size, underline, lines = m[1], float(m[2]), m[3], int(m[4])
        plain = rows[f"{m[1]} {m[2]} none {m[4]}"]
        font = Font(face, size, underline=font_underline(underline))
        if lines == 1:
            got = row_metrics(("Calibri", 1.0), cell_fonts=[font], platform="mac")
        else:
            got = row_metrics(("Calibri", 1.0), wrapped=[(font, lines)], platform="mac")
        checked += 1
        if got.accounting_height != float(height) - float(plain):
            misses.append((tag, float(height) - float(plain), got.accounting_height))
    assert checked
    assert not misses, f"{len(misses)} rows differ: {misses[:10]}"


@pytest.mark.parametrize(
    ("name", "count"),
    [("font_height_split.layout.tsv.gz", 42954), ("font_height_split2.layout.tsv.gz", 6524)],
)
def test_the_split_faces_and_the_small_sizes(name: str, count: int) -> None:
    # item 92: the six faces alone and beside Calibri (1 to 93 points) and Arial; every face at 1
    # to 8.5 points beside Calibri 9 to 12. The Normal font is the face (split) or Calibri at 1
    # point (the small sizes), as rows[0] names it; Calibri above 72 points is not modeled.
    rows = _rows(name)
    assert len(rows) == count
    with gzip.open(CAPTURES / name, "rt", encoding="utf-8") as f:
        header = [next(f) for _ in range(4)][3]
    assert "Normal style the face at 1 point" in header
    small = name.endswith("split2.layout.tsv.gz")
    kept = []
    for face, tag, height in rows:
        other = re.fullmatch(r".+ beside \w+ (\d+)", tag)
        if other and float(other[1]) > 72:
            continue
        normal = "Calibri" if small and face not in IRREGULAR else face
        if small and " beside Calibri " in tag:
            normal = "Calibri"
        kept.append([normal, tag, height])
    _assert_rows(kept)


def test_wrapped_lines_of_the_split_faces() -> None:
    rows = _rows("wrapped_height_split.layout.tsv")
    assert len(rows) == 144
    misses = []
    for normal, tag, height in rows:
        m = re.fullmatch(r"(.+?) (\d+) wrapped (\d)", tag)
        assert m, tag
        got = row_metrics(
            ("Calibri", float(normal.split()[1])),
            wrapped=[((m[1], float(m[2])), int(m[3]))],
            platform="mac",
        ).height
        if got != float(height):
            misses.append((normal, tag, height, got))
    assert not misses, f"{len(misses)} rows differ: {misses[:10]}"


def test_a_name_matches_ignoring_case() -> None:
    more = {(f, t): h for f, t, h in _rows("font_height_more.layout.tsv")}
    known = {(f, t): h for f, t, h in _rows("font_height.layout.tsv")}
    lower = {t.replace("arial", "Arial", 1): h for (f, t), h in more.items() if f == "arial"}
    assert lower == {t: h for (f, t), h in known.items() if f == "Arial"}


def test_the_split_table_is_what_the_captures_give() -> None:
    from capture.mac_rows import MODULE, fit, render

    table, problems = fit()
    assert not problems
    assert render(table) == MODULE.read_text(encoding="utf-8")
