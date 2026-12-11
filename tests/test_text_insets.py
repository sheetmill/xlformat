"""Text insets against every row of the inset captures (CAPTURING.md section 2 item 81).

Each row holds four cells: left- and right-aligned under a single underline, whose ends are the
text's, then the same under a single accounting underline, whose text edges are the H's ink less
the bearings the plain cells show. In device pixels: the left inset from the left gridline's first
pixel column (column B's is under column A's fill, which ends on its last), the right one from the
text's last pixel column to the right gridline's first. A gridline is a pixel wide on Windows and
two on the Mac's 2x display.
"""

from __future__ import annotations

import math
import re
from pathlib import Path

import pytest

from xlformat import ColumnMetrics, column_metrics, text_insets

CAPTURES = Path(__file__).parent / "captures"
LAYOUTS = {
    "windows": CAPTURES / "windows" / "screen_insets.layout.tsv",
    "windows_more": CAPTURES / "windows" / "screen_insets_more.layout.tsv",
    "windows_rest": CAPTURES / "windows" / "screen_insets_rest.layout.tsv",
    "windows_last": CAPTURES / "windows" / "screen_insets_last.layout.tsv",
    "mac": CAPTURES / "insets.layout.tsv",
}
# rows each file holds: the first three faces, then Times New Roman, Arial Narrow, Tahoma and
# Verdana on Windows (CAPTURING.md section 2 item 99), the other families (item 100), Courier and
# MS Sans Serif at the ppems their digit is measured at (item 102)
CHECKED = {
    "windows": 444,
    "windows_more": 592,
    "windows_rest": 2656,
    "windows_last": 96,
    "mac": 444,
}
# Courier's and MS Sans Serif's rows past the ppems their width tables measure: text_insets raises
OUTSIDE = {"windows_last": 200}
# Haettenschweiler rows whose cells the reader could not measure (item 100)
UNREAD = {"windows_rest": 8}
# the Mac's first face row of each workbook: its right accounting cell's ink reads past its line
# (item 81); the line agrees
MAC_INK_MISREADS = {"Calibri 9", "Calibri 40"}


def _rows(path: Path) -> list[list[str]]:
    lines = path.read_text(encoding="utf-8").splitlines()
    return [x.split("\t") for x in lines if x and not x.startswith("#")][1:]


@pytest.mark.parametrize(
    "layout", ["windows", "windows_more", "windows_rest", "windows_last", "mac"]
)
def test_every_captured_row_matches_text_insets(layout: str) -> None:
    platform = layout.split("_")[0]
    px = 4 / 3 if platform == "windows" else 2.0  # device pixels a point at zoom 100
    width = 1 if platform == "windows" else 2  # a gridline's device pixels
    checked = 0
    unread = 0
    outside = 0
    for normal, zoom, tag, _rh, _ppp, *cells in _rows(LAYOUTS[layout]):
        face, size = tag.rsplit(" ", 1)
        if any("-" in cell.split() for cell in cells):
            unread += 1
            continue
        z = int(zoom)
        if layout == "windows_last" and round(float(size) * 4 / 3 * z / 100) > 32:
            with pytest.raises(LookupError, match="its digit is measured to ppem 32"):
                text_insets((face, float(size)), zoom=z, platform=platform)
            outside += 1
            continue
        got = text_insets((face, float(size)), normal_font=_font(normal), zoom=z, platform=platform)
        c = [[int(v) for v in cell.split()] for cell in cells]
        gl1, ls1, il1 = c[0][0], c[0][2], c[0][4]
        gr2, le2, ih2 = c[1][1], c[1][3], c[1][5]
        gl3, gr3, ls3, le3, il3 = c[2][0], c[2][1], c[2][2], c[2][3], c[2][4]
        gr4, ih4 = c[3][1], c[3][5]
        unit = px * z / 100
        assert ls1 - (gl1 - width + 1) == pytest.approx(got.left * unit), (platform, zoom, tag)
        assert gr2 - le2 - 1 == pytest.approx(got.right * unit), (platform, normal, zoom, tag)
        bearing_left, bearing_right = il1 - ls1, le2 - ih2
        assert il3 - bearing_left - gl3 == pytest.approx(got.accounting_left * unit)
        assert ls3 - gl3 == pytest.approx(got.accounting_left * unit)  # the line starts there
        assert gr3 - le3 - 1 == pytest.approx(got.accounting_right * unit)
        if not (platform == "mac" and tag in MAC_INK_MISREADS):
            assert gr4 - (ih4 + bearing_right) - 1 == pytest.approx(got.accounting_right * unit)
        checked += 1
    assert checked == CHECKED[layout]
    assert unread == UNREAD.get(layout, 0)
    assert outside == OUTSIDE.get(layout, 0)


def _font(label: str) -> tuple[str, float]:
    name, size = label.rsplit(" ", 1)
    return name, float(size)


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_the_column_insets_are_the_normal_fonts(platform: str) -> None:
    for font in (("Calibri", 11), ("Arial", 11), ("Aptos Narrow", 12), ("Calibri", 24)):
        m: ColumnMetrics = column_metrics(8.43, font, platform=platform)
        insets = text_insets(font, platform=platform)
        assert (m.left_inset, m.right_inset) == (insets.left, insets.right)


def test_windows_insets_resolve_names_as_windows_does() -> None:
    """Helv is MS Sans Serif on Windows (item 97), whose digit is its own, not Times New Roman's
    (the Mac's substitute for it)."""
    ms = text_insets(("MS Sans Serif", 18), platform="windows")  # ppem 24: digit 13
    assert ms == text_insets(("Helv", 18), platform="windows")
    assert (ms.left, ms.right) == (3.75, 3.0)
    assert ms != text_insets(("Times New Roman", 18), platform="windows")


def test_text_insets_raises_outside_its_captures() -> None:
    with pytest.raises(LookupError, match="no text insets"):
        text_insets(("Courier", 36), platform="windows")
    with pytest.raises(LookupError, match="no text insets"):
        text_insets(("Symbol", 11), platform="windows")
    with pytest.raises(LookupError):
        text_insets(("Geneva", 11), platform="mac")
    with pytest.raises(LookupError, match="no text insets"):
        text_insets(("Calibri", 100), platform="mac")
    with pytest.raises(LookupError, match="under one screen unit"):
        text_insets(("Calibri", 1), zoom=10, platform="windows")


# the faces and italics captures (CAPTURING.md section 2 items 83 and 84); at zoom 150 a 36-point
# face sits at screen size 54, whose overhang item 87's rule gives as Excel shows it
def test_windows_italics_end_their_overhang_further_in() -> None:
    from xlformat import Font

    rows = _rows(CAPTURES / "windows" / "screen_insets_italics.layout.tsv")
    assert len(rows) == 48
    missed = []
    for _normal, zoom, tag, _rh, _ppp, *cells in rows:
        family, size, _ = tag.rsplit(" ", 2)
        z = int(zoom)
        got = text_insets(Font(family, float(size), italic=True), zoom=z, platform="windows")
        unit = 4 / 3 * z / 100  # device pixels a sheet point
        c = [[int(v) for v in cell.split()] for cell in cells]
        assert c[0][2] - c[0][0] == pytest.approx(got.left * unit), (tag, z)
        assert c[2][2] - c[2][0] == pytest.approx(got.accounting_left * unit), (tag, z)
        text_end = c[1][1] - c[1][3] - 1  # right-aligned: from the underline's end to the line
        assert c[3][1] - c[3][5] - (c[1][3] - c[1][5]) - 1 == text_end  # beside accounting too
        if text_end != pytest.approx(got.right * unit):
            missed.append((tag, z, text_end - round(got.right * unit)))
    assert missed == []


def test_the_drawn_styles_of_courier_and_ms_sans_serif() -> None:
    """Bold, italic and bold italic of the two, and Helv, at every ppem from 11 to 32 (item 140)."""
    from xlformat import Font

    rows = _rows(CAPTURES / "windows" / "screen_insets_drawn.layout.tsv")
    assert len(rows) == 428
    checked = set()
    for _normal, zoom, tag, _rh, _ppp, *cells in rows:
        match = re.fullmatch(r"(.+?) ([\d.]+)( bold)?( italic)?", tag)
        assert match is not None
        family, size, bold, italic = match.groups()
        font = Font(family, float(size), bold is not None, italic is not None)
        z = int(zoom)
        unit = 4 / 3 * z / 100  # device pixels a sheet point
        ppem = math.floor(float(size) * unit + 0.5)
        if ppem > 32:
            with pytest.raises(LookupError, match="its digit is measured to ppem 32"):
                text_insets(font, zoom=z, platform="windows")
            continue
        got = text_insets(font, zoom=z, platform="windows")
        c = [[int(v) for v in cell.split()] for cell in cells]
        text_end = c[3][1] - c[3][5] - (c[1][3] - c[1][5]) - 1
        assert (
            c[0][2] - c[0][0],  # the underline's start and, right-aligned, its end
            c[1][1] - c[1][3] - 1,
            c[2][2] - c[2][0],  # the same beside an accounting underline
            text_end,
        ) == pytest.approx(
            [v * unit for v in (got.left, got.right, got.accounting_left, got.accounting_right)]
        ), (tag, z)
        checked.add((family, font.style, ppem))
    styles = ("bold", "italic", "bold_italic")
    for family in ("Courier", "MS Sans Serif"):
        assert {(family, s, p) for s in styles for p in range(11, 33)} <= checked


FACES_FILES = {"insets_faces.layout.tsv": 30, "insets_italics.layout.tsv": 18}


@pytest.mark.parametrize("name", sorted(FACES_FILES))
def test_the_faces_captures_match_text_insets(name: str) -> None:
    from xlformat import Font

    checked = 0
    rows = _rows(CAPTURES / name)
    first = rows[0][2]  # the face row read first: item 81's ink misread
    for _normal, zoom, tag, _rh, _ppp, *cells in rows:
        words = tag.split(" ")
        italic = words[-1] == "italic"
        if italic:
            words = words[:-1]
        z = int(zoom)
        font = Font(" ".join(words[:-1]), float(words[-1]), italic=italic)
        got = text_insets(font, zoom=z, platform="mac")
        c = [[int(v) for v in cell.split()] for cell in cells]
        unit = 2 * z / 100  # device pixels a sheet point
        clear = (got.left - 100 / z) * unit  # the accounting line ends at the clear space
        assert c[0][2] - (c[0][0] - 1) == pytest.approx(got.left * unit), (tag, z)
        assert c[2][2] - c[2][0] == pytest.approx(got.accounting_left * unit), (tag, z)
        assert c[2][1] - c[2][3] - 1 == pytest.approx(clear), (tag, z)
        assert c[1][1] - c[1][3] - 1 == pytest.approx(got.right * unit), (tag, z)
        bearing = c[1][3] - c[1][5]
        if tag != first:
            text_end = c[3][5] + bearing
            assert c[3][1] - text_end - 1 == pytest.approx(got.accounting_right * unit)
        checked += 1
    assert checked == FACES_FILES[name]


def test_windows_insets_under_9_points() -> None:
    """Seven faces from 5 to 8.5 points, two of them in every style (item 144)."""
    from xlformat import Font

    rows = _rows(CAPTURES / "windows" / "screen_insets_small.layout.tsv")
    assert len(rows) == 208
    for _normal, zoom, tag, _rh, _ppp, *cells in rows:
        match = re.fullmatch(r"(.+?) ([\d.]+)( bold)?( italic)?", tag)
        assert match is not None
        font = Font(match[1], float(match[2]), match[3] is not None, match[4] is not None)
        got = text_insets(font, zoom=int(zoom), platform="windows")
        unit = 4 / 3 * int(zoom) / 100
        c = [[int(v) for v in cell.split()] for cell in cells]
        assert (
            c[0][2] - c[0][0],
            c[1][1] - c[1][3] - 1,
            c[2][2] - c[2][0],
        ) == pytest.approx([v * unit for v in (got.left, got.right, got.accounting_left)]), tag
