"""``vertical_metrics`` against ``tests/captures/vertical.layout.tsv`` (CAPTURING.md items 47, 55).

The capture holds, per Normal font (Calibri 11, Aptos Narrow 11, Arial 10), each row's height
and, in image pixels from the row's top at 2 a point, the top and the bottom of the ink of "H"
per line (the bottom being the baseline) and the bottom of "g". Each row's tag names its
alignment and face; the test rebuilds every baseline from the face's metrics and the row's
height, to half a point, and the ink exactly.
"""

from __future__ import annotations

import copy
import csv
import dataclasses
import pickle
import re
from pathlib import Path

import pytest

from xlformat import Font, InkMetrics, VerticalMetrics, ink_metrics, vertical_metrics

LAYOUT = Path(__file__).parent / "captures" / "vertical.layout.tsv"
PIXELS_PER_POINT = 2
# The file's distances run from each row's top as computed from the view's first marker band, which
# starts below the column header's separator; every other band starts on its own top gridline, 2 px
# higher (band_shift -2). So each row's own top is 2 px above the file's origin (CAPTURING.md
# section 2 item 54).
FRAME_PX = 2
_FAMILIES = "Calibri|Aptos Narrow|Arial|Times New Roman|Courier New|Georgia"
PHASE_DESCENDERS = {
    ("Arial", "11"), ("Arial", "16"),
    ("Times New Roman", "11"), ("Times New Roman", "16"), ("Times New Roman", "20"),
    ("Georgia", "11"), ("Georgia", "20"),
}  # fmt: skip
_FACE = re.compile(rf"({_FAMILIES}) (\d+)((?: bold)?)((?: italic)?)$")


def _font(label: str) -> Font:
    m = _FACE.search(label)
    assert m, label
    return Font(m.group(1), float(m.group(2)), bool(m.group(3)), bool(m.group(4)))


def _baselines(
    normal: VerticalMetrics, face: VerticalMetrics, tag: str, height: float
) -> list[float]:
    """Each line's baseline below the row's top, as the metrics place it."""
    kind = tag.split()[0]
    lines = int(tag.split()[1]) if kind == "wrapped" else 1
    # wrapped text in a face with a smaller line inset sits higher by the difference
    lift = max(0.0, normal.line_inset - face.line_inset) if kind == "wrapped" else 0.0
    # face is measured with the workbook's Normal font passed, so its baseline_from_bottom
    # already holds the Normal font's floor
    last = height - face.baseline_from_bottom - lift
    bottom = [last - (lines - 1 - i) * face.line_pitch for i in range(lines)]
    if kind == "top":
        return [face.baseline_from_top]
    if kind == "center":
        return [(face.baseline_from_top + bottom[0]) / 2]
    return bottom


def _rows() -> list[list[str]]:
    with LAYOUT.open(encoding="utf-8") as f:
        lines = [line for line in f if not line.startswith("#")]
    return list(csv.reader(lines, dialect="excel-tab"))[1:]


def test_every_captured_placement() -> None:
    rows = _rows()
    assert len(rows) == 2340
    misses = []
    for normal_label, tag, _, height, _, _, h_ink, g_ink in rows:
        normal = vertical_metrics(_font(normal_label), platform="mac")
        face = vertical_metrics(_font(tag), normal_font=_font(normal_label), platform="mac")
        ink = [tuple(int(v) for v in line.split("-")) for line in h_ink.split()]
        tails = [int(v) for v in g_ink.split()]
        got = [(bottom + 1 + FRAME_PX) / PIXELS_PER_POINT for _, bottom in ink]
        want = _baselines(normal, face, tag, float(height))
        if len(got) != len(want) or any(abs(a - b) > 0.5 for a, b in zip(got, want, strict=False)):
            misses.append((normal_label, tag, got, want))
        for (top, bottom), tail in zip(ink, tails, strict=True):
            cap = (bottom + 1 - top) / PIXELS_PER_POINT
            descender = (tail - bottom) / PIXELS_PER_POINT
            # these faces draw the descender half a point either way by the baseline's pixel
            # position (the same in all three workbooks, by alignment)
            face_key = _FACE.search(tag)
            assert face_key, tag
            slack = 0.5 if (face_key[1], face_key[2]) in PHASE_DESCENDERS else 0.0
            ink = ink_metrics(_font(tag), platform="mac")
            if cap != ink.cap_height or abs(descender - ink.descender) > slack:
                misses.append((normal_label, tag, (cap, descender)))
    assert not misses, f"{len(misses)} rows differ: {misses[:10]}"


def test_fields() -> None:
    m = vertical_metrics(platform="mac")
    assert m == VerticalMetrics(
        baseline_from_top=12.0,
        baseline_from_bottom=3.0,
        font_height=15.0,
        line_height=16.0,
        line_pitch=15.0,
        line_inset=1.0,
    )
    assert vertical_metrics(Font("Calibri", 16, italic=True), platform="mac") == vertical_metrics(
        ("Calibri", 16), platform="mac"
    )
    assert ink_metrics(platform="mac") == InkMetrics(cap_height=7.0, descender=2.0)


def test_the_ink_fields_of_vertical_metrics_are_deprecated() -> None:
    m = vertical_metrics(("Arial", 14), platform="mac")
    with pytest.warns(DeprecationWarning, match="ink_metrics"):
        assert m.cap_height == ink_metrics(("Arial", 14), platform="mac").cap_height
    with pytest.warns(DeprecationWarning, match="ink_metrics"):
        assert m.descender == ink_metrics(("Arial", 14), platform="mac").descender
    # placement covers every supported size; ink only what was measured
    assert vertical_metrics(("Times New Roman", 13), platform="mac").baseline_from_top == 14.0
    with pytest.raises(LookupError, match="no ink measured for Times New Roman 13"):
        ink_metrics(("Times New Roman", 13), platform="mac")


def test_unmeasured_faces() -> None:
    with pytest.raises(LookupError, match="no ink measured for Calibri 21"):
        ink_metrics(("Calibri", 21), platform="mac")
    with pytest.raises(LookupError, match="no row heights for Calibri 73"):
        vertical_metrics(("Calibri", 73), platform="mac")
    with pytest.raises(LookupError, match="Comic Sans"):
        vertical_metrics("Comic Sans", platform="mac")


def test_the_normal_font_floors_a_bottom_aligned_baseline() -> None:
    # Calibri 9 and Arial 9 to 11 sit 2 points up of their own and 3 under a Calibri 11 Normal
    # font, 2 under Arial 10 (vertical.layout.tsv, CAPTURING.md section 2 item 55)
    assert vertical_metrics(("Calibri", 9), platform="mac").baseline_from_bottom == 2.0
    assert (
        vertical_metrics(
            ("Calibri", 9), normal_font=("Calibri", 11), platform="mac"
        ).baseline_from_bottom
        == 3.0
    )
    assert (
        vertical_metrics(
            ("Calibri", 9), normal_font=("Arial", 10), platform="mac"
        ).baseline_from_bottom
        == 2.0
    )
    assert (
        vertical_metrics(
            ("Arial", 11), normal_font=("Aptos Narrow", 11), platform="mac"
        ).baseline_from_bottom
        == 3.0
    )
    # a face that sits higher than the Normal font keeps its own
    assert (
        vertical_metrics(
            ("Calibri", 24), normal_font=("Arial", 10), platform="mac"
        ).baseline_from_bottom
        == 6.0
    )
    # the default is the cell's own font
    assert vertical_metrics(("Calibri", 11), platform="mac") == vertical_metrics(
        ("Calibri", 11), normal_font=("Calibri", 11), platform="mac"
    )
    with pytest.raises(LookupError, match="Comic Sans"):
        vertical_metrics(("Calibri", 11), normal_font="Comic Sans", platform="mac")


def test_vertical_metrics_shows_its_fields_only() -> None:
    m = vertical_metrics(("Arial", 14), platform="mac")
    fields = ("baseline_from_top", "baseline_from_bottom", "font_height", "line_height",
              "line_pitch", "line_inset", "layout_line_pitch",
              "layout_baseline_from_top", "layout_ascent", "layout_descent",
              "layout_line_gap")  # fmt: skip
    assert tuple(f.name for f in dataclasses.fields(m)) == fields
    assert tuple(dataclasses.asdict(m)) == fields
    assert "_font" not in repr(m)
    assert not hasattr(m, "__dict__")
    plain = VerticalMetrics(*dataclasses.astuple(m))
    assert plain == m
    assert hash(plain) == hash(m)
    assert vertical_metrics(("Arial", 14), platform="mac") == m
    # replace keeps the fields; the result does not know its font, so the deprecated ink raises
    moved = dataclasses.replace(m, font_height=20.0)
    assert moved.font_height == 20.0
    assert moved.line_inset == m.line_inset
    with (
        pytest.warns(DeprecationWarning, match="cap_height"),
        pytest.raises(LookupError, match="does not know its font"),
    ):
        moved.cap_height  # noqa: B018
    # so does one made directly
    with (
        pytest.warns(DeprecationWarning, match="descender"),
        pytest.raises(LookupError, match="does not know its font"),
    ):
        plain.descender  # noqa: B018
    # a copy or a pickle keeps it
    for kept in (copy.copy(m), pickle.loads(pickle.dumps(m))):
        assert kept == m
        with pytest.warns(DeprecationWarning, match="cap_height"):
            assert kept.cap_height == ink_metrics(("Arial", 14), platform="mac").cap_height


SPLIT_LAYOUT = Path(__file__).parent / "captures" / "vertical_split.layout.tsv"
_SPLIT_FACE = re.compile(
    r"(Arial Black|Candara|Comic Sans MS|Consolas|Haettenschweiler|Impact|Calibri) (\d+)$"
)
# Comic Sans MS's "H" reaches 83/2048 em below the baseline (the glyph's yMin in the font), so
# the bottom of its ink lies that much, in whole pixels, under the baseline
H_BELOW_BASELINE = {"Comic Sans MS": 83 / 2048}
# known deviation: Placement: Candara centered below 11 points
# CAPTURING.md section 2 item 94: Candara centered at 6, 7 and 9 points sits a point lower than
# the placement gives (its top- and bottom-aligned rows half a point, within the tolerance)
SPLIT_MISSES = {
    "center F Candara 6",
    "center F Candara 7",
    "center 2F Candara 7",
    "center F Candara 9",
    "center 2F Candara 9",
}


def test_the_split_faces_on_screen() -> None:
    # the six faces whose ascent is captured per size (item 92) and Calibri below 7.5 points,
    # under a Calibri 11 Normal font; the row Excel caps at 409.5 points is the caller's
    with SPLIT_LAYOUT.open(encoding="utf-8") as f:
        rows = list(csv.reader([ln for ln in f if not ln.startswith("#")], dialect="excel-tab"))[1:]
    assert len(rows) == 504
    normal = vertical_metrics(Font("Calibri", 11), platform="mac")
    misses = []
    for _, tag, _, height, _, _, h_ink, _ in rows:
        if float(height) == 409.5:
            continue
        m = _SPLIT_FACE.search(tag)
        assert m, tag
        font = Font(m[1], float(m[2]))
        face = vertical_metrics(font, normal_font=Font("Calibri", 11), platform="mac")
        # the dip as drawn: whole pixels at 2 a point
        dip = (
            round(H_BELOW_BASELINE.get(m[1], 0.0) * font.size * PIXELS_PER_POINT) / PIXELS_PER_POINT
        )
        ink = [tuple(int(v) for v in line.split("-")) for line in h_ink.split()]
        got = [(bottom + 1 + FRAME_PX) / PIXELS_PER_POINT - dip for _, bottom in ink]
        want = _baselines(normal, face, tag, float(height))
        good = len(got) == len(want) and all(
            abs(a - b) <= 0.5 for a, b in zip(got, want, strict=False)
        )
        if good == (tag in SPLIT_MISSES):
            misses.append((tag, got, want))
    assert not misses, f"{len(misses)} rows differ: {misses[:10]}"
