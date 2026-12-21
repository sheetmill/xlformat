"""Each face's ascent, descent and line gap in drawings against CAPTURING.md section 2 item 160:
the font files' numbers (``tests/captures/face_metrics.layout.tsv``) by the rule, checked
against the line pitch and the first baseline at zoom 100 that text boxes were captured with on
both platforms (the items `_drawing_mac` and `_drawing_windows` are written from)."""

from __future__ import annotations

import pytest

import xlformat
from capture import face_metrics
from xlformat import _drawing_mac, _drawing_windows, _face_metrics

TABLES = {"mac": _drawing_mac.LINES, "windows": _drawing_windows.LINES}
METRICS = {"mac": _face_metrics.MAC, "windows": _face_metrics.WINDOWS}
PITCH = 0.0002  # of an em: the captured pitch is fitted to 5 decimals
FIRST = 0.0007  # of an em: the first baseline at zoom 100, from pictures
# faces whose first baseline at zoom 100 lies elsewhere than ascent and gap, as their tables hold
# them: Comic Sans MS on both platforms, and Helvetica on the Mac, drawn by macOS's own numbers
FIRST_MISSES = {("mac", "Comic Sans MS"): 0.052, ("windows", "Comic Sans MS"): 0.029}
FIRST_MISSES[("mac", "Helvetica")] = 0.0089
CASES = [(platform, family) for platform, table in TABLES.items() for family in table]


def test_module_matches_the_capture() -> None:
    assert _face_metrics.__file__ is not None
    with open(_face_metrics.__file__, encoding="utf-8") as f:
        assert f.read() == face_metrics.render()


def test_every_drawing_face_has_metrics() -> None:
    for platform, table in TABLES.items():
        assert set(METRICS[platform]) == set(table)


@pytest.mark.parametrize(("platform", "family"), CASES)
def test_the_parts_add_up_to_the_captured_pitch(platform: str, family: str) -> None:
    units, ascent, descent, gap = METRICS[platform][family]
    pitch, _, first = TABLES[platform][family]
    assert abs((ascent + descent + gap) / units - pitch) <= PITCH
    assert abs((ascent + gap) / units - first) <= FIRST_MISSES.get((platform, family), FIRST)


def test_the_two_platforms_differ_only_where_their_files_do() -> None:
    differ = {f for f in _face_metrics.MAC if _face_metrics.MAC[f] != _face_metrics.WINDOWS[f]}
    assert differ == {"Helvetica", "Times New Roman"}
    assert _face_metrics.WINDOWS["Helvetica"] == _face_metrics.MAC["Arial"]
    assert _face_metrics.WINDOWS["Times New Roman"][3] == 87


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_vertical_metrics_gives_them_at_the_size(platform: str) -> None:
    v = xlformat.vertical_metrics(("Arial", 10), layout="drawing", platform=platform)
    assert (v.layout_ascent, v.layout_descent) == (1854 * 10 / 2048, 434 * 10 / 2048)
    assert v.layout_line_gap == 67 * 10 / 2048
    bold = xlformat.vertical_metrics(("Arial", 10, True), layout="drawing", platform=platform)
    assert bold.layout_ascent == v.layout_ascent  # every style places as regular
    aptos = xlformat.vertical_metrics(("Aptos Narrow", 12), layout="drawing", platform=platform)
    assert (aptos.layout_ascent, aptos.layout_descent, aptos.layout_line_gap) == (
        1923 * 12 / 2048,
        577 * 12 / 2048,
        0.0,
    )


def test_cells_have_none() -> None:
    v = xlformat.vertical_metrics(("Calibri", 11))
    assert (v.layout_ascent, v.layout_descent, v.layout_line_gap) == (None, None, None)


def test_an_alias_answers_as_its_face() -> None:
    a = xlformat.vertical_metrics(("arial", 10), layout="drawing")
    assert a == xlformat.vertical_metrics(("Arial", 10), layout="drawing")
