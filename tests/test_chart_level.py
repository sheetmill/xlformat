"""How wide Excel takes a chart's category labels when it decides whether they stay level,
against CAPTURING.md section 2 item 164, both platforms: the drawing width on a text axis, and on a
date axis each digit 0.115 times the size wider, with one ratio to the slot fitted on the labels
without a digit (the forms were frozen in ``capture/predictions/chart_level.tsv`` before the run).
"""

from __future__ import annotations

from pathlib import Path

import pytest

from capture import chart_level

CAPTURES = Path(__file__).parent / "captures"
FILES = {
    "mac": CAPTURES / "chart_level.layout.tsv",
    "windows": CAPTURES / "windows" / "chart_level.layout.tsv",
}


def _rows(path: Path) -> list[list[str]]:
    body = [x.split("\t") for x in path.read_text(encoding="utf-8").splitlines()]
    return [x for x in body if not x[0].startswith("#")][1:]


def _score(platform: str, kind: str, form: str) -> tuple[int, int]:
    want = {
        r[0]: dict(zip(chart_level.FORMS, map(float, r[2:]), strict=True))
        for r in _rows(chart_level.PREDICTIONS)
        if r[1] == platform
    }
    got = _rows(FILES[platform])

    def ratio(r: list[str], form: str) -> float:
        return want[r[0]][form] / (float(r[9]) / int(r[4]))

    fit = [(ratio(r, "drawing"), r[11] == "1") for r in got
           if r[1] == "text" and not any(ch.isdigit() for ch in r[6])]  # fmt: skip
    cut = max(sorted({x for x, _ in fit}), key=lambda c: sum((x <= c) == lv for x, lv in fit))
    held = [(ratio(r, form), r[11] == "1") for r in got
            if r[1] == kind and any(ch.isdigit() for ch in r[6])]  # fmt: skip
    return sum((x <= cut) == lv for x, lv in held), len(held)


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_a_text_axis_takes_digits_as_drawn(platform: str) -> None:
    right, n = _score(platform, "text", "drawing")
    assert right / n > 0.97
    for form in ("pad_size", "pad_fixed", "digits_x1.2", "digits_11pt"):
        assert _score(platform, "text", form)[0] < right - 70


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_a_date_axis_widens_each_digit_by_a_share_of_the_size(platform: str) -> None:
    right, n = _score(platform, "date", "pad_size")
    assert right / n > 0.97
    assert _score(platform, "date", "drawing")[0] < right - 25
    assert _score(platform, "date", "pad_fixed")[0] < right
    assert _score(platform, "date", "digits_11pt")[0] < right - 25


def test_the_platforms_decide_alike() -> None:
    mac = {r[0]: r[11] for r in _rows(FILES["mac"])}
    windows = {r[0]: r[11] for r in _rows(FILES["windows"])}
    assert len(mac) == 768
    assert len(windows) == 752
    assert all(mac[k] == v for k, v in windows.items())
