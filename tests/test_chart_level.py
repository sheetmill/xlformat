"""How wide Excel takes a chart's category labels when it decides whether they stay level,
against CAPTURING.md section 2 item 164, both platforms: the drawing width on a text axis, and on a
date axis 1.2 times the first label's drawing width; the text axis' ratio to the slot fitted on
the labels without a digit (the forms were frozen in ``capture/predictions/chart_level.tsv``
before the run).
"""

from __future__ import annotations

from pathlib import Path

import pytest

pytest.importorskip("openpyxl")  # capture's modules need it; the sdist's tests may lack it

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
def test_a_date_axis_takes_its_first_label_1_2_times_as_wide(platform: str) -> None:
    every = chart_level.cases()
    right = widest = total = 0
    for r in _rows(FILES[platform]):
        if r[1] != "date":
            continue
        case = every[int(r[0])]
        labels = chart_level.date_labels(case.date_format, case.count)
        slot = float(r[9]) / int(r[4])

        def fits(text: str, case: chart_level.Case = case, slot: float = slot) -> bool:
            return 1.2 * chart_level.drawn(text, case.face, case.size, platform) <= slot

        level = r[11] == "1"
        right += fits(labels[0]) == level
        widest += (
            fits(max(labels, key=lambda t, c=case: chart_level.drawn(t, c.face, c.size, platform)))
            == level
        )
        total += 1
    assert right >= total - 2
    assert widest < right - 10  # the first label stands for all, not the widest


def test_the_platforms_decide_alike() -> None:
    mac = {r[0]: r[11] for r in _rows(FILES["mac"])}
    windows = {r[0]: r[11] for r in _rows(FILES["windows"])}
    assert len(mac) == 768
    assert len(windows) == 752
    assert all(mac[k] == v for k, v in windows.items())
