"""What a chart's value axis writes under General against CAPTURING.md section 2 item 162, both
platforms: every label of 150 fixed axes, in a column chart and a bar chart, the axis' format its
own and linked to the source cells, is ``format_value(value, "General", width=9)``, the General
of a cell nine characters wide."""

from __future__ import annotations

from pathlib import Path

import pytest

import xlformat

CAPTURES = Path(__file__).parent / "captures"
FILES = {
    "mac": CAPTURES / "chart_general.layout.tsv",
    "windows": CAPTURES / "windows" / "chart_general.layout.tsv",
}


def _rows(path: Path) -> list[dict[str, str]]:
    lines = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    lines = [line for line in lines if not line[0].startswith("#")]
    return [dict(zip(lines[0], line, strict=True)) for line in lines[1:]]


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_every_label_is_general_nine_characters_wide(platform: str) -> None:
    rows = [r for r in _rows(FILES[platform]) if r["text"] != "?"]
    assert len(rows) == 2944
    assert {r["linked"] for r in rows} == {"0", "1"}
    for r in rows:
        shown = xlformat.format_value(float(r["value"]), "General", width=9, platform=platform)
        assert shown == r["text"], r


@pytest.mark.parametrize("name", ["chart_general", "chart_factors"])
def test_the_two_platforms_write_the_same_labels(name: str) -> None:
    mac = _rows(CAPTURES / f"{name}.layout.tsv")
    windows = _rows(CAPTURES / "windows" / f"{name}.layout.tsv")
    assert [list(r.values()) for r in mac] == [list(r.values()) for r in windows]


def test_only_the_top_label_of_some_thirds_is_left_out() -> None:
    # in the axes of a third of 100 and up, Excel draws no label at the fixed maximum
    missing = [r for r in _rows(FILES["mac"]) if r["text"] == "?"]
    assert len(missing) == 56
    assert {r["case"] for r in missing} <= {f"third-e{e}" for e in range(2, 16)}
    assert {r["k"] for r in missing} == {"4"}


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_no_chart_property_gives_eleven_characters(platform: str) -> None:
    # item 163: column or bar, linked or not, automatic or fixed scale, cached General or not
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    rows = _rows(folder / "chart_factors.layout.tsv")
    assert (
        len({tuple(r[f] for f in ("data", "kind", "linked", "scale", "cache")) for r in rows}) == 32
    )
    decided = 0
    for r in rows:
        value = float(r["text"])
        assert xlformat.format_value(value, "General", width=9, platform=platform) == r["text"], r
        decided += xlformat.format_value(value, "General", width=11) != r["text"]
    assert decided > 100  # labels that 11 characters would write otherwise
