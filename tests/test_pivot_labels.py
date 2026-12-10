"""The columns Excel fits to a pivot table's labels: ``pivot_labels``, ``pivot_labels_more`` and
``pivot_label_sizes`` (CAPTURING.md item 125), by ``pivot_label_width``."""

from __future__ import annotations

from pathlib import Path

import pytest

from xlformat import Font, autofit_width, column_metrics_from_points, pivot_label_width

CAPTURES = Path(__file__).parent / "captures"
GROUPS = ("pivot_labels", "pivot_labels_more", "pivot_label_sizes")


def _rows(platform: str) -> list[list[str]]:
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    out = []
    for group in GROUPS:
        lines = (folder / f"{group}.layout.tsv").read_text(encoding="utf-8").splitlines()
        out += [x.split("\t") for x in lines if not x.startswith("#")][1:]
    return out


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_every_label_column_is_excels(platform: str) -> None:
    rows = _rows(platform)
    for label, _, kind, fields, level_text, style, text, width in rows:
        face, size = label.rsplit(" ", 1)
        normal, level = Font(face, float(size)), int(level_text)
        fit = {"normal_font": normal, "platform": platform}
        # PivotStyleLight16 draws the first two levels of outer row labels bold
        font = Font(face, float(size), bold=True) if style != "-" and level < 2 else normal
        if kind == "column total" or (kind == "row" and fields == "1"):
            points = autofit_width(text, font, **fit)
        else:
            points = pivot_label_width(text, font, level=level, subtotal=kind == "subtotal", **fit)
        if kind == "row" and fields != "1":  # the deepest field's one-letter label
            points = max(points, pivot_label_width("a", level=int(fields) - 1, **fit))
        found = column_metrics_from_points(points, normal_font=normal, platform=platform)
        assert found.file_width == float(width), (
            platform, label, kind, fields, level, style, text, width,
        )  # fmt: skip
    assert len(rows) == 1632


def test_a_mac_font_without_a_captured_button_says_so() -> None:
    with pytest.raises(LookupError, match=r"Georgia 10.*expand button is not captured") as caught:
        pivot_label_width("East", normal_font=("Georgia", 10), platform="mac")
    assert "Calibri 8, 9, 10, 11, 12, 13" in str(caught.value)
    with pytest.raises(LookupError, match=r"Calibri 10\.5"):
        pivot_label_width("East", normal_font=("Calibri", 10.5), platform="mac")
    # a subtotal takes no button; from 14 points the size has a rule; Windows has one throughout
    assert pivot_label_width("E", subtotal=True, normal_font=("Georgia", 10), platform="mac") > 0
    assert pivot_label_width("E", normal_font=("Georgia", 14), platform="mac") > 0
    assert pivot_label_width("E", normal_font=("Georgia", 10)) > 0


def test_what_a_label_cannot_be() -> None:
    with pytest.raises(ValueError, match="level counts from 0"):
        pivot_label_width("East", level=-1)
    with pytest.raises(ValueError, match="one line"):
        pivot_label_width("East\nWest")
