"""The columns Excel fits to a pivot table's labels: ``pivot_labels``, ``pivot_labels_more`` and
the one-label groups (CAPTURING.md item 125), by ``pivot_label_width``."""

from __future__ import annotations

from pathlib import Path

import pytest

from xlformat import (
    Font,
    autofit_width,
    column_metrics_from_points,
    measured_fonts,
    pivot_label_width,
)

CAPTURES = Path(__file__).parent / "captures"
GROUPS = (
    "pivot_labels",
    "pivot_labels_more",
    "pivot_label_sizes",
    "pivot_label_buttons",
    "pivot_label_large",
)


def _rows(platform: str) -> list[list[str]]:
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    out = []
    for group in GROUPS:
        lines = (folder / f"{group}.layout.tsv").read_text(encoding="utf-8").splitlines()
        out += [x.split("\t") for x in lines if not x.startswith("#")][1:]
    if platform == "windows":  # its machine has no Helvetica
        out = [row for row in out if not row[0].startswith("Helvetica ")]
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
    assert len(rows) == (2382 if platform == "mac" else 2346)


def test_a_mac_font_without_a_captured_button_says_so() -> None:
    def width(face: str, size: float, *, subtotal: bool = False, platform: str = "mac") -> float:
        normal = (face, size)
        return pivot_label_width("E", subtotal=subtotal, normal_font=normal, platform=platform)

    with pytest.raises(LookupError, match=r"Georgia 7.*captured from 8 points"):
        width("Georgia", 7)
    with pytest.raises(LookupError, match=r"Consolas 22.*8 to 13, 14, 15, 16, 18, 20, 24 points"):
        width("Consolas", 22)
    # a subtotal takes no button; Windows has a rule throughout
    assert width("Georgia", 7, subtotal=True) > 0
    assert width("Georgia", 7, platform="windows") > 0
    assert width("Consolas", 22, platform="windows") > 0


def test_every_measured_mac_face_has_its_buttons() -> None:
    for face in measured_fonts(platform="mac"):
        for size in (7.5, 8, 10.5, 13, 13.5, 14, 24):
            assert pivot_label_width("E", normal_font=(face, size), platform="mac") > 0


def test_what_a_label_cannot_be() -> None:
    with pytest.raises(ValueError, match="level counts from 0"):
        pivot_label_width("East", level=-1)
    with pytest.raises(ValueError, match="one line"):
        pivot_label_width("East\nWest")
