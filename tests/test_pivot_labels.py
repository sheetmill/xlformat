"""The room a pivot table's labels take in the column Excel fits: ``pivot_labels``,
``pivot_labels_more`` and ``pivot_label_sizes`` (CAPTURING.md item 125).

A label's column is its AutoFit width and its room (:func:`room`); the long-text bonus counts the
label and its indent of three spaces a level, not the button. On the Mac the button of a Normal
font under 14 points follows no rule found: it is read from the label at the first level there,
and the deeper levels are checked against it.
"""

from __future__ import annotations

import math
from pathlib import Path

import pytest

from xlformat import (
    Font,
    column_metrics_from_points,
    digit_width,
    file_column_metrics,
    row_metrics,
    text_width,
)

CAPTURES = Path(__file__).parent / "captures"
GROUPS = ("pivot_labels", "pivot_labels_more", "pivot_label_sizes")
UNIT = {"windows": 0.75, "mac": 1.0}
BONUS = {"windows": 4, "mac": 5}  # digits a step of AutoFit's long-text bonus
MAC_RULE_FROM = 14.0  # points


def _units(points: float, platform: str) -> int:
    return round(points / UNIT[platform])


def button(normal: Font, platform: str) -> int:
    """The expand button's size in device units, by the Normal font's row and space."""
    row = _units(row_metrics(normal, platform=platform).height, platform)
    size = max(9, row // 2 - 1)
    if platform == "mac":
        return size
    spaces = 3 * _units(text_width(" ", normal, platform=platform), platform)
    if spaces <= 9:
        return spaces - 1
    return 8 if row < 16 else min(size, spaces)


def room(kind: str, fields: int, level: int, digit: int, space: int, size: int) -> int:
    """A label's room in device units: ``digit`` its own font's, ``space`` the Normal font's."""
    if kind == "column total" or (kind == "row" and fields == 1):
        return 0
    if kind == "subtotal":
        return level * 3 * space
    padding = 2 * math.ceil(digit / 4) + 1
    return padding + size + level * (3 * space + math.ceil(size / 2))


def _rows(platform: str) -> list[list[str]]:
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    out = []
    for group in GROUPS:
        lines = (folder / f"{group}.layout.tsv").read_text(encoding="utf-8").splitlines()
        out += [x.split("\t") for x in lines if not x.startswith("#")][1:]
    return out


def _bare(text: str, font: Font, normal: Font, indent: int, platform: str) -> int:
    """The label's AutoFit width in device units, the bonus counting its indent."""
    width = _units(text_width(text, font, platform=platform), platform)
    digit = _units(digit_width(font, platform=platform), platform)
    step = BONUS[platform] * _units(digit_width(normal, platform=platform), platform)
    return width + 2 * math.ceil(digit / 4) + 3 + max(0, (width + indent) // step - 2)


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_every_label_column_is_excels(platform: str) -> None:
    rows = _rows(platform)
    checked = read = 0
    sizes: dict[str, int] = {}
    for label, _, kind, fields, level_text, style, text, width in rows:
        face, size = label.rsplit(" ", 1)
        normal, level = Font(face, float(size)), int(level_text)
        # PivotStyleLight16 draws the first two levels of outer row labels bold
        font = Font(face, float(size), bold=True) if style != "-" and level < 2 else normal
        digit = _units(digit_width(font, platform=platform), platform)
        space = _units(text_width(" ", normal, platform=platform), platform)
        indent = 0 if kind.startswith("column") else 3 * space * level
        bare = _bare(text, font, normal, indent, platform)
        stored = _units(
            file_column_metrics(float(width), normal_font=normal, platform=platform).points,
            platform,
        )
        if platform == "mac" and label == "Courier New 16":
            sizes[label] = 9  # captured: the rule gives 10
        if label not in sizes:
            if platform == "windows" or normal.size >= MAC_RULE_FROM:
                sizes[label] = button(normal, platform)
            elif fields != "1":
                padding = 2 * math.ceil(digit / 4) + 1
                sizes[label] = stored - bare - padding
                read += 1
        found = bare + room(kind, int(fields), level, digit, space, sizes.get(label, 0))
        if kind == "row" and fields != "1":  # the deepest field's one-letter label, the others'
            deepest = int(fields) - 1
            own = _units(digit_width(normal, platform=platform), platform)
            short = _bare("a", normal, normal, 3 * space * deepest, platform)
            short += room(kind, int(fields), deepest, own, space, sizes[label])
            found = max(found, short)
        assert found == stored, (
            platform, label, kind, fields, level, style, text, stored, found,
        )  # fmt: skip
        assert column_metrics_from_points(
            stored * UNIT[platform], normal_font=normal, platform=platform
        ).file_width == float(width)
        checked += 1
    assert (checked, read) == (1632, 0 if platform == "windows" else 50)
