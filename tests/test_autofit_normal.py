"""``autofit_width`` against ``autofit_normal`` (CAPTURING.md item 116).

Each column was fitted by Excel to one word text under a Normal font from Calibri 12 to 16 or
Aptos Narrow 14, or in a Calibri 14 cell font under a Calibri 11 Normal font; its stored width is
``column_metrics_from_points`` of the text's ``autofit_width`` with that Normal font.
"""

from __future__ import annotations

from pathlib import Path

import pytest

from xlformat import Font, autofit_width, column_metrics_from_points

CAPTURES = Path(__file__).parent / "captures"


def _font(label: str) -> Font:
    face, size = label.rsplit(" ", 1)
    return Font(face, float(size))


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_every_column_is_excels(platform: str) -> None:
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    lines = (folder / "autofit_normal.layout.tsv").read_text(encoding="utf-8").splitlines()
    rows = [x.split("\t") for x in lines if x and not x.startswith("#")][1:]
    for case, _, text, width in rows:
        normal, _, cell = case.partition(" / ")
        font = _font(cell or normal)
        points = autofit_width(text, font, normal_font=_font(normal), platform=platform)
        found = column_metrics_from_points(points, normal_font=_font(normal), platform=platform)
        assert found.file_width == float(width), (platform, case, text)
    assert len(rows) == 140
