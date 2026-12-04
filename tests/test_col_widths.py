"""The ``<col width>`` Excel stores for a dialog width, against both platforms' captures.

``capture/col_widths.py`` (CAPTURING.md section 2 item 103): six Normal fonts, 30 widths each, set
the way a user sets them, read back, saved and the copy's ``<col>`` read.
"""

from __future__ import annotations

import math
from pathlib import Path

import pytest

from xlformat import column_metrics, file_column_metrics
from xlformat._measure import _file_width, _mdw, _units, column_points, file_points
from xlformat._platform import check_platform

CAPTURES = Path(__file__).parent / "captures"
FILES = {
    "mac": CAPTURES / "col_widths.layout.tsv",
    "windows": CAPTURES / "windows" / "col_widths.layout.tsv",
}
# columns set to the default column's width, for which Excel writes no <col>
DEFAULT_WIDTH_ROWS = {"mac": 6, "windows": 4}


def _rows(path: Path) -> list[list[str]]:
    lines = path.read_text(encoding="utf-8").splitlines()
    return [x.split("\t") for x in lines if x and not x.startswith("#")][1:]


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_every_stored_width_is_the_rule(platform: str) -> None:
    p = check_platform(platform, "test", windows=True)
    checked = unwritten = 0
    for normal, column, set_width, read_width, stored, custom in _rows(FILES[platform]):
        name, size = normal.rsplit(" ", 1)
        font = (name, float(size))
        device = column_points(float(set_width), font, p)
        mdw = _mdw(font, p)
        # Excel shows the width to two decimals, a half rounded up (7.125 as 7.13)
        shown = math.floor(_units(device, mdw) * 100 + 0.5) / 100
        assert shown == float(read_width), (normal, column)
        if not stored:  # a column at the default width
            default = file_column_metrics(None, normal_font=font, platform=platform)
            assert device == default.points * p.scale, (normal, column)
            unwritten += 1
            continue
        assert _file_width(device, mdw) == float(stored), (normal, column, set_width)
        public = column_metrics(float(set_width), font, platform=platform)
        assert public.file_width == float(stored), (normal, column, set_width)
        back = file_column_metrics(public.file_width, normal_font=font, platform=platform)
        assert back.points == public.points
        assert custom == "1"
        assert file_points(float(stored), font, p) == device
        checked += 1
    assert (checked, unwritten) == (
        180 - DEFAULT_WIDTH_ROWS[platform],
        DEFAULT_WIDTH_ROWS[platform],
    )
