"""The values that make Show Details fit its whole table (CAPTURING.md item 126)."""

from __future__ import annotations

import re
from pathlib import Path

import pytest
from capture.drill_trigger import read_layout

from capture import drill_values
from xlformat import (
    Font,
    RegionalSettings,
    builtin_format,
    column_metrics_from_points,
    file_column_metrics,
    show_details_widths,
)

CAPTURES = Path(__file__).parent / "captures"
BUILTIN = {drill_values.DATE: 14, drill_values.DATE_TIME: 22, **drill_values.IDS}


GROUPS = {
    "values": ("drill_values", "drill_values_more"),
    "line breaks": ("drill_lines", "drill_breaks"),
    "German": ("drill_german",),
}
SETTINGS = {"German": RegionalSettings("de-DE")}
TIMES = {"German": {19: 21}}  # the new sheet's time where the region's has no AM/PM


@pytest.mark.parametrize(
    ("platform", "group", "fitted", "tables"),
    [
        ("windows", "values", 679, 841),
        ("mac", "values", 336, 841),
        ("windows", "line breaks", 298, 427),
        ("mac", "line breaks", 192, 427),
        ("windows", "German", 174, 213),
        ("mac", "German", 95, 213),
    ],
)
def test_show_details_columns_are_excels(
    platform: str, group: str, fitted: int, tables: int
) -> None:
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    characters = drill_values.PLATFORMS[platform][0]
    settings = SETTINGS.get(group)
    routes = {True: 0, False: 0}
    for suite in GROUPS[group]:
        normals = drill_values.SUITES[suite]
        sheets = read_layout(folder / f"{suite}.layout.tsv.gz")
        for label in normals:
            normal = Font(label.name, label.size)
            default = file_column_metrics(
                None, base_col_width=characters, normal_font=normal, platform=platform
            ).points
            mine = [kinds for name, _, kinds in sheets if name == label.label]
            for case, kinds in zip(drill_values.cases(label), mine, strict=True):
                code = BUILTIN.get(case.number_format)
                code = TIMES.get(group, {}).get(code, code)
                shown = "General" if code is None else builtin_format(
                    code, platform=platform, regional_settings=settings
                )  # fmt: skip
                found = show_details_widths(
                    ("R", case.header, "x"),
                    normal,
                    default_points=default,
                    values=(
                        [("a", "General"), ("b", "General")],
                        [(case.value, shown)],
                        [(case.beside, "General"), (4, "General")],
                    ),
                    platform=platform,
                    regional_settings=settings,
                )
                assert found.fits_table == ("bestFit" in kinds["cols"]), (label, case)
                stored: dict[int, float] = {}
                for first, last, width in re.findall(
                    r'<col min="(\d+)" max="(\d+)" width="([\d.]+)"', kinds["cols"]
                ):
                    stored |= dict.fromkeys(range(int(first), int(last) + 1), float(width))
                for column, points in enumerate(found.widths, start=1):
                    want = None if points is None else column_metrics_from_points(
                        points, normal_font=normal, platform=platform
                    ).file_width  # fmt: skip
                    assert want == stored.get(column), (label, case, column)
                routes[found.fits_table] += 1
    assert routes == {True: fitted, False: tables - fitted}


def test_values_has_one_entry_a_header() -> None:
    with pytest.raises(ValueError, match="1 columns for 2 headers"):
        show_details_widths(["R", "x"], default_points=48.0, values=[[(1, "General")]])
