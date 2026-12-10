"""The values that make Show Details fit its whole table (CAPTURING.md item 126)."""

from __future__ import annotations

import re
from pathlib import Path

import pytest
from capture.drill_trigger import read_layout

from capture import drill_values
from xlformat import (
    Font,
    autofit_width,
    builtin_format,
    file_column_metrics,
    format_value,
    show_details_widths,
)

CAPTURES = Path(__file__).parent / "captures"
BUILTIN = {drill_values.DATE: 14, drill_values.DATE_TIME: 22, drill_values.TIME: 19}


@pytest.mark.parametrize(("platform", "tables"), [("windows", 805), ("mac", 805)])
def test_a_value_fits_the_table_by_its_autofit_width(platform: str, tables: int) -> None:
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    characters, unit, _ = drill_values.PLATFORMS[platform]
    seen = 0
    for suite, normals in drill_values.SUITES.items():
        sheets = read_layout(folder / f"{suite}.layout.tsv.gz")
        for label in normals:
            normal = Font(label.name, label.size)
            default = file_column_metrics(
                None, base_col_width=characters, normal_font=normal, platform=platform
            ).points
            mine = [kinds for name, _, kinds in sheets if name == label.label]
            for case, kinds in zip(drill_values.cases(label), mine, strict=True):
                assert kinds["headers"].split("|")[1] == case.header
                number = not isinstance(case.value, str) and case.number_format == "General"
                if isinstance(case.value, str):
                    text = case.value
                elif number:
                    text = format_value(case.value, "General", platform=platform)
                else:
                    code = builtin_format(BUILTIN[case.number_format], platform=platform)
                    text = format_value(case.value, code, platform=platform)
                if number and "." in text and "E" not in text:
                    continue  # rounded to its column (item 127)
                made = show_details_widths(
                    ["R", case.header, "x"], normal, default_width=default, platform=platform
                )
                width = autofit_width(
                    text, normal, normal_font=normal, platform=platform, general_number=number
                )
                room = default if made.fits_table else made.widths[1] or default
                fits = made.fits_table or width - 2 * unit >= room
                assert fits == bool(re.search("bestFit", kinds["cols"])), (label, case)
                seen += 1
    assert seen == tables
