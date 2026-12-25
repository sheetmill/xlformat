"""The width a column takes when a number is typed (CAPTURING.md item 127), by ``typed_width``."""

from __future__ import annotations

from pathlib import Path

import pytest

from xlformat import (
    ExcelError,
    Font,
    RegionalSettings,
    builtin_format,
    column_metrics_from_points,
    file_column_metrics,
    format_value,
    typed_width,
)

CAPTURES = Path(__file__).parent / "captures"
SUITES = ("typed_width", "typed_decimals", "typed_repeats", "typed_formats")
# formats a saved copy names as openpyxl does: the platform's built-in short dates
BUILTIN = {"mm-dd-yy": 14, "d-mmm-yy": 15, "h:mm:ss": 21, "m/d/yy h:mm": 22}
# a job saves these ids with the en-US layout, where the cell shows the region's
SAVED = {
    '"€"#,##0.00_);[Red]\\("€"#,##0.00\\)': 8,
    '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)': 43,
}
TYPED = {"TRUE": True, "FALSE": False, "=1/0": ExcelError.DIV0, "=NA()": ExcelError.NA}
TEXT = "a text longer than its column"
# entries the rule does not give, by the sheet, the entry and what is special, with their count
AFTER = "after an exponent"
EXCEPTIONS = {
    "mac": {
        ("base3", "=1/3", AFTER): 6,
        ("base2", "-0.0001234", "-"): 1,
    },
    "windows": {
        ("base3", "0.0001234", AFTER): 12,
        ("base3", "=-1.5*10^-20", AFTER): 12,
        ("base8", "=10000000/3", AFTER): 12,
        ("base8", "1234567.891", AFTER): 6,
        ("base8", "1234567.891", "Arial 16"): 1,
    },
}
# typed soon after 123456789012, first shown with an exponent: the same in en-US in that order
GERMAN: dict[str, dict[tuple[str, str, str], int]] = {
    "mac": {},
    "windows": {("base8", "1234567,891", "-"): 3},
}


def _font(label: str) -> Font:
    face, size = label.removesuffix(" bold").rsplit(" ", 1)
    return Font(face, float(size), bold=label.endswith(" bold"))


def _score(
    platform: str, suites: tuple[str, ...], settings: RegionalSettings | None = None
) -> tuple[int, dict[tuple[str, str, str], int]]:
    """The entries of the suites, and those whose column is not Excel's."""
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    misses: dict[tuple[str, str, str], int] = {}
    count = 0
    for suite in suites:
        text = (folder / f"{suite}.layout.tsv").read_text(encoding="utf-8")
        sheet_before, exponent_before = None, False
        for line in [x for x in text.splitlines() if not x.startswith("#")][1:]:
            label, sheet, _, cell_font, preset, typed, held, code, width = line.split("\t")
            normal = _font(label)
            if settings is not None and code in SAVED:
                code = builtin_format(SAVED[code], platform=platform, regional_settings=settings)
            if code in BUILTIN:
                code = builtin_format(BUILTIN[code], platform=platform, regional_settings=settings)
            value: object = TYPED.get(typed)
            if value is None:
                # Excel for Mac adds a percent sign of its own to the cell's: a text
                doubled = platform == "mac" and (preset, typed) == ("0%", "1234567%")
                value = typed if typed == TEXT or doubled or preset == "@" else float(held)
            column = file_column_metrics(
                None, base_col_width=int(sheet[4:]), normal_font=normal, platform=platform
            )
            found = typed_width(
                value,
                code,
                None if cell_font == "-" else _font(cell_font),
                column_points=column.points,
                normal_font=normal,
                platform=platform,
                regional_settings=settings,
            )
            stored = "-" if found is None else column_metrics_from_points(
                found, normal_font=normal, platform=platform
            ).file_width  # fmt: skip
            after = sheet_before == (suite, label, sheet) and exponent_before
            if stored != (width if width == "-" else float(width)):
                key = (sheet, typed, AFTER if after else cell_font)
                misses[key] = misses.get(key, 0) + 1
            sheet_before = (suite, label, sheet)
            exponent_before = not isinstance(value, str) and "E+" in format_value(
                value, code
            ).replace("E-", "E+")
            count += 1
    return count, misses


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_every_column_is_excels(platform: str) -> None:
    assert _score(platform, SUITES) == (3160, EXCEPTIONS[platform])


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_every_column_is_excels_under_german_settings(platform: str) -> None:
    german = RegionalSettings("de-DE")
    assert _score(platform, ("typed_german",), german) == (288, GERMAN[platform])


def test_what_never_widens_a_column() -> None:
    for value in (None, "a long text " * 9):
        assert typed_width(value, column_points=20) is None
    assert typed_width(-5, "m/d/yyyy", column_points=20) is None  # shows ####
    assert typed_width(0, column_points=48) is None


def test_general_within_a_format_says_where_it_is_not_captured() -> None:
    assert typed_width(1234, 'General" kg"', column_points=48) is None  # it fits whole
    with pytest.raises(LookupError, match="not captured for a number under 10,000"):
        typed_width(1234, 'General" kg"', column_points=24)
    with pytest.raises(LookupError, match="nor under a text format"):
        typed_width(123456789, "@", column_points=24)
    with pytest.raises(LookupError, match="no glyph table"):
        typed_width(5, font="Papyrus", column_points=48)
