"""``BuiltinFormat``: names for the built-in number format ids Excel defines in every language."""

from __future__ import annotations

import pytest

from xlformat import BUILTIN_FORMATS, BuiltinFormat, builtin_format

# each member and the code Excel for Mac reports for its id in en-US (BUILTIN_FORMATS, CAPTURING.md
# section 2 item 49): the names are public API, pinned here so that a rename fails
CODES = {
    "GENERAL": "General",
    "INTEGER": "0",
    "DECIMAL_2": "0.00",
    "THOUSANDS": "#,##0",
    "THOUSANDS_DECIMAL_2": "#,##0.00",
    "CURRENCY": "$#,##0_);($#,##0)",
    "CURRENCY_RED": "$#,##0_);[Red]($#,##0)",
    "CURRENCY_DECIMAL_2": "$#,##0.00_);($#,##0.00)",
    "CURRENCY_DECIMAL_2_RED": "$#,##0.00_);[Red]($#,##0.00)",
    "PERCENT": "0%",
    "PERCENT_DECIMAL_2": "0.00%",
    "SCIENTIFIC": "0.00E+00",
    "FRACTION_1_DIGIT": "# ?/?",
    "FRACTION_2_DIGITS": "# ??/??",
    "SHORT_DATE": "m/d/yy",
    "DATE_D_MMM_YY": "d-mmm-yy",
    "DATE_D_MMM": "d-mmm",
    "DATE_MMM_YY": "mmm-yy",
    "TIME_H_MM_AM_PM": "h:mm AM/PM",
    "TIME_H_MM_SS_AM_PM": "h:mm:ss AM/PM",
    "TIME_H_MM": "h:mm",
    "TIME_H_MM_SS": "h:mm:ss",
    "SHORT_DATE_TIME": "m/d/yy h:mm",
    "THOUSANDS_PARENS": "#,##0_);(#,##0)",
    "THOUSANDS_PARENS_RED": "#,##0_);[Red](#,##0)",
    "THOUSANDS_DECIMAL_2_PARENS": "#,##0.00_);(#,##0.00)",
    "THOUSANDS_DECIMAL_2_PARENS_RED": "#,##0.00_);[Red](#,##0.00)",
    "ACCOUNTING_NO_SYMBOL": '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)',
    "ACCOUNTING": '_($* #,##0_);_($* (#,##0);_($* "-"_);_(@_)',
    "ACCOUNTING_NO_SYMBOL_DECIMAL_2": '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)',
    "ACCOUNTING_DECIMAL_2": '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)',
    "TIME_MM_SS": "mm:ss",
    "ELAPSED_H_MM_SS": "[h]:mm:ss",
    "TIME_MM_SS_0": "mm:ss.0",
    "ENGINEERING": "##0.0E+0",
    "TEXT": "@",
}


def test_the_members_are_the_ids_defined_in_every_language() -> None:
    assert [m.value for m in BuiltinFormat] == [*range(23), *range(37, 50)]
    assert [m.name for m in BuiltinFormat] == list(CODES)


@pytest.mark.parametrize("member", list(BuiltinFormat))
def test_every_member_is_its_id(member: BuiltinFormat) -> None:
    assert isinstance(member, int)
    assert member == member.value
    assert hash(member) == hash(member.value)
    assert str(member) == format(member) == str(member.value)
    assert BUILTIN_FORMATS[member] == CODES[member.name]


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_builtin_format_takes_members(platform: str) -> None:
    for member in BuiltinFormat:
        assert builtin_format(member, platform=platform) == builtin_format(
            member.value, platform=platform
        )
    assert builtin_format(BuiltinFormat.SHORT_DATE, platform=platform) == (
        "m/d/yyyy" if platform == "windows" else "m/d/yy"
    )
