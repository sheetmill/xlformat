"""``displayed_number``: the number a cell shows, as Set precision as displayed stores it.

The stored values are quoted from xlrecalc's capture ``precision`` (Excel for Mac 16.115 and Excel
for Windows 16.0.20527, which store the same values), the first formats at
https://github.com/sheetmill/xlrecalc/blob/5255bcdbedafa1634eec41c534fb72464e977c92/tests/captures/precision.tsv
https://github.com/sheetmill/xlrecalc/blob/5255bcdbedafa1634eec41c534fb72464e977c92/tests/captures/windows/precision.tsv
and four more at
https://github.com/sheetmill/xlrecalc/blob/2a6f70823fc0a4023deff2e1c17ede3c289c93f2/tests/captures/precision.tsv
https://github.com/sheetmill/xlrecalc/blob/2a6f70823fc0a4023deff2e1c17ede3c289c93f2/tests/captures/windows/precision.tsv
A workbook with ``fullPrecision="0"``, opened and saved, each row holding a constant in a format,
``=A`` of it in the same format, and ``=1/3`` in the format. The round trip then checks every
captured number row: the number returned renders as the number shown, so the two cannot drift
apart.
"""

from __future__ import annotations

import pytest
from capture.schema import read_rows
from tests.test_captures import SUITE_FILES, _excel_value

from xlformat import FormatError, NumberFormat, SectionKind, displayed_number, format_value
from xlformat._render import select
from xlformat._values import normalize

ONE_THIRD = 1 / 3
# (value, format, stored): =A of a constant, and =1/3, in the format (capture precision)
STORED = [
    (1.23456, "0.00", 1.23),
    (44000.7512345, "h:mm", 44000.7512345),
    (1234567.0, "0,", 1235000.0),
    (0.3, "# ?/?", 0.2857142857142857),
    (1.23456, "0.00E+00", 1.23),
    (3.14159, "0.00;(0.00)", 3.14),
    (-3.14159, "0.00;(0.00)", -3.14),
    (1.23456, '"x"0.0', 1.2),
    (1.23456, "@", 1.23456),
    (123.456, "[Red]0.0", 123.5),
    (2.5, "0", 3.0),
    (-2.5, "0", -3.0),
    (0.3333333333333333, "0.000", 0.333),
    (1.005, "0.00", 1.01),
    (1234.5678, "#,##0.0", 1234.6),
    (0.125, "0%", 0.13),
    (12345.678912, "General", 12345.678912),
    (44000.75, "m/d/yyyy", 44000.75),
    (ONE_THIRD, "0.00", 0.33),
    (ONE_THIRD, "h:mm", 0.333333333333333),
    (ONE_THIRD, "0,", 0.0),
    (ONE_THIRD, "# ?/?", 0.3333333333333333),
    (ONE_THIRD, "0.00E+00", 0.333),
    (ONE_THIRD, "0.00;(0.00)", 0.33),
    (ONE_THIRD, '"x"0.0', 0.3),
    (ONE_THIRD, "@", 0.333333333333333),
    (ONE_THIRD, "[Red]0.0", 0.3),
    (ONE_THIRD, "0", 0.0),
    (ONE_THIRD, "0.000", 0.333),
    (ONE_THIRD, "#,##0.0", 0.3),
    (ONE_THIRD, "0%", 0.33),
    (ONE_THIRD, "General", 0.333333333333333),
    (ONE_THIRD, "m/d/yyyy", 0.333333333333333),
    (0.0, '0;-0;"zero"', 0.0),
    (100.004, "[>100]0.00", 100.0),
    (1.23456, "?/100", 1.23),
    (1.0123456, "[h]:mm", 1.0123456),
    (ONE_THIRD, '0;-0;"zero"', 0.0),
    (ONE_THIRD, "[>100]0.00", 0.33),
    (ONE_THIRD, "?/100", 0.33),
    (ONE_THIRD, "[h]:mm", 0.333333333333333),
]


@pytest.mark.parametrize(("value", "fmt", "stored"), STORED)
def test_what_precision_as_displayed_stores(value: float, fmt: str, stored: float) -> None:
    assert displayed_number(value, fmt) == stored
    assert NumberFormat.parse(fmt).displayed_number(value) == stored


def test_a_failed_lone_condition_stores_the_sections_rounding() -> None:
    # 1/3 under [>100]0.00, which the condition does not take, is drawn as General (numeric_core)
    # and stored 0.33 (capture precision, the row E20: "[>100]0.00", stored 0.33)
    assert format_value(ONE_THIRD, "[>100]0.00") == "0.333333333"
    assert displayed_number(ONE_THIRD, "[>100]0.00") == 0.33


def test_a_number_entered_is_rounded_to_its_format() -> None:
    # the capture's edit: 1.23456 entered under 0.00 is stored 1.23
    assert displayed_number(1.23456, "0.00") == 1.23
    assert displayed_number(5, "0.0") == 5.0


@pytest.mark.parametrize("value", [True, False, "1.5", None, 1j])
def test_only_numbers(value: object) -> None:
    with pytest.raises(TypeError):
        displayed_number(value, "0.00")  # type: ignore[arg-type]


def test_the_number_returned_renders_as_the_number_shown() -> None:
    # every captured row with a number value: format_value of the number returned is the text of
    # the value (width-less), each (value, format) once, where the number returned takes the
    # value's section (0.1 under an accounting format shows 0, and 0 takes the zero section, "-")
    seen: set[tuple[float, str, bool]] = set()
    misses, crossed = [], 0
    for path in SUITE_FILES:
        header, rows = read_rows(path)
        for row in rows:
            value = _excel_value(row, header)
            if isinstance(value, bool) or not isinstance(value, int | float):
                continue
            d = row.date1904 == "1"
            key = (value, row.format_string, d)
            if key in seen:
                continue
            seen.add(key)
            try:
                fmt = NumberFormat.parse(row.format_string)
                shown = displayed_number(value, row.format_string, date1904=d)
            except FormatError:
                continue
            before = normalize(value, date1904=d).number
            after = normalize(shown, date1904=d).number
            assert before is not None
            assert after is not None
            section = select(fmt, before)[0]
            if section is not select(fmt, after)[0]:
                crossed += 1
                continue
            if getattr(section, "fraction", None) and abs(before) > 99_999_999_999_999:
                continue  # a fraction beside 15 integer digits is drawn from the double's digits
                # past the 15th, which no 15-digit number holds
            want = format_value(value, row.format_string, date1904=d, platform="mac")
            got = format_value(shown, row.format_string, date1904=d, platform="mac")
            if (
                (shown == 0 and "-" in want)  # "-0" shown: no number renders it
                or (shown == 0 and before < 0)  # a negative shown as zero is rendered again
                # from section selection on (conditions; what Excel stores is not captured)
                or set(want) == {"#"}  # a '#' run shown ([<=0]0;[>1]0 with -0.3)
                or (section is None and len(fmt.numeric) == 1)  # a lone condition the value
                # fails: drawn as General, stored by the section's rounding (test_a_failed_lone_...)
                or getattr(section, "kind", None) is SectionKind.DATETIME  # stored to 15
                # digits, as the capture shows, which can move a second ('ss': 30 to 29)
                or abs(before) < 1e-307  # 15 digits of the smallest normal double fall below it
            ):
                continue
            if got != want:
                misses.append((path.name, row.format_string, value, shown, want, got))
    assert len(seen) > 100_000
    assert crossed < len(seen) // 20  # 5,583 of 156,790
    assert not misses, f"{len(misses)} differ: {misses[:8]}"
