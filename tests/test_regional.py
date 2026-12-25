"""Regional settings against Excel run in them (CAPTURING.md section 2 items 166 to 168).

``regional_settings.layout.tsv.gz`` holds the built-in ids, a few stored formats and ``TEXT``
under each setting changed alone, under German ones and, on Windows, under every pair of currency
patterns.
The suites ``german_*`` and ``language_*`` run in ``tests/test_captures.py``.
"""

from __future__ import annotations

import gzip
import hashlib
import re
from ast import literal_eval
from functools import cache
from pathlib import Path

import pytest

pytest.importorskip("openpyxl")

from capture.regional import ALL, CURRENCY, SETTINGS, job

from xlformat import (
    ExcelError,
    FormatLetters,
    RegionalSettings,
    builtin_format,
    format_value,
    text_function,
)

CAPTURES = Path(__file__).parent / "captures"
VALUES = (45292.5625, 1234.5678, -1234.5678, 0.25, 0, 1.5, "abc")
FONT = ("Calibri", 11)


@cache
def _rows(platform: str) -> dict[str, list[tuple[str, str, list[str]]]]:
    """Each setting's rows: what the row holds, its local format, its texts."""
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    text = gzip.decompress((folder / "regional_settings.layout.tsv.gz").read_bytes()).decode()
    lines = [x for x in text.split("\n") if x and not x.startswith("#")]
    out: dict[str, list[tuple[str, str, list[str]]]] = {}
    for line in lines[1:]:
        setting, row, *cells = line.split("\t")
        local, *texts = (literal_eval(c) for c in cells)
        out.setdefault(setting, []).append((row, local, texts))
    return out


CASES = [("mac", s) for s, (_, mac, _f) in SETTINGS.items() if mac is not None] + [
    ("windows", s) for s in ALL
]


# rows a blank off: č has no measured width on Windows and counts as a digit
UNMEASURED = {
    ("windows", "currency_point"): [
        ("id 42", 0.25),
        ("id 42", 1.5),
        ("id 44", 0.25),
        ("id 44", 1.5),
    ]
}


@pytest.mark.excel
@pytest.mark.parametrize(("platform", "setting"), CASES)
def test_cells_and_text_under_each_setting(platform: str, setting: str) -> None:
    settings = RegionalSettings(**ALL[setting][2])
    failures = []
    for row, _, texts in _rows(platform)[setting]:
        for value, want in zip(VALUES, texts, strict=True):
            if row.startswith("TEXT "):
                got = str(
                    text_function(
                        value, literal_eval(row[5:]), platform=platform, regional_settings=settings
                    )
                )
            else:
                code = (
                    builtin_format(int(row[3:]), platform=platform, regional_settings=settings)
                    if row.startswith("id ")
                    else literal_eval(row)
                )
                got = format_value(
                    value, code, column_width=40, font=FONT, normal_font=FONT,
                    platform=platform, regional_settings=settings,
                )  # fmt: skip
            if got != want:
                failures.append((row, value, want, got))
    listed = UNMEASURED.get((platform, setting), [])
    assert [f[:2] for f in failures] == listed, failures


@pytest.mark.excel
def test_the_windows_runs_are_these_jobs(tmp_path: Path) -> None:
    """Each run's manifest, written again from its job id, has the SHA-256 its header gives."""
    text = gzip.decompress((CAPTURES / "windows" / "regional_settings.layout.tsv.gz").read_bytes())
    runs = re.findall(r"^# run: (\S+) \{.*\} (\S+) ([0-9a-f]{64})$", text.decode(), re.M)
    assert [r[0] for r in runs] == list(ALL)
    for setting, job_id, sha in runs[:: len(runs) // 8]:
        made = (job(setting, job_id, tmp_path) / "job.json").read_bytes()
        assert hashlib.sha256(made).hexdigest() == sha, setting


@pytest.mark.excel
@pytest.mark.parametrize(
    ("platform", "setting"),
    [c for c in CASES if c[1] in CURRENCY or c[1] in ("stock", "short_date", "time", "currency")],
)
def test_builtin_formats_are_the_codes_excel_reports(platform: str, setting: str) -> None:
    """Where the letters and separators are English, the local format is the code itself."""
    settings = RegionalSettings(**ALL[setting][2])
    ids = [(row, local) for row, local, _ in _rows(platform)[setting] if row.startswith("id ")]
    codes = [
        (row, builtin_format(int(row[3:]), platform=platform, regional_settings=settings))
        for row, _ in ids
    ]
    assert codes == ids


GERMANY = RegionalSettings("de-DE")


def test_the_region_shows_its_own_form_for_an_id_and_keeps_a_stored_code() -> None:
    assert builtin_format(7, regional_settings=GERMANY) == "#,##0.00 €;-#,##0.00 €"
    assert builtin_format(15, regional_settings=GERMANY) == "dd. mmm yy"
    shown = format_value(
        -1234.5, builtin_format(7, regional_settings=GERMANY), regional_settings=GERMANY
    )
    assert shown == "-1.234,50 €"
    stored = '"$"#,##0.00_);("$"#,##0.00)'
    assert format_value(-1234.5, stored, regional_settings=GERMANY) == "($1.234,50)"


def test_march_is_each_platforms() -> None:
    assert format_value(46086, "d. mmm", regional_settings=GERMANY) == "5. Mrz"
    assert format_value(46086, "d. mmm", platform="mac", regional_settings=GERMANY) == "5. Mär"


def test_text_reads_the_regions_letters() -> None:
    def german(value: object, code: str) -> object:
        return text_function(value, code, regional_settings=GERMANY)

    assert german(46086, "TT.MM.JJJJ") == "05.03.2026"
    assert german(46086, "yyyy") == "yyyy"
    assert german(1234.5, "#.##0,00") == "1.234,50"
    assert german(1234.5, "Standard") == "1234,5"
    assert german(1234.5, "General") is ExcelError.VALUE
    assert text_function(46086, "TT.MM.JJJJ") is ExcelError.VALUE


def test_a_language_tag_shows_its_languages_names() -> None:
    assert format_value(46086, "[$-407]d. mmmm") == "5. März"
    assert format_value(46086, "[$-de-DE]dddd") == "Donnerstag"
    assert format_value(46086, "[$-409]mmmm", regional_settings=GERMANY) == "March"
    assert format_value(46086, "[$-xx-XX]mmmm", regional_settings=GERMANY) == "März"
    half_days = RegionalSettings(am_pm=("vorm.", "nachm."))
    assert format_value(0.75, "[$-409]h AM/PM", regional_settings=half_days) == "6 nachm."
    assert format_value(0.75, "[$-407]h AM/PM", regional_settings=half_days) == "6 PM"


@pytest.mark.parametrize(
    ("field", "value"),
    [
        ("currency_pattern", "x"),
        ("negative_currency_pattern", "n"),
        ("first_day_of_week", "Montag"),
        ("two_digit_year_max", 49),
        ("month_names", ("Januar",)),
        ("short_day_names", "MoDiMiDoFrSaSo"),
        ("format_letters", "TMJ"),
        ("decimal_separator", ""),
        ("short_date", 5),
    ],
)
def test_a_field_excel_could_not_hold_raises(field: str, value: object) -> None:
    with pytest.raises(ValueError, match=field):
        RegionalSettings(**{field: value})  # type: ignore[arg-type]


def test_format_letters_not_stated_are_the_regions() -> None:
    stated = RegionalSettings("de-DE", format_letters=FormatLetters(year="A"))
    assert stated.format_letters == FormatLetters(year="A")
    resolved = stated.resolve("mac")
    assert resolved.format_letters == FormatLetters("A", "M", "T", "h", "m", "s")
    assert resolved.resolve("windows") is resolved
    assert text_function(46086, "TT.MM.AAAA", regional_settings=stated) == "05.03.2026"
    english = RegionalSettings(format_letters=FormatLetters()).resolve(None)
    assert english == RegionalSettings.EN_US_WINDOWS


def test_format_letters_are_single_letters() -> None:
    with pytest.raises(ValueError, match="year must be one letter"):
        FormatLetters(year="JJ")


def test_the_language_table_is_what_the_captures_give() -> None:
    from capture import language_fit

    assert language_fit.OUTPUT.read_text(encoding="utf-8") == language_fit.render()
