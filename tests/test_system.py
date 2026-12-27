"""``RegionalSettings.from_system`` from stored system values (CAPTURING.md section 2 item 169).

``countries.layout.tsv.gz`` holds, for each run, what the system held and what Excel showed:
the settings read from the first must give the second.
"""

from __future__ import annotations

import dataclasses
import gzip
import hashlib
import json
import locale
import re
import sys
from functools import cache
from pathlib import Path
from typing import Any

import pytest

pytest.importorskip("openpyxl")

from capture import countries, country_fit, system_blanks
from xlformat import (
    FormatLetters,
    RegionalSettings,
    _countries,
    _language_ids,
    _shown,
    _system,
    builtin_format,
    format_value,
    text_function,
)

# known deviation: The system date's and time's names in a few regions
SYSTEM_NAMES = {
    "mac": {
        "ar-AE", "ar-BH", "ar-DZ", "ar-EG", "ar-IQ", "ar-JO", "ar-KW", "ar-LB", "ar-LY",
        "ar-MA", "ar-OM", "ar-QA", "ar-TN", "ar-YE", "az-AZ", "el-CY", "el-GR", "en-AU",
        "en-GB", "en-IE", "eu-ES", "fr-FR", "ja-US", "ko-KP", "ko-KR", "ko-US", "mi-NZ",
        "ml-IN", "mn-MN", "ru-MD", "ru-RU", "ru-US", "sq-XK", "sr-ME", "ta-IN", "ur-PK",
        "vi-US", "zh-CN", "zh-HK", "zh-MO", "zh-SG",
    },
    "windows": {"el-CY", "el-GR", "en-IE", "ru-RU"},
}  # fmt: skip
# the Mac's locales refused: what Excel shows is not what macOS states, another calendar, or two
# times that pad the hour differently, which one field can't hold
REFUSED = {
    "mac": {
        "ar-SA", "ast-ES", "ca-AD", "ca-FR", "dz-BT", "fa-AF", "fa-IR", "ja-JP", "my-MM", "ne-NP",
        "oc-ES", "ps-AF", "sq-MK", "tg-TJ", "th-TH", "uz-UZ", "vi-VN", "zh-Hans-HK", "zh-Hans-MY",
        "zh-Hans-US", "zh-Hant-TW", "zh-Hant-US", "zh-TW",
    },
    "windows": set[str](),
}  # fmt: skip


@cache
def _runs(platform: str) -> dict[str, country_fit.Run]:
    return {run[0]: run for run in country_fit.runs(platform)}


def _fields(platform: str, name: str) -> dict[str, Any]:
    return country_fit.fields(platform, name, _runs(platform)[name][1])


@pytest.mark.excel
@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_the_settings_read_show_what_excel_shows(platform: str) -> None:
    system_names: set[str] = set()
    refused: set[str] = set()
    for name, system, _, rows in country_fit.runs(platform):
        if platform == "windows" and not country_fit.whole(system):
            continue
        if platform == "mac" and "@" in system["apple_locale"]:
            continue
        tag = country_fit.tag(platform, name, system)
        try:
            settings = RegionalSettings(**country_fit.fields(platform, name, system))
        except LookupError:
            refused.add(tag)
            continue
        found = set(country_fit.mismatches(platform, settings, rows))
        if found & country_fit.SYSTEMS:
            system_names.add(tag)
        assert found <= country_fit.SYSTEMS, name
    assert system_names == SYSTEM_NAMES[platform]
    assert refused == REFUSED[platform]


@pytest.mark.excel
def test_the_windows_runs_are_these_jobs(tmp_path: Path) -> None:
    """Jobs written again from their ids and settings have the SHA-256 the header gives."""
    lines = country_fit.header("windows")
    held = {name: system for name, system, _, _ in country_fit.runs("windows")}
    runs = [line.split() for line in lines if line.startswith("# run: ")]
    assert [run[2] for run in runs] == list(held)
    for _, _, name, job_id, sha, *asked in runs[:: len(runs) // 6]:
        made = countries.job(json.loads(" ".join(asked)), job_id, tmp_path / name) / "job.json"
        assert hashlib.sha256(made.read_bytes()).hexdigest() == sha, name


def test_the_country_table_is_what_the_captures_give() -> None:
    assert country_fit.OUTPUT.read_text(encoding="utf-8") == country_fit.render()


def test_a_comma_country_keeps_its_list_separator_under_a_point() -> None:
    for name, system, excel, _ in _runs("mac").values():
        if name.startswith(("de_DE+", "fr_FR+")) and system["decimal"] == ".":
            assert _fields("mac", name)["list_separator"] == excel["list separator"] == ";"
            break
    else:
        pytest.fail("no such run")


def test_a_region_beside_another_language_is_not_seen() -> None:
    assert _system.mac_locale("en_US@rg=dezzzz", "en-US") == ("en_US", False)
    assert _system.mac_locale("en_US@currency=EUR", "en-US") == ("en_US", True)
    assert _system.mac_locale("de_DE", "en-US") == ("de_DE", False)
    assert _system.mac_locale("de_DE", "de-DE") == ("de_DE", True)
    assert _system.mac_locale("zh-Hans_CN", "zh-Hans-CN") == ("zh_CN", True)


@pytest.mark.parametrize(
    ("pattern", "icu", "code"),
    [
        ("EEEE, d. MMMM y", True, "dddd, d. mmmm yyyy"),
        ("d 'de' MMMM 'de' y", True, 'd "de" mmmm "de" yyyy'),
        ("h:mm:ss\u202fa z", True, "h:mm:ss AM/PM"),
        ("h:mm:ss\u202ftt", False, 'h:mm:ss"\u202f"AM/PM'),
        ("HH 'h' mm", True, 'hh "h" mm'),
        ("y年M月d日", True, 'yyyy"年"m"月"d"日"'),
        ("dd-MMM-yy", False, "dd-mmm-yy"),
        ("dddd, d' de 'MMMM' de 'yyyy", False, 'dddd, d" de "mmmm" de "yyyy'),
        ("H:mm:ss", False, "h:mm:ss"),
        ("hh:mm:ss tt", False, "hh:mm:ss AM/PM"),
    ],
)
def test_a_pattern_becomes_a_format_code(pattern: str, icu: bool, code: str) -> None:
    codes = _system._ICU if icu else _system._WINDOWS
    assert _system._translate(pattern, codes, "short_date") == code


@pytest.mark.parametrize(("pattern", "icu"), [("d.M.y QQQ", True), ("dd.MM.yyyy gg", False)])
def test_an_unknown_letter_names_the_pattern(pattern: str, icu: bool) -> None:
    codes = _system._ICU if icu else _system._WINDOWS
    with pytest.raises(ValueError, match="no Excel code") as raised:
        _system._translate(pattern, codes, "short_date")
    assert repr(pattern) in str(raised.value)
    assert "from_system(short_date=...)" in str(raised.value)


def test_no_excel_to_match_elsewhere(monkeypatch: pytest.MonkeyPatch) -> None:
    monkeypatch.setattr(sys, "platform", "linux")
    with pytest.raises(LookupError, match="on 'linux' there is no Excel to match"):
        RegionalSettings.from_system()


@pytest.fixture
def french(monkeypatch: pytest.MonkeyPatch) -> dict[str, Any]:
    fields = _fields("windows", "fr-fr")
    monkeypatch.setattr(_system, "system_fields", lambda stated: dict(fields))
    return fields


def test_every_field_comes_back_stated(french: dict[str, Any]) -> None:
    found = RegionalSettings.from_system()
    assert found.region == "fr-FR"
    assert found.resolve("windows") is found
    assert found.format_letters == FormatLetters("a", "m", "j", "h", "m", "s")


def test_overrides_win_and_a_part_of_the_letters_too(french: dict[str, Any]) -> None:
    found = RegionalSettings.from_system(
        short_date="yyyy-mm-dd", currency=None, format_letters=FormatLetters(year="y")
    )
    assert found.short_date == "yyyy-mm-dd"
    assert found.currency == french["currency"]
    assert found.format_letters == FormatLetters("y", "m", "j", "h", "m", "s")
    with pytest.raises(TypeError, match="not region"):
        RegionalSettings.from_system(region="de-DE")
    with pytest.raises(ValueError, match="currency_pattern"):
        RegionalSettings.from_system(currency_pattern="x")


def test_a_region_without_a_preset_needs_every_field(french: dict[str, Any]) -> None:
    assert RegionalSettings(**french) == RegionalSettings.from_system()
    with pytest.raises(ValueError, match=r"'fr-FR'; there are: .* not: currency$"):
        RegionalSettings(**(french | {"currency": None}))


def test_a_mac_locale_not_captured_is_named() -> None:
    values = _runs("mac")["en_US"][1]
    for name, reason in (
        ("eu_FR", "for eu-FR is not captured"),
        ("ca_IT", "for ca-IT is not captured"),
        ("zh-Hans_US", "shows zh-Hans-US otherwise"),
        ("ja_JP", "shows ja-JP otherwise"),
        ("zh_TW", "shows zh-TW otherwise"),
        ("vi_VN", "shows vi-VN otherwise"),
    ):
        with pytest.raises(LookupError, match=reason) as raised:
            _system.mac_fields(values, name, {"short_date"})
        region = name.replace("_", "-")
        assert "RegionalSettings('de-DE')" in str(raised.value)
        assert f"state every field, RegionalSettings('{region}', ...)" in str(raised.value)


@pytest.mark.parametrize("region", ["es-ES", "es-MX"])
def test_a_preset_is_what_a_stock_system_gives(region: str) -> None:
    spoken = f'{region.replace("-", "_")}+AppleLanguages=["{region}"]'
    assert RegionalSettings(region).resolve("mac") == RegionalSettings(**_fields("mac", spoken))
    held = country_fit.windows_locales()[region]
    values = {**held, "LocaleName": region}
    assert RegionalSettings(region).resolve("windows") == RegionalSettings(
        **_system.windows_fields(values)
    )


def test_ten_locales_of_windows_keep_their_own_half_days() -> None:
    assert len(_countries._WINDOWS_HALF_DAYS) == 10
    customized = RegionalSettings("es-MX", am_pm=("vorm.", "nachm."))
    assert text_function(0.75, "h:mm AM/PM", regional_settings=customized) == "6:00 p. m."
    assert text_function(0.75, "h:mm AM/PM", platform="mac", regional_settings=customized) == (
        "6:00 nachm."
    )


def test_resolve_gives_the_half_days_windows_excel_uses() -> None:
    x_y = ("x", "y")
    stated = RegionalSettings("es-MX", am_pm=x_y)
    assert stated.am_pm == x_y
    assert stated.resolve("mac").am_pm == x_y
    whole = stated.resolve("mac")  # every field stated
    for settings in (stated, whole):
        assert settings.resolve("windows").am_pm == ("a. m.", "p. m.")
        assert settings.resolve(None).am_pm == ("a. m.", "p. m.")
    resolved = stated.resolve("windows")
    assert resolved.resolve("windows") is resolved
    assert RegionalSettings("de-DE", am_pm=x_y).resolve("windows").am_pm == x_y
    for region, half_days in _countries._WINDOWS_HALF_DAYS.items():
        other = dataclasses.replace(resolved, region=region, am_pm=x_y)
        assert other.resolve("windows").am_pm == half_days


def test_uruguays_own_tag_is_known_by_its_id() -> None:
    settings = RegionalSettings(**_fields("windows", "es-uy"))
    code = builtin_format(18, regional_settings=settings)
    assert code == "[$-380a]h:mm AM/PM"
    assert format_value(0.75, code, regional_settings=settings) == "6:00 p.\xa0m."


def test_the_macs_system_time_has_the_language_tags_half_days() -> None:
    def shown(settings: RegionalSettings, platform: str = "mac") -> str:
        return format_value(0.75, "[$-F400]", platform=platform, regional_settings=settings)

    customized = RegionalSettings("es-MX", am_pm=("vorm.", "nachm."), time="h:mm:ss AM/PM")
    assert shown(RegionalSettings("es-MX")) == shown(customized) == "6:00:00 p. m."
    # the viewer's where the tag has AM and PM, and in English
    german = RegionalSettings("de-DE", am_pm=("vorm.", "nachm."), time="h:mm:ss AM/PM")
    assert shown(german) == "6:00:00 nachm."
    australia = RegionalSettings(**(_fields("mac", "en_AU") | {"am_pm": ("vorm.", "nachm.")}))
    assert shown(australia) == "6:00:00 nachm."
    assert shown(german, "windows") == "6:00:00 nachm."


@pytest.mark.parametrize(
    ("region", "tag"),
    [("fr-CM", "2c0c"), ("es-CU", "5c0a"), ("bs-BA", "141a"), ("ro-MD", "818")],
)
def test_half_days_are_the_own_tags_by_its_id(region: str, tag: str) -> None:
    """Ids 18 and 19 on the Mac: the texts are Excel's, which reports the codes without a tag."""
    name = f'{region.replace("-", "_")}+AppleLanguages=["{region}"]'
    settings = RegionalSettings(**_fields("mac", name))
    for number, code in ((18, "h:mm AM/PM"), (19, "h:mm:ss AM/PM")):
        ours = builtin_format(number, platform="mac", regional_settings=settings)
        assert ours == f"[$-{tag}]{code}"
        rows = {f"id {number}": _runs("mac")[name][3][f"id {number}"]}
        assert country_fit.mismatches("mac", settings, rows) == {}


def test_canadian_french_has_letters_of_its_own_beside_english() -> None:
    fields = _fields("mac", 'fr_CA+AppleLanguages=["fr-CA"]')
    assert fields["format_letters"] == FormatLetters("a", "m", "j", "h", "m", "s")
    assert (fields["general_name"], fields["short_date"]) == ("Standard", "yyyy-mm-dd")
    assert (fields["currency_pattern"], fields["negative_currency_pattern"]) == ("n $", "(n $)")
    assert _fields("mac", "en_CA")["general_name"] == "General"
    # the United States have Canada's country code on Windows, and English letters in French
    assert _fields("mac", 'fr_US+AppleLanguages=["fr-US"]')["general_name"] == "General"


def test_a_field_stated_is_not_read() -> None:
    values = _runs("windows")["fr-fr"][1] | dict.fromkeys(country_fit.NAME_FIELDS)
    unreadable = values | {"sShortDate": "dd.MM.yyyy gg"}
    with pytest.raises(ValueError, match=r"state it, from_system\(short_date=\.\.\.\)"):
        _system.windows_fields(unreadable)
    found = _system.windows_fields(unreadable, {"short_date"})
    assert "short_date" not in found
    assert found["long_date"] == "dddd, mmmm d, yyyy"


@pytest.mark.excel
def test_thailands_mac_works_with_its_time_stated() -> None:
    name = next(n for n in _runs("mac") if n.startswith("th_TH"))
    _, system, _, rows = _runs("mac")[name]
    with pytest.raises(
        LookupError, match=r"pad the hour differently: state it, from_system\(time="
    ):
        _fields("mac", name)
    settings = RegionalSettings(**_system.mac_fields(system, "th_TH", {"time"}), time="hh:mm:ss")
    assert settings.region == "th-TH"
    # the system's own time alone is another: it spells out hours, minutes and seconds
    assert set(country_fit.mismatches("mac", settings, rows)) == {"'[$-F400]'"}


def test_from_system_passes_on_what_is_stated(monkeypatch: pytest.MonkeyPatch) -> None:
    asked: list[set[str]] = []
    fields = _fields("windows", "fr-fr")

    def system_fields(stated: set[str]) -> dict[str, Any]:
        asked.append(set(stated))
        return {name: value for name, value in fields.items() if name not in stated}

    monkeypatch.setattr(_system, "system_fields", system_fields)
    whole = FormatLetters("a", "m", "j", "h", "m", "s")
    RegionalSettings.from_system(time="hh:mm", currency=None, format_letters=whole)
    RegionalSettings.from_system(format_letters=FormatLetters(year="y"))
    assert asked == [{"time", "format_letters"}, set()]


def test_a_country_not_captured_is_named() -> None:
    values = _runs("windows")["fr-fr"][1] | dict.fromkeys(country_fit.NAME_FIELDS, ())
    with pytest.raises(LookupError, match="country code 9999 in Excel for Windows"):
        _system.windows_fields(values | {"iCountry": "9999"})
    stated = {"general_name", "format_letters"}
    with pytest.raises(
        LookupError, match=r"from_system\(general_name=\.\.\., format_letters=\.\.\.\)"
    ):
        _system.windows_fields(values | {"iCountry": "9999"})
    assert _system.windows_fields(
        values | {"iCountry": "9999"},
        stated | set(country_fit.NAME_FIELDS),
    )["region"] == "fr-FR"  # fmt: skip


BLANKS = Path(__file__).parent / "captures" / "windows" / system_blanks.NAME


@cache
def _blank_runs() -> dict[str, dict[str, Any]]:
    """Each run of ``system_blanks``: its system values and rows (CAPTURING.md item 176)."""
    out: dict[str, dict[str, Any]] = {}
    text = gzip.decompress(BLANKS.read_bytes()).decode("utf-8")
    for line in [x for x in text.split("\n") if x and not x.startswith("#")][1:]:
        name, row, cells = line.split("\t", 2)
        out.setdefault(name, {})[row] = json.loads(cells)
    return out


@pytest.mark.excel
@pytest.mark.parametrize("name", system_blanks.RUNS)
def test_windows_no_break_spaces_are_shown_as_excel_shows_them(name: str) -> None:
    rows = dict(_blank_runs()[name])
    system = rows.pop("system")
    settings = RegionalSettings(**country_fit.fields("windows", name, system))
    texts = {code: rows.pop(f"TEXT {code!r}") for code in system_blanks.TEXTS}
    assert country_fit.mismatches("windows", settings, rows) == {}
    for code, (_, *cells) in texts.items():
        shown = [
            str(text_function(value, code, regional_settings=settings))
            for _, value in system_blanks.VALUES
        ]
        assert shown == cells, code


def test_windows_blanks_in_each_field() -> None:
    fields = {
        name: country_fit.fields("windows", name, rows["system"])
        for name, rows in _blank_runs().items()
    }
    assert fields["es-ar"]["am_pm"] == ("a.\u202fm.", "p.\u202fm.")
    assert fields["es-ve"]["time"] == 'h:mm:ss"\u202f"AM/PM'
    assert fields["es-ve.dates"]["long_date"] == 'dddd"\u202f"d mmmm"\xa0"yyyy'
    # held as U+00A0 and U+202F, both shown as a space
    assert fields["cs-cz"]["thousands_separator"] == fields["fr-fr"]["thousands_separator"] == " "


@pytest.mark.excel
def test_the_runs_of_blanks_are_these_jobs(tmp_path: Path) -> None:
    text = gzip.decompress(BLANKS.read_bytes()).decode("utf-8")
    runs = re.findall(r"^# run: (\S+) (\S+) ([0-9a-f]{64})$", text, re.M)
    assert [name for name, _, _ in runs] == list(system_blanks.RUNS)
    for name, job_id, sha in runs:
        made = countries.job(
            system_blanks.settings(name), job_id, tmp_path, system_blanks.books, system_blanks.GROUP
        )
        assert hashlib.sha256((made / "job.json").read_bytes()).hexdigest() == sha, name


def test_language_ids_are_the_packages_own(monkeypatch: pytest.MonkeyPatch) -> None:
    """Python's own table differs between its patch releases, so nothing may read it."""
    monkeypatch.delattr(locale, "windows_locale")
    _shown.own_tags.cache_clear()
    for region, ids in {
        "en-US": ("409",), "es-ES": ("40a", "c0a"), "es-MX": ("80a",), "es-UY": ("380a",),
        "en-IN": ("4009",), "en-SG": ("4809",), "uz-UZ": ("443",), "ca-ES-VALENCIA": ("803",),
        "en-MX": (),
    }.items():  # fmt: skip
        assert _shown.own_tags(region) == (*ids, region.lower())
    known = country_fit.windows_locales()
    named = {
        region for region in _language_ids._by_region() if region in {k.lower() for k in known}
    }
    assert len(named) == NAMED_IDS
    table = re.compile(r"\bwindows_locale\b")
    root = Path(__file__).parents[1]
    readers = [
        path.name
        for folder in ("src", "capture")
        for path in (root / folder).rglob("*.py")
        if "build" not in path.parts
        for line in path.read_text(encoding="utf-8").splitlines()
        if table.search(line) and "``" not in line
    ]
    assert readers == []


NAMED_IDS = 269
"""The regions Windows holds that Microsoft's list gives an id; the others have none."""
