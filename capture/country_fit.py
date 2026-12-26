"""The country captures gathered into their layout files, and ``src/xlformat/_countries.py`` made.

    uv run python -m capture.country_fit gather mac FILE...     # files of countries' run
    uv run python -m capture.country_fit gather windows FOLDER  # FOLDER/<name>/ of each job
    uv run python -m capture.country_fit write    # _countries.py from the two layout files
    uv run python -m capture.country_fit check    # it is what the layout files give

A country has one row for every language when each captured there gives the same, and a row for each
where they differ. On Windows a row is a country code's, and ``windows_locales.json.gz``, what
Windows itself holds for each locale (``GetLocaleInfoEx``), gives a region's code. A locale whose
names are not the system's by the rule of ``xlformat._system`` is listed with its own.
"""

from __future__ import annotations

import gzip
import hashlib
import json
import re
import sys
import textwrap
from ast import literal_eval
from collections.abc import Iterator
from functools import cache
from pathlib import Path
from typing import TYPE_CHECKING, Any

from capture import builtin_formats as bf
from capture import countries
from capture.cli import checked

if TYPE_CHECKING:
    from xlformat import RegionalSettings
    from xlformat._countries import Country

ROOT = Path(__file__).resolve().parents[1]
CAPTURES = ROOT / "tests" / "captures"
OUTPUT = ROOT / "src" / "xlformat" / "_countries.py"
NAME = "countries.layout.tsv.gz"
LOCALES = CAPTURES / "windows" / "windows_locales.json.gz"
MARK = "# generated below"
FONT = ("Calibri", 11)
SYSTEMS = {"'[$-F800]'", "'[$-F400]'"}  # the rows the system itself writes, names included
GREGORIAN = ("1", "7")  # the calendars of Windows whose dates xlformat shows: 7 is Buddhist
NAME_FIELDS = ("month_names", "short_month_names", "day_names", "short_day_names")
LETTERS = ("year code", "month_code", "day code", "hour code", "minute_code", "second code")
Run = tuple[str, dict[str, Any], dict[str, Any], dict[str, list[str]]]
"""A run: its name, the system's values, Excel's ``International`` and each row's cells."""


def _name(spec: str) -> str:
    return spec.partition("@")[0].partition("+")[0].replace("_", "-")


def _mac_runs(files: list[Path]) -> tuple[list[str], list[Run]]:
    head: list[str] = []
    runs: dict[str, Run] = {}  # a run made again takes the earlier one's place
    for file in files:
        doc = json.loads(file.read_text(encoding="utf-8"))
        head = head or [f"# excel_build: {doc['excel_build']}", doc["edition"]]
        for spec, found in doc["locales"].items():
            rows = {label: cells for label, *cells in found["rows"]}
            found["system"].pop("from_system", None)  # what the package of that day answered
            runs[spec] = (spec, found["system"], found["international"], rows)
    return head, list(runs.values())


def _windows_runs(folder: Path) -> tuple[list[str], list[Run]]:
    from capture.job import _results

    head: list[str] = []
    runs: list[Run] = []
    for at in sorted(folder.iterdir()):
        raw = (at / "result.json").read_bytes()
        job = (at / "job.json").read_bytes()
        asked = json.loads(job)["regional_settings"]
        result = json.loads(raw)
        header, sha = result["header"], hashlib.sha256(job).hexdigest()
        if result["status"] != "ok" or header["manifest_sha256"] != sha:
            sys.exit(f"{at.name}: not this job's result, or not ok")
        if not head:
            env = header["environment"]
            head.append(f"# excel_build: {env['excel']['build']}")
            head.append(f"# runner_version: {header['runner_version']}")
        given = json.dumps(asked, ensure_ascii=False)
        head.append(f"# run: {at.name} {header['job_id']} {sha} {given}")
        rows: dict[str, list[str]] = {}
        labels = ([f"id {i}" for i in countries.IDS], [repr(f) for f in countries.FORMATS],
                  [n for n, _, _ in countries.NAMES])  # fmt: skip
        for wb, names in zip(result["workbooks"], labels, strict=True):
            got = _results(wb)
            local, texts = got["formats"]["number_format_local"], got["texts"]["text"]
            rows |= {n: [str(local[k][0]), *map(str, texts[k])] for k, n in enumerate(names)}
        said = result["international"]
        excel = dict(zip(LETTERS, said[18:24], strict=True))
        excel |= {"country_code": said[0], "country_setting": said[1]}
        excel["general format name"] = said[25]
        runs.append((at.name, result["region"]["values"], excel, rows))
    return head, runs


def gather(platform: str, sources: list[Path]) -> Path:
    """Write the platform's layout file: a line for the system, one for Excel, one a row."""
    head, runs = _mac_runs(sources) if platform == "mac" else _windows_runs(sources[0])
    path = (CAPTURES if platform == "mac" else CAPTURES / "windows") / NAME
    lines = [
        "# suite: countries (capture/countries.py)",
        f"# platform: {platform}",
        *head,
        "# method: a fresh Excel in each locale; system: what the system holds; excel: "
        "International; then each row's number format local and texts at column width 40",
        "run\trow\tcells",
    ]
    for name, system, excel, rows in runs:
        lines.append(f"{name}\tsystem\t{json.dumps(system, ensure_ascii=False)}")
        lines.append(f"{name}\texcel\t{json.dumps(excel, ensure_ascii=False)}")
        lines += [f"{name}\t{k}\t{json.dumps(v, ensure_ascii=False)}" for k, v in rows.items()]
    path.write_bytes(gzip.compress(("\n".join(lines) + "\n").encode("utf-8"), mtime=0))
    return path


def header(platform: str) -> list[str]:
    """The header lines of a layout file."""
    path = (CAPTURES if platform == "mac" else CAPTURES / "windows") / NAME
    text = gzip.decompress(path.read_bytes()).decode("utf-8")
    return [line for line in text.split("\n") if line.startswith("#")]


def runs(platform: str) -> Iterator[Run]:
    """The runs of a layout file."""
    path = (CAPTURES if platform == "mac" else CAPTURES / "windows") / NAME
    text = gzip.decompress(path.read_bytes()).decode("utf-8")
    found: dict[str, dict[str, Any]] = {}
    for line in [x for x in text.split("\n") if x and not x.startswith("#")][1:]:
        name, row, cells = line.split("\t", 2)
        found.setdefault(name, {})[row] = json.loads(cells)
    for name, rows in found.items():
        yield name, rows.pop("system"), rows.pop("excel"), rows


def patterns(local: str, symbol: str) -> list[str]:
    """The two currency patterns of the id 7's local form (``#.##0,00 €;-#.##0,00 €``)."""
    parts = re.sub(r"_[)-]|[\\\\\"]", "", local.replace(symbol, "$") if symbol else local).split(
        ";"
    )
    return [re.sub(r"[#0][^$()-]*[#0]", "n", part.strip()) for part in parts]


@cache
def windows_locales() -> dict[str, dict[str, Any]]:
    """What Windows holds for each locale: its patterns, names and country code."""
    found: dict[str, dict[str, Any]] = json.loads(gzip.decompress(LOCALES.read_bytes()))
    return found


def whole(system: dict[str, Any]) -> bool:
    """Whether a Windows run is a state Windows gives: a locale it knows, under its own code.

    Under a calendar other than the Gregorian Excel takes the locale's settings, not the user's.
    """
    held = windows_locales().get(system["LocaleName"])
    return (
        held is not None
        and held["iCountry"] == system["iCountry"]
        and held["iCalendarType"] in GREGORIAN
    )


def tag(platform: str, name: str, system: dict[str, Any]) -> str:
    """The locale a run was in."""
    return _name(name) if platform == "mac" else str(system["LocaleName"])


def _names(rows: dict[str, list[str]]) -> tuple[tuple[str, ...], ...]:
    """A run's months, short months, days and short days."""
    months = [rows[n] for n, _, _ in countries.NAMES[:12]]
    days = [rows[n] for n, _, _ in countries.NAMES[12:]]
    return tuple(tuple(row[k] for row in part) for part in (months, days) for k in (1, 2))


def fields(platform: str, name: str, system: dict[str, Any]) -> dict[str, Any]:
    """The settings' fields read from a run's system values."""
    from xlformat._system import mac_fields, mac_locale, windows_fields

    if platform == "mac":
        return mac_fields(system, mac_locale(system["apple_locale"], None)[0])
    held = windows_locales()[system["LocaleName"]]
    return windows_fields(system | {n: held[n] for n in NAME_FIELDS})


def mismatches(
    platform: str, settings: RegionalSettings, rows: dict[str, list[str]]
) -> dict[str, tuple[str, str]]:
    """The rows whose texts are not what the package shows, each with its first two.

    How often a fill repeats is not compared: under some display languages Excel for Mac's Normal
    font is another face, and some currency symbols have no measured width.
    """
    from xlformat import builtin_format, format_value

    names = {n: (serial, codes.split("|")) for n, serial, codes in countries.NAMES}
    values = [value for _, value in bf.VALUES]
    out = {}
    for row, (_, *texts) in rows.items():
        if row in names:
            serial, codes = names[row]
            asked = [(serial, code) for code in codes]
        elif row.startswith("id "):
            code = builtin_format(int(row[3:]), platform=platform, regional_settings=settings)
            asked = [(value, code) for value in values]
        else:
            asked = [(value, literal_eval(row)) for value in values]
        for (value, code), text in zip(asked, texts, strict=True):
            shown = format_value(
                value, code, column_width=40, font=FONT, normal_font=FONT, platform=platform,
                regional_settings=settings,
            )  # fmt: skip
            want, got = (re.sub("#{9,}", "##", re.sub(" +", " ", t)) for t in (text, shown))
            if want != got and "##" not in (want, got):
                out.setdefault(row, (text, shown))
    return out


def _english_half_days() -> frozenset[str]:
    """The Mac's locales whose id 18 ends in PM where macOS has another text."""
    return frozenset(
        _name(name)
        for name, system, _, rows in runs("mac")
        if rows["id 18"][1].endswith("PM") and system["am_pm"][1] != "PM"
    )


def _windows_half_days() -> dict[str, tuple[str, str]]:
    """Windows' locales where Excel shows its own half days whatever the user's are, with them."""
    out: dict[str, tuple[str, str]] = {}
    for _, system, _, rows in runs("windows"):
        if not whole(system):
            continue
        # 6:00 and 13:30 under the id 18, padded and with another separator in some
        clock = (re.fullmatch(r"0?([16])\D[03]0 (.+)", text) for text in rows["id 18"][1:])
        shown = {found[1]: found[2] for found in clock if found}
        if "6" in shown and "1" in shown:
            half_days = shown["6"], shown["1"]
            if half_days != (system["s1159"] or "AM", system["s2359"] or "PM"):
                out[system["LocaleName"]] = half_days
    return out


def _unmatched(found: dict[Any, dict[str, dict[str, Any]]], own: dict[str, Any]) -> list[str]:
    """The Mac's locales with a row no field explains, the rows of :data:`SYSTEMS` aside."""
    from unittest import mock

    from xlformat import RegionalSettings, _builtin, _countries, _system

    table = {
        str(country): {lang: _country(row) for lang, row in _rows(languages).items()}
        for country, languages in found.items()
    }
    names = {tag: tuple("|".join(part) for part in lists) for tag, lists in own.items()}
    out = []
    with (
        mock.patch.object(_countries, "_table", return_value=table),
        mock.patch.object(_countries, "_MAC_NAMES", names),
        mock.patch.object(_system, "mac_problem", return_value=None),
        mock.patch.object(_system, "english_half_days", return_value=_english_half_days()),
    ):
        _builtin._regional_code.cache_clear()
        for name, system, _, rows in runs("mac"):
            if "@" in system["apple_locale"]:
                continue
            try:
                settings = RegionalSettings(**fields("mac", name, system))
            except LookupError:
                continue  # it says so itself
            except ValueError:  # another currency symbol than macOS', so no pattern read
                out.append(_name(name))
                continue
            if set(mismatches("mac", settings, rows)) - SYSTEMS:
                out.append(_name(name))
    _builtin._regional_code.cache_clear()
    return sorted(set(out))


def _country(row: dict[str, Any]) -> Country:
    from xlformat._countries import Country

    return Country(
        row["letters"], row["general_name"], row.get("slash", "-"), row.get("spaced", False),
        row.get("currency_pattern", ""), row.get("negative_currency_pattern", ""),
        row.get("list_separator", ";" if "currency_pattern" in row else ""),
    )  # fmt: skip


def _evidence(platform: str) -> tuple[dict[Any, dict[str, dict[str, Any]]], dict[str, Any]]:
    """What the runs show: each country's fields by language, and the names no rule gives."""
    from xlformat._platform import CURRENCY_PATTERNS, NEGATIVE_CURRENCY_PATTERNS
    from xlformat._system import mac_locale, region_names, system_names

    locales = windows_locales() if platform == "windows" else {}
    found: dict[Any, dict[str, dict[str, Any]]] = {}
    own_names: dict[str, Any] = {}
    for name, system, excel, rows in runs(platform):
        region = tag(platform, name, system)
        if platform == "mac" and not mac_locale(system["apple_locale"], None)[1]:
            continue  # a region Excel does not see
        if platform == "windows" and not whole(system):
            continue
        country: Any = region.split("-")[-1] if platform == "mac" else int(system["iCountry"])
        row = found.setdefault(country, {}).setdefault(region.rpartition("-")[0], {})
        separator = excel.get("date_separator") or system["sDate"]
        between = re.split(r"[^\W_]+", rows["id 15"][0].replace("\\", ""))[
            1
        ]  # after the day's letters
        given = {"slash": between} if separator == "/" else {"spaced": " " in between}
        given |= {
            "letters": "".join(excel[k] for k in LETTERS),
            "general_name": excel["general format name"],
        }
        if platform == "mac":
            symbol = re.sub("[\u200e\u200f]", "", system["currency"])
            pair = patterns(rows["id 7"][0], symbol)
            if pair[0] in CURRENCY_PATTERNS and pair[1] in NEGATIVE_CURRENCY_PATTERNS:
                given["currency_pattern"], given["negative_currency_pattern"] = pair
            if excel["decimal separator"] != ",":
                given["list_separator"] = excel["list separator"]
        for field, value in given.items():
            if row.setdefault(field, value) != value:
                sys.exit(f"{platform} {name}: {field} is {value!r}, elsewhere {row[field]!r}")
        if platform == "mac" and system["calendar"] not in ("gregorian", "buddhist"):
            continue
        held = system if platform == "mac" else locales[region]
        shown_names = _names(rows)
        if shown_names != region_names(platform, region, system_names(held), exceptions={}):
            own_names[region] = shown_names
    return found, own_names


def _filled(mac: dict[Any, dict[str, Any]], windows: dict[Any, dict[str, Any]]) -> None:
    """Give the Mac's rows the forms of the ids 15 to 17 that their own short date does not show.

    A locale's date has a slash or another separator, and its runs show the one form; Windows' runs
    have both. The two platforms must agree wherever each shows it, but in a Chinese script outside
    its own country: Excel for Mac shows China's or Taiwan's forms there.
    """
    codes = {v["iso"]: int(v["iCountry"]) for v in windows_locales().values()}
    for region, languages in mac.items():
        twins = _rows(windows.get(codes.get(region, 0), {}))
        for language, row in languages.items():
            twin = twins.get("") or {}
            if (
                f"{language}-{region}" in windows_locales()
            ):  # Canada's code is the United States' too
                twin = twin or twins.get(language) or {}
            for field in ("slash", "spaced", "letters", "general_name"):
                if field not in twin or row.setdefault(field, twin[field]) == twin[field]:
                    continue
                if not language.startswith("zh-"):
                    sys.exit(f"{language}-{region}: {field} is {row[field]!r}, not Windows' own")


def _rows(found: dict[str, dict[str, Any]]) -> dict[str, dict[str, Any]]:
    """A country's rows by language, or one under ``""`` where no two languages differ."""
    if not found:
        return {}
    fields = {f for row in found.values() for f in row}
    if all(len({repr(r[f]) for r in found.values() if f in r}) <= 1 for f in fields):
        return {"": {f: v for row in found.values() for f, v in row.items()}}
    return found


def render() -> str:
    """The text of ``_countries.py``."""
    head = OUTPUT.read_text(encoding="utf-8").partition(MARK)[0] + MARK + "\n"
    out = [head]
    evidence = {platform: _evidence(platform) for platform in ("mac", "windows")}
    _filled(evidence["mac"][0], evidence["windows"][0])
    for platform, (found, names) in evidence.items():
        rows = {
            (country, language): tuple(_country(row))
            for country, languages in sorted(found.items(), key=lambda c: str(c[0]))
            for language, row in _rows(languages).items()
        }  # fmt: skip
        kinds: dict[tuple[Any, ...], list[tuple[Any, str]]] = {}
        for key, value in rows.items():
            kinds.setdefault(value, []).append(key)
        out.append(f"_{platform.upper()}: _Kinds = {{\n")
        for value, keys in kinds.items():
            out.append(f"    Country{value!a}: (\n")
            text = " ".join(f"{c}:{lang}" if lang else str(c) for c, lang in keys)
            out += [f"        {line!r}\n" for line in _wrapped(text)]
            out.append("    ),\n")
        out.append("}\n")
        out.append(f"_{platform.upper()}_NAMES: dict[str, _Names] = {{\n")
        for tag, lists in sorted(names.items()):
            out.append(f"    {tag!r}: (\n")
            out += [f"        {'|'.join(part)!a},\n" for part in lists]
            out.append("    ),\n")
        out.append("}\n")
        if platform == "mac":
            lines = _wrapped(" ".join(_unmatched(found, names))) or [""]
            half_days = _wrapped(" ".join(sorted(_english_half_days())))
            out += ["_MAC_ENGLISH_HALF_DAYS = (\n", *(f"    {x!r}\n" for x in half_days), ")\n"]
            tags = {_name(name) for name, *_ in runs("mac")}
            captured = _wrapped(" ".join(sorted(t for t in tags if not t.startswith("en-"))))
            out += ["_MAC_CAPTURED = (\n", *(f"    {x!r}\n" for x in captured), ")\n"]
            out += ["_MAC_UNMATCHED = (\n", *(f"    {line!r}\n" for line in lines), ")\n"]
        else:
            own = sorted(_windows_half_days().items())
            out.append("_WINDOWS_HALF_DAYS: dict[str, tuple[str, str]] = {\n")
            out += [f"    {tag!a}: {half_days!a},\n" for tag, half_days in own] + ["}\n"]
    codes = " ".join(
        f"{region}{code}"
        for region, code in sorted(
            {(v["iso"], v["iCountry"]) for v in windows_locales().values() if len(v["iso"]) == 2}
        )
    )
    out.append("_WINDOWS_CODES = (\n")
    out += [f"    {line!r}\n" for line in _wrapped(codes)]
    return "".join([*out, ")\n"])


def _wrapped(text: str) -> list[str]:
    """A text in pieces of a line's length, each but the last ending in a blank."""
    lines = textwrap.wrap(text, 84, break_long_words=False, break_on_hyphens=False)
    return [line + " " for line in lines[:-1]] + lines[-1:]


def main(argv: list[str]) -> None:
    """Command-line entry point."""
    match argv:
        case ["gather", ("mac" | "windows") as platform, *sources] if sources:
            print(gather(platform, [Path(s) for s in sources]))
        case ["write"]:
            OUTPUT.write_text(render(), encoding="utf-8")
        case ["check"]:
            if OUTPUT.read_text(encoding="utf-8") != render():
                sys.exit(f"{OUTPUT.name} is not what the captures give")
        case _:
            sys.exit(__doc__)


if __name__ == "__main__":
    main(checked(sys.argv[1:], __doc__, ("gather", "write", "check")))
