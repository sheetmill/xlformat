"""The computer's own regional settings, as its Excel takes them.

``system_fields`` gives every field of :class:`~xlformat.RegionalSettings`. Two steps make them:
``mac_values`` and ``windows_values`` read what the system holds (CoreFoundation through
``ctypes``, a few milliseconds and no other process; the registry and ``GetLocaleInfoEx``), and
``mac_fields`` and ``windows_fields`` turn that into Excel's terms, with no system call, so that
stored values can be tested anywhere. What only Excel knows, a country's format letters among
it, comes from ``_countries.py`` (CAPTURING.md section 2 item 169).
"""

from __future__ import annotations

import ctypes
import re
import sys
from collections.abc import Mapping
from typing import Any

from xlformat._countries import country_row, english_half_days, mac_problem, own_names
from xlformat._platform import CURRENCY_PATTERNS, DAYS_OF_WEEK, NEGATIVE_CURRENCY_PATTERNS
from xlformat._regions import FormatLetters

_FRAMEWORK = "/System/Library/Frameworks/CoreFoundation.framework/CoreFoundation"
_UTF8 = 0x08000100
_P = ctypes.c_void_p
_FUNCTIONS: dict[str, tuple[Any, list[Any]]] = {
    "CFArrayGetCount": (ctypes.c_long, [_P]),
    "CFArrayGetTypeID": (ctypes.c_ulong, []),
    "CFArrayGetValueAtIndex": (_P, [_P, ctypes.c_long]),
    "CFCalendarCopyCurrent": (_P, []),
    "CFCalendarGetFirstWeekday": (ctypes.c_long, [_P]),
    "CFCalendarSetLocale": (None, [_P, _P]),
    "CFDateFormatterCopyProperty": (_P, [_P, _P]),
    "CFDateFormatterCreate": (_P, [_P, _P, ctypes.c_long, ctypes.c_long]),
    "CFDateFormatterGetFormat": (_P, [_P]),
    "CFGetTypeID": (ctypes.c_ulong, [_P]),
    "CFLocaleCopyCurrent": (_P, []),
    "CFLocaleCreate": (_P, [_P, _P]),
    "CFLocaleGetIdentifier": (_P, [_P]),
    "CFLocaleGetValue": (_P, [_P, _P]),
    "CFNumberFormatterCreate": (_P, [_P, _P, ctypes.c_long]),
    "CFNumberFormatterGetFormat": (_P, [_P]),
    "CFPreferencesCopyAppValue": (_P, [_P, _P]),
    "CFRelease": (None, [_P]),
    "CFStringCreateWithCString": (_P, [_P, ctypes.c_char_p, ctypes.c_uint32]),
    "CFStringGetCString": (ctypes.c_bool, [_P, ctypes.c_char_p, ctypes.c_long, ctypes.c_uint32]),
    "CFStringGetTypeID": (ctypes.c_ulong, []),
}
_NAMES = {
    "month_names": "StandaloneMonthSymbols",
    "short_month_names": "ShortStandaloneMonthSymbols",
    "day_names": "StandaloneWeekdaySymbols",
    "short_day_names": "ShortStandaloneWeekdaySymbols",
}


class _CoreFoundation:
    """The few functions of the framework that read a locale."""

    def __init__(self) -> None:
        self.lib = ctypes.CDLL(_FRAMEWORK)
        for name, (result, arguments) in _FUNCTIONS.items():
            function = getattr(self.lib, name)
            function.restype, function.argtypes = result, arguments

    def text(self, ref: int | None) -> str | None:
        """A CFString's text, or ``None`` for a null reference or another type."""
        if not ref or self.lib.CFGetTypeID(ref) != self.lib.CFStringGetTypeID():
            return None
        buffer = ctypes.create_string_buffer(4096)
        if not self.lib.CFStringGetCString(ref, buffer, len(buffer), _UTF8):
            return None
        return buffer.value.decode("utf-8")

    def string(self, text: str) -> int:
        made: int = self.lib.CFStringCreateWithCString(None, text.encode("utf-8"), _UTF8)
        return made

    def constant(self, name: str) -> _P:
        return _P.in_dll(self.lib, name)


def mac_values(identifier: str | None = None) -> dict[str, Any]:
    """A locale's settings as macOS holds them: the user's own, or those ``identifier`` names.

    ``apple_locale`` is the stored preference, ``language`` the first of the display languages and
    ``identifier`` the locale read. Dates are the
    styles 1 to 4 (short to full), times 1 to 3; ``first_weekday`` is 1 for Sunday. The user's own
    hold what they customized; a named locale holds what macOS gives it.
    """
    cf = _CoreFoundation()
    lib = cf.lib
    app = cf.constant("kCFPreferencesCurrentApplication")
    key, languages_key = cf.string("AppleLocale"), cf.string("AppleLanguages")
    stored = lib.CFPreferencesCopyAppValue(key, app)
    languages = lib.CFPreferencesCopyAppValue(languages_key, app)
    first = None
    if languages and lib.CFGetTypeID(languages) == lib.CFArrayGetTypeID():
        first = lib.CFArrayGetValueAtIndex(languages, 0) if lib.CFArrayGetCount(languages) else None
    if identifier is None:
        locale = lib.CFLocaleCopyCurrent()
    else:
        locale = lib.CFLocaleCreate(None, cf.string(identifier))

    def value(name: str) -> str | None:
        return cf.text(lib.CFLocaleGetValue(locale, cf.constant(name)))

    def pattern(date: int, time: int) -> str | None:
        formatter = lib.CFDateFormatterCreate(None, locale, date, time)
        found = cf.text(lib.CFDateFormatterGetFormat(formatter))
        lib.CFRelease(formatter)
        return found

    symbols = lib.CFDateFormatterCreate(None, locale, 1, 1)

    def listed(name: str) -> list[str | None]:
        array = lib.CFDateFormatterCopyProperty(symbols, cf.constant(f"kCFDateFormatter{name}"))
        count = lib.CFArrayGetCount(array)
        return [cf.text(lib.CFArrayGetValueAtIndex(array, i)) for i in range(count)]

    def half_day(name: str) -> str | None:
        return cf.text(lib.CFDateFormatterCopyProperty(symbols, cf.constant(name)))

    money = lib.CFNumberFormatterCreate(None, locale, 2)  # the currency style
    calendar = lib.CFCalendarCopyCurrent()
    if identifier is not None:
        lib.CFCalendarSetLocale(calendar, locale)
    out: dict[str, Any] = {
        "apple_locale": cf.text(stored),
        "language": cf.text(first),
        "identifier": cf.text(lib.CFLocaleGetIdentifier(locale)),
        "calendar": value("kCFLocaleCalendarIdentifier"),
        "decimal": value("kCFLocaleDecimalSeparator"),
        "thousands": value("kCFLocaleGroupingSeparator"),
        "currency": value("kCFLocaleCurrencySymbol"),
        "currency_pattern": cf.text(lib.CFNumberFormatterGetFormat(money)),
        "dates": [pattern(style, 0) for style in range(1, 5)],
        "times": [pattern(0, style) for style in range(1, 4)],
        "am_pm": [half_day("kCFDateFormatterAMSymbol"), half_day("kCFDateFormatterPMSymbol")],
        "first_weekday": lib.CFCalendarGetFirstWeekday(calendar),
    }
    out |= {name: listed(symbol) for name, symbol in _NAMES.items()}
    for ref in (symbols, money, calendar, locale, key, languages_key, stored, languages):
        if ref:
            lib.CFRelease(ref)
    return out


_KEY = r"Control Panel\International"
_YEARS = _KEY + r"\Calendars\TwoDigitYearMax"
# GetLocaleInfoEx: the first of each list's numbers; the days start on Monday
_DAYS, _SHORT_DAYS, _MONTHS, _SHORT_MONTHS = 0x2A, 0x31, 0x38, 0x44


def windows_values() -> dict[str, Any]:
    """The user's settings as Windows holds them: the registry's values, by their names there.

    ``TwoDigitYearMax`` is absent on a machine where nobody changed it. ``month_names`` and the
    other three lists are the locale's, by its name.
    """
    import winreg  # type: ignore[import-not-found,unused-ignore]

    registry: Any = winreg
    out: dict[str, Any] = {}
    with registry.OpenKey(registry.HKEY_CURRENT_USER, _KEY) as key:
        for i in range(registry.QueryInfoKey(key)[1]):
            name, value, _ = registry.EnumValue(key, i)
            out[name] = value
    try:
        with registry.OpenKey(registry.HKEY_CURRENT_USER, _YEARS) as key:
            out["TwoDigitYearMax"] = registry.QueryValueEx(key, "1")[0]
    except FileNotFoundError:
        pass
    ask = ctypes.WinDLL("kernel32", use_last_error=True).GetLocaleInfoEx  # type: ignore[attr-defined,unused-ignore]
    ask.argtypes = [ctypes.c_wchar_p, ctypes.c_uint32, ctypes.c_wchar_p, ctypes.c_int]

    def listed(first: int, count: int) -> list[str]:
        found = []
        for number in range(first, first + count):
            buffer = ctypes.create_unicode_buffer(256)
            if not ask(out["LocaleName"], number, buffer, len(buffer)):
                msg = f"Windows gives no names for the locale {out['LocaleName']!r}"
                raise LookupError(msg)
            found.append(buffer.value)
        return found

    days, short_days = listed(_DAYS, 7), listed(_SHORT_DAYS, 7)
    out["month_names"] = listed(_MONTHS, 12)
    out["short_month_names"] = listed(_SHORT_MONTHS, 12)
    out["day_names"] = [days[-1], *days[:-1]]
    out["short_day_names"] = [short_days[-1], *short_days[:-1]]
    return out


# ------------------------------------------------------------------- a pattern as a format code

_ICU = {
    **dict.fromkeys(("y", "yyyy"), "yyyy"), "yy": "yy",
    **{c * n: "m" * n for c in "ML" for n in range(1, 5)},
    "d": "d", "dd": "dd",
    **dict.fromkeys(("E", "EE", "EEE", "ccc"), "ddd"), "EEEE": "dddd", "cccc": "dddd",
    "h": "h", "hh": "hh", "H": "h", "HH": "hh", "m": "m", "mm": "mm", "s": "s", "ss": "ss",
    "a": "AM/PM",
}  # fmt: skip
_WINDOWS = {
    "yyyy": "yyyy", "yy": "yy", **{"M" * n: "m" * n for n in range(1, 5)},
    **{"d" * n: "d" * n for n in range(1, 5)},
    "h": "h", "hh": "hh", "H": "h", "HH": "hh", "m": "m", "mm": "mm", "s": "s", "ss": "ss",
    "tt": "AM/PM", "t": "A/P",
}  # fmt: skip
_WINDOWS_CALENDARS = ("1", "7")  # Gregorian, and Buddhist, whose years Excel shows as Gregorian
_ZONE = frozenset("zvVOXx")  # ICU's zone letters, which Excel leaves out
_PART = re.compile(
    r"'(?P<quoted>(?:[^']|'')*)'|(?P<letters>([A-Za-z])\3*)|(?P<other>[^A-Za-z']+|')", re.DOTALL
)
_PLAIN = frozenset(" -/:.,()")


def _translate(pattern: str, codes: Mapping[str, str], what: str) -> str:
    """A system's date or time pattern as Excel's format code; ``ValueError`` for a letter unknown.

    Text between the codes becomes a quoted text, a narrow no-break space a space.
    """
    out: list[str] = []
    for part in _PART.finditer(pattern):
        letters = part["letters"]
        if letters is None:
            quoted = part["quoted"]
            text = part["other"] if quoted is None else quoted.replace("''", "'") or "'"
            text = text.replace("\u202f", " ")
            out.append(text if set(text) <= _PLAIN else f'"{text}"')
        elif letters in codes:
            out.append(codes[letters])
        elif codes is _ICU and letters[0] in _ZONE:
            while out and out[-1].isspace():
                out.pop()
            if out and out[-1].endswith(' "'):
                out[-1] = out[-1][:-1].rstrip() + '"'
        else:
            msg = (
                f"the system's {what} pattern {pattern!r} has {letters!r}, which has no Excel code"
            )
            raise ValueError(msg)
    return "".join(out).strip()


# ------------------------------------------------------------------------- the settings' fields


def _spaced(text: str) -> str:
    """A separator or symbol as Excel shows it: plain spaces, no direction marks."""
    return _unmarked(text).replace("\u202f", " ").replace("\xa0", " ")


def _unmarked(text: str) -> str:
    """A text without the marks of its direction, which Excel shows none of."""
    return re.sub("[\u200e\u200f\u061c]", "", text)


def _pads(code: str) -> bool:
    return "hh" in code


def mac_locale(apple_locale: str, language: str | None) -> tuple[str, bool]:
    """The locale Excel for Mac reads for the stored one, and whether it takes customized fields.

    A region chosen beside another language (``en_US@rg=dezzzz``) is not seen: Excel shows the
    locale before the ``@`` as macOS gives it. Customized fields count only where the locale's
    language is the display language (item 169).
    """
    base, _, keywords = apple_locale.partition("@")
    base = re.sub("^zh-(Hans(?=_(CN|SG)$)|Hant(?=_(TW|HK|MO)$))", "zh", base)  # its usual script
    if "rg=" in keywords:
        return base, False
    spoken = re.split("[-_]", base)[0]
    return base, language is None or re.split("[-_]", language)[0] == spoken


def mac_fields(values: Mapping[str, Any], locale: str) -> dict[str, Any]:
    """Every field from :func:`mac_values`, for the locale :func:`mac_locale` gives."""
    region = locale.replace("_", "-")
    if problem := mac_problem(region):
        raise LookupError(problem)
    row = country_row("mac", region)
    if values["calendar"] not in ("gregorian", "buddhist"):
        msg = f"no regional settings under the {values['calendar']} calendar of {region}"
        raise LookupError(msg)
    dates = [_unmarked(p.replace(" G", "")).replace("\u060c", ",") for p in values["dates"]]
    values = {**values, "times": [_unmarked(p) for p in values["times"]]}
    time = _translate(values["times"][2], _ICU, "time")
    if _pads(time) != _pads(_translate(values["times"][0], _ICU, "short time")):
        msg = (
            f"the times {values['times'][0]!r} and {values['times'][2]!r} pad the hour differently"
        )
        raise LookupError(msg)
    decimal = _spaced(values["decimal"])
    return {
        "region": region,
        "decimal_separator": decimal,
        "thousands_separator": _spaced(values["thousands"]),
        "list_separator": ";" if decimal == "," else row.list_separator,
        "short_date": _translate(dates[0], _ICU, "short date"),
        "long_date": _translate(dates[3], _ICU, "long date"),
        "time": time,
        "am_pm": ("AM", "PM") if region in english_half_days() else tuple(values["am_pm"]),
        **dict(zip(_NAMES, region_names("mac", region, system_names(values)), strict=True)),
        "first_day_of_week": DAYS_OF_WEEK[values["first_weekday"] - 1],
        "two_digit_year_max": 2049,
        "currency": _unmarked(values["currency"])[:4],  # the rest is cut: F CF for F CFA
        "currency_pattern": row.currency_pattern,
        "negative_currency_pattern": row.negative_currency_pattern,
        "general_name": row.general_name,
        "format_letters": FormatLetters(*row.letters),
    }


Names = tuple[tuple[str, ...], ...]


def system_names(values: Mapping[str, Any]) -> Names:
    """The four lists of names of either reader's values."""
    return tuple(tuple(values[name]) for name in _NAMES)


def region_names(
    platform: str,
    region: str,
    system: Names,
    exceptions: Mapping[str, tuple[str, ...]] | None = None,
) -> Names:
    """The months, short months, days and short days Excel shows without a language tag.

    Short names lose a period at their end that the system's and a tag's have (item 169): on the Mac
    the system's, their only period; on Windows the names Excel shows under the region's own tag,
    where it knows it. A locale that follows neither has its names as captured.
    """
    own = own_names(platform, region) if exceptions is None else exceptions.get(region)
    if own is not None:
        return tuple(tuple(part.split("|")) for part in own)
    names = system
    if platform != "mac":
        from xlformat._languages import LANGUAGES, TAGS  # large, and only needed here

        language = TAGS.get(region.lower(), (-1, -1))[1]
        if language >= 0:
            names = tuple(tuple(part.split("|")) for part in LANGUAGES[language][:4])
    months, short_months, days, short_days = names
    alone = platform == "mac"

    def short(name: str) -> str:
        return name[:-1] if name.endswith(".") and (not alone or name.count(".") == 1) else name

    return months, tuple(map(short, short_months)), days, tuple(map(short, short_days))


def windows_fields(values: Mapping[str, Any]) -> dict[str, Any]:
    """Every field from :func:`windows_values`."""
    region = values["LocaleName"]
    if str(values["iCalendarType"]) not in _WINDOWS_CALENDARS:
        msg = f"no regional settings under Windows' calendar {values['iCalendarType']} of {region}"
        raise LookupError(msg)
    row = country_row("windows", region, int(values["iCountry"]))
    return {
        "region": region,
        "decimal_separator": values["sDecimal"],
        "thousands_separator": _spaced(values["sThousand"]),
        "list_separator": values["sList"],
        "short_date": _translate(values["sShortDate"], _WINDOWS, "short date"),
        "long_date": _translate(values["sLongDate"], _WINDOWS, "long date"),
        "time": _translate(values["sTimeFormat"], _WINDOWS, "time"),
        "am_pm": tuple(
            (values[name] or english).replace("\u202f", "\xa0")
            for name, english in (("s1159", "AM"), ("s2359", "PM"))
        ),
        **dict(zip(_NAMES, region_names("windows", region, system_names(values)), strict=True)),
        "first_day_of_week": DAYS_OF_WEEK[(int(values["iFirstDayOfWeek"]) + 1) % 7],
        "two_digit_year_max": int(values.get("TwoDigitYearMax", 2049)),
        "currency": _unmarked(values["sCurrency"]),
        "currency_pattern": CURRENCY_PATTERNS[int(values["iCurrency"])],
        "negative_currency_pattern": NEGATIVE_CURRENCY_PATTERNS[int(values["iNegCurr"])],
        "general_name": row.general_name,
        "format_letters": FormatLetters(*row.letters),
    }


def system_fields() -> dict[str, Any]:
    """Every field, and the region, as this computer's Excel takes them."""
    system: str = sys.platform  # a type checker would take it for the one it runs on
    if system == "darwin":
        values = mac_values()
        stored = values["apple_locale"] or values["identifier"]
        locale, customized = mac_locale(stored, values["language"])
        return mac_fields(values if customized else mac_values(locale), locale)
    if system == "win32":
        return windows_fields(windows_values())
    msg = (
        f"from_system() reads the settings Excel takes on Windows or a Mac; on {system!r} there is "
        "no Excel to match. Name a region instead: RegionalSettings('de-DE')"
    )
    raise LookupError(msg)
