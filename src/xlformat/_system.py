"""The computer's own regional settings, as the system stores them.

``mac_values`` asks CoreFoundation through ``ctypes``: a few milliseconds and no other process.
Its patterns are ICU's; nothing here is translated.
"""

from __future__ import annotations

import ctypes
from typing import Any

_FRAMEWORK = "/System/Library/Frameworks/CoreFoundation.framework/CoreFoundation"
_UTF8 = 0x08000100
_P = ctypes.c_void_p
_FUNCTIONS: dict[str, tuple[Any, list[Any]]] = {
    "CFArrayGetCount": (ctypes.c_long, [_P]),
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

    ``apple_locale`` is the stored preference and ``identifier`` the locale read. Dates are the
    styles 1 to 4 (short to full), times 1 to 3; ``first_weekday`` is 1 for Sunday. The user's own
    hold what they customized; a named locale holds what macOS gives it.
    """
    cf = _CoreFoundation()
    lib = cf.lib
    key, app = cf.string("AppleLocale"), cf.constant("kCFPreferencesCurrentApplication")
    stored = lib.CFPreferencesCopyAppValue(key, app)
    apple_locale = cf.text(stored)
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
        "apple_locale": apple_locale,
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
    for ref in (symbols, money, calendar, locale, key, *([stored] if stored else [])):
        lib.CFRelease(ref)
    return out
