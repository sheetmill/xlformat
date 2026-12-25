"""Each region's settings as Excel shows them by default, per platform.

``REGIONS[region][platform]`` states every field of ``RegionalSettings`` but ``region``
(CAPTURING.md section 2 items 70 and 168). en-US's two platforms differ in the short date alone;
de-DE's in the short date and in March's short name. ``SPACED_MONTHS`` holds what no field states.
"""

from __future__ import annotations

from collections.abc import Mapping
from dataclasses import dataclass, fields
from typing import Any


@dataclass(frozen=True, slots=True)
class FormatLetters:
    """The letters a region writes date and time codes with, as ``TEXT`` reads them.

    German Excel writes the date code ``dd.mm.yyyy`` as ``TT.MM.JJJJ``:
    ``FormatLetters(year="J", month="M", day="T", hour="h", minute="m", second="s")``. A part not
    stated reads ``None`` and is the region's own, which :meth:`RegionalSettings.resolve` fills in.
    A file always stores the English letters. Either case is read, but where the month and the
    minute share a letter in two cases, as in German: there ``M`` is the month and ``m`` the minute.
    English writes both as ``m``, told apart by the codes beside it.
    """

    year: str | None = None
    month: str | None = None
    day: str | None = None
    hour: str | None = None
    minute: str | None = None
    second: str | None = None

    def __post_init__(self) -> None:
        for f in fields(self):
            letter = getattr(self, f.name)
            if letter is not None and not (
                isinstance(letter, str) and len(letter) == 1 and letter.isalpha()
            ):
                msg = f"{f.name} must be one letter, not {letter!r}"
                raise ValueError(msg)


_EN_US: dict[str, Any] = {
    "decimal_separator": ".",
    "thousands_separator": ",",
    "list_separator": ",",
    "long_date": "dddd, mmmm d, yyyy",
    "time": "h:mm:ss AM/PM",
    "am_pm": ("AM", "PM"),
    "month_names": (
        "January", "February", "March", "April", "May", "June", "July", "August", "September",
        "October", "November", "December",
    ),
    "short_month_names": (
        "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec",
    ),
    "day_names": (
        "Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday",
    ),
    "short_day_names": ("Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"),
    "first_day_of_week": "sunday",
    "two_digit_year_max": 2049,
    "currency": "$",
    "currency_pattern": "$n",
    "negative_currency_pattern": "($n)",
    "general_name": "General",
    "format_letters": FormatLetters("y", "m", "d", "h", "m", "s"),
}  # fmt: skip
_DE_DE: dict[str, Any] = {
    "decimal_separator": ",",
    "thousands_separator": ".",
    "list_separator": ";",
    "long_date": "dddd, d. mmmm yyyy",
    "time": "hh:mm:ss",
    "am_pm": ("AM", "PM"),
    "month_names": (
        "Januar", "Februar", "März", "April", "Mai", "Juni", "Juli", "August", "September",
        "Oktober", "November", "Dezember",
    ),
    "day_names": (
        "Sonntag", "Montag", "Dienstag", "Mittwoch", "Donnerstag", "Freitag", "Samstag",
    ),
    "short_day_names": ("So", "Mo", "Di", "Mi", "Do", "Fr", "Sa"),
    "first_day_of_week": "monday",
    "two_digit_year_max": 2049,
    "currency": "€",
    "currency_pattern": "n $",
    "negative_currency_pattern": "-n $",
    "general_name": "Standard",
    "format_letters": FormatLetters("J", "M", "T", "h", "m", "s"),
}  # fmt: skip


def _german_months(march: str) -> tuple[str, ...]:
    return ("Jan", "Feb", march, "Apr", "Mai", "Jun", "Jul", "Aug", "Sep", "Okt", "Nov", "Dez")


REGIONS: Mapping[str, Mapping[str, Mapping[str, Any]]] = {
    "en-US": {
        "mac": {**_EN_US, "short_date": "m/d/yy"},
        "windows": {**_EN_US, "short_date": "m/d/yyyy"},
    },
    "de-DE": {
        "mac": {**_DE_DE, "short_date": "dd.mm.yy", "short_month_names": _german_months("Mär")},
        "windows": {
            **_DE_DE, "short_date": "dd.mm.yyyy", "short_month_names": _german_months("Mrz"),
        },
    },
}  # fmt: skip

SPACED_MONTHS = frozenset({"de-DE"})
"""The regions whose built-in ids 15 to 17 set the month's name between spaces (``dd. mmm yy``)
where the short date's separator is no slash; elsewhere the separator stands on both sides."""
