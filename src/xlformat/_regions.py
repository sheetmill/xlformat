"""Each region's settings as Excel shows them by default, per platform.

``REGIONS[region][platform]`` states every field of ``RegionalSettings`` but ``region``
(CAPTURING.md section 2 items 70, 168 and 172). en-US's two platforms differ in the short date
alone; de-DE's in the short date and in March's short name; es-ES's and es-MX's in the short date,
the half days, September's or the days' short names and Mexico's time. What no field states is in
``_countries.py``.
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


_ES: dict[str, Any] = {  # what Spain and Mexico share
    "month_names": (
        "enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre",
        "octubre", "noviembre", "diciembre",
    ),
    "day_names": (
        "domingo", "lunes", "martes", "miércoles", "jueves", "viernes", "sábado",
    ),
    "short_day_names": ("dom", "lun", "mar", "mié", "jue", "vie", "sáb"),
    "two_digit_year_max": 2049,
    "general_name": "Estándar",
    "format_letters": FormatLetters("a", "m", "d", "h", "m", "s"),
}  # fmt: skip
_ES_ES: dict[str, Any] = {
    **_ES,
    "decimal_separator": ",",
    "thousands_separator": ".",
    "list_separator": ";",
    "time": "h:mm:ss",
    "first_day_of_week": "monday",
    "currency": "€",
    "currency_pattern": "n $",
    "negative_currency_pattern": "-n $",
}
_ES_MX: dict[str, Any] = {
    **_ES,
    "decimal_separator": ".",
    "thousands_separator": ",",
    "list_separator": ",",
    "first_day_of_week": "sunday",
    "currency": "$",
    "currency_pattern": "$n",
    "negative_currency_pattern": "-$n",
}
# the same date, with the text between the codes quoted as each system states it
_LONG_DATE = {
    "mac": 'dddd, d "de" mmmm "de" yyyy',
    "windows": 'dddd, d" de "mmmm" de "yyyy',
}


def _spanish_months(september: str) -> tuple[str, ...]:
    return (
        "ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", september, "oct", "nov", "dic",
    )  # fmt: skip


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
    "es-ES": {
        "mac": {
            **_ES_ES, "short_date": "d/m/yy", "long_date": _LONG_DATE["mac"],
            "am_pm": ("a.\u202fm.", "p.\u202fm."), "short_month_names": _spanish_months("sept"),
        },
        "windows": {
            **_ES_ES, "short_date": "dd/mm/yyyy", "long_date": _LONG_DATE["windows"],
            "am_pm": ("AM", "PM"), "short_month_names": _spanish_months("sep"),
            "short_day_names": ("do", "lu", "ma", "mi", "ju", "vi", "sá"),
        },
    },
    "es-MX": {
        "mac": {
            **_ES_MX, "short_date": "dd/mm/yy", "long_date": _LONG_DATE["mac"],
            "time": "h:mm:ss AM/PM", "am_pm": ("a.m.", "p.m."),
            "short_month_names": _spanish_months("sep"),
        },
        "windows": {
            **_ES_MX, "short_date": "dd/mm/yyyy", "long_date": _LONG_DATE["windows"],
            "time": "hh:mm:ss AM/PM", "am_pm": ("a. m.", "p. m."),
            "short_month_names": _spanish_months("sep"),
        },
    },
}  # fmt: skip
