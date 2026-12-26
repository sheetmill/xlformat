"""What regional settings change in a rendering, worked out once for each settings object.

``shown_by`` turns resolved :class:`~xlformat.RegionalSettings` into a :class:`Shown`, whose fields
the renderers read: the separators, the names, and the system date and time as tokens. Results are
kept by the resolved object, so a sheet that passes one object with every cell pays for it once.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, replace
from functools import lru_cache

from xlformat._parser import NumberFormat, Token
from xlformat._platform import _EN_US_MAC, _EN_US_WINDOWS, RegionalSettings


@dataclass(frozen=True, slots=True)
class Names:
    """The names of months and days, and the half days' texts, a date section shows.

    A month has one form in Excel, the one that stands alone: Polish shows ``5 marzec``.
    """

    months: tuple[str, ...]
    short_months: tuple[str, ...]
    days: tuple[str, ...]
    short_days: tuple[str, ...]
    am_pm: tuple[str, ...]


@dataclass(frozen=True, slots=True, eq=False)
class Shown:
    """The viewer's settings as the renderers read them.

    Attributes:
        region: The settings' region, whose own language tag :func:`section_names` knows.
        point: The decimal separator.
        comma: The thousands separator.
        date_separator: What a ``/`` in a date section shows: the short date's separator.
        time_separator: What a ``:`` in a date section shows (:func:`time_separator`).
        names: The viewer's names.
        plain_am_pm: What ``AM/PM`` without a tag shows: English in a cell, the viewer's in
            ``TEXT``.
        date: The system long date's tokens, for ``[$-F800]``.
        time: The system time's tokens, for ``[$-F400]``.
    """

    region: str
    point: str
    comma: str
    date_separator: str
    time_separator: str
    names: Names
    plain_am_pm: tuple[str, ...]
    date: tuple[Token, ...]
    time: tuple[Token, ...]


def unspaced(short_date: str) -> str:
    """A short date's code without what Excel drops: blanks after a separator, a text at the end."""
    code = re.sub(r"(?<=[^\sA-Za-z])\s+", "", short_date)
    return re.sub(r"""(?<=[A-Za-z])(?:"[^"]*"|\\.|[^A-Za-z"\\])+$""", "", code)


def date_separator(short_date: str) -> str:
    """The separator of a short date's code: the first text between two of its codes."""
    found = re.search(r"[A-Za-z]([^A-Za-z]+)[A-Za-z]", unspaced(short_date))
    return "/" if found is None else re.sub(r'["\\]', "", found[1])


def time_separator(time: str, date_separator: str) -> str:
    """The separator after the hour of a time's code, or ``:`` where the date has the same.

    Excel shows ``6.00`` under ``h.mm.ss`` beside ``m/d/yyyy``, and ``6:00`` beside ``d.m.yyyy``
    (CAPTURING.md section 2 item 169).
    """
    found = re.search(r"h([^\w\s\"\\])", time)
    return ":" if found is None or found[1] == date_separator else found[1]


def _shown(settings: RegionalSettings, text: bool = False) -> Shown:
    s = settings
    assert s.decimal_separator is not None  # resolved: every field is filled in
    assert s.thousands_separator is not None
    assert s.short_date is not None
    assert s.long_date is not None
    assert s.time is not None
    assert s.month_names is not None
    assert s.short_month_names is not None
    assert s.day_names is not None
    assert s.short_day_names is not None
    assert s.am_pm is not None
    return Shown(
        region=s.region,
        point=s.decimal_separator,
        comma=s.thousands_separator,
        date_separator=date_separator(s.short_date),
        time_separator=time_separator(s.time, date_separator(s.short_date)),
        names=Names(
            s.month_names,
            s.short_month_names,
            s.day_names,
            s.short_day_names,
            s.am_pm,
        ),
        plain_am_pm=s.am_pm if text else ("AM", "PM"),
        date=NumberFormat.parse(s.long_date).sections[0].tokens,
        time=NumberFormat.parse(s.time).sections[0].tokens,
    )


EN_US = _shown(_EN_US_WINDOWS)
"""en-US on either platform: nothing here follows the short date but its separator, the same."""
_cached = lru_cache(maxsize=64)(_shown)


def shown_by(settings: RegionalSettings, *, text: bool = False) -> Shown:
    """The :class:`Shown` of resolved settings, in a cell or (``text``) in ``TEXT``."""
    if settings is _EN_US_WINDOWS or settings is _EN_US_MAC:
        return EN_US
    return _cached(settings, text)


# the system formats, and the ids that ask for the viewer's own language
_VIEWERS_TAGS = frozenset({"x-sysdate", "x-systime", "f800", "f400", "400"})
_SYSTEM_TIME = frozenset({"x-systime", "f400"})
_SYSTEMS_TAG = "800"  # the system's language: the viewer's on the Mac, English on Windows
_LANGUAGE_ID = re.compile(r"[0-9a-f]{1,8}")


@lru_cache(maxsize=1024)
def tagged_names(tag: str, mac: bool) -> Names | None:
    """The names a section's tag shows, or ``None`` for the viewer's own.

    A tag is a language id in hexadecimal, whose low four digits name the language (the digits
    above them ask for other digits and another calendar, which are not shown), or a language's
    name, perhaps with such a request after a comma. A name in a region Excel lists nowhere is its
    language's (``de-XX``). A tag Excel does not know shows the viewer's names (CAPTURING.md
    section 2 item 166).
    """
    from xlformat._languages import LANGUAGES, TAGS  # large, and few formats need it

    key = _key(tag)
    if key in _VIEWERS_TAGS or (mac and key == _SYSTEMS_TAG):
        return None
    found = TAGS.get(key) or TAGS.get(key.partition("-")[0])
    if found is None:
        return EN_US.names if _is_english(key) else None
    language = found[0 if mac else 1]
    if language < 0:  # a tag this platform's Excel does not know
        return None
    return Names(*(tuple(part.split("|")) for part in LANGUAGES[language]))


def _key(tag: str) -> str:
    key = tag.lower().partition(",")[0]
    return f"{int(key, 16) & 0xFFFF:x}" if _LANGUAGE_ID.fullmatch(key) else key


def section_names(tag: str, shown: Shown, mac: bool) -> Names:
    """The names a section shows under a tag, to a viewer.

    The tag's, the viewer's own language's too: Excel shows ``mars`` and ``févr`` in France, and
    ``févr.`` under ``[$-40C]``. But the half days of the own language are the viewer's where the
    tag's are ``AM`` and ``PM``: customized ones show there (CAPTURING.md section 2 item 174).
    """
    tagged = tagged_names(tag, mac)
    if tagged is None:
        return _mac_time_names(shown) if mac and _key(tag) in _SYSTEM_TIME else shown.names
    if tagged.am_pm == EN_US.names.am_pm and _key(tag) in own_tags(shown.region):
        return replace(tagged, am_pm=shown.names.am_pm)
    return tagged


@lru_cache(maxsize=64)
def _mac_time_names(shown: Shown) -> Names:
    """The names of the Mac's system time: the viewer's, but for the half days.

    These are the ones of the region's own language tag: ``p. m.`` in Mexico, as under ``[$-80A]``,
    where ``TEXT``'s ``AM/PM`` is ``p.m.``. They are the viewer's where the tag's are ``AM`` and
    ``PM``, where Excel lists no such tag, and in English. That is what fits the captures, not a
    rule known to be Excel's (CAPTURING.md section 2 item 169).
    """
    from xlformat._languages import TAGS

    own = next((key for key in own_tags(shown.region) if key in TAGS), None)
    if own is None or shown.region.partition("-")[0] == "en":
        return shown.names
    am_pm = section_names(own, shown, mac=True).am_pm
    return shown.names if am_pm == shown.names.am_pm else replace(shown.names, am_pm=am_pm)


def _is_english(key: str) -> bool:
    """Whether a tag is of an English region, or the invariant one, with en-US's names."""
    if _LANGUAGE_ID.fullmatch(key):
        return int(key, 16) & 0x3FF == 9 or key in ("7f", _SYSTEMS_TAG)
    return key.partition("-")[0] == "en"


@lru_cache(maxsize=64)
def own_tags(region: str) -> tuple[str, ...]:
    """The tags of the viewer's own language: the region's id, if it has one, and its name."""
    if region == "en-US":
        return ("409", "en-us")
    from locale import windows_locale

    # Python writes Uruguay's as es_UR
    known = "es_UR" if region == "es-UY" else region.replace("-", "_")
    ids = [f"{n:x}" for n, name in windows_locale.items() if name == known]
    return (*ids, region.lower())
