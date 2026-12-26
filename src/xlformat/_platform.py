"""Where the viewer's Excel runs (``Platform``) and its regional settings (``RegionalSettings``)."""

from __future__ import annotations

import re
from dataclasses import KW_ONLY, astuple, dataclass, fields, replace
from functools import lru_cache
from typing import Any, ClassVar, Literal

from xlformat._regions import REGIONS, FormatLetters

PlatformName = Literal["mac", "windows"]
# what ``platform=None`` means
DEFAULT_PLATFORM: PlatformName = "windows"
# the display resolutions whose Windows glyph tables are captured
WINDOWS_DPIS = (96,)


@dataclass(frozen=True, slots=True)
class Platform:
    """The platform whose Excel shows the sheet: how it lays out and measures text.

    ``Platform.WINDOWS`` is Excel for Windows at 96 dpi, what ``platform=None`` means
    (``DEFAULT_PLATFORM`` is ``"windows"``); ``Platform.MAC`` is Excel for Mac, which every
    function takes as ``platform="mac"``. A function given a platform it has no captured
    evidence for raises ``LookupError``, as Windows at another resolution does. On Windows the
    width model, ``builtin_format`` and ``text_function`` are measured, rows and text placement
    (``row_metrics``, ``vertical_metrics``) in the faces :func:`~xlformat.row_metrics` lists for
    each platform, ink (``ink_metrics``) in Calibri, Aptos Narrow and Arial, rules
    (``rule_metrics``) in those and Times New Roman, Arial Narrow, Tahoma, Verdana, Georgia and
    Courier New, and insets (``text_insets``) in every family it measures widths in, Courier and
    MS Sans Serif at the ppems their widths are measured; each function's docstring gives its
    coverage. Every result is in points; Windows' fall on its pixel grid (0.75 points at 96
    dpi). Fields can be overridden with :func:`dataclasses.replace`.

    Attributes:
        name: ``"mac"`` or ``"windows"``. The Mac measures in points, glyphs hinted at the
            font's size; Windows measures in device pixels, glyphs hinted at ``size * dpi / 72``.
        dpi: Windows only: 96 at 100% display scaling, 120 at 125%. ``None`` on the Mac.
        default_column_step: The device units a column without its own width is rounded up to:
            1 on the Mac, 8 pixels on Windows.
        long_fill: A ``*`` fill that would pass 255 characters: ``"hash"`` shows a ``#`` run
            (the Mac), ``"cap"`` stops the text at 255 characters (Windows).
    """

    name: PlatformName = "mac"
    dpi: int | None = None
    default_column_step: int = 1
    long_fill: Literal["hash", "cap"] = "hash"

    MAC: ClassVar[Platform]
    WINDOWS: ClassVar[Platform]

    @property
    def scale(self) -> float:
        """Device units per point: 1 on the Mac (points), ``dpi / 72`` on Windows (pixels)."""
        return 1.0 if self.dpi is None else self.dpi / 72

    def __post_init__(self) -> None:
        if self.name not in ("mac", "windows"):
            msg = f"platform name must be 'mac' or 'windows', not {self.name!r}"
            raise ValueError(msg)
        if self.name == "mac" and self.dpi is not None:
            msg = "dpi is a Windows setting; the Mac's must be None"
            raise ValueError(msg)
        if self.name == "windows" and (self.dpi is None or self.dpi <= 0):
            msg = f"Windows needs a positive dpi, not {self.dpi!r}"
            raise ValueError(msg)


Platform.MAC = Platform()
_MAC = Platform.MAC
Platform.WINDOWS = Platform("windows", dpi=96, default_column_step=8, long_fill="cap")
_WINDOWS = Platform.WINDOWS


@dataclass(frozen=True, slots=True)
class RegionalSettings:
    """The viewer's regional settings, which some formats follow: separators, dates, names.

    A region and the fields the caller states otherwise: ``RegionalSettings()`` is en-US,
    ``RegionalSettings("de-DE", currency="CHF")`` Germany with another currency. A field not stated
    reads ``None``; each function fills it in from the region's preset for its own ``platform=``,
    as :meth:`resolve` does. ``RegionalSettings.EN_US_MAC`` and ``RegionalSettings.EN_US_WINDOWS``
    are en-US with every field stated, as each platform's Excel shows it by default. en-US, de-DE,
    es-ES and es-MX have presets.

    Separate from the platform (how Excel lays out text) and from the workbook (``date1904``)
    and Excel's behaviors (:class:`Quirks`). What a file stores is the same in every region: format
    codes keep the English letters and separators, and so do the patterns here. A format code the
    file writes keeps its currency and layout; only the separators, names and system formats are
    the viewer's (:func:`builtin_format`).

    Two objects are equal when their regions and the fields they state are equal, so
    ``RegionalSettings()`` differs from ``RegionalSettings.EN_US_WINDOWS`` though both give the same
    output on Windows: to compare settings, or to keep results by them, resolve them first.

    Attributes:
        region: The region as a BCP 47 tag (``"en-US"``); ``"en_US"``, as macOS writes it, and
            other letter cases are taken as the same tag. ``ValueError`` for a region without a
            preset, unless every other field is stated, as :meth:`from_system` does.
        decimal_separator: The decimal separator shown, and read by ``TEXT``.
        thousands_separator: The thousands separator shown, and read by ``TEXT``.
        list_separator: What separates a formula's arguments and a CSV file's fields. No format
            shows it: it is held for the packages that read them.
        short_date: The system short date as a format code: the string of the 20 built-in ids whose
            en-US string is the short date (14, 27 to 31, 36, 50 to 58, 71 and 72), and the start of
            22 and 78. Its separator is what a ``/`` in any date format shows, and the ids 15 to 17
            and 73 to 75 take its separator and its padded day.
        long_date: The system long date as a format code, shown for ``[$-F800]``.
        time: The system time as a format code, shown for ``[$-F400]``. Where it pads the hour
            (``hh``), so do the ids 20 to 22, 32 to 35 and 76 to 78.
        am_pm: The two strings of ``AM/PM``. In ten locales of Windows Excel has its own whatever
            is stated here, which :meth:`resolve` gives.
        month_names: January to December.
        short_month_names: January to December, as ``mmm`` shows them.
        day_names: Sunday to Saturday.
        short_day_names: Sunday to Saturday, as ``ddd`` shows them.
        first_day_of_week: ``"sunday"`` to ``"saturday"``. No format shows it: Excel sorts the days'
            names by it.
        two_digit_year_max: The last year a two-digit year stands for (2049: ``49`` is 2049 and
            ``50`` is 1950) in dates typed, pasted or read from a CSV file. It never governs
            ``DATEVALUE``, ``VALUE`` or arithmetic on text, which turn at 2029 whatever it says. No
            format shows it.
        currency: The currency symbol of the built-in currency formats.
        currency_pattern: Where the symbol stands: ``$`` is the symbol, whatever it is, and ``n``
            the number, as .NET's ``NumberFormatInfo`` writes them: ``"$n"``, ``"n$"``, ``"$ n"`` or
            ``"n $"``.
        negative_currency_pattern: The same for a negative number: ``"($n)"``, ``"-$n"``,
            ``"$-n"``, ``"$n-"``, ``"(n$)"``, ``"-n$"``, ``"n-$"``, ``"n$-"``, ``"-n $"``,
            ``"-$ n"``, ``"n $-"``, ``"$ n-"``, ``"$ -n"``, ``"n- $"``, ``"($ n)"`` or ``"(n $)"``.
        general_name: What the region calls ``General`` where ``TEXT`` reads it (``"Standard"``).
        format_letters: The letters ``TEXT`` reads date and time codes by, a
            :class:`FormatLetters`; a part it leaves out is the region's.
    """

    region: str = "en-US"
    _: KW_ONLY
    decimal_separator: str | None = None
    thousands_separator: str | None = None
    list_separator: str | None = None
    short_date: str | None = None
    long_date: str | None = None
    time: str | None = None
    am_pm: tuple[str, str] | None = None
    month_names: tuple[str, ...] | None = None
    short_month_names: tuple[str, ...] | None = None
    day_names: tuple[str, ...] | None = None
    short_day_names: tuple[str, ...] | None = None
    first_day_of_week: str | None = None
    two_digit_year_max: int | None = None
    currency: str | None = None
    currency_pattern: str | None = None
    negative_currency_pattern: str | None = None
    general_name: str | None = None
    format_letters: FormatLetters | None = None

    EN_US_MAC: ClassVar[RegionalSettings]
    EN_US_WINDOWS: ClassVar[RegionalSettings]

    def __post_init__(self) -> None:
        object.__setattr__(self, "region", _region_tag(self.region))
        for name in _FIELDS:
            value = getattr(self, name)
            if value is not None:
                object.__setattr__(self, name, _checked(name, value))
        if self.region not in REGIONS and (missing := self._unstated()):
            msg = (
                f"no regional settings for region {self.region!r}; there are: "
                f"{', '.join(sorted(REGIONS))}. Any other region needs every field stated, "
                f"and these are not: {', '.join(missing)}"
            )
            raise ValueError(msg)

    def _unstated(self) -> list[str]:
        """The fields that read ``None``, format letters with a part missing among them."""
        letters = self.format_letters
        partial = letters is not None and None in astuple(letters)
        return [
            name
            for name in _FIELDS
            if getattr(self, name) is None or (partial and name == "format_letters")
        ]

    @classmethod
    def from_system(cls, **overrides: Any) -> RegionalSettings:
        """This computer's own settings, as its Excel takes them, every field stated.

        On Windows they are the user's in the registry; on a Mac macOS', read as Excel for Mac
        reads them: a region chosen in System Settings beside another language (an English Mac set
        to Germany) changes nothing in Excel, nor here. What no system states, the letters of the
        format codes among it, is Excel's own for the country. ``region`` is the system's, whether
        or not it has a preset. Pass the result with the ``platform=`` of the same computer.

        Args:
            **overrides: Fields to state: ``from_system(short_date="yyyy-mm-dd")``. A field stated
                is not read from the system, so stating it is the way past an error that names it.

        Raises:
            LookupError: Neither Windows nor a Mac, where there is no Excel to match; a country
                whose format letters are not captured; a Mac in a locale not captured, or in one
                where Excel shows other forms than macOS states (Japan, Taiwan, Vietnam, Chinese in
                a region not its own and a few more); a Mac set up for Thailand, Myanmar
                or Uzbekistan unless ``time`` is stated; or another calendar than the Gregorian or
                Buddhist one. The message says what to state, or to name a region that has a
                preset.
            ValueError: A date or time pattern with a letter that has no Excel code, or an override
                Excel could not hold.
            TypeError: An override that is no field, or ``region``, which is the system's.
        """
        if unknown := sorted(set(overrides) - set(_FIELDS)):
            msg = f"from_system() takes the fields other than region, not {', '.join(unknown)}"
            raise TypeError(msg)
        from xlformat._system import system_fields

        given = {name: value for name, value in overrides.items() if value is not None}
        letters = given.get("format_letters")
        partial = isinstance(letters, FormatLetters) and None in astuple(letters)
        found = system_fields(given.keys() - ({"format_letters"} if partial else set()))
        if partial:
            assert isinstance(letters, FormatLetters)
            given["format_letters"] = _completed(letters, found["format_letters"])
        return cls(**{**found, **given})

    def resolve(self, platform: str | Platform | None) -> RegionalSettings:
        """These settings with every field filled in, as ``platform``'s Excel shows them.

        A stated field stays; the others take the region's preset for the platform:
        ``RegionalSettings().resolve("mac")`` is ``RegionalSettings.EN_US_MAC``. Settings with
        every field stated are returned as they are, but for one field: in ten locales Excel for
        Windows shows and reads half days of its own whatever the user's are, and there
        ``resolve("windows")`` gives those as ``am_pm``. ``RegionalSettings("es-MX", am_pm=("x",
        "y"))`` resolves to ``a. m.`` and ``p. m.`` on Windows and to ``x`` and ``y`` on the Mac;
        the object itself keeps what it states (CAPTURING.md section 2 item 174).

        Args:
            platform: ``"mac"``, ``"windows"`` or a :class:`Platform`; ``None`` means the
                default, ``"windows"``.

        Raises:
            ValueError: An unknown platform name.
        """
        stated = {name: value for name in _FIELDS if (value := getattr(self, name)) is not None}
        name = _platform_name(platform)
        if not self._unstated():
            return _with_own_half_days(self) if name == "windows" else self
        preset = _PRESETS[self.region, name]
        if self.format_letters is not None:
            assert preset.format_letters is not None
            stated["format_letters"] = _completed(self.format_letters, preset.format_letters)
        if not stated:
            return preset
        found = replace(preset, **stated)
        return _with_own_half_days(found) if name == "windows" else found


def _with_own_half_days(settings: RegionalSettings) -> RegionalSettings:
    """Settings with the half days Excel for Windows takes: in a few locales its own."""
    from xlformat._countries import windows_half_days  # large, and few settings need it

    own = windows_half_days(settings.region)
    return settings if own is None or own == settings.am_pm else _with_half_days(settings, own)


@lru_cache(maxsize=64)
def _with_half_days(settings: RegionalSettings, am_pm: tuple[str, str]) -> RegionalSettings:
    return replace(settings, am_pm=am_pm)


def _completed(letters: FormatLetters, whole: FormatLetters) -> FormatLetters:
    """``letters`` with the parts not stated taken from ``whole``."""
    given = {f.name: v for f in fields(letters) if (v := getattr(letters, f.name)) is not None}
    return replace(whole, **given)


_FIELDS = tuple(f.name for f in fields(RegionalSettings) if f.name != "region")


DAYS_OF_WEEK = ("sunday", "monday", "tuesday", "wednesday", "thursday", "friday", "saturday")
CURRENCY_PATTERNS = ("$n", "n$", "$ n", "n $")
"""Windows' ``iCurrency`` values 0 to 3."""
NEGATIVE_CURRENCY_PATTERNS = (
    "($n)", "-$n", "$-n", "$n-", "(n$)", "-n$", "n-$", "n$-", "-n $", "-$ n", "n $-", "$ n-",
    "$ -n", "n- $", "($ n)", "(n $)",
)  # fmt: skip
"""Windows' ``iNegCurr`` values 0 to 15."""
_LISTS = {
    "am_pm": 2, "month_names": 12, "short_month_names": 12, "day_names": 7, "short_day_names": 7,
}  # fmt: skip
_CHOICES = {
    "first_day_of_week": DAYS_OF_WEEK,
    "currency_pattern": CURRENCY_PATTERNS,
    "negative_currency_pattern": NEGATIVE_CURRENCY_PATTERNS,
}
_MAY_BE_EMPTY = frozenset({"thousands_separator", "currency"})


def _checked(name: str, value: object) -> object:
    """A stated field's value; ``ValueError`` for one Excel could not hold."""
    if name in _LISTS:
        n = _LISTS[name]
        if isinstance(value, (list, tuple)) and len(value) == n:
            value = tuple(value)
            if all(isinstance(v, str) for v in value):
                return value
        msg = f"{name} must hold {n} texts, not {value!r}"
    elif name in _CHOICES:
        if value in _CHOICES[name]:
            return value
        msg = f"{name} must be one of {', '.join(map(repr, _CHOICES[name]))}, not {value!r}"
    elif name == "two_digit_year_max":
        if isinstance(value, int) and not isinstance(value, bool) and 1999 <= value <= 9999:
            return value
        msg = f"{name} must be a year from 1999 to 9999, not {value!r}"
    elif name == "format_letters":
        if isinstance(value, FormatLetters):
            return value
        msg = f"{name} must be a FormatLetters, not {value!r}"
    else:
        if isinstance(value, str) and (value or name in _MAY_BE_EMPTY):
            return value
        msg = f"{name} must be a text, not {value!r}"
    raise ValueError(msg)


def _region_tag(region: object) -> str:
    """A region's BCP 47 tag, from any letter case and with ``_`` or ``-``."""
    if not isinstance(region, str):
        msg = f"region must be a BCP 47 tag such as 'en-US', not {region!r}"
        raise TypeError(msg)
    asked = region.replace("_", "-")
    found = re.fullmatch(r"([a-z]{2,3})(-[a-z]{4})?((?:-[a-z0-9]{2,8})*)", asked.lower())
    if found is None:
        msg = (
            f"no regional settings for region {region!r}; there are: {', '.join(sorted(REGIONS))}. "
            "A region is a BCP 47 tag such as 'en-US'"
        )
        raise ValueError(msg)
    language, script, rest = found.groups()
    return language + (script or "").title() + rest.upper()


# every region's settings with each field filled in, by region and platform
_PRESETS = {
    (region, name): RegionalSettings(region, **preset)
    for region, platforms in REGIONS.items()
    for name, preset in platforms.items()
}
_EN_US_MAC = RegionalSettings.EN_US_MAC = _PRESETS["en-US", "mac"]
_EN_US_WINDOWS = RegionalSettings.EN_US_WINDOWS = _PRESETS["en-US", "windows"]


def _platform_name(platform: str | Platform | None) -> str:
    if platform is None:
        platform = DEFAULT_PLATFORM
    name = platform.name if isinstance(platform, Platform) else platform
    if name not in ("mac", "windows"):
        msg = f"platform must be 'mac', 'windows' or a Platform, not {platform!r}"
        raise ValueError(msg)
    return name


def check_platform(
    platform: str | Platform | None, function: str, *, windows: bool = False
) -> Platform:
    """The platform a call means; ``LookupError`` where ``function`` has no evidence for it.

    ``windows`` is True for a function with Windows evidence, which holds at the display
    resolutions of ``WINDOWS_DPIS``.
    """
    if platform is None:
        platform = DEFAULT_PLATFORM
    # the common cases, kept cheap: every format call passes through here
    if platform == "windows" or platform is _WINDOWS:
        if windows:
            return _WINDOWS
        platform = _WINDOWS
    elif platform is _MAC or platform == "mac":
        return _MAC
    if isinstance(platform, str):
        presets = {"mac": Platform.MAC, "windows": Platform.WINDOWS}
        if platform not in presets:
            msg = f"platform must be 'mac', 'windows' or a Platform, not {platform!r}"
            raise ValueError(msg)
        platform = presets[platform]
    if windows and platform.name == "windows":
        if platform.dpi not in WINDOWS_DPIS:
            msg = f"{function} has no captured evidence for Excel for Windows at {platform.dpi} dpi"
            raise LookupError(msg)
        return platform
    if platform != Platform.MAC:
        what = "Excel for Windows" if platform.name == "windows" else "a Mac with other rules"
        msg = f"{function} has no captured evidence for {what}; Platform.MAC is supported"
        raise LookupError(msg)
    return platform


def check_regional(regional_settings: object, platform: Platform) -> RegionalSettings:
    """The regional settings a call means, every field filled in: en-US by default."""
    if regional_settings is None:
        return _EN_US_MAC if platform.name == "mac" else _EN_US_WINDOWS
    # the common cases, kept cheap: a caller may pass the presets with every cell
    if regional_settings is _EN_US_WINDOWS or regional_settings is _EN_US_MAC:
        return regional_settings
    if not isinstance(regional_settings, RegionalSettings):
        msg = f"regional_settings must be a RegionalSettings, not {regional_settings!r}"
        raise TypeError(msg)
    return regional_settings.resolve(platform)
