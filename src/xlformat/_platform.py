"""Where the viewer's Excel runs (``Platform``) and its regional settings (``RegionalSettings``)."""

from __future__ import annotations

from dataclasses import KW_ONLY, dataclass, fields, replace
from typing import ClassVar, Literal

from xlformat._regions import REGIONS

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
    ``RegionalSettings(short_date="yyyy-mm-dd")`` en-US with another short date. A field not stated
    reads ``None``; each function fills it in from the region's preset for its own ``platform=``,
    as :meth:`resolve` does. ``RegionalSettings.EN_US_MAC`` and ``RegionalSettings.EN_US_WINDOWS``
    are en-US with every field stated, as each platform's Excel shows it by default.

    Separate from the platform (how Excel lays out text) and from the workbook (``date1904``)
    and Excel's behaviors (:class:`Quirks`). Only en-US is supported: ``short_date`` is used
    (the built-in short-date ids follow the system's short date), and every other field must be
    left out or keep its en-US value, or ``ValueError``.

    Two objects are equal when their regions and the fields they state are equal, so
    ``RegionalSettings()`` differs from ``RegionalSettings.EN_US_WINDOWS`` though both give the same
    output on Windows: to compare settings, or to keep results by them, resolve them first.

    Attributes:
        region: The region as a BCP 47 tag (``"en-US"``); ``"en_US"``, as macOS writes it, and
            other letter cases are taken as the same tag. ``ValueError`` for a region without a
            preset.
        decimal_separator: The decimal separator shown (format codes keep ``.``).
        thousands_separator: The thousands separator shown (format codes keep ``,``).
        short_date: The system short date: the string of the 20 built-in ids whose en-US string
            is the short date (14, 27 to 31, 36, 50 to 58, 71 and 72), and the start of 22 and 78.
        long_date: The system long date, shown for ``[$-F800]``.
        time: The system time, shown for ``[$-F400]``.
        am_pm: The two strings of ``AM/PM``.
        month_names: January to December.
        day_names: Sunday to Saturday.
        currency: The currency symbol of the built-in currency formats.
    """

    region: str = "en-US"
    _: KW_ONLY
    decimal_separator: str | None = None
    thousands_separator: str | None = None
    short_date: str | None = None
    long_date: str | None = None
    time: str | None = None
    am_pm: tuple[str, str] | None = None
    month_names: tuple[str, ...] | None = None
    day_names: tuple[str, ...] | None = None
    currency: str | None = None

    EN_US_MAC: ClassVar[RegionalSettings]
    EN_US_WINDOWS: ClassVar[RegionalSettings]

    def __post_init__(self) -> None:
        region = _region_tag(self.region)
        object.__setattr__(self, "region", region)
        presets = REGIONS[region].values()
        for name in _FIELDS:
            value = getattr(self, name)
            if value is None or name == "short_date":
                continue
            if all(value != preset[name] for preset in presets):
                msg = (
                    f"only {region} regional settings are supported: {name} must be left out or "
                    f"keep its {region} value"
                )
                raise ValueError(msg)

    def resolve(self, platform: str | Platform | None) -> RegionalSettings:
        """These settings with every field filled in, as ``platform``'s Excel shows them.

        A stated field stays; the others take the region's preset for the platform:
        ``RegionalSettings().resolve("mac")`` is ``RegionalSettings.EN_US_MAC``. Settings with
        every field stated are returned as they are, whatever the platform.

        Args:
            platform: ``"mac"``, ``"windows"`` or a :class:`Platform`; ``None`` means the
                default, ``"windows"``.

        Raises:
            ValueError: An unknown platform name.
        """
        stated = {name: value for name in _FIELDS if (value := getattr(self, name)) is not None}
        if len(stated) == len(_FIELDS):
            return self
        preset = _PRESETS[self.region, _platform_name(platform)]
        return replace(preset, **stated) if stated else preset


_FIELDS = tuple(f.name for f in fields(RegionalSettings) if f.name != "region")


def _region_tag(region: object) -> str:
    """The BCP 47 tag of a region with a preset, from any letter case and with ``_`` or ``-``."""
    if not isinstance(region, str):
        msg = f"region must be a BCP 47 tag such as 'en-US', not {region!r}"
        raise TypeError(msg)
    asked = region.replace("_", "-").lower()
    for tag in REGIONS:
        if tag.lower() == asked:
            return tag
    msg = f"no regional settings for region {region!r}; there are: {', '.join(sorted(REGIONS))}"
    raise ValueError(msg)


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
