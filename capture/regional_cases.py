"""The suites of regional settings and language tags (CAPTURING.md section 2 items 166 to 168, 173
and 175).

``language_tags`` and ``language_names`` hold ``TEXT`` of a date under ``[$-tag]`` formats: a
workbook takes about 200 custom formats, while a formula reads its format from a cell.
``language_cells`` holds some of them as cell formats. ``text_letters`` holds ``TEXT`` under letters
that are no codes. The ``german_*`` suites are captured under de-DE (``Suite.region``), the
``spanish_*`` ones under es-ES and the ``mexican_*`` ones under es-MX. ``narrow_space`` fits columns
to texts with a narrow no-break space.
"""

from __future__ import annotations

from functools import partial
from string import ascii_letters

from capture.cases import ROOT, SUITES, Case, Suite
from capture.schema import read_rows

THURSDAY = 46086.5628125  # Thursday 5 March 2026, 13:30:27
FIVE_PAST = 46027.0035  # Monday 5 January 2026, 0:05:02
BAR = '"|"'

LOCALES = (
    "af-ZA am-ET ar-AE ar-BH ar-DZ ar-EG ar-IQ ar-JO ar-KW ar-LB ar-LY ar-MA ar-OM ar-QA ar-SA "
    "ar-SY ar-TN ar-YE arn-CL as-IN az-AZ ba-RU be-BY bg-BG bn-IN bo-BT bo-CN br-FR bs-BA ca-ES "
    "co-FR cs-CZ cy-GB da-DK de-AT de-CH de-DE de-LI de-LU div-MV dsb-DE el-GR en-AU en-BZ en-CA "
    "en-CB en-GB en-IE en-IN en-JA en-MY en-NZ en-PH en-TT en-US en-ZA en-ZW es-AR es-BO es-CL "
    "es-CO es-CR es-DO es-EC es-ES es-GT es-HN es-MX es-NI es-PA es-PE es-PR es-PY es-SV es-UR "
    "es-US es-VE et-EE eu-ES fa-IR fi-FI fil-PH fo-FO fr-BE fr-CA fr-CH fr-FR fr-LU fr-MC fy-NL "
    "ga-IE gbz-AF gl-ES gsw-FR gu-IN ha-NG he-IL hi-IN hr-BA hr-HR hu-HU hy-AM id-ID ii-CN is-IS "
    "it-CH it-IT iu-CA ja-JP ka-GE kh-KH kk-KZ kl-GL kn-IN ko-KR kok-IN ky-KG lb-LU lo-LA lt-LT "
    "lv-LV mi-NZ mk-MK ml-IN mn-CN mn-MN moh-CA mr-IN ms-BN ms-MY mt-MT nb-NO ne-NP nl-BE nl-NL "
    "nn-NO ns-ZA oc-FR or-IN pa-IN pl-PL ps-AF pt-BR pt-PT qut-GT quz-BO quz-EC quz-PE rm-CH "
    "ro-RO ru-RU rw-RW sa-IN sah-RU se-FI se-NO se-SE si-LK sk-SK sl-SI sma-NO sma-SE smj-NO "
    "smj-SE smn-FI sms-FI sq-AL sr-BA sr-SP sv-FI sv-SE sw-KE syr-SY ta-IN te-IN tg-TJ th-TH "
    "tk-TM tmz-DZ tn-ZA tr-TR tt-RU ug-CN uk-UA ur-IN ur-PK uz-UZ vi-VN wen-DE wo-SN xh-ZA yo-NG "
    "zh-CHS zh-CHT zh-CN zh-HK zh-MO zh-SG zh-TW zu-ZA"
)
"""The locales whose tags ``language_tags`` was captured with, es-UR, no locale, among them."""

SWEEP_LANGUAGES = range(0xA0)  # the low ten bits of a language id
SWEEP_REGIONS = range(0x20)  # the six above them
SWEEP_FORMAT = f"dddd{BAR}mmmm{BAR}ddd{BAR}mmm{BAR}AM/PM"


def tag_names() -> tuple[str, ...]:
    """BCP 47 tags: the locales, their languages alone, and scripts."""
    regions = set(LOCALES.split())
    languages = {name.partition("-")[0] for name in regions}
    scripts = {
        "az-Cyrl-AZ", "az-Latn-AZ", "bs-Cyrl-BA", "bs-Latn-BA", "ca-ES-valencia", "en-001",
        "en-150", "es-419", "ff-Latn-SN", "ha-Latn-NG", "iu-Cans-CA", "iu-Latn-CA", "ku-Arab-IQ",
        "mn-Mong-CN", "pa-Arab-PK", "sd-Arab-PK", "sr-Cyrl-BA", "sr-Cyrl-ME", "sr-Cyrl-RS",
        "sr-Latn-BA", "sr-Latn-ME", "sr-Latn-RS", "tg-Cyrl-TJ", "tzm-Latn-DZ", "uz-Cyrl-UZ",
        "uz-Latn-UZ", "zh-Hans", "zh-Hant", "nb", "nn", "nb-NO", "nn-NO", "xx", "xx-XX", "de-XX",
        "DE-de", "de-de", "de_DE", "german", "deu", "0", "invariant",
    }  # fmt: skip
    return tuple(sorted(regions | languages | scripts))


def language_tags() -> Suite:
    """One date under every language id and tag name: which ones Excel takes, and as what."""
    name = "language_tags"
    ids = [r << 10 | n for r in SWEEP_REGIONS for n in SWEEP_LANGUAGES]
    tags = [f"{i:X}" for i in ids] + ["0407", "00000407", "000407", "407 ", "x407", *tag_names()]
    cases = tuple(
        Case(name, "text:thursday", THURSDAY, f"[$-{tag}]{SWEEP_FORMAT}", text_function=True)
        for tag in tags
    )
    return Suite(name, cases, fast_cap=0)


# tags that ask for another calendar or other digits, beside the same languages' plain ones
CALENDAR_TAGS: tuple[str, ...] = (
    "409", "401", "411", "41E", "404", "412", "804", "429", "439", "40D", "463", "1010409",
    "1070409", "D000409", "2000401", "2010401", "2060401", "2000000", "D00041E", "107041E",
    "D07041E", "1030411", "30411", "1B030411", "80411", "D010439", "4010439", "3010429", "160429",
    "60401", "170401", "B2000401", "1000409", "130000", "30000", "70000", "1000000", "D000000",
    "10409", "90409", "C0409", "8040D", "1008040D", "E0404", "50412", "20411", "1E000804",
    "ja-JP-u-ca-japanese", "ar-SA", "th-TH", "th-TH-u-ca-buddhist", "fa-IR", "ja-JP,80",
    "th-TH,107", "en-US,D00", "en-US,107", "ja-JP-x-gannen", "ar-SA,2010000", "en-001,2060000",
    "he-IL,8",
)  # fmt: skip
CALENDAR_FORMATS: tuple[str, ...] = (
    "yyyy", "yy", "d mmmm yyyy", "dddd", "h:mm AM/PM", "0.00", "gge", "bbbb",
)  # fmt: skip


def language_calendars() -> Suite:
    """What a tag asking for another calendar or other digits gives."""
    name = "language_calendars"
    cases = tuple(
        Case(name, "text:thursday", THURSDAY, f"[$-{tag}]{f}", text_function=True)
        for tag in CALENDAR_TAGS
        for f in CALENDAR_FORMATS
    )
    return Suite(name, cases)


MONTHS_2026 = tuple(
    (f"month {m}", 46027.3 + d)
    for m, d in enumerate((0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334), 1)
)
"""The 5th of each month of 2026, in the morning."""
WEEK_2026 = tuple((f"day {d}", 46026 + d) for d in range(7))
"""Sunday 4 January 2026 to Saturday."""
ENGLISH_SWEEP = "Thursday|March|Thu|Mar|PM"


def swept() -> dict[str, tuple[str, str]]:
    """Each tag of the captured sweep and its text on the Mac and on Windows.

    Without the tags Excel misreads: ``de_DE``, ``german`` and ``wen-DE`` show January in March, and
    in other months characters that are no name.
    """
    folder = ROOT / "tests" / "captures"
    mac, windows = (read_rows(f / "language_tags.tsv.gz")[1] for f in (folder, folder / "windows"))
    return {
        a.format_string[3 : a.format_string.index("]")]: (a.expected_text, b.expected_text)
        for a, b in zip(mac, windows, strict=True)
        if "|January|" not in a.expected_text
    }


def named_tags() -> tuple[str, ...]:
    """The tags the sweep shows in another language than English on either platform."""
    return tuple(t for t, texts in swept().items() if texts != (ENGLISH_SWEEP, ENGLISH_SWEEP))


def distinct_tags() -> tuple[str, ...]:
    """The first tag of each pair of texts the sweep gives, English among them."""
    first: dict[tuple[str, str], str] = {}
    for tag, texts in swept().items():
        first.setdefault(texts, tag)
    return tuple(first.values())


def language_names() -> Suite:
    """Every month's, day's and half day's name under each tag that has its own."""
    name = "language_names"
    cases = []
    for tag in named_tags():
        for f, values in (
            (f"mmmm{BAR}mmm{BAR}mmmmm", MONTHS_2026),
            (f"d mmmm{BAR}mmm", MONTHS_2026),
            (f"dddd{BAR}ddd", WEEK_2026),
            (f"AM/PM{BAR}A/P", (("morning", 46086.25), ("afternoon", 46086.75))),
        ):
            cases += [
                Case(name, f"text:{label}", v, f"[$-{tag}]{f}", text_function=True)
                for label, v in values
            ]
    return Suite(name, tuple(cases), fast_cap=1)


_FORMS: tuple[str, ...] = (
    "mmmm", "d mmmm", "dd mmmm", "mmmm d", "mmmm dd", "d. mmmm yyyy", "yyyy mmmm d", "mmmm yyyy",
    "dddd mmmm", "ddd, mmmm", '"d" mmmm', "d mmm", "mmm d", "mmm yyyy", "d mmmmm", "h mmmm",
    "d h:mm mmmm", "mmmm;@", "d;mmmm",
)  # fmt: skip


def language_forms() -> Suite:
    """A month's name beside other codes, once a language: some take another form by a day."""
    name = "language_forms"
    values = (("march", 46086.3), ("august", 46239.8))
    cases = tuple(
        Case(name, f"text:{label}", v, f"[$-{tag}]{f}", text_function=True)
        for tag in distinct_tags()
        for f in _FORMS
        for label, v in values
    )
    return Suite(name, cases)


def language_cells() -> Suite:
    """The tags in cells instead of ``TEXT``: as many as a workbook takes custom formats."""
    name = "language_cells"
    cases = tuple(
        Case(name, label, v, f"[$-{tag}]dddd, d mmmm{BAR}mmm{BAR}h AM/PM")
        for tag in distinct_tags()[:190]
        for label, v in (("thursday", THURSDAY), ("august", 46239.3))
    )
    return Suite(name, cases, widths=(None, 60))


# --- letters that are no codes, under en-US ---------------------------------------------------

_BEFORE_POINT: tuple[str, ...] = (
    ".mm", ",mm", ".dd", ".yyyy", ".h", ".s", ".ss", ".AM/PM", ".[h]", ".[h]:mm", ".e", ".b", ".g",
    "T.mm", "T,mm", "TT.MM.JJJJ", "TT.MM", "TT,MM", "J.d", '"T".mm', "\\T.mm", "-.mm", "/.mm",
    ":.mm", " .mm", "x.mm", "_x.mm", "*x.mm", "[Red].mm", "[$-409].mm", ".[$-409]mm", "[>1].mm",
    "..mm", ".T.mm", ".Tmm", "T.T", "T.", ".T", ".", ",", "T,", ",T", "T.J.K", "%mm", ".%mm",
    "mm.", "mm,", "mm.T", "mm.TT.J", "mm,T", "h.mm", "h,mm", "[h].mm", "[h],mm", "s.", "s.0",
    "ss.T", "mm.dd.yyyy", "mm..dd", "TT/MM/JJJJ", "TT-MM-JJJJ", "TT MM JJJJ", "TT. MMM JJ",
    "TTTT, TT. MMMM JJJJ", "TTTT TT. MMMM JJJJ", "JJJJ-MM-TT", "JJJJ.MM.TT", "JJJJ,MM", "JJJJ",
    "MM.JJJJ", "MM/JJJJ", "hh:mm:ss,00", "mm:ss,0", "mm:ss.0", "0;.mm", ".mm;0", "0;T.mm",
    "T.mm;0", "0.0;TT.MM", '"."mm', "\\.mm", ".\\mm", '."x"mm', "Standard", "Standart", "[Rot]0",
    "[Schwarz]0", "aa.mm.jjjj", "jj/MM/aaaa", "dd.MM.jjjj", "jj.mm", "gg/mm/aaaa", "DD.MM.JJJJ",
    "DD.MM.RRRR", "kk.pp",
)  # fmt: skip
# a # or ? before a later 0 in the decimals
DECIMAL_HOLES: tuple[str, ...] = (
    "0.#0", "0.##0", "0.#00", "0.?0", "0.??0", "0.#?0", "0.?#0", "0.0#0", "0.0?0", "0.#0#", "0.#0?",
    "0.?0#", "0.#0%", "#.#0", "0.#0E+0", "0.?0E+0", "#.##0,00", "#,##0.##0", '0.#"x"0', "0.#0,",
)  # fmt: skip
_HOLE_VALUES: tuple[tuple[str, object], ...] = (
    ("half", 1234.5), ("tenth", 0.1), ("hundredth", 1.05), ("thousandth", 1.005), ("whole", 12),
    ("zero", 0), ("neg", -0.5), ("full", 1.234567), ("round", 1.9996), ("small", 0.0004),
)  # fmt: skip


def text_letters() -> Suite:
    """``TEXT`` in en-US under other languages' letters, points before a code, and each letter."""
    name = "text_letters"
    formats = [
        *_BEFORE_POINT,
        *(f"{c}{tail}" for c in ascii_letters for tail in ("", ".mm", " mm", ".0")),
        *(f"mm {c}" for c in ascii_letters),
    ]
    values = (("thursday", THURSDAY), ("half", 1234.5), ("neg", -5.5))
    cases = [
        Case(name, f"text:{tag}", v, f, text_function=True)
        for f in dict.fromkeys(formats)
        for tag, v in values
    ]
    cases += [
        Case(name, f"text:{tag}", v, f, text_function=True)
        for f in DECIMAL_HOLES
        for tag, v in _HOLE_VALUES
    ]
    return Suite(name, tuple(cases))


def decimal_holes() -> Suite:
    """A ``#`` or ``?`` before a later ``0`` in the decimals, in cells."""
    name = "decimal_holes"
    cases = tuple(Case(name, tag, v, f) for f in DECIMAL_HOLES for tag, v in _HOLE_VALUES)
    return Suite(name, cases, widths=(None, 6, 9), measure=True)


_CODES: tuple[str, ...] = (
    "a", "aa", "aaa", "aaaa", "aaaaa", "AAA", "AAAA", "aAa", "yyyy aaa", "d aaaa", "aaa d",
    "[$-411]aaa", "[$-411]aaaa", "[$-407]aaaa", "0aaa", "aaa.0", "aaaaaaaa", "s mm", "ss mm",
    "s h mm", "h s mm", "yyyy s mm", "s yyyy mm", "s d mm", "s mm s mm", "[s] mm", "[ss]:mm",
    "mm s", "ss.0 mm", "s mm d", "s mmm", "s mmmm", "s mm mm", "s m", "h mm mm", "%yyyy", "yyyy%",
    "m%", "%h", "%s", "%[h]", "%AM/PM", "%aaa", "/yyyy", "/m", "/h", "/[h]", "/AM/PM", "h/m",
    "x/m", '"/"m', "\\/m", "/", "//", "%", ":.mm", ".:mm", "-:.mm", ":%mm", ":/mm", ":,mm",
    ":TT.MM", "T:.M", ":.", ":", ":0", ":0.0", ".0:", ".mm:", "T-.mm", "0:.mm", ",mm", ",.mm",
    "e.mm", "g.mm", "b.mm", ".g", ".e+", "A.T", "T.J.K", "T.J", ".J.K", "0.T.0", "0.TT", "0.T0",
    ".x", ".x.", "E.J.", "0.J.K.0", "mm/TT", "mm%TT", "General.mm", "General/mm", "@.mm", "@/m",
    "yyyy/TT/%",
)  # fmt: skip


def text_codes() -> Suite:
    """``TEXT`` in en-US: weekday letters, minutes after seconds, and what may precede a code."""
    name = "text_codes"
    values = (("thursday", THURSDAY), ("five-past", FIVE_PAST), ("half", 1234.5), ("neg", -5.5))
    cases = tuple(
        Case(name, f"text:{tag}", v, f, text_function=True) for f in _CODES for tag, v in values
    )
    return Suite(name, cases)


# --- under de-DE ------------------------------------------------------------------------------

GERMAN_FORMATS: tuple[str, ...] = (
    "General", 'General" u."', "( General )", "[Red]General", "General;-General", "0", "0.0",
    "0.00", "0.###", "#.##", "0.??", "#,##0", "#,##0.00", "#,##0.0,", '0.0,,"M"', "0.0%",
    "0.00E+00", "##0.0E+0", "#.#E+0", "# ?/?", "# ??/16", "00000", "0.0.0", "000-00-0000",
    "#\\ ##0.00", '0.0", x. y"', "0\\.0", "0\\,0", "0 , 0", "?,???.??", "?,??0", "#,##0_);(#,##0)",
    "#,##0.00_);[Red](#,##0.00)",
    '_-* #,##0.00\\ "€"_-;\\-* #,##0.00\\ "€"_-;_-* "-"??\\ "€"_-;_-@_-',
    '#,##0.00\\ "€";[Red]\\-#,##0.00\\ "€"', "$#,##0.00", "[$€-407]#,##0.00",
    "#,##0.00\\ [$€-407]", "[$$-409]#,##0.00", "*x0.0", "0.0*-", "_.0.0", "[>1000]#,##0.0;0.00",
    "[<0.5]0.0;0.00", '@" x"', "0.0;-0.0;0;@", "m/d/yyyy", "m/d/yy", "mm/dd/yyyy", "d/m/yyyy h:mm",
    "yyyy/mm/dd", "dd.mm.yyyy", "yyyy-mm-dd", "d\\/m\\/yyyy", 'd"/"m', "m/d;@", "[$-409]m/d/yyyy",
    "[$-407]m/d/yyyy", "d-mmm-yy", "d-mmm", "mmm-yy", "d mmmm yyyy", "dddd, mmmm d, yyyy", "ddd",
    "dddd", "mmm", "mmmm", "mmmmm", "yy", "e", "bbbb", "g", "[$-F800]",
    "[$-F800]dddd, mmmm dd, yyyy", "[$-x-sysdate]", "[$-F400]", "[$-F400]h:mm:ss AM/PM",
    "[$-x-systime]", "[$-409]dddd, mmmm d", "[$-407]dddd, d. mmmm", "[$-de-DE]mmm", "[$-en-US]mmm",
    "[$-809]dd mmm yyyy", "[$-40C]d mmmm", "[$-0]mmmm", "[$-400]mmmm", "[$-800]mmmm", "[$-7F]mmmm",
    "[$-5FF]mmmm", "[$-xx-XX]mmmm", "[$-7]mmmm", "[$-C07]mmm", "[$-9]mmmm AM/PM", "[$€-407]mmmm",
    "[$-407]General", "h:mm", "h:mm:ss", "hh:mm", "h:mm AM/PM", "h:mm A/P", "AM/PM",
    "[$-409]h:mm AM/PM", "[$-407]h:mm AM/PM", "mm:ss.0", "h:mm:ss.000", "s.00", "[s].00",
    "[h]:mm:ss", "[mm]/ss", "h/mm", "m/d h.mm", 'yyyy General', "dd.mm.yyyy;-0.0", "mm.dd,yyyy",
)  # fmt: skip
GERMAN_VALUES: tuple[tuple[str, object], ...] = (
    ("thursday", THURSDAY), ("five-past", FIVE_PAST), ("half", 1234.5), ("big", 1234567.891),
    ("neg", -1234567.891), ("neg-small", -0.5), ("small", 1.23456789e-7), ("huge", 1.5e20),
    ("zero", 0), ("text", "1,5"),
)  # fmt: skip
GERMAN = "de-DE"


def german_formats() -> Suite:
    """Formats in cells under German settings, with columns too narrow for some."""
    name = "german_formats"
    cases = tuple(Case(name, tag, v, f) for f in GERMAN_FORMATS for tag, v in GERMAN_VALUES)
    return Suite(name, cases, widths=(None, 4, 6, 8, 9, 10, 12, 16, 24), region=GERMAN)


def german_autofit() -> Suite:
    """The columns autofit gives numbers and dates under German settings."""
    name = "german_autofit"
    formats = (
        "General", "0.00", "#,##0.00", "?,??0.??", "?,???", "# ?/?", "0.00E+00", "m/d/yyyy",
        "d-mmm-yy", "dddd, mmmm d, yyyy", "[$-F800]", "mm:ss.0", "#,##0.00_);(#,##0.00)", "_.0.0",
        "_,0", 'General" u."',
    )  # fmt: skip
    cases = tuple(Case(name, tag, v, f) for f in formats for tag, v in GERMAN_VALUES)
    return Suite(name, cases, measure=True, region=GERMAN)


_GERMAN_TEXT: tuple[str, ...] = (
    "yyyy", "yy", "yyyy-mm-dd", "m/d/yyyy", "mm/dd/yyyy", "d", "dd", "ddd", "dddd", "m", "mm",
    "mmm", "mmmm", "mmmmm", "M", "MM", "MMM", "MMMM", "MMMMM", "MMMMMM", "DD", "YYYY", "JJJJ",
    "JJJ", "JJ", "J", "jjjj", "jj", "T", "TT", "TTT", "TTTT", "TTTTT", "t", "tttt", "TT.MM.JJJJ",
    "tt.mm.jjjj", "TT.MM.JJ", "JJJJ-MM-TT", "TT/MM/JJJJ", "T. MMMM JJJJ", "TT. MMM JJ",
    "TTTT, TT. MMMM JJJJ", "TTT, T.M.", "MM/JJJJ", "MM.JJJJ", "MM-TT", "Mm", "mM", "MMmm", "h",
    "hh", "H", "HH", "h:mm", "hh:mm", "HH:MM", "hh:MM", "h:M", "MM:ss", "mm:ss", "MM:SS", "ss",
    "s", "S", "SS", "h:mm AM/PM", "h:mm A/P", "AM/PM", "hh:mm:ss", "hh:mm:ss,00", "hh:mm:ss.00",
    "mm:ss,0", "mm:ss.0", "ss,000", "[h]:mm", "[hh]:mm", "[H]:mm", "[m]", "[mm]", "[M]", "[MM]",
    "[s]", "[ss]", "[S]", "[ss],00", "[t]", "[T]", "e", "ee", "E", "b", "bb", "bbbb", "g", "gg",
    "G", "TT.MM.JJJJ hh:mm", "TT.MM.JJJJ HH:MM", "TT.MM.JJJJ hh:mm:ss", "0", "0.00", "0,00",
    "#,##0", "#.##0", "#.##0,00", "#,##0.00", "0,0%", "0.0%", "0,00E+00", "0.00E+00", "##0,0E+0",
    "0,###", "0.###", "0,0.", "0,0..", "0..", '0,0.."M"', "#.##0,0.", "0.0,0", "0,0.0", "0,0,0",
    "?.??0,??", "# ?/?", "# ??/16", "00000", "0;-0;;@", "0,0;(0,0)", "0;[Red]-0", "0;[Rot]-0",
    "[>1000]0,0;0", "[>1000]0.0;0", "[>1234,4]0,0;0", "[>1234.4]0,0;0", "[<0,5]0,0;0",
    "[<0.5]0,0;0", "0,#0", "#.##0,##0", "#.##0 €", "#.##0,00 €", "$#.##0,00", "[$€-407]#.##0,00",
    "[$$-409]#.##0,00", "[$€-407]#,##0.00", '0,0" x. y"', '"T"0', "\\T0", "_x0,0", "*x0,0",
    "General", "Standard", "standard", "STANDARD", "Standart", '"x"Standard', 'Standard" x"',
    "[Red]Standard", "Standard;-Standard", "0;Standard", "@", '@" x"', "[$-F800]",
    "[$-F800]TTTT, MMMM TT, JJJJ", "[$-F800]dddd, mmmm dd, yyyy", "[$-F800]dddd mmmm dd yyyy",
    "[$-x-sysdate]", "[$-F400]", "[$-F400]h:mm:ss AM/PM", "[$-x-systime]", "[$-407]TTTT",
    "[$-407]MMMM", "[$-407]mmmm", "[$-409]TTTT", "[$-409]MMMM", "[$-409]mmmm", "[$-409]dddd",
    "[$-409]JJJJ", "[$-409]yyyy", "[$-409]0,0", "[$-409]0.0", "[$-de-DE]T. MMMM",
    "[$-en-US]T. MMMM", "[$-809]T. MMMM", "[$-40C]T MMMM", "[$-409]h:mm AM/PM", "[$-0]MMMM",
    "[$-400]MMMM", "[$-5FF]MMMM", "[$-7F]MMMM", "[$-xx-XX]MMMM", "[$-411]MMMM", "a", "aaa", "aaaa",
    "TTTT aaaa", "s mm", "ss MM", "", "TT.MM.JJJJ;@", "T,MM", ",MM", ".MM", "T/M", "T\\/M",
    'T"/"M', "T-MMM-JJ", "MMM-JJ",
)  # fmt: skip


def german_text() -> Suite:
    """``TEXT`` under German settings: German, English and mixed codes, and each letter."""
    name = "german_text"
    formats = [*_GERMAN_TEXT, *ascii_letters, *(f"TT {c}" for c in ascii_letters)]
    values = [v for v in GERMAN_VALUES if v[0] not in ("huge", "neg")]
    cases = tuple(
        Case(name, f"text:{tag}", v, f, text_function=True)
        for f in dict.fromkeys(formats)
        for tag, v in values
    )
    return Suite(name, cases, region=GERMAN)


# --- under es-ES and es-MX ---------------------------------------------------------------------

SPAIN, MEXICO = "es-ES", "es-MX"
_SPANISH_TAGS = {"spanish": ("C0A", "\u20ac", SPAIN), "mexican": ("80A", "$", MEXICO)}


def _spanish_formats(name: str) -> tuple[str, ...]:
    """The German formats with the region's own tag and currency for Germany's."""
    lcid, symbol, region = _SPANISH_TAGS[name]
    swaps = (("-407", f"-{lcid}"), ("-de-DE", f"-{region}"), ("\u20ac", symbol), ("dd.mm", "dd/mm"))
    found = []
    for code in GERMAN_FORMATS:
        for old, new in swaps:
            code = code.replace(old, new)
        found.append(code)
    more = ("d-mmm-yyyy", "d mmm", "dddd, d \\de mmmm \\de yyyy", '"("mmm")"', "[$-409]mmm", "aaaa")
    return tuple(dict.fromkeys((*found, *more)))


_SPANISH_TEXT: tuple[str, ...] = (
    "aaaa", "aaa", "aa", "a", "aaaaa", "AAAA", "AA", "A", "yyyy", "yy", "y", "YYYY", "e", "d",
    "dd", "ddd", "dddd", "ddddd", "D", "DD", "DDDD", "m", "mm", "mmm", "mmmm", "mmmmm", "M", "MM",
    "MMMM", "dd/mm/aaaa", "DD/MM/AAAA", "d/m/aa", "dd/mm/yyyy", "m/d/yyyy", "aaaa-mm-dd",
    "yyyy-mm-dd", "dd.mm.aaaa", "dd-mmm-aa", "d mmm aaaa", "mmm-aa", "mm/aaaa",
    'd "de" mmmm "de" aaaa', 'dddd, d "de" mmmm "de" aaaa', "d de mmmm de aaaa", "aaaa/dd/%",
    "aaaa a", "a aaaa", "aaaa.0", "h", "hh", "H", "HH", "h:mm", "hh:mm", "HH:MM", "h:mm:ss",
    "hh:mm:ss", "h:mm AM/PM", "h:mm A/P", "h:mm a. m./p. m.", "h:mm a.m./p.m.", "AM/PM", "am/pm",
    "a/p", "mm:ss", "mm:ss,0", "mm:ss.0", "s", "ss", "S", "ss,00", "ss.00", "[h]:mm",
    "[hh]:mm:ss", "[m]", "[mm]", "[s]", "[ss],00", "[ss].00", "dd/mm/aaaa hh:mm",
    "dd/mm/aaaa h:mm:ss AM/PM", "dd/mm/aaaa;@", "s mm", "mm s", ".mm", "dd,mm", "0", "0,00",
    "0.00", "#,##0", "#.##0", "#.##0,00", "#,##0.00", "# ##0,00", "0,0%", "0.0%", "0,00E+00",
    "0.00E+00", "##0,0E+0", "0,###", "0.###", "0,0.", "0.0,", "0..", "0,,", '0,0.."M"',
    '0.0,,"M"', "0.0,0", "0,0.0", "0,0,0", "?.??0,??", "?,??0.??", "# ?/?", "# ??/16", "00000",
    "0;-0;;@", "0,0;(0,0)", "0;[Red]-0", "0;[Rojo]-0", "[Azul]0", "[Blue]0", "[Color5]0",
    "[Color 5]0", "[>1000]0,0;0", "[>1000]0.0;0", "[>1234,4]0;0,0", "[>1234.4]0;0.0",
    "[<0,5]0,0;0", "[<0.5]0.0;0", "#.##0 \u20ac", "#.##0,00 \u20ac", "$#,##0.00", "$#.##0,00",
    "[$\u20ac-C0A]#.##0,00", "[$$-80A]#,##0.00", "[$$-409]#,##0.00", '0" x, y."', '"d"0', "\\d0",
    "_d0", "*d0", "General", "general", "Est\u00e1ndar", "Estandar", "est\u00e1ndar",
    "EST\u00c1NDAR", "ESTANDAR", "Standard", '"x"Est\u00e1ndar', '"x"Estandar', 'General" x"',
    "[Red]Est\u00e1ndar", "[Red]Estandar", "[Red]General", "0;Est\u00e1ndar", "0;Estandar",
    "0;General", "@", '@" x"', "[$-F800]", "[$-F800]dddd, mmmm dd, yyyy",
    "[$-F800]dddd, mmmm dd, aaaa", "[$-x-sysdate]", "[$-F400]", "[$-F400]h:mm:ss AM/PM",
    "[$-x-systime]", "[$-C0A]dddd", "[$-C0A]mmm", "[$-C0A]aaaa", "[$-80A]ddd", "[$-80A]mmm",
    "[$-80A]aaaa", "[$-40A]mmmm", "[$-A]mmm", "[$-409]mmmm", "[$-409]dddd", "[$-409]aaaa",
    "[$-409]yyyy", "[$-409]0,0", "[$-409]0.0", "[$-es-ES]mmm", "[$-es-MX]mmm", "[$-en-US]mmm",
    "[$-407]mmmm", "[$-0]mmmm", "[$-C0A]h:mm AM/PM", "[$-80A]h:mm AM/PM", "[$-409]h:mm AM/PM", "",
    "x", "TT.MM.JJJJ", "jj/mm/aaaa",
)  # fmt: skip


def _spanish(name: str, kind: str) -> Suite:
    """Formats in cells, autofitted columns or ``TEXT``, in Spain's or Mexico's settings."""
    suite, region = f"{name}_{kind}", _SPANISH_TAGS[name][2]
    if kind == "text":
        values = [v for v in GERMAN_VALUES if v[0] not in ("huge", "neg")]
        codes = [*_SPANISH_TEXT, *ascii_letters, *(f"dd {c}" for c in ascii_letters)]
        cases = tuple(
            Case(suite, f"text:{tag}", v, f, text_function=True)
            for f in dict.fromkeys(codes)
            for tag, v in values
        )
        return Suite(suite, cases, region=region)
    if kind == "autofit":
        formats = (
            "General", "0.00", "#,##0.00", "?,??0.??", "# ?/?", "0.00E+00", "m/d/yyyy", "d-mmm-yy",
            "dddd, mmmm d, yyyy", "[$-F800]", "h:mm AM/PM", "#,##0.00_);(#,##0.00)", "_.0.0",
        )  # fmt: skip
        cases = tuple(Case(suite, tag, v, f) for f in formats for tag, v in GERMAN_VALUES)
        return Suite(suite, cases, measure=True, region=region)
    cases = tuple(
        Case(suite, tag, v, f) for f in _spanish_formats(name) for tag, v in GERMAN_VALUES
    )
    return Suite(suite, cases, widths=(None, 4, 6, 8, 9, 10, 12, 16, 24), region=region)


def narrow_space() -> Suite:
    """The width of the narrow no-break space that some half days hold (``1:30 p.\u202fm.``)."""
    from capture import faces

    faces_and_sizes = (
        ("Calibri", 11), ("Calibri", 14), ("Aptos Narrow", 12), ("Arial", 10), ("Verdana", 10),
        ("Times New Roman", 12), ("Courier New", 10),
    )  # fmt: skip
    texts = ["x" * 2, "x" * 12, "1:30 p.\u202fm."]
    texts += [f"x{space * n}x" for space in (" ", "\u00a0", "\u202f") for n in (1, 5, 10)]
    return faces._suite(
        "narrow_space", "Calibri", 11, {f"{f}|{s}|regular": texts for f, s in faces_and_sizes}
    )


REGIONAL_SUITES = {
    "language_tags": language_tags,
    "language_calendars": language_calendars,
    "language_names": language_names,
    "language_forms": language_forms,
    "language_cells": language_cells,
    "text_letters": text_letters,
    "text_codes": text_codes,
    "decimal_holes": decimal_holes,
    "german_formats": german_formats,
    "german_autofit": german_autofit,
    "german_text": german_text,
    "narrow_space": narrow_space,
    **{
        f"{name}_{kind}": partial(_spanish, name, kind)
        for name in _SPANISH_TAGS
        for kind in ("formats", "autofit", "text")
    },
}
SUITES.update(REGIONAL_SUITES)
