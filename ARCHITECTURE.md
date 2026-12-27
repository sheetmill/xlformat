# Architecture

Companions: `CAPTURING.md` (test data) and `QUIRKS.md` (Excel evidence per quirk). Callers with
error cells: see section 5.

## 1. Scope and principles

`xlformat` turns a value and an Excel number-format string into the text Excel displays.
Pure Python, standard library only, Python 3.11+. Priorities in order: match Excel 16 for Mac,
and Excel for Windows where captured, then speed, then code quality. Excel's behavior is the specification; ECMA-376 section 18.8.31
is a secondary reference and is wrong or silent in places where Excel is definite.

Out of scope: calendars and digits other than en-US's (a language tag shows its language's names
alone, calendar prefixes print nothing), presets for regions other than en-US, de-DE, es-ES and es-MX (`from_system()`, or every field stated, serves the others), Excel's display language
(`WAHR`, `#NV`), fonts without a bundled glyph table in Excel mode
(section 8), conditional formatting, cell styles beyond what the format string itself implies.

## 2. Pipeline

```
format string ──parse──▶ NumberFormat (cached)
                            │  sections: tuple[Section, ...]
value ──normalize──▶ Value  │
        (kind, serial/text)─┴─select section──▶ pieces ──assemble(width, measure)──▶ str | FormattedCell
```

1. **Parse** (`_parser.py`): split into at most four sections on `;` outside quotes and escapes;
   tokenize each section; classify it; compile it into a `Section` dataclass. Parsing is pure,
   raises `FormatError` only when Excel itself has no rendering for the string (section 11), and
   is cached (`functools.lru_cache`, size 1024) keyed on the string alone. Quirks bind at format
   time, not parse time: none of the three quirks affects parsing.
2. **Normalize the value** (`_values.py`): every input becomes `Value(kind, number, text)` where
   `kind` is `NUMBER`, `TEXT`, `BOOL`, `EMPTY`; numbers are `Decimal`. See section 5.
3. **Select the section** (section 4).
4. **Render** (`_number.py`, `_datetime.py`, `_text.py`): the section renderer returns a list of
   pieces: literal text, digit text, and markers (`Fill(char)`, `Pad(char)`).
5. **Assemble** (`_assemble.py`): compute the unconstrained text, then apply the width decision
   (overflow, General reduction, fill, pad) through a measure function (section 8), produce the
   string and, for `format_cell()`, the `FormattedCell` record with color and alignment.

## 3. Format model

Tokens per section, produced by one regex pass:

| token | notes |
|---|---|
| `"..."`, `\x`, and the always-literal characters `$ - + ( ) : space ! ^ & ~ { } < > =` | literals; `\` and `"` are consumed |
| `[Red]` ... `[Color56]` | section color; case-insensitive; `[Color 3]` with a space is accepted and kept as `[Color3]` (`CAPTURING.md` §2 item 9) |
| `[<=100]`, `[<>0]`, `[=1]` | condition, sections 1 and 2 only; a condition in the text section is an error |
| `[$€-x-euro2]`, `[$-409]`, `[$-F800]` | currency symbol (emitted as a literal) and language tag (its names, section 7) |
| `[h]`, `[mm]`, `[ss]` and longer runs | elapsed time; at most one per section, and with it `%`, `AM/PM` and `/` before a digit are a `FormatError`. A code of the same letter right after it is elapsed too (`[h]h` is stored as `[h][h]`) |
| `.0`, `.00`, `.000` after any date or time code in the section | fractions of a second, whatever the codes and literals between (`[s].00`, `yyyy.00`, `s x.00`). More than three zeros, or another placeholder after the point, is a `FormatError`, and so is a point and zeros before any code |
| `General` (case-insensitive), `@` | General placeholder (allowed in numeric and text sections, with literals around it); text placeholder |
| `0 # ?`, `.`, `,`, `%`, `E+ E-`, `/` | numeric codes. Lower-case `e+`/`e-` after digits make Excel refuse the file (`FormatError`, `CAPTURING.md` §2 item 9). A second `.` is a literal inside the decimal digits (`0.0.0` shows `1234.5.7`). `%` between mantissa and `E` is a literal and does not scale (`0%E+0` shows `1%E+3`) |
| `y m d h s e b g`, `AM/PM`, `A/P` runs | date/time codes, case-insensitive except as below, normalized (`yyy`→`yyyy`, `mmmmmm`→`mmmm`, `ddddd`→`dddd`, `sss`→`ss`, `bbb`→`bbbb`). `e` is a four-digit year in en-US (`e+` shows `1903+` for serial 1234); `b` and `bb` are the Buddhist year's last two digits and longer runs all four, the plain year after any `[$...]` tag; `g` is an era name, which is empty in en-US. An upper-case `E` without a sign and digits is a `FormatError`; so is a format whose last character is a lone code `B` (`B`, `bB`, `[Red]B`, `0;B`; `BB` and `B;0` are the year) |
| `b1`, `b2` | calendar prefix, printing nothing, only before every other code in its section and never with digit placeholders (`b1` shows nothing, and `-` for a negative). Any other digit after `b` is a `FormatError` |
| `n`, `N` | a `FormatError` anywhere outside quotes, escapes, `_x` and `*x` |
| `_x`, `*x` | pad (one space, in text output and in a column's fit; autofit alone measures it as `x`, §8) and fill (repeat `x`). Excel accepts two fills in a file and honors the last one (`*-0*-` shows `1235` then dashes); the dialog refuses it |
| anything else | literal |

Classification of a section, in this order: contains a date/time code → **datetime** (numeric
codes are then errors, except the `0` runs of `s.0`, `s.00`, `s.000`); contains `/` between digit
runs → **fraction**; contains `E+`/`E-` after a digit run → **scientific**; contains `0 # ? .` →
**number**; contains `@` → **text**; only `General` and literals → **general**; nothing → **empty**.

Compiled `Section` fields (frozen dataclass): `kind`, `color`, `condition` (op, Decimal),
`locale`, `pieces` (literals and markers), and per kind: integer placeholders with their
inter-digit literals, decimal placeholders, grouping flag, scale (10^-3 per trailing comma),
percent count, exponent placeholders and sign style, fraction numerator/denominator placeholders
or fixed denominator, resolved date fields (`m` already resolved to month or minute, `h` already
knows whether AM/PM is present, fractional-second digit count).

`m` resolution (verified by the Excel captures): scanning left to right, an `m` run
is a minute if an `h` run precedes it since the previous `m` run; otherwise a minute if the next
date/time code is a second; otherwise a month. The general rule is that `m` next to `h` or `s` is
a minute, and a fraction of a second counts as a second there (`m.00` is minutes and hundredths).

Comma rules (which the Excel captures confirm): commas between digit
placeholders before the decimal point turn on grouping; commas immediately after the last digit
placeholder scale by a thousand each; commas before any placeholder, or after a literal, are
literals; commas after the decimal point are dropped.

## 4. Section selection

Given the normalized value and the compiled sections (n = 1..4):

- **Text and booleans** use the text section if there is one (the fourth, or the last section if
  it contains `@`); otherwise the text is displayed as is (General). Booleans render as `TRUE` /
  `FALSE` through that path, so `_(@_)` gives `' TRUE '`.
- **Empty** (`None`) renders as `''`.
- **Numbers**, conditions present (`_render.py: select`; suites `numeric_core`,
  `conditions_rounding`, `lone_zero`, `selection_fallback`): the condition sees the unrounded
  value (`[=0]"zero";0` shows `0` for 0.001). A conditioned first section applies when it holds
  and keeps the sign (`-1` under `[<=9999999]###-####;...` gives `--1`) unless the condition can
  only hold for negatives (`<` with bound ≤ 0, `<=` with bound < 0), which drops it like the
  implicit negative section (`[<0]0.0` shows `1.0` for -1). When it fails: with one section,
  General (sign dropped when the bound is negative; a `General` body shows `#`); with two, an
  unconditioned second section is "everything else" with the sign kept (`[>100]0.00;0` shows
  `-1`) unless the failing range holds only non-positive values (`[>0]0;"neg"` shows `neg`), and
  a conditioned second section applies when it holds or else the value shows a `#` run
  (`[<=0]0;[>1]0` with 0.3); with three, an unconditioned second section is the negative one
  (`[>1]0;0;0.0` shows `2` for -2) and the third takes the rest (`0.3`, `0.0`), while a failing
  conditioned second section sends the value to the third with its sign. An unconditioned first
  section before a conditioned second takes positives only: `0;[>1]0` shows `#` for 0 and
  negatives, `0;[>1]0;0.0` shows `-0.3` and `0.0`. A negative rendered with its sign whose
  magnitude renders as zero is rendered again as the positive magnitude, from section selection
  onward (`[<=0]0` shows `0.001` for -0.001, `[<=0.1]0` shows `0.3` for -0.3, `[<=0.5]0` shows
  `0`; `[<0]0` shows `0` because its sign was already dropped).
- **Numbers**, no conditions: 1 section → all values, with an automatic leading `-` for
  negatives placed before the whole section text (`x( General )` gives `-x( 1234 )`); 2 sections
  → `>= 0` and `< 0`, the negative section renders the absolute value and adds no sign; 3 or 4 →
  `> 0`, `< 0`, `= 0`. The sign test uses the unrounded value: `-0.4` under `0;(0)` gives `(0)`,
  while under the single section `0` it gives `0` (a negative that rounds to zero drops the sign).
- An empty section renders nothing (this is how `0;;` hides negatives), except that an empty first
  section, or an empty section carrying a color or condition, behaves as General.
- Values a datetime section cannot show (negative, or `>= 2958466` after rounding to the displayed
  precision) render as overflow (section 8). A clock section reached as the negative section does
  so too (`0;yy` and `0;h:mm` show `#` for -0.5), while an elapsed one shows the magnitude (`0;[h]`
  shows `12`).

## 5. Value model

Accepted inputs and their normalization:

| input | becomes |
|---|---|
| `bool` (checked first) | `BOOL`; text `TRUE`/`FALSE` |
| `int`, `float`, `Decimal`, objects with `__index__` | `NUMBER`, `Decimal`; floats via exact `Decimal(float)` (NaN and infinities raise `ValueError`) |
| `str` | `TEXT` |
| `None` | `EMPTY` |
| `datetime.datetime`, `date` | `NUMBER`: serial under the selected date system (the Lotus shift applies to 1900-01-01..1900-02-28 so that round-tripping agrees with Excel) |
| `datetime.time` | `NUMBER`: fraction of a day |
| `datetime.timedelta` | `NUMBER`: days as a fraction (for elapsed formats) |
| anything else | `TypeError` |

**Decimal, not float**, is the working type: Excel's display is a decimal process (15
significant digits, half-up rounding at the displayed place) applied to a binary double, and
`Decimal(float)` reproduces the double exactly so the decimal process can be applied faithfully.
`float` arithmetic would round where Excel's decimal process does not. Performance
cost is acceptable (a few microseconds per value) and is measured, not assumed.

Precision rules applied at normalization, each a quirk (section 9):
- `fifteen_digit_precision`: round the magnitude to 15 significant digits (tie rule below).
  Evidence: `0.1234512345123456` under thirty decimals shows `0.123451234512346000...`.
- The tie rule (`CAPTURING.md` §2 items 8, 15 and 16; `QUIRKS.md`): the exact binary value is
  rounded to 15 significant digits with **ties down** (`12345123451234.25` under `0.0` shows
  `….2`, `123451234512345.5` under `0` shows `…345`, `….515625` shows `…346`). Zero failures on
  69,690 numeric captured rows.

**Platform and regional settings.** Every function whose result can differ by platform takes a
keyword-only `platform: str | Platform | None = None`, a name (`"mac"`, `"windows"`) or a frozen
`Platform`, as `csv` takes a dialect's name or a `Dialect`; `None` means `DEFAULT_PLATFORM`,
`"windows"`; `"mac"` selects Excel for Mac. `Platform` holds what is a rule rather than a table: `name` (the Mac measures in
points, Windows in device pixels at `size · dpi / 72`), `dpi` (Windows only),
`default_column_step` and `long_fill`; presets
`Platform.MAC` and `Platform.WINDOWS`, fields overridden with `dataclasses.replace`. A function
raises `LookupError` for a platform it has no captured evidence for: Excel for Windows is
measured at 96 dpi for the width model (Excel mode of `format_value` and `format_cell`, the
column and glyph functions), for `row_metrics` and text placement (`vertical_metrics`) in every
measured family, for `builtin_format` and
`text_function`, for ink (`ink_metrics`) in Calibri, Aptos Narrow and Arial, for rules
(`rule_metrics`) in those and Times New Roman, Arial Narrow, Tahoma, Verdana, Georgia and Courier
New, and for insets
(`text_insets`) in every family it measures widths in. The viewer's regional settings are separate (`RegionalSettings`, presets
`EN_US_MAC` and `EN_US_WINDOWS`, a `regional_settings=` keyword on the functions that format or
resolve built-in formats, objects only): `None` means the platform's en-US preset. The object holds
a region (a BCP 47 tag, `en_US` normalized to it) and the fields the caller states; the others
read `None`, and each call fills them in for its own platform (`resolve(platform)`), from
`_regions.py`, which holds every field per region and platform as data. The presets are resolved
objects. Equality compares the stated fields, so anything kept or compared by settings takes the
resolved object. en-US, de-DE, es-ES and es-MX have presets; another region raises `ValueError` unless every field is
stated, as `RegionalSettings.from_system()` states them. That reads the computer's settings
(`_system.py`: the registry and `GetLocaleInfoEx`, or CoreFoundation through `ctypes`, and no
other process) and writes the system's date and time patterns as format codes; a
letter without one is an error. A field the caller states is neither read nor translated, so stating it
is the way past its error. What Excel keeps for a country and no system states is in
`_countries.py`, generated from the captures (`CAPTURING.md` §2 item 169): the format letters,
`General`'s name, the Mac's negative currency pattern and list separator, and how the ids 15 to 17
join the month's name, which is no field and is looked up by region and platform for every settings
object. A country outside it raises `LookupError`. `_shown.py` turns resolved settings
into what the renderers read (`Shown`: separators, names, the system date and time as tokens), kept by
the resolved object; a call without settings, or with an en-US preset, takes the constant for en-US.
The decimal and thousands separators replace those a section places (a later point of `0.0.0` too, an
escaped one or a comma among literals not); a `/` in a date section shows the short date's separator;
`[$-F800]` and `[$-F400]` render the long date's and the time's codes; `AM/PM` the settings' texts,
but on the Mac `[$-F400]` those of the region's own language tag, English aside.
`TEXT`'s format is read in the region's letters and separators first (`_text_codes.py` writes it in
English): beside a date code the thousands separator is a character, and the minute's letter, where
it is not the month's (`m` and `M` in German), is a minute whatever stands beside it. A language tag
takes its names from `_languages.py`, generated per platform from the captures (`CAPTURING.md` §2 item
166), under every setting, the region's own tag too; one Excel does not know shows the viewer's.
In ten locales Excel for Windows has half days of its own, which `resolve("windows")` puts in place of
any stated (`CAPTURING.md` §2 item 174).
Results stay in sheet points on every platform. Neither setting changes parsing:
both bind at call time, as `quirks` does.

**Error values.** `#N/A`, `#DIV/0!` and the other error values are inputs as
`ExcelError` (section 11). Excel displays them regardless of number format, and openpyxl exposes
them as strings with `cell.data_type == 'e'`, so a reader passes `ExcelError(cell.value)`. A plain
string such as `'#N/A'` passed in is text.

**No subnormal numbers.** Excel has none: a magnitude below the smallest normal double,
2.2250738585072014e-308, is exact zero under every format and takes the zero section with no
sign (suite `subnormal`, `CAPTURING.md` §2 item 34). This is matched unconditionally, not a quirk.

Fraction formats work from the exact double, not the 15-digit value, and run the denominator
search and the fixed-denominator rounding in double arithmetic, which is what reproduces Excel.

## 6. Numbers

- **Rounding**: `Decimal.quantize` with `ROUND_HALF_UP` at the number of decimal placeholders
  after percent and comma scaling.
- **Digit placement**: from the quantized digit tuple, right to left for the integer part (`0`
  pads with zeros, `?` with spaces, `#` with nothing; grouping inserts `,` every three digits
  when on; inter-digit literals are emitted where they sit), left to right for the decimal part
  (trailing `#` positions beyond the value's digits are omitted, `?` become spaces).
- **General**: integer values print as integers; otherwise up to 11 characters (10 significant
  digits plus the point), trailing zeros stripped; at or above `99,999,999,999.5` or below
  `0.0001` (with more than nine decimals needed) switch to `d.dddddE+ee` with up to five
  mantissa decimals and an exponent of at least two digits. From an exponent magnitude of 99, read
  before the mantissa rounds, the mantissa has up to four decimals (`1.23457E+98`, `1.2346E+99`,
  `1.2346E-300`; `9.99995E+98`, but `9.99995e-99` shows `1E-98`). These thresholds come from the
  Excel captures (`width_general`, `general_exponent_sweep`; `CAPTURING.md` §2 items 11 and 34); the
  width-dependent form is in section 8.
- **Scientific**: with `n` integer placeholders the mantissa has `(exponent mod n) + 1` integer
  digits (so `##0.0E+0` is engineering notation); zero renders every integer placeholder as `0`
  (`000.0E+0`, but `#.#E+#` shows `0.E+0`); the exponent is padded to its placeholder count,
  shows at least one digit, and is signed per `E+`/`E-`; `%` is a literal and does not scale.
  1,770 rows of 2023 and the 960-row `scientific` suite pass.
- **Fraction**: whole part (optional) from the integer digits, numerator and denominator digit
  counts from the placeholders, fixed denominator when digits follow `/`. Fractions work from
  the exact double; the
  fixed-denominator numerator is Excel's nudged half-up in double arithmetic: with `f` the
  fraction part, `f' = fl(f · (1 + 2⁻⁵²))`, `t = fl(f' · D)`, numerator `floor(t)` plus one when
  `t − floor(t) ≥ 0.5` (`CAPTURING.md` §2 item 22). Free denominators use a continued-fraction search bounded by
  `10^digits - 1` with the epsilon from ExcelNumberFormat, which the Excel captures confirm for the
  2023 cases; `fraction_denominators` off uses `Fraction.limit_denominator`. Zero fraction: `?`
  numerators show spaces (the bar too), `#` show nothing, `0` show `0/1`; a whole value of zero
  shows `0` even under `#`; a numerator above 32767 with a fixed denominator (`3276.7` under
  `?/10` shows its fraction and `3276.8` shows a `#` run), or from 2147483647 with a free one,
  shows a `#` run (`fraction_percent`); `%` scales, and scaling past the largest double leaves
  zero (`?/?%` with 1.7976931348623157e308 shows `0/1%`). A whole part prints digits past 15 as
  zeros. A decimal point before the bar is a `FormatError` (Excel refuses the file). All 5,310 rows of 2023 pass.

**Fixed-denominator numerator** (`fraction_ties`, `fraction_threshold`,
`fraction_random`; `CAPTURING.md` §2 item 22). The nudge by one relative epsilon on the
fraction part, before the product, fits all 38,904 fixed-denominator rows with no known
deviation. `strict` rounds the exact product half-up, the closest fraction.

## 7. Dates and times

In `_datetime.py`; every rule below is pinned by the 2023 suites
(35,990 date/time rows), `datetime` (3,630 rows) and `date1904` (336 rows).

**Excel's clock arithmetic, operation for operation** (`CAPTURING.md` §2 item 15; fitted to the
formula-written rows, zero misses on 41,266 date and time rows). The serial `x` is the double
Excel stores, not the 15-digit display value (`29.5` seconds shows `30`, and 23:59:59.5 on the
last day overflows). With `scale` = 1, 10, 100 or 1000 for the finest displayed unit (a second,
or a tenth, hundredth or thousandth; never coarser):

```
d = x + (0.5 / scale) / 86400          bias of half the displayed unit, in days
day = floor(d);        h = (d - day) * 24
hour = floor(h);       m = (h - hour) * 60
minute = floor(m);     s = (m - minute) * 60
second = floor(s);     fraction = floor((s - second) * scale)
elapsed [h], [m], [s] = floor((x / (1/86400) + 0.5 / scale) / unit)
```

An elapsed count prints digits past 15 as zeros (`[h]` with 1e100 is `24` and 100 zeros). A total
past the largest double is 0, judged per unit: 1e304 under `[s]` is `0`, while under `[h]` it is
2.4e305 and overflows to a `#` run (suite `huge_values`, `CAPTURING.md` §2 item 36).

Every field is truncated, so the bias rounds half-up and the carry propagates into the day:
23:59:59.999 under `h:mm` is `0:00` the next day, under `ss.000` it is `59.999`. The
floating-point noise of the peel is Excel's: a `General` token inside a date section shows `s`
before truncation (`0.5` for a whole day, `0.499999803` for serial 44927), which is how the
order of operations was pinned (nine digits per row over 66 serials). The clock and elapsed
paths differ in the last bit and Excel shows it: 59.5 seconds under `[mm]:ss` is `01:59`, and
44927 + 59.5 s shows `64694881:59`. The 59.5-second rows separate `x / (1/86400)` from
`x * 86400` (59.5 against 59.49999999999999); the day-44927 rows separate the bias in days from a
bias in seconds.

- **1900 system** (default): day `d >= 61` → civil date `1899-12-30 + d`; `1 <= d <= 59` →
  `1899-12-31 + d`; `d == 60` → February 29, 1900; `d == 0` → "January 0, 1900". The weekday is
  `(d + 6) mod 7` with Sunday = 0 (serial 1 is a Sunday; it was a Monday). With `leap_year_1900`
  off the mapping is `1899-12-30 + d` for all `d` (LibreOffice's model) and weekdays are true.
- **1904 system**: day `d` → `1904-01-01 + d`; weekday `(d + 5) mod 7`; no leap quirk. A
  negative value renders as `-` followed by the rendering of its magnitude (`-1` under
  `m/d/yyyy` is `-1/2/1904`, `-0.5` under `h:mm` is `-12:00`).
- **Negatives in 1900**: a section made only of elapsed codes shows `-` and the magnitude
  (`[h]` with -1 is `-24`) and has no upper limit; any other section, one with a fraction of a
  second included (`[s].00`), shows the `#` run, decided on the raw sign (-1e-9 is `#`, not
  January 0).
- **Limits**: a clock section whose rounded value reaches day 2958466 (year 10000) shows `#`;
  under 1904 the limit is 1462 days lower. 23:59:59.5 on 9999-12-31 overflows under `ss` and
  shows `59.5` under `ss.0`.
- Civil conversion is integer arithmetic (days-from-civil and back, proleptic Gregorian), not
  `datetime`, so year 0 to 9999 and the two synthetic 1900 dates need no special objects.
- `h` shows 1..12 when the section contains `AM/PM` or `A/P`. `AM/PM` always renders upper-case
  whatever its spelling; `A/P` keeps the token's case (`a/p` gives `a`/`p`).
- `e` is a four-digit year code. `[$-x-sysdate]` and `[$-F800]` render `dddd, mmmm d, yyyy`
  (the system long date in en-US; Excel's canned string says `dd`, the display says `d`);
  `[$-x-systime]` and `[$-F400]` render `h:mm:ss AM/PM`; a bare tag is the whole format.
- `General` inside a date section shows Excel's biased seconds before truncation (`s` above):
  a whole day shows `0.5`, 23:59:59.999 shows `0.499`, serial 365 shows `0.499999999`. The
  noise is reproduced because the arithmetic is. At a width it reduces like a General among
  literals (`General yyyy` with 45000.75 shows `0 2023` at width 6 and `0.5 2023` at 12).
- Names are English; month and weekday names, `mmmmm` (initial) and `ddd` (three letters).

## 8. Width model

Two ways a caller limits width, one mechanism underneath.

**Character mode**: `width: int`, a literal character count. Exact for
monospace and terminal output. It is not an approximation of Excel; it is its own contract.
One place in Excel writes it: a chart's value axis writes General as character mode at width 9,
on vertical and horizontal axes alike, its format its own or linked to its source, its scale
automatic or fixed, on both platforms (CAPTURING.md section 2 items 162 and 163, suites
`chart_general`, `chart_factors` and their Windows counterparts: 3,224 labels each, every one).

**Excel mode**: the caller passes an Excel column width, the number from the Column
Width dialog (8.43 in a new Windows sheet; a column a file leaves without a width is
`baseColWidth` units, 8 for openpyxl files), and gets what Excel displays: the same overflow decision,
the same count of `#`, the same General digit reduction, the same `*` fill count. Excel decides
by glyph widths, not characters: "Tuesday, January 4, 2000" and "Sunday, December 3, 2000"
are both 24 characters, yet at column width 21.17 only the second shows `####` (verified by
hand).
Excel mode therefore needs per-glyph advance tables. Expected outputs come from Excel for Mac and
from Excel for Windows (16.0.20527.20196, Microsoft 365, en-US, 96 dpi); the two renderers hint
advances differently, so each platform has its own tables and a borderline fit is matched for the
platform asked for.

**Glyph advances** on the Mac are per face, not per size (`_faces_mac.py`, generated by
`capture/face_fit.py` from the `faces_*` captures; `CAPTURING.md` §2 item 82). A face is its units
per em E and, for each of 218 characters (space, printable ASCII and the cp1252 code page's others),
an advance u in units of 1/E em; at size S a glyph's advance is `u · S / E` rounded half up to whole
points (digits are 6 points at both 11 and 12 in Calibri, 1038/2048 em, because 5.58 and 6.08 both
round to 6). Every u is recovered from Excel for Mac's own autofit widths, not read from a font
file: at 383, 397 and 409 points a run of a glyph between two `é` makes Excel sum the text
unrounded, each width pins `u / E` to a fraction of a font unit, and the three sizes together leave
one multiple of `1/E` (one E per face: 2048, 1024 for Consolas and Lucida Console, 1000 for
Haettenschweiler). 27 families are measured, each in regular, bold, italic and bold italic (a style
Excel synthesizes is captured as itself), at every size (captured to 192 points and, by autofit, at
383, 397 and 409; between 193 and 382 points the same rule, its fit and `#` decisions captured to
318); a half size is measured as the whole size it rounds to,
half up (`faces_phalf`). Calibri is what openpyxl writes as the workbook default (Calibri 11; Excel
for Mac's own default is Aptos Narrow 12 under Microsoft 365 and was Calibri 12 under Office 2021);
the others are the faces workbooks use most and Office's later defaults. Names Excel for Mac has no
face for are measured in two layers (`CAPTURING.md` §2 item 97; `_substitutes.py`, written by
`capture/substitutes.py` from the captures). First a table of the names Excel resolves by name:
on the Mac Helv as Helvetica and Arial MT as Arial, in every style (`font_substitutes()`), and
Geneva, which macOS has, as itself; MS Sans Serif there by its style, as Times New Roman or, in
bold and italic, Helvetica (item 141). `_measure.drawn_face` is the one place a name is looked
up, and every function taking `font=` goes through it: widths, rows, placement, lines and insets
know the same names, and a face without figures of a kind raises `LookupError` naming the face. Then
the rule Excel follows for any other name, which only `fallback_font` applies, so that a
caller chooses it: on the Mac by the style, whatever the family class or charset (Times New
Roman regular, Helvetica bold, italic as no measured face); on Windows by the family class the
file records, `Font.family` (1 Times New Roman, 3 Courier New, 0, 2, 4 and 5 Arial). On Windows the
table holds Helv, drawn as MS Sans Serif, a face Excel draws for both names and the package
measures in its regular style (item 98). A name in neither layer raises `LookupError` in every
function, `fallback_font` included where the rule gives no measured face. Segoe UI autofits as
none of the families, and its widths are not proportional to the size, so it raises. Digit runs are rounded per
glyph up to 192 points (`faces_p<size>`). At large sizes autofit sums an ASCII text in the
workbook's Normal font unrounded and rounds a cell font's glyphs at every size (`CAPTURING.md` §2
item 95): Calibri as the Normal font from 286 points (`faces_s<size>`), every other proportional
face at 383, 397 and 409 (`faces_r<size>`; from 321 to 382 points not captured, where the package
rounds), the monospaced faces (Consolas, Courier, Courier New, Lucida Console) never; four italic
faces' overhang rules are fitted to those three sizes as well. Fit and `#` decisions round each
glyph at large sizes too (runs of digits and commas in Calibri and Arial at 194 to 318 points,
`fit_large_*`, item 88, Calibri's 287 to 318 included). Below 6 points autofit measures every face
as Times New Roman in the cell's style (item 96: six faces from 1 to 6 points, and the digit runs
of all 27 at 1 to 5), and `autofit_width` does too; a cell's text is fitted so as well (item 142).
Excel for Windows measures 26 of the
Mac's families (all but Helvetica, which its machine lacks; Courier in its regular style only) and
MS Sans Serif (regular only), 27 families in all, in
whole device pixels per ppem, with tables of its own (**Excel for Windows** below). Installed fonts
are not read.

**The seam**: internally both modes are "a measure function plus a width in its units": `len`
for character mode, a glyph-advance sum for Excel mode. The same seam is exposed for callers
with special needs (a measure callable plus a width). The pipeline is built around it from the
start so that character mode and Excel mode share every line except the measure. The public
spelling is in section 11: `width` for character mode, `column_width` and `font` for Excel mode.

What the width logic does, and why a caller cannot do it afterwards from the plain string:
- `*x` repeats `x` so the text measures exactly the width (never negative); the last `*`
  in a section is honored (`*-0*-` shows `1235` then dashes).
- Numbers and dates whose text measures wider than the width become a run of `#` that fills the
  width (as many as fit: none in a column too narrow for one except under General, at most 255);
  text never overflows (clipping or spilling is the renderer's job). The caller cannot
  apply this rule from outside because it depends on the value kind and on the section, not on
  the string.
- General reduces before it overflows: it drops decimals (rounding) to fit, then tries
  scientific with fewer mantissa digits, then `#`. The exact order comes from the
  `width_general` capture suite.
- `_x` is one space in both modes: Excel's fit, `#` run and fill count measure a pad as a space
  whatever `x` is, `_W` and `_M` included (`padding`, `padding_aptos_narrow`, `CAPTURING.md` §2
  item 108). Autofit alone measures it as `x` (§10, `FormattedCell.autofit_text`). A `?` without a
  digit is the same: a space shown, a `0` under autofit (item 128).

`width=None` is the unconstrained rendering: `*x` emits nothing, `_x` emits one space, General
uses the 11-character rule, and a value a datetime section cannot show gives 255 `#`. That is
Excel's clipboard text; `Range.Text` gives as many `#` as the column holds (30 at width 30), and
255 is the widest column Excel allows, so the two agree at the limit (`CAPTURING.md` §2 items 1
and 2). sheetmosaic always passes a width, so the 255 case is for callers without a layout. Angled
text is also the width-less rendering: Excel turns the text with its `_x` padding, no fill and no
`#` run, whatever the column, at every angle captured (15, 30, 45, 60, 75 and 90 degrees, -45 and
-90; `angled_formats.layout.tsv`, `CAPTURING.md` §2 item 56).

Observed in the `width_general` capture (`CAPTURING.md` §2 item 11): General drops decimals one at
a time, rounding, until the text fits (`999.9999999` becomes `1000` as soon as one decimal goes);
when the integer part does not fit it switches to scientific with as many mantissa decimals as
fit, down to `1E+07`; below that, `#`. Values below one reduce to `0` rather than overflow.
An exponent magnitude of 99 or more is charged three digits while reducing, including 99 itself,
which prints two (`1.23E-99` is eight characters, yet `1.2E-99` shows at 8.67 units).
Booleans overflow like numbers; text never does. Fill and overflow counts in Excel are
glyph-measured (35 dashes and 53 spaces at width 30), so character mode and Excel mode differ
on them by design.

Consequences for the captures: the character-mode suite uses digit-only output (digits are tabular in
Excel's default fonts, so character and pixel agree); the Excel-mode suite uses everything,
including dates with month and day names. Both are captured with `string value` at set column
widths, and `autofit` followed by reading `column width` back gives Excel's own measurement of
a text, which is the data a glyph table is built or verified from.

**Character mode** (`_measure.py`, `_assemble.py`, `general_text_fitting`
in `_number.py`; suites `width_general`, `width_fill`, `numeric_core_width`; `CAPTURING.md` §2 item
23). `width: int` is a count of characters, `measure` is `len`. The `#` run is `width` characters
long by contract; Excel's count is glyph-measured (six at width 5 in Calibri 11), so in character
mode at a width the capture test treats any two `#` runs as equal (4,907 of 5,396 such rows
differ in count); width-less rows and every Excel-mode row are compared exactly. Rows where Excel fitted a text longer than the width
(commas, points, spaces and minus signs are narrower than digits: `1,000.0` fits width 6,
`-12345678` fits 8.43) or overflowed a text no longer than it (`%` is wider: `10000%` overflows
width 6) are glyph slack and glyph tightness; character mode cannot reproduce them and the test
skips them (2,224 of the 32,832 `numeric_core_width` rows, 11 of `width_fill`, 16 of
`width_general`); Excel mode reproduces them. Rows at fractional widths
(8.43) have no character-mode meaning and are skipped. Two refinements of the rules above came
from the suites: text does overflow to `#` when its section carries a `*` fill (`@*-` with
`Hello World` at width 6), and a negative whose `General` reduces to zero at the width drops its
sign when the section has literals (`General"x"` shows `0x`) but keeps it when the section is a
bare `General` (`-0.05` at width 3 shows `-0`). `FormattedCell.fill` reports the position in
`text`. Section 13 gives the timings.

**Excel mode** (`_measure.py`, the `_faces_mac.py` and `_faces_windows.py`/`.bin` tables; suites
`measure11`, `measure12` and the width suites; `CAPTURING.md` §2 items 24 and 25). Excel for Mac
works in whole points. A column of `w` units is `round(MDW · w + P)` points, MDW being the maximum digit width of
the Normal font: 5 points at 9 and 10, 6 at 11 and 12 (so 8.43 snaps to 8.5 units, 56 points at
Calibri 11), 7 at 14, 8 at 16, 9 at 18, 10 at 20, 12 at 24, in Calibri and Aptos Narrow alike;
Arial's digit is 5, 6, 6, 7, 8, 9, 10, 11 and 13 from 9 to 24. `P` is the padding,
`column_padding(MDW) = 2 · ceil(MDW / 4) + 1`: 5 points for a digit width up to 8, 7 for 9 to 12,
9 for 13 (`column_file18` to `24`, `column_file_arial24`; `CAPTURING.md` §2 items 48 and 55). Text has those points less the
padding: `MDW · w`. A text
measures the sum of its whole glyph advances in points at the cell's size, each `u · S / E`
rounded half up (**Glyph advances** above). A line feed and a tab measure as a space on the
Mac and, on Windows, as the face's box for a character it lacks (`_line_feeds_windows.py`); a
carriage return as the same in most faces and as nothing in Aptos, Calibri and Consolas
(`line_breaks`, `line_feed_faces`, `carriage_return_faces`; item 129);
a glyph beyond the cp1252 characters measures as the widest digit, except the narrow no-break space
(U+202F), which has a width of its own (items 175 and 177). Fit, `#` and fill decisions
round every glyph, a non-ASCII one too (`numeric_core_width_arial10`: `€ 99.00 ` does not fit 6
units). Autofit measures differently, and only the faces captures depend on it: a text holding
any non-ASCII glyph sums every glyph unrounded, one at a time in double precision, and rounds
the total half up; the width is that
plus the padding `2·ceil(d/4) + 3`, d the cell face's widest digit, plus twice the italic
overhang, plus a bonus of `max(0, floor(W / D / 5) - 2)` points, W the text's width and one
overhang, D the Normal font's digit (the check captures: 56,896 of 56,896 rows; the padding
and switch captures reach 55 widths, a bonus of 9). `autofit_width()` gives this width, and with
`drop_down=True` the width of a cell drawing a drop-down button (an AutoFilter header, a table's
header, a pivot table's label cells): the button's 16 pixels on Windows and 15 points on the Mac
added (items 115 and 120; a table's header is measured bold, as its style draws it).
`general_number=True` is a number under plain `General`: each digit and the point as the widest
digit, an exponent's minus as a plus (item 124).
The bonus is
the tenth the earlier per-size tables carried on wide glyphs (`W` was 10.1 at Calibri 11 because
ten measure 101); fit and fill use whole points, and ten `W` and a digit fit a budget
of 106 (`advance_tenths11`, `advance_tenths12`; `CAPTURING.md` §2 item 41). The
space (2, 2, 2, 3, 3, 4, 4, 5, 5 points from 9 to 24) comes from the `space_fill` suites, rendered through
the package with every candidate advance (`CAPTURING.md` §2 item 26); `_x` pads and `?` blanks
measure as spaces. A `#` run holds `floor(budget / 5)` characters at 11 points (six at width 5),
a `*` fill `floor((budget − text) / advance)` repeats (35 dashes at width 30 in Calibri 12). Fits
are `measure ≤ budget`: `1,000.0` (36 points) fits width 6 and `10000%` (38) does not. `General`
reduces by characters, not points: one unit per character, a leading minus costing its own
advance in digits (3 / 6 at Calibri 11, 4 / 7 at 14), against the column width in units
(`-12345678` fits 8.5, `-1234.6` does not fit 6, `-2E-07` needs 6); among literals the General
token gets the units less the literals' and the sign's advances in digit units (`( 1234 )` shows
at width 6, `( 0.125 )` becomes `( 0.13 )`, `3.14 units` shows at 8.17). When no reduced form fits
by characters, the shorter of the rounded integer and the one-digit scientific form shows if its
glyphs fit the column, else the `#` run: `1E+06` at 4.67 units (28 points of 28), `-1E+05x` at
width 6. On a tie the format `General` keeps the integer (`12345` at 4.67 is `#####`) and a
General section takes the scientific form (`( 1E+04 )` at 6.33, also under `General;-General`).
With less than one character left among literals or beside a sign, a value shows `0` from 0.0001 to
under 0.5 and from 1 to under 10,000 with a leading digit under 5 (`( 0 )` for -1.5 at 2.67 units),
and otherwise nothing fits (-5 and -0.5 are `#` there; `general_sign_narrow`). Among literals a General that reduced to
zero drops the sign and a `-` literal just before it (`0x`, and `0` under `General;-General`);
bare General keeps `-0`. Every General text also passes the glyph test (`0 units` at width 1 is
`#`; `1E+06` in Arial 10 at 5 units is 31 points against 30 and shows `#####`, since Arial's `E` and
`+` are wider than its digit, `column_file_arial10`), except the one character the General format
keeps with less than one left. At whole widths these rules agree with the character count alone, which is why the suites
at whole widths did not show them (`general_points<size>`, `general_literals_points`; `CAPTURING.md` §2 item
27). Text overflows only through a
section whose `*` fill follows it (`@*-` shows `#`, `*-@` shows the text). Every width row of
every suite passes in Excel mode, the 2,251 glyph-slack rows included; character mode is
unchanged (timings in section 13). `width_general14` passes
at Calibri 14 with no change to the model.

**The column model** (`_measure.column_points`, `file_points`, `file_column_metrics`; suites
`column_file<size>`, `column_default_*`, `column_narrow11`, `column_narrow14`, `limits`;
`CAPTURING.md` §2 item 28). A file's `<col width>` of `w` is
`trunc((256 · w' + trunc(128 / MDW)) / 256 · MDW)` points with `w' = trunc(256 · w) / 256`: the
pixel formula of ECMA-376 Part 1 §18.3.1.13 with MDW in points, exact for all 137 widths of each
`column_file` suite at every one of the nine measured sizes, and for widths on either side of a
1/256 step (`column_boundary11`, `16`, `24`). A column without `<col>` is `defaultColWidth` as a file width when the
sheet has one, else `baseColWidth · MDW + P` points (53 at Calibri 11, 8.0 in the dialog). The
dialog shows `(points − P) / MDW`, below one unit `points / (MDW + P)`, to two decimals half up;
`ColumnMetrics.width` is that number exact, so it round-trips through `column_width`. Below one
unit a dialog width is `round(w · (MDW + P))` points. A `#` run holds as many `#` as fit, none in a
column too narrow for one (the cell shows nothing) except under the plain General format, which
shows one `#` and keeps a one-character result (`1` in a 1-point column), while a number through
`@`, `[Red]General` or `General;General` shows nothing there (`general_text_narrow`); at most 255. A number or text
whose displayed text with its `*` fill would exceed 255 characters shows a `#` run, and a number
whose text exceeds 255 characters is 255 `#` without a width as well (`1E+300` under `0`).
`ColumnMetrics` also carries the text insets of the Normal font, from the cell's boundaries: on
the left the gridline (one screen unit) and `ceil(digit_width / 4)` screen units of clear space,
on the right the clear space, so that the two make the column padding. `text_insets(font, *,
normal_font, zoom, platform)` gives a cell font's: the same rule with the widest digit of the
cell's font at its screen size (the Mac's rounded screen size, Windows' ppem), whatever the Normal
font, with or without an accounting underline (`CAPTURING.md` §2 item 81, both platforms, every
row; on the Mac every measured face from 1 to 72 points, item 83). Right-aligned italic
text ends further in by the face's italic overhang at the screen size, while an accounting line
still runs to the clear space (items 83 and 84, on the Mac: Verdana, Calibri, Aptos Narrow and
Arial italic, every row but two at a screen size whose overhang is not measured; item 136, on
Windows: six faces, every row, the overhang past ppem 32 from a line fitted to each face; item
140: Courier and MS Sans Serif in the bold and italic Windows draws for them). Calibri 11 gives 3
and 2
points on the Mac, as Excel's print layout does (`capture/alignment.py`).

**Merged cells** (suites `merged11`, `merged14`; `CAPTURING.md` §2 item 40). A cell merged across
columns formats exactly as one column of the sum of their points, with a single padding `P`: its
budget is that sum less `P`, not less `P` per column, and a hidden column counts as 0.
`column_metrics_from_points` gives that column.

**Excel for Windows** (`_faces_windows.py` and `_faces_windows.bin`; the `tests/captures/windows/` suites, `CAPTURING.md` §2
items 65 to 72 and 85, from Excel 16.0.20527.20196, Microsoft 365, en-US, at 96 dpi). A Windows
suite is made by a capture job: `capture/job.py` writes a manifest of every operation and the
workbooks it opens, a program on a Windows machine runs it in Excel, and `capture/job.py` turns the
result into suite files; the manifest is committed beside them as `<group>.job.json` and
`tests/test_windows_captures.py` requires that writing the job again gives the same bytes. The same
model in device pixels: a size draws at ppem `size · dpi / 72`, a half pixel rounded up (8 and 8.5
points both at 11), and every glyph, non-ASCII ones too, advances a whole number of pixels hinted at
that ppem (Calibri 11 has a digit of 7 pixels at 96 dpi). 27 families are measured: the 25 the
machine has, of the Mac's 27, in four styles, and Courier, which it draws from a face it has no
TrueType file for (one advance for every glyph at a ppem, 8 pixels at 10 points), and MS Sans
Serif, the face it draws for that name and Helv (item 98), in their regular style only (Courier's
synthesized bold and italic take paddings the rule does not give, item 93; MS Sans Serif's bold
advances are not whole pixels and its italics take such paddings, item 98); every
ppem from 11 to 32 (the `faces_windows` groups, `facesw_<face>_<size>`; written by
`capture/face_fit_windows.py`). Below ppem 11 (under 8 points) Excel measures every family alike, in
one set of whole-pixel
advances a ppem (`_small_windows.py`, item 144): bold a pixel wider a glyph with an overhang of one
pixel, italic an overhang of 1 to 5. Above ppem 32 a glyph's advance is the Mac's units at the ppem,
rounded to a
64th of a pixel and then half up (item 132: 96% of the advances captured to 200 points, the rest
hinted, most by a pixel). `_wide_windows.py` holds that rest at Excel's font sizes from 26 to 72 points
(item 171); between them the rule is an estimate, and `measured_fonts` lists the sizes that are not estimates. A style a family has no file for
(Arial Black, Impact or Haettenschweiler bold, for example) is the one Windows synthesizes, measured
as drawn. In the first four families the advances differ from the face's units scaled to the ppem
and rounded where the hinting moves them: at most 3.3% of a style's advances in Aptos Narrow and
Calibri, 14% in Arial and 23% in Times New Roman regular (98 of its 218 glyphs at ppem 29). Autofit
adds a pixel once a text's advances and overhang reach 12 widths of the Normal font's widest digit
and one more every 4 widths, `max(0, floor(W / D / 4) - 2)` (on the Mac from 15, every 5;
`autofit_windows`, 13 Normal fonts to 45 widths, `CAPTURING.md` §2 item 90). The earlier per-size Windows suites (`measure*`, `space_fill*`, 108 faces at 9 to
24 points) agree with every advance and overhang (`tests/test_glyph_tables.py`); the column is
`round(MDW · w + P)` pixels with `P = 2 · ceil(MDW / 4) + 1`, a half rounding up as on the Mac
(`column_half_points_*`, `CAPTURING.md` §2 item 67), the budget, `#` runs, fills and a cell font's
extra padding as on the Mac. Two rules differ (`Platform` fields; the `rules` group, `CAPTURING.md`
§2 item 66): a column without a width is `baseColWidth · MDW + P` rounded up to a multiple of 8
pixels (`default_column_step`), and a fill that would pass 255 characters stops at 255
(`long_fill="cap"`) where the Mac shows a `#` run. A row on Windows is `max(lines · H − D) + max D`
pixels over its cells, the Normal font a one-line cell among them, with a height H and a descent D
per face and style (`_rows_windows.py`, fitted by `capture/windows_rows.py` to every one of the
34,992 rows of the Windows row capture, `CAPTURING.md` §2 item 69); wrapped lines are H apart. The
internals count in the platform's device units (`Platform.scale`, 1 on the Mac, `dpi / 72` on
Windows); every public result is in points.

**Cell font and Normal font** (`_render.resolve_width`; suites `cell_font`, `general_cell_font`,
`cell_font_numeric`, `general_zero_sign`; `CAPTURING.md` §2 item 29). The column comes from the
workbook's Normal font (`normal_font`, default `font`): its digit width sets the unit and the
budget. The text is measured in the cell's font (`font`): fit, `#` count and fill count. General
counts characters against the budget in the cell font's digits, a leading minus by the cell font's
own advance. Measuring everything in either one font fails 111 to 172 rows per size; the split
matches every row. The padding too is the cell font's own, `2·ceil(MDW/4)+1` of its digit: a cell
with a larger digit than the Normal font's loses the difference from its budget (a digit of 9
points or more in a Calibri 11 column) and one with a smaller digit gains it (a Calibri 8 cell
there, a Calibri 11 cell under an Arial 12 Normal font on Windows), General in the cell font's
digits, beside an italic overhang (suites `cell_font_large`, `cell_font_small`,
`cell_font_under_arial12` and `cell_font_under_calibri20`, `CAPTURING.md` §2 items 64 and 142). On
the Mac a cell under 6 points is measured as Times New Roman, and on both platforms a `*` fill whose
character has no width draws nothing (item 142). Only the plain General format (no color, no other
section, not reached through
a text format or a failed condition) keeps `-0` and charges its minus inside the General text;
any other General renders the magnitude after a sign piece, as among literals, so a reduced zero
shows `0` (`[Red]General` with -0.05 at 1.5 units, where plain General shows `-0`).

**Styles and families** (`_faces_mac.py`; suites `faces_c10_<family>` and `faces_c13_<family>`,
`faces_r<size>_<family>`, `faces_p<size>`, and earlier `measure_<family>_<style><size>`,
`space_fill_...`, `cell_font_styles`, `general_cell_font_styles`, `cell_font_arial`,
`general_cell_font_arial`, `column_file_aptos_narrow11`, `column_file_arial<size>`,
`general_points_aptos_narrow11`, `general_points_arial10` and `11`,
`numeric_core_width_aptos_narrow11`, `numeric_core_width_arial10`; `CAPTURING.md` §2 items 30,
55 and 82). Each style is captured with the Normal style the regular face of the family at the
size and the cells styled. The rule reproduces every glyph of the 108 per-size tables measured
earlier for Calibri, Aptos Narrow and Arial at 9 to 24 points, their tenths as the bonus
(`tests/test_glyph_tables.py`). A bold face's digit can be wider than the regular one's
(Bookman Old Style, Cambria, Georgia, Rockwell, Tahoma, Trebuchet MS and Verdana at some of 10 to
16 points), and the padding follows the cell
face's own digit. An italic face autofits with a larger padding than the upright face's: its
slant reaches half the excess past its advances on each side, the overhang, measured per face at
every whole size from 6 to 192 (`faces_p<size>`; Calibri 1, 2, 2, 2, 2, 3, 3, 3, 4 from 9 to 24;
Arial 1, 1, 2, 2, 2, 2, 3, 3, 4) and at 383, 397 and 409 (`faces_r<size>`). Each italic face's 190
overhangs are one rule, `floor(a · S + b)` points with a and b the simplest fractions that hold
every captured size (Calibri italic `55/289 · S + 1/9`), which `_faces_mac.py` stores with the
captured ranges (`OVERHANG_SIZES`) and which answers the sizes between and below them, not
captured there (`CAPTURING.md` §2 items 87 and 95). A
cell in an italic face has that much less budget, General's characters included: an italic
Calibri 11 cell holds one fill space fewer than an upright one.

**Text in shapes** (`_measure.text_width(..., layout="drawing")`, `_kern_mac.py`; suites
`shape_fit`, `shape_kern`). Excel lays out text in a shape or text box (DrawingML) by other
widths than a cell's: each
glyph's advance unrounded, the units per em of `_faces_mac.py` times the size, at the size given
(`text_width(..., layout="drawing")`). A wrapped text box breaks a line by them to a tenth of a
point, and the space at a break takes no room (CAPTURING.md section 2 item 145, `shape_fit`: text
boxes fitted to their text in eight faces, three styles and eleven sizes on the Mac). A run's
`kern` attribute (in hundredths of a point; 0 for none)
kerns its pairs from that size up, pair by pair and additively, each kern a whole number of the
face's units (items 146, 158 and 161, `shape_kern`, `shape_kern_more` and `shape_kern_chart`:
every pair of letters, digits, punctuation and `+%$/` in Calibri, Aptos, Arial and Times New
Roman in four styles and in Aptos Narrow, Arial Narrow, Cambria, Tahoma, Verdana, Georgia and
Courier New, regular and bold; the last two, and Tahoma and Verdana in bold, kern no pair):
`_kern_mac.py`, written by `capture/kern_fit.py`. Windows lays out by the same advances and kerns
the same pairs but those with a hyphen in Calibri and Cambria and those ending in a semicolon in
Arial, Arial Narrow, Times New Roman, Tahoma and Verdana (items 150, 158 and 161, suites
`windows/shape_fitted`, `windows/shape_kern`, `windows/shape_kern_more` and
`windows/shape_kern_chart`; `_kern_windows.py`).
Every style's lines place as regular (item 157, `shape_fit_italic`, `shape_lines`,
`windows/shape_lines_italic`).
A box Excel fits to its text is stored 1.0097 times the text's size, in width and in height
(items 145 and 154), so a shape's line pitch is its fitted line height over 1.0097, and its first
baseline lies a constant times the size below the box's top inset (`_drawing_mac.py` and
`_drawing_windows.py`, written by `capture/drawing_fit.py`; items 145 and 147 to 154, suites
`shape_fit`, `shape_fit_rest`, `shape_lines` and their Windows counterparts);
`vertical_metrics(..., layout="drawing")` gives these as `layout_line_pitch` and
`layout_baseline_from_top`, and `None` in the screen fields. The pitch is the face's ascent,
descent and line gap (`layout_ascent`, `layout_descent`, `layout_line_gap`; `_face_metrics.py`,
written by `capture/face_metrics.py` from the font files' numbers, item 160, suite
`face_metrics`): the file's typographic ascender and descender where it sets `USE_TYPO_METRICS`,
else `usWinAscent` and `usWinDescent`, and as the gap the platform's pitch less the two, which is
the `hhea` total's excess over them but on Windows in Times New Roman (its file's 87 units). The
three add up to every captured pitch within 0.0002 of an em, and ascent and gap to the first
baseline at zoom 100 within 0.0006 but in Comic Sans MS and the Mac's Helvetica (macOS's `hhea`
numbers). At zoom 100 each line is placed by
itself (item 156, suites `shape_lines` and `windows/shape_lines_offsets`): the box's top goes to
the nearest device pixel, a half down (toward the sheet's top), then each baseline on the grid
line nearest the first baseline plus the line's pitches, a half up, from that top, the grid a
whole point on the Mac and a pixel on Windows. A row's top is the first pixel row of the gridline above it, where Excel
draws the row's fill and a shape anchored at the row's top (item 159, suites `shape_frame` and
`windows/shape_lines_frame`). The first baseline it starts from is the one Excel draws
at zoom 100, about 1.5% of the size lower than zoom 400 and 200 show; the tables hold it per face,
fitted to every zoom-100 capture, one value for both platforms where it places each platform's
rows as well as its own (`drawing_baselines`; Comic Sans MS on Windows is the face it fits
worst). A size places by itself, not by its pixels an em (item 152).

## 9. Quirks

```python
@dataclass(frozen=True, slots=True)
class Quirks:
    leap_year_1900: bool = True
    fifteen_digit_precision: bool = True   # includes the large-value tie rule, section 5
    fraction_denominators: bool = True

    EXCEL: ClassVar[Quirks]   # all True (the default everywhere)
    STRICT: ClassVar[Quirks]  # all False
```

Names are shared with `xlrecalc` where a quirk exists in both packages. Quirks bind at format
time: `format_value`, `format_cell` and the `NumberFormat` methods take
`quirks: Quirks | None = None` (None means `Quirks.EXCEL`); `NumberFormat.parse` does not, and
the parse cache is keyed on the string alone. If a parse-affecting quirk ever appears, revisit.
`QUIRKS.md` holds, per quirk, the Excel evidence (captured rows) and what `strict` does instead.
One candidate needs evidence before it is added: the `[$-x-sysdate]` `dd` versus `d`
discrepancy. Scientific zero rendering (`000.0E+0`), the
section-selection sign rules, the last `*` fill winning and `General` inside a date section are
Excel semantics matched unconditionally, not quirks (`QUIRKS.md`).

The full set of Excel captures runs under `EXCEL`; `STRICT` gets unit tests that pin the alternative behavior
on a handful of values.

## 10. Output types: plain versus rich

Design principle: the plain call returns a plain `str`, and a caller who wants more than the
string asks for it explicitly.

What Excel shows beyond the characters: the section color (eight names or `Color1..56`), the
default horizontal alignment (numbers and dates right, text left, booleans centered, except that
a number through a format with only a text section, such as `@` or `@" units"`, is left, as text;
`alignment.layout`, `CAPTURING.md` §2 item 31), the position of a `*` fill, and whether the cell
overflowed.

Options considered, with precedent:

**A. `str` subclass with attributes** (`markupsafe.Markup`,
`bs4.NavigableString`, lxml's smart strings). One function, zero friction, `isinstance(x, str)`.
Against: attributes vanish silently on `.strip()`, `+`, f-strings and `json`; `type(x) is str`
is false; every caller pays for the subclass whether they want it or not; and it breaks the
principle above, since every caller gets more than a string without asking. The lxml and
BeautifulSoup experience is that string subclasses carrying context are a recurring source of
confusion.

**B. Two entry points: plain function returns `str`, rich function returns a result object**
(`subprocess.check_output` versus `subprocess.run` → `CompletedProcess`; `os.listdir` versus
`os.scandir`; `re.search` → `Match`). Explicit, the plain path stays plain and fast, the record
can grow fields without breaking anyone, and it prints readably. Against: two names to learn.
A variant is a `details=True` flag with `@overload` (as `open()` and `Path.read_text` do by
mode); workable but flag-selected return types are the less idiomatic form.

**C. Query functions on the compiled format** (`numfmt.formatColor(pattern, value)`,
`numfmt.getFormatInfo(pattern)`, `isDateFormat`; ExcelNumberFormat's `NumberFormat` object).
Pattern-level facts (`is_date`, `is_text`, has colors) belong here. Against, for value-level
facts: color needs section selection, so `format_value` plus `color_for(value)` does that work
twice, and fill position is a property of the rendered text, not the pattern.

**Chosen: B plus the pattern-level part of C.** `format_value()`
returns `str`; `format_cell()` returns `FormattedCell`; `NumberFormat` (the compiled object, as
`re.compile` returns a `Pattern`) exposes `is_date`, `is_text`, `is_general`, `sections` and
both methods. Not A. The rich function is not called `render`: in sheetmosaic, which imports it
next to its own functions, rendering means producing HTML or terminal output from a sheet.
`format_cell` takes a value and a format string, not an openpyxl cell; the name describes what
comes back, the display of one cell.

```python
@dataclass(frozen=True, slots=True)
class FormattedCell:
    text: str                  # what the cell shows under the given width
    full_text: str             # the width=None rendering; always set, never None
    color: str | None          # 'Red', 'Blue', ..., 'Color12'; canonical spelling
    align: Literal["left", "right", "center"]
    fill: tuple[int, str] | None   # index in text and character of a `*` fill
    overflow: bool             # text is a run of '#'
    autofit_text: str          # full_text with each `_x` as `x`, a `?` blank as `0`: what autofit measures
```

`full_text` is what copy-and-paste gives a user and what the 2023 capture holds, apart from the
Buddhist-year code, where it follows the sheet (`QUIRKS.md`); it is computed before the width
decision, so it costs nothing. `overflow` means only "`text` is a `#` run";
General digit reduction and `*` fill also make `text` differ from `full_text` without being
overflow, and a caller who needs to know compares the two fields. `autofit_text` is the text
Excel's autofit measures, passed to `autofit_width`: a pad is one space in the cell (its fit, `#`
run and fill) and its character under autofit (`CAPTURING.md` §2 item 108); without a pad it is
`full_text` itself. `xlformat.DEFAULT_PALETTE` maps the
canonical color names to `RRGGBB` in the default palette (the eight names and `Color1` to
`Color56`, with the palette's duplicates), confirmed value by value by the `colors` suite.

## 11. Public API

The signatures quoted below are abbreviated: every function whose result can differ by platform
also takes `platform=None` (and the format functions `regional_settings=None`): the list of
names follows below.

```python
from xlformat import (
    format_value, format_cell, text_function, displayed_number, NumberFormat, FormattedCell,
    Section, SectionKind, Quirks, FormatError, ExcelError, DEFAULT_PALETTE, section_rgb,
    builtin_format, BUILTIN_FORMATS, BuiltinFormat,
    Font, ColumnMetrics, column_metrics, column_metrics_from_points, file_column_metrics,
    text_width, autofit_width, glyph_widths, digit_width, overhang, measured_fonts,
    font_substitutes, fallback_font,
    RowMetrics, row_metrics, RowCell, autofit_height, WrappedLine, wrap_lines,
    NoteMetrics, note_metrics, SheetGrid, DrawingAnchor,
    typed_width, pivot_label_width, ShowDetailsWidths, show_details_widths,
    VerticalMetrics, vertical_metrics, InkMetrics, ink_metrics, RuleMetrics, rule_metrics,
    TextInsets, text_insets, drawing_baselines,
    Platform, RegionalSettings, FormatLetters, DEFAULT_PLATFORM, __version__,
)

def format_value(value, format_string="General", *, width=None, column_width=None, font=None,
                 normal_font=None, measure=None, date1904=False, show_zeros=True, quirks=None,
                 platform=None, regional_settings=None) -> str
def format_cell(value, format_string="General", *, width=None, column_width=None, font=None,
                normal_font=None, measure=None, date1904=False, show_zeros=True,
                quirks=None, platform=None, regional_settings=None) -> FormattedCell
def text_function(value, format_string, *, date1904=False, quirks=None, platform=None,
                  regional_settings=None) -> str | ExcelError
def displayed_number(value, format_string, *, date1904=False, quirks=None) -> float

class NumberFormat:
    @classmethod
    def parse(cls, format_string: str) -> "NumberFormat"      # cached; raises FormatError
    def format(self, value, *, width=None, column_width=None, font=None, normal_font=None,
               measure=None, date1904=False, show_zeros=True, quirks=None, platform=None,
               regional_settings=None) -> str
    def text_function(self, value, *, date1904=False, quirks=None, platform=None,
                      regional_settings=None) -> str | ExcelError
    def displayed_number(self, value, *, date1904=False, quirks=None) -> float
    def format_cell(self, value, *, width=None, column_width=None, font=None, normal_font=None,
                    measure=None, date1904=False, show_zeros=True, quirks=None, platform=None,
                    regional_settings=None) -> FormattedCell
    is_date: bool; is_text: bool; is_general: bool; sections: tuple[Section, ...]

class FormatError(ValueError): ...
```

`platform` and `regional_settings` are keyword-only wherever they appear, and `None` means
`DEFAULT_PLATFORM` (`"windows"`) and that platform's en-US preset (§5, **Platform and regional
settings**). `platform` is taken by every function whose result can differ by platform: the
format functions above, `builtin_format`, the glyph functions (`text_width`, `autofit_width`,
`glyph_widths`, `digit_width`, `overhang`, `measured_fonts`, `font_substitutes`, `fallback_font`),
the column functions, the row and wrap functions (`row_metrics`, `autofit_height`, `wrap_lines`),
`note_metrics` and `SheetGrid`, `typed_width`, `pivot_label_width` and `show_details_widths`, and
`vertical_metrics`, `ink_metrics`, `rule_metrics`,
`text_insets` and `drawing_baselines`; `regional_settings` by the format functions, `builtin_format`,
`typed_width` and `show_details_widths`. `"windows"` (Excel for Windows at 96 dpi) works in all of them, the last
five from window captures (`CAPTURING.md` §2 items 74, 76 to 80 and 147 to 156); every function raises
`LookupError` for a resolution other than 96 dpi.

Width parameters: `width: int | None` is character mode, a count of characters;
`column_width: float | None` is Excel mode in Column Width dialog units, measured with the glyph
advances of `font`; passing both raises `ValueError`. `font: str | tuple[str, float] | None` names
the font and size, default `("Calibri", 11)` (openpyxl's workbook default; sheetmosaic passes the
workbook's Normal style); a font without advances raises `LookupError` naming the measured fonts (on
the Mac the 27 families of `measured_fonts(platform="mac")` in four styles at every size; on Windows
26 of those families in four styles (Courier in its regular style only) and MS Sans Serif in its
regular style, measured at every ppem to 32, 24 points, and at Excel's font sizes to 72, and by the face's units
between and above). Text insets
cover the same faces on
the Mac (1 to 72 points) and on Windows (1 to 72 points; Courier and MS Sans Serif only at their
measured ppems, item 102), and row heights and vertical placement every measured family on both
platforms (1 to 72 points); ink and rules cover fewer, each function's docstring says which.
`measure: Callable[[str], float] | None` is the hook for special cases and is used with `width` as
the budget in the measure's own units. `DEFAULT_PALETTE` maps color names to `RRGGBB`.

`font` and `normal_font` take a `FontSpec`: a name, `(name, size)` or the frozen
`Font(name, size=11, bold=False, italic=False, underline=None, family=None, vert_align=None)`,
`underline` one of `"single"`, `"double"`, `"single_accounting"` and `"double_accounting"` (a value
describing the font is snake case; the file's `"singleAccounting"` and `"doubleAccounting"` are
taken until 1.0 with a `DeprecationWarning` and stored as the snake-case value), read only by
`row_metrics` and `autofit_height`, and `family` the file's family class, read only by `fallback_font`.
`font` is the cell's font, the one the text is
measured in; `normal_font` is the workbook's Normal font, whose digit width sets the column, and
defaults to `font`, so a caller with one font passes only `font`.

The column model is public: `file_column_metrics(file_width=None, *, base_col_width=8,
default_col_width=None, normal_font=None)` for a column as a file states it and
`column_metrics(column_width, normal_font=None)` for a dialog width, and
`column_metrics_from_points(points, normal_font=None)` for a width in points, such as a merged
cell's sum of its columns' points, all returning a frozen
`ColumnMetrics(width, points, budget, left_inset, right_inset, digit_width, file_width)`; `width` is
what `column_width` takes, except that a column of no width has a `width` of 0 and `column_width`
raises `ValueError` for it; `file_width` is the `<col width>` Excel stores for the column (item
103). `budget` is `points` less the padding `P`, and 0 under `P` points. `column_metrics` and `file_column_metrics` still accept the Normal font under its deprecated name
`font`, with a `DeprecationWarning`, until 1.0, and raise `ValueError` when given both. Format functions take no file width:
callers convert once per column.

`BuiltinFormat`, an `IntEnum`, names the ids defined in every language (0 to 22 and 37 to 49; the
names follow Format Cells where it has one, since neither ECMA-376 nor [MS-OI29500] names them),
and a member passes wherever an id is taken. `builtin_format(number_format_id, *, platform=None,
regional_settings=None) -> str` and the
read-only `BUILTIN_FORMATS` give the string Excel uses for a built-in `numFmtId` (0 to 163), as
Excel reports it in en-US (`CAPTURING.md` §2 items 49 and 70; `BUILTIN_FORMATS` is the Mac's); a reader resolves an id with it and passes the string, and `format_value` takes strings
only. The sources disagree: ECMA-376 Part 1 §18.8.30 defines 14 as `mm-dd-yy`, 22 as `m/d/yy h:mm`
and 47 as `mmss.0`; Microsoft's [MS-OI29500] §2.1.712 says Excel defines 14 as `m/d/yyyy`, 22 as
`m/d/yyyy h:mm`, 37 to 40 with `_)` and 47 as `mm:ss.0`, for en-US. Excel for Mac reports 14 as
`m/d/yy` and 22 as `m/d/yy h:mm`; neither source says an id follows the system's settings, and the
Mac follows a custom short date for 14 to 16 and 22. The ids whose display follows the viewer's
system (a custom short date on the Mac; on Windows, the date and time formats Format Cells marks
with an asterisk, which Microsoft's [Format numbers as dates or times](https://support.microsoft.com/en-us/excel/format-numbers-as-dates-or-times) says "respond to
changes in regional date and time settings") take the regional settings' short date: the 20 ids
whose en-US string is the short date (14, 27 to 31, 36, 50 to 58, 71 and 72, and 22 and 78
before ` h:mm`) are `m/d/yy` on the Mac and `m/d/yyyy` on Windows, and follow a custom
`short_date`. Other settings give the region's own form of the ids 5 to 8, 15 to 17, 20 to 22, 32 to
35, 37 to 44 and 63 to 78 (`CAPTURING.md` §2 item 168), in English letters: for a cell that names its
format by id alone, a code the file states being passed as it is. `RegionalSettings(region="en-US", *, <field>=None, ...)` leaves a field
not stated `None`, and `resolve(platform)` returns the settings with every field filled in.

`section_rgb(color, palette=None) -> str` turns `FormattedCell.color` into `RRGGBB` under a
workbook's `<indexedColors>` (`CAPTURING.md` §2 item 50): `[ColorN]` is entry N + 7, the eight
names their standard colors always. The format functions keep returning names; the palette is a
drawing matter, looked up by the caller that draws.

`show_zeros` is a sheet property, passed beside the workbook's `date1904` rather than as a
quirk: `False` for a sheet with `showZeros="0"`, where a number equal to 0 shows nothing under a
format of fewer than three sections (`CAPTURING.md` §2 item 45). It is checked once, after the
value is known to be a number, before section selection.

`autofit_height(cells, *, normal_font=None, platform=None, thick_top=False, thick_bottom=False,
row_font=None) ->
float` fits a row to its cells as Excel does when it opens a file and the row has no stored height
(AutoFit Row Height gives the same in item 114's rows), each cell a frozen
`RowCell(text="", font=None, wrap=False, rotation=0,
column_width=None)` (`column_width` in dialog units, `rotation` in degrees from -90 to 90): every
cell's font by its ascent and its part below the baseline, a superscript or subscript
(`Font.vert_align`, read by this function alone) by its own parts, wrapped text broken again by
`autofit_width` (the long-text bonus only strictly past a step) into the row model's lines, text at
90 or -90 degrees by its autofit width; at least the Normal font's row, at most 409.5 points. Which
cells count (merges, hidden columns) and whether a row is fitted at all are the caller's. Other
angles raise `LookupError`, and so on Windows does wrapped or turned text over 72 points (items 106
and 170), and in Courier and MS Sans Serif, whose widths no rule gives, at a size over 24 not
captured (`has_widths`). Accepted against sheetmosaic's public row captures (made when it
was named sheetpeek), copied under `tests/captures/sheetpeek/` with their commits
(`CAPTURING.md` §2
item 105). `wrap_lines(text, column_width, font=None, *, normal_font=None, platform=None,
autofit=False)` returns the frozen `WrappedLine(text, width)` lines that count: a word joins a line
when the line up to it fits by `autofit_width` (on the Mac in whole points for every character,
where `autofit_width` and the lines of `autofit=True` sum a tab, a carriage return and text outside
ASCII unrounded: item 165), spaces at a break and at the end belong to no line,
and an italic line counts one of the two overhangs `autofit_width` adds; `width` is the line's
`autofit_width`, and Excel's AutoFit gives a wrapped cell's column its widest line at the column's
current width (item 109), or with `autofit=True`, when the row would pass 409.5 points, at the
narrowest column whose row fits under it (item 110). `note_metrics(row, column, *,
column_widths=None, row_heights=None, hidden_columns=(), hidden_rows=(), base_col_width=8,
default_col_width=None, default_row_height=None, normal_font=None, platform=None)` returns the
frozen `NoteMetrics(anchor, left, top, width, height)` of the box Excel draws for a note it adds: a
fixed size in device units, 15 past the cell's right edge and 10 above its top (at least 2), left of
the cell past the last column and up from the cell near the last row, anchored in the sheet's
columns and rows (row heights cut to whole device units); rows and columns count from 1, the anchor
from 0 as the file stores it (item 111). `SheetGrid(*, <the same sheet arguments>)` is that walk,
built once per sheet: `column_left(column)` and `row_top(row)` in points, and `anchor(row, column,
width, height, *, column_offset=0.0, row_offset=0.0)` returns the frozen `DrawingAnchor(from_, to,
left, top, width, height)` of a picture Excel inserts at the cell, corners `(column, column_offset,
row, row_offset)` from 0 with offsets in EMUs and the box in EMUs. Columns are
`file_column_metrics`' widths in whole device units, rows cut to whole device units on both
platforms, hidden lines none; a corner lies in the line its position falls in, cut to whole device
units (on a line's start the first line starting there, hidden or not; at the sheet's end the last
line at its full size), with an exact offset, so a corner less than a unit past a hidden line's
start lies in that line, past its size; Excel for Mac moves a picture whose top-left corner is so
placed back to the hidden line's start; a picture past the last column or row moves back to end
there (items 112 and 113). `note_metrics` builds a grid per call.

`thick_top` and `thick_bottom` take a row's `thickTop` and `thickBot` marks: Excel fits a marked row
one device unit taller per mark, whatever its fonts and wrapped lines, and on opening a file by the
marks it stores, not by the borders. It marks rows from borders: a thick or double edge marks both
rows beside it, a medium edge only the row above it, a thin one neither (item 114). A row with a
style of its own counts the style's font where a row without one counts the Normal font (its cells
without a record take it), so it can fit lower than the sheet's default row, and its marks add to
that fit; the platforms agree (item 117). `row_font` (on `autofit_height` and `row_metrics`) takes
that style's font: it replaces the Normal font in the row's height only, while column widths,
wrapping and a cell whose font is `None` stay in the Normal font. More generally a cell without a
record takes the row's style, else its column's style, else the Normal font, and the row fits, its
height and its stored descent, by every cell's font so taken: a row without a style counts each
styled column it has no cell in, wherever the column is, and the sheet's default row
(`defaultRowHeight` and its descent) is the Normal font's with every styled column's (item 119).
A `thickBot` mark's unit is stored in the row's descent too, a `thickTop` mark's not (item 118).

`pivot_label_width(text, font=None, *, level=0, subtotal=False, normal_font=None, platform=None) ->
float` is the column Excel fits to a pivot table's label: autofit's width and a room of the label's
cell padding, the expand button, and a level three spaces of the Normal font and half the button,
the long-text bonus counting the label and its spaces (item 125). The button's size has a rule by
the Normal font's row and space on Windows, and by its row on the Mac from 14 points; the fonts
that break it, and every face at 8 to 13 points on the Mac, are tables of captured sizes. On the
Mac a Normal font under 8 points, and Candara or Consolas at a larger size not captured, raise
`LookupError`.

`show_details_widths(headers, normal_font=None, *, default_points, values=None, platform=None)`
returns a frozen
`ShowDetailsWidths(fits_table, widths)`: each column widened to its bold header and a constant, or,
when a header's autofit width with the button, less two device units, is all its column's room or
more, every column fitted (items 121 to 123). `values` holds each column's `(value,
number_format)` pairs, under the formats the new sheet gives them: a value whose width by
`typed_width`'s rule (a text's by the same test) is more than its column's room fits the table too,
and counts in its fitted column (item 126).

`typed_width(value, number_format="General", font=None, *, column_points, normal_font=None,
platform=None)` returns the points Excel widens a column to when a number is typed, or `None` (item
127). One test decides, the headers' of Show Details: the target's autofit width less two device
units reaches the column. The target is the text shown, but for `General`, which shrinks: an
integer or exponent whole, a number with decimals its rounded integer (under 10,000) or its
fewest telling decimals, and `General` within a longer format its one-digit exponent form. What
Excel does after an entry shown with an exponent depends on that entry and is left out. A width in
Column Width units is called a width (`column_width`); one in points says so (`column_points`,
`default_points`).

The row model is public too: `row_metrics(normal_font=None, *, cell_fonts=(), wrapped=(),
platform=None, thick_top=False, thick_bottom=False,
row_font=None)` returns a frozen `RowMetrics(height, font_height, line_height, accounting_height,
file_descent)`, the height Excel fits a row without a stored height to (`CAPTURING.md` §2 items 44,
55, 57 and 91), what the row's accounting underlines add to it, and the `x14ac:dyDescent` Excel
stores for the row (item 107): the row's largest part below the baseline in twentieths of a device
unit, `(D + accounting) / 20` pixels on Windows and `(F − ascent + 1 + accounting) / 20` points on
the Mac; Excel
for Mac stores none in a workbook whose cells use a font below 6 points. A face of size `S` has the
height `F = floor(a · ceil(S) + 1.5)` from 7.5 points (Calibri 1.2689, Aptos Narrow 1.2815, Arial
1.2122, Times New Roman 1.2162, Courier New 1.3007, Georgia 1.2190, and 15 more faces from item 91),
and the captured heights below that; its ascent is `ceil(S) + 1` from 7.5 points and its descent
`B = F − ceil(S) − 1`; below 7.5 points the descent is the smaller of that and 2 (item 92: every face at
1 to 7 points beside Calibri 9, whose descent is 2, makes Calibri 9's row; a descent under 2 shows in no
row, so 2 is kept). A row is the largest
ascent plus the largest descent of its fonts, wrapped cells' fonts included, or its wrapped lines if
taller: `lines · (F + 1)` plus the amount by which the largest line inset `B − 2` of its unwrapped
fonts exceeds the wrapped face's. Faces of one family split their heights alike, so such a row is
as tall as its tallest face; Arial's descent is smaller, so a row of Arial 11 and Calibri 10 (14
points each) is 15. `wrapped` holds one `(font, lines)` per
cell with wrapped text, `None` for the Normal font: `row_metrics` takes line counts, not text.
`wrap_lines` breaks a text into the lines Excel wraps it into, and `autofit_height` fits a row from
its cells' texts, fonts and widths with those lines (above). One slope per face
carries the model (with a few captured heights below 7.5 points), so it covers every size from 1 to
72 points of 21 faces measured on the Mac. Arial Black, Candara, Comic Sans MS, Consolas,
Haettenschweiler and Impact fit no one slope: each has a height and an ascent captured at every half
size from 1 to 72 points (`_rows_mac.py`, `capture/mac_rows.py`; item 92), solved from rows of the face
beside Calibri and Arial. On Windows the rows
are a captured `(H, D)` per face, style and ppem (items 69, 86, 89 and 91) for every measured
family and MS Sans Serif and Courier. Another face, or a size outside 1 to 72 points, raises
`LookupError`. The slope is per face and comes from captures: it is not the font's ascent plus
descent.

`vertical_metrics(font=None, *, normal_font=None)` returns a frozen
`VerticalMetrics(baseline_from_top, baseline_from_bottom, font_height, line_height, line_pitch,
line_inset)`: where Excel places a face's text in a cell, measured on screen (`CAPTURING.md` §2
items 47 and 55). Placement follows from the face's height by rule, so it covers every face and size
the row model does; the ink of the text is measured and partial, so it is a separate function,
`ink_metrics(font=None)` returning `InkMetrics(cap_height, descender)`, which raises `LookupError`
for a face or size not measured, as the glyph-table functions do. `VerticalMetrics.cap_height` and
`.descender` remain until 1.0 as deprecated properties that warn and forward to `ink_metrics`.
`VerticalMetrics`' fields are facts, as the column's insets are; the caller aligns the text, as it
does horizontally. The fields are the distances the screen shows: the top inset and the ascent
appear only as their sum, and no split by convention is made. `line_inset` is the row model's `B −
2`. The Normal font moves two placements. Bottom-aligned text sits at least the Normal font's
`baseline_from_bottom` up (Calibri 9 and Arial 9 to 11 have 2 points of their own and sit 3 up in a
Calibri 11 workbook; `CAPTURING.md` §2 item 55); given `normal_font`, the function applies this
itself, as `row_metrics` takes the Normal font, and `None` means the cell's own font. Wrapped text
in a face with a smaller inset than the row's unwrapped fonts sits that difference higher; the
caller applies that one, since it depends on every unwrapped font in the row and has no field of its
own.

`rule_metrics(font=None, *, zoom=100)` returns `RuleMetrics(underline_top, underline_thickness,
double_gap, accounting_top, strikethrough_top, strikethrough_thickness, double_top,
double_thickness)`, in sheet points from the baseline. Excel draws the lines at the nearest whole
screen size, `P = round(size · zoom / 100)`, and at a whole screen size they depend on `P` alone
(equal screen sizes at zoom 100 and 200 draw equal lines; `CAPTURING.md` §2 items 62 and 63). At a
fractional screen size that rounding misses a line by a screen point in some rows, and Courier New's
lines there also differ by zoom, so the table holds whole screen sizes only. At the screen sizes
captured each value is the line Excel drew, from a table generated from the captures
(`_rules_drawn.py`, by `capture/rule_table.py`); elsewhere it comes from the font's `post` and
`OS/2` numbers in whole screen points (item 60), with a double underline's first line stepped up
from the single's top a line thickness at a time until the double ends at or above the accounting
underline's top, and its lines `floor(P · min(underlineThickness, yStrikeoutSize) / em)` thick.
Where the double's gap is wider than two thicknesses (Times New Roman at `P` 37 to 40; Courier New,
whose gap is a captured table with no closed form) the double hangs up from the single's table
position and the single moves onto its first line. The table is preferred because the rule misses
some doubles (`QUIRKS.md`) and the tables miss a few lines: Aptos Narrow's accounting underline at
20 screen sizes (drawn lower) and every Calibri line from 80, where Excel draws on half screen
points. Six faces carry those numbers; Courier New raises `LookupError` outside `P` 6 to 144, where
its gap is not measured. The same gap sets the row model's accounting rows: an accounting underline
adds its line's thickness and its double's gap to a row and to each wrapped line, three thicknesses
where the gap is two. On Windows it is three thicknesses of its own line, the double's thinner lines
for a double, in the faces `rule_metrics` measures there (item 135).

On Windows (`platform="windows"`, 96 dpi) the lines are whole device pixels at the ppem
`P = round(size · 4/3 · zoom / 100)` for any whole zoom from 10 to 400, and an equal `P` draws
equal lines at every zoom captured (`CAPTURING.md` §2 items 77 to 80). The rule is the font's
numbers rounded half up: a single underline's top `round(P · −underlinePosition / em)` and
thickness `max(1, round(P · underlineThickness / em))`, an accounting underline's top `A` the
hinted descent (the font's `VDMX` descent at `P` where it has one, else `usWinDescent` rounded), a
strikethrough's top and thickness from `OS/2`, and Calibri's three lines a pixel higher from `P`
171; they hold on rows not used to write them (items 77, 80 and 101). A double
underline is the single's line where three of its thicknesses fit above `A`, else lines `max(1, A
// 4)` thick centered above `A` (item 101). Calibri's and Arial's doubles are a table at every `P`
from 1 to 384, as are Arial's accounting underline and every line of the nine faces up to `P`
11, where the lines follow no rule (`_screen_windows.py`, by `capture/windows_screen_tables.py`);
above `P` 11 Times New Roman, Arial Narrow, Tahoma, Verdana, Georgia and Courier New take the rule
alone, their `VDMX`
descents stored by `capture/font_tables.py` (`_hinted_windows.py`). Bold and italic take their own
file's numbers and `VDMX` from the same module, at the ppems captured (12 to 192), but five face
and style pairs raise at the few captured ppems where their lines follow no rule (item 104). Courier
New's double
hangs from its underline's position by a gap of its own, stored as the ppems it grows at (item
137). Other faces are not captured on Windows and raise `LookupError`. A line may reach past its
row's
bottom; Excel draws it on into the row below, under that row's top gridline (item 80), and a
caller that draws within the row cuts it there.

**Error values.** `ExcelError` is a frozen class, neither a `str` nor an `Enum`, holding a pair:
`text`, what the cell shows, and `error_type`, Excel's `ERROR.TYPE` number. A pair, not a text,
because one text comes with more than one number (`#CALC!` 14 and 15, `#VALUE!` 3, 1 and 17; xlio's
capture `error_kinds`,
[Mac](https://github.com/sheetmill/xlio/blob/00f5026d8171f38efea897f8ff4dba935a83985d/tests/captures/error_kinds.tsv)
and
[Windows](https://github.com/sheetmill/xlio/blob/00f5026d8171f38efea897f8ff4dba935a83985d/tests/captures/windows/error_kinds.tsv),
the source of every pair below). Its 17 constants, `NULL` (1) to `TIMEOUT` (20), are the pair Excel
reads from a CSV field holding the text, and for `#NULL!`, `#VALUE!`, `#REF!`, `#NAME?` and `#NUM!`
from a file storing the error (`#BUSY!` is 16 from CSV, 0 stored). `ExcelError(text)` gives a text's
constant and `ExcelError(text, error_type)` any pair (`None`, the default, means the usual pair, so
`ExcelError("#N/A", None)` is `ExcelError.NA`); an unlisted code shaped like one (`#` and capitals,
digits, `_` or `/`, optionally `!` or `?`, such as `#EXTERNAL!`, which Excel refuses in a file cell
and reads as text from a CSV field) gets `error_type` `None`, so a newer Excel's error renders;
other text, and an `error_type` that is not `None` or an `int` of at least 0 (not a `bool`), raise
`ValueError`. Each pair is one interned object (pickling and copying keep it); equality and hash are
the pair's, and an error equals neither its text nor another package's error value: `xlio`
and `xlrecalc` have their own types with the same `text` and `error_type`, and a value
crossing packages is converted with the constructor, `ExcelError(e.text, e.error_type)`. `repr` is
`ExcelError.NA` for a constant and `ExcelError('#CALC!', 15)` otherwise, evaluating back with the
class in scope. The format functions accept an error as the value: its own text under any format,
centered, color `None` (the font's), and at a width a `#` run like a number, by glyph width (suite
`error_width`, `alignment.layout`; `CAPTURING.md` §2 item 32); the number does not change the
rendering.

**Excel's `TEXT` function.** `text_function` gives what `=TEXT(value, format)` returns, so format
semantics stay in this package for a formula engine. It is the width-less rendering, which already
drops `*` fills and turns `_x` into one space, with what `TEXT` does differently (suites
`text_function`, `text_function1904`; `CAPTURING.md` §2 item 38): `None` is 0; an `ExcelError` value
passes through, under any format; a format Excel refuses, or a value the section shows as a `#`
run, is `ExcelError.VALUE`, while a literal `"#"` or `"#VALUE!"` in the format
stays a plain one; and the empty format gives the empty text for a number (`-` for a negative) and
leaves text and booleans as they are. Parsing text as a number is the caller's: it needs the
caller's date context, and the package treats `str` as text throughout. `NumberFormat.parse("")`
is `General`, so the empty format is reached through the function only.

**Precision as displayed.** `displayed_number` gives the number a cell shows, which a workbook with
Set precision as displayed (`fullPrecision="0"`) stores in place of a result or an entered number,
for a formula engine. The section is the one the value takes before rounding, and each kind rounds
by the step its renderer draws from, a function both call (`_number.rounded_number`,
`scientific_parts` and `mantissa_spec`, `_fraction.fraction_parts`): a number section to its digits
from the 15-digit decimal, half away from zero, a percent and a trailing thousands comma scaled
back; a fraction to the fraction shown; scientific notation to its mantissa. General, a date, time
or elapsed-time section, a text format and a section without digits keep the value's 15 significant
digits. A value a lone condition refuses, which the renderer draws as General, still takes that
section's rounding (`1/3` under `[>100]0.00` is stored `0.33`). The values Excel stored, the same on
both platforms, are quoted in `tests/test_displayed_number.py`, which also renders the number
returned for every captured number row and requires the text of the value, where both take the
same section.

Measurement is public in the shape of reportlab's `stringWidth(text, fontName, fontSize)`, a
function naming the font by argument (Pillow's `ImageFont.getlength` and tkinter's
`Font.measure` are methods on a font object; xlformat already names fonts by a `font=` keyword):
`text_width(text, font=None)` is Excel's measure, the sum of the whole advances in points;
`autofit_width(text, font=None, *, normal_font=None, drop_down=False, general_number=False,
wrap_at=None)` the column width Excel's autofit gives a cell, a separate measure (non-ASCII text
unrounded on the Mac, padding and a long-text bonus counted in the Normal font's digits; an empty
text is 0.0). The cell does not wrap, Excel's default, and its text is one line with its breaks,
unless `wrap_at` gives its column's current width: then the widest of `wrap_lines(...,
autofit=True)`. A wrapped cell cannot be fitted without that width, so giving it says the cell
wraps. A number never wraps or makes room for a button (item 133);
`glyph_widths(text, font=None)` the whole advance of each character, for runs;
`digit_width(font=None)` the maximum digit width; `overhang(font=None)` an italic face's reach
past its advances; `measured_fonts()` the measured fonts as family, style and the sizes whose
every glyph was captured; `font_substitutes()` the names Excel resolves to another measured
face; `fallback_font(font)` the font Excel draws for a name it has no face for, by its rule
(section 8), raising where that face is not measured.

Behavioral contract:
- `FormatError` is raised only when Excel itself has no rendering for the format string **as it
  appears in a file**. "What the Format Cells dialog refuses" is the wrong test for a library
  that mostly reads files: of 21 dialog-rejected strings written with openpyxl, Excel refused to
  open the file for 17 (lower-case `e+` after digits, five sections, unclosed `[` or `"`, two
  colors, two conditions, `@` in two sections or a middle section, date and digit codes mixed,
  `E+` without digits, `/` without denominator, two elapsed codes, two `General`) and rendered
  the other four (`*-0*-`, `e+`, `0.0.0`, `0%E+0`; `CAPTURING.md` §2 item 9; the refusal is Excel's
  repair dialog, confirmed by hand). The first group is `FormatError`; the second is behavior to
  match. Consumers catch `FormatError` and fall back to `General`, which is what Excel's recovery
  does to the cell. Invalid-format strings are captured rows.
- Invalid values for a valid format never raise; they render as `#`.
- Unsupported types raise `TypeError`; `None` renders as `''`; an empty format string means
  `General`.
- Thread-safe (immutable compiled objects, `lru_cache`).

This signature is the formatter contract the sibling packages `sheetmosaic`, `xlrecalc` and
`xlcraft` rely
on, with `format_cell` / `FormattedCell` as the rich pair.

## 12. Module layout

```
src/xlformat/
  __init__.py      public names, __version__
  _parser.py       tokenizer, section split, classification, Section/NumberFormat
  _values.py       input normalization, date serial conversion both ways
  _number.py       number and scientific rendering
  _fraction.py     fraction rendering: denominator search, fixed denominators
  _datetime.py     civil date arithmetic, time rounding, date/time rendering
  _text.py         text and General sections
  _render.py       section selection and dispatch to the renderers
  _assemble.py     width decision through a measure function; fill, pad, overflow; FormattedCell
  _autofit_rows.py autofit_height, RowCell, wrap_lines and WrappedLine: a row fitted to its cells' texts and fonts
  _grid.py         SheetGrid and DrawingAnchor: a sheet's columns and rows in device units, where
                   Excel anchors a picture
  _pivot.py        pivot_label_width, show_details_widths and ShowDetailsWidths: the columns Excel fits
                   to a pivot table's labels and to Show Details' table
  _typed.py        typed_width: the column Excel widens for a typed number, a rule Show Details'
                   values follow too
  _notes.py        note_metrics and NoteMetrics: where Excel puts a new note's box
  _measure.py      measure functions: len (character mode); glyph measure and column model (Excel mode)
  _faces_mac.py    Excel for Mac's faces: units per em, advances, italic overhangs
                   (generated by capture/face_fit.py)
  _kern_mac.py     Excel's kerning in text boxes: kerned pairs per face and style in units per em
                   (capture/kern_fit.py)
  _kern_windows.py the same on Windows (capture/kern_fit.py)
  _drawing_mac.py  where Excel for Mac puts a text box's lines: line pitch and first baselines
                   (layout and zoom 100) over the size, per face (capture/drawing_fit.py)
  _drawing_windows.py the same on Windows (capture/drawing_fit.py)
  _face_metrics.py each face's ascent, descent and line gap in drawings, per platform
                   (capture/face_metrics.py)
  _small_windows.py Excel for Windows' advances under 8 points, one table for every family
                   (capture/small_fit_windows.py)
  _line_feeds_windows.py what a line break measures in each face on Windows (capture/line_feed_fit.py)
  _faces_windows.py Excel for Windows' faces: the index of the advances in _faces_windows.bin
                   (one byte a glyph, read on first use) and italic overhangs per ppem at 96 dpi
                   (both generated by capture/face_fit_windows.py)
  _language_ids.py Windows' language ids by region, from Microsoft's list (capture/language_ids.py)
  _wide_windows.py where its widths from 26 to 72 points are not the rule's
                   (capture/face_fit_windows.py)
  _accounting_mac.py the points accounting underlines add in bold and italic (capture/accounting_fit.py)
  _rows_mac.py     the split faces' heights and ascents on the Mac (capture/mac_rows.py)
  _substitutes.py  the faces Excel measures names it lacks as (capture/substitutes.py)
  _rows_windows.py the row heights of Excel for Windows (capture/windows_rows.py)
  _rules_drawn.py  the underlines and strikethrough Excel drew, by face and screen size
                   (generated by capture/rule_table.py)
  _screen_windows.py Excel for Windows' rules and ink, in pixels (capture/windows_screen_tables.py)
  _hinted_windows.py the hinted descents (VDMX) of faces Windows draws accounting underlines at
                   (generated by capture/font_tables.py)
  _palette.py      DEFAULT_PALETTE, section_rgb
  _platform.py     Platform, RegionalSettings, DEFAULT_PLATFORM and their checks
  _regions.py      each region's settings per platform, as data, and FormatLetters
  _system.py       the computer's own regional settings, as its Excel takes them
  _countries.py    what Excel holds for a country that no setting states (capture/country_fit.py)
  _shown.py        what settings and language tags change in a rendering
  _text_codes.py   a format read as TEXT reads it, by the region's letters and separators
  _languages.py    the names each language tag shows, per platform (generated)
  _builtin.py      builtin_format, BUILTIN_FORMATS (the built-in number format ids)
  _quirks.py       Quirks
  _errors.py       FormatError
  _error_values.py ExcelError
tests/
  captures/        TSV suites (see CAPTURING.md); *.measure.tsv autofit widths; *.layout.tsv[.gz]
                   files of other shapes: placement, row heights, rules and colors on screen,
                   angled text, repair, built-in ids, palette (listed on the testing page)
  test_*.py        unit tests per module, the capture suites, alignment, repair, doc examples
capture/            generator, capture scripts (not part of the wheel)
bench/              golden.py (every captured row rendered, to prove a change renders
                   identically; in shards, compared with a saved output), timing.py (the
                   speed figures)
tools/              release_checks.py (a release's checks: the benchmark alone, the last
                   release and the candidate alternating; then lint, tests, docs, the build
                   job, Linux (under a lock directory when given one), golden by suite,
                   consumers and the caller's scan commands at once)
```

## 13. Performance

Targets: parse under 50 µs for a typical format; format under 10 µs for `#,##0.00`, under 20 µs
for dates. Techniques: parse once and cache, precompute everything derivable from the format, no
regex at render time, no `datetime` objects, Decimal only where precision needs it, one scan per
section, table-driven tokens, identity hashing for the parser's token kinds, the column's budget,
measure and units cached per column width and fonts, and one-character tokens and pieces shared
between formats.

Measured with `bench/timing.py` (Python 3.11, Apple Silicon) at this version, the medians of three
runs (`bench/timing-0.19.0.txt` holds them) alternating with the last release's; parse times bypass
the cache, render times are per call with a parsed format, Excel mode on the default platform,
Windows (a `General` cell in a font other than the Normal font takes 14.5 µs). `bench/golden.py`
renders every captured row in every mode, so a change meant to keep the output can show that it did.

| operation | measured |
|---|---|
| parse `#,##0.00` | 12.6 µs |
| parse `General` | 3.4 µs |
| parse the four-section accounting format (target 50) | 46.4 µs |
| parse `m/d/yy` | 8.8 µs |
| parse `yyyy-mm-dd hh:mm:ss.000` | 18.1 µs |
| format `#,##0.00`: width-less, `width=10`, `column_width=10` | 6.0, 6.3, 6.4 µs |
| format `#,##0.00` in Excel mode with a cell font other than the Normal font | 7.0 µs |
| format `General` with 1234567.891: width-less, `width=10`, `column_width=10` | 5.2, 8.3, 8.7 µs |
| format the accounting format with -1234.5 in Excel mode | 7.3 µs |
| format `yyyy-mm-dd hh:mm:ss.000` in Excel mode | 11.0 µs |
| memory retained by 1,000 distinct compiled formats | 1,148 KiB |
| memory of one compiled accounting format | 2.5 KiB |
| `pytest`: the Mac's 394 suite files, 981,846 rows, and Windows' 398, 927,207 rows, in all modes, with the rest of the full tier (8,223 tests; `-n 4 --dist loadscope` spreads them over four workers, each module on one) | 8,003 pass and 220 are skipped (Python 3.11, macOS) |
| `pytest --tier=fast` | a sample of each suite's rows in place of every row |

## 14. What the code taught

- A bare `[$-x-systime]` or `[$-x-sysdate]` tag is the whole format: the section has no date
  codes, yet Excel shows the system time or long date. Classification treats a section whose
  locale is one of these as date/time.
- Excel honors the **last** `*` fill in a section, not the first (`*-0*-` shows `1235` then
  dashes), so `FormattedCell.fill` records the last one.
- Trailing `#` placeholders in the decimal part count toward the rendered digits: `0.0#` is not
  `0.0`, and the 2023 capture has no such format. The renderer keeps them and drops trailing zero digits only over `#` and `?`
  positions (`1.55` → `1.55`, `1` →
  `1.0` under `0.0#`, `1.` under `0.##`); the `numeric_core` suite covers this.
- `-0.5` under `0` renders `-1` (half-up on the magnitude, sign kept); under `0.00` a value that
  rounds to zero drops its sign. Both follow from "round the magnitude, then decide the sign".
- Grouping separators are decided per digit place from what sits to their left: a digit gives
  `,`, a `?` pad gives a space, an unfilled `#` gives nothing. This reproduces `0,000` → `0,001`,
  `#,###` → `` for zero and `#,##0` for every magnitude without special cases.
- An empty first section hides numbers (`;` shows nothing for every number; `;;;` for text and
  booleans too), while `[Red]` or `[>1]` alone is kept by Excel as `[Red]General` / `[>1]General`.
- Sign rules with conditions, from 14 formats: a section whose condition can only hold for
  negatives (`<` with bound ≤ 0, `<=` with bound < 0) drops the sign like the implicit negative
  section; the "everything else" second section keeps it; a lone failing condition falls back to
  General, dropping the sign when the bound is negative, and shows `#` when the body is
  `General`. Four `[<=0]0` rows (negatives that round to zero show General of the magnitude)
  were known deviations until the re-render rule (`CAPTURING.md` §2 item 17) explained them.
- The empty text is text like any other: `@" units"` shows ` units` and `@*-` fills. A blank cell
  (`None`) shows nothing. A `""` constant written by openpyxl is a blank cell, which once read as
  a rule that the empty text hides its literals; a formula (`=""`) gives Excel the real value
  (`empty_text`, `CAPTURING.md` §2 item 37).
- The clock arithmetic needed the double, not the 15-digit value, and two different paths for
  clock and elapsed fields (section 7). Excel rounds date-only formats to the second too, not to
  the nearest day; rounding them to the day breaks 4,116 rows.
- Epoch constants come from `days_from_civil`, not from typed numbers, and a round-trip test
  guards them: a constant typed by hand is easily a day or two off.
- **openpyxl writes floats with 16 significant digits** (`"%.16g"`), so the captures' constants
  denoted a neighboring double for about half of all floats, and three rules had been fitted
  to the wrong doubles: the 16-digit step of the tie rule, the fraction-first clock nesting and
  the millisecond-first elapsed path. Formula cells (`=44927+(6*3600+30*60+30.5)/86400`) give
  Excel the double Python holds, and reading the significand back through `INT(B*2^P/2^30)`
  proved Excel's parser correctly rounded. Floats are now written as `repr` text
  (`CAPTURING.md` §2 item 16). Lesson: before fitting a rule to boundary rows, make sure the
  capture's input is the double you think it is.
- **Nine digits per row beat a thousand rows.** The leaked `General` seconds (`0.499999803`)
  pinned the order of Excel's floating-point operations where half-second rows, which only say
  "up" or "down", could not.
- **Whole widths hide rules.** At whole dialog widths a character count and a glyph measure
  agree, so the suites at whole widths passed with "General reduces by characters" alone; capturing every
  whole point (fractional dialog widths, which files mostly have) showed the glyph-tested
  fallback, the minus by its own advance and the nearly-full-column rules (`CAPTURING.md` §2
  item 27).
- **Read back what Excel made of the input.** Column widths written into the file and read back
  in points pinned the conversion (ECMA-376's formula, the width truncated to 1/256) in one run,
  where guessing between rounding rules would not have (item 28).
- **A misfit in one place is a rule in another.** Italic faces autofit with a larger padding
  and their fill rows matched no space width; one space fewer at every width meant the cell's
  budget, not the glyphs, and the overhang was half the extra padding (item 30).
- **Tags carry what the schema does not.** A cell font goes into the tag as a label so the frozen
  schema stays unchanged; a suite captured without the label had to be captured again.

## 15. Decisions

- Negative serials under the 1904 system render as a minus sign followed by the magnitude's
  rendering, and `strict` does the same for lack of a stated alternative (section 7; `date1904`
  suite).
- `FormattedCell.fill` reports the position of the fill in `text`, and is `None` without a `*`
  (section 10).
- Width-less overflow is 255 `#`, Excel's clipboard rendering (`CAPTURING.md` §2 items 1 and 2).
- Regional settings are the viewer's and bind at format time, like quirks: a parsed format holds
  none. A stored code is English and keeps its currency; an id's code is the region's, so the caller
  passes one or the other (section 11). `TEXT`'s argument is the one text read by the region.
- A language tag shows names; another calendar or other digits it asks for are not shown
  (sections 1 and 7).
- Error values are inputs: `ExcelError`, a pair of text and `ERROR.TYPE` number with a constant
  for each text's usual pair, admitting unlisted codes shaped like one. It is not a `str`, and it
  equals neither its text nor another package's error value; values crossing packages are
  converted with the constructor (section 11).
- `font` is the cell's font and `normal_font` the workbook's Normal font, defaulting to `font`
  (section 11); measurement is functions taking `font=`, not methods on `Font`.
- Format functions take no file width: `file_column_metrics` converts once per column.
- `TEXT` is a separate function and method, not a flag on `format_value`: width arguments have no
  meaning there, its result can be an error, and the format functions' hot path stays as it is.
  `date1904` stays a keyword beside `quirks`, as a workbook property rather than a switchable quirk.
- `displayed_number` takes neither `platform` nor `regional_settings` (both platforms store the
  same values) and only an `int` or a `float`: anything else, a `bool` included, raises
  `TypeError`, since a formula engine rounds numeric results only.
- The 255-character limit is modeled from `string value` rows; the screen is not yet checked
  (`CAPTURING.md` §2 item 28).
- `ColumnMetrics` carries the text insets of the Normal font and `text_insets` those of any cell
  font, by one rule on both platforms, captured on screen (`CAPTURING.md` §2 items 81, 83 and
  84): from the cell's boundaries, the left gridline and `ceil(D / 4)` screen units on the left,
  `ceil(D / 4)` on the right, `D` the font's widest digit at its screen size; on the Mac an
  italic face's right-aligned text ends its overhang further in.
- The fraction rules ship with zero deviations (`QUIRKS.md`; `CAPTURING.md` §2 item 22).
- Lower-case `e+` after digits is a `FormatError`, and `e` alone is a year code (`CAPTURING.md`
  §2 item 9).
- The Buddhist-year code shows the Buddhist year width-less as well, as the sheet and `TEXT` do;
  Excel's clipboard alone gives the plain year, a known deviation for that medium, not modeled
  (`QUIRKS.md`, `CAPTURING.md` §2 item 35).
- A condition in section 3 or 4, or on the text section, is a `FormatError`, because Excel refuses
  the file (`CAPTURING.md` §2 item 9, second run).
