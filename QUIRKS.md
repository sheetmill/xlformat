# Quirks

Excel behaviors that `xlformat` reproduces on purpose and that a caller may switch off through
`Quirks` (see `ARCHITECTURE.md` §9). Every entry names the switch, states what Excel does, what
`strict` does instead, and the evidence (rows captured from Excel 16 for Mac). Names are
shared with `xlrecalc` where the quirk exists in both.

## `fifteen_digit_precision`

**Excel**: a number is displayed from at most 15 significant digits. The exact binary value of
the double is rounded to 15 significant digits with ties **down**; only then is the format's own
rounding (half-up at the displayed decimals) applied (`CAPTURING.md` §2 items 15 and 16).

**Strict**: the exact value is used with no 15-digit rounding.

**Evidence** (`tests/captures/rounding_15digit.tsv`, 135 rows, with exact
number texts; `clock_formulas`, 270 numeric rows written as constants and as formulas; the 1,695
float rows of the 2023 capture under `0`, `0.00` and thirty decimals; zero failures on 69,690
numeric captured rows in all):

| value written | exact double | format | Excel | note |
|---|---|---|---|---|
| 0.1234512345123456 | …3455999… | 30 decimals | 0.123451234512346000… | 15 digits, 16th rounds up |
| 12345123451234.25 | exact | `0.0` | 12345123451234.2 | exact tie at the 16th digit rounds down |
| 12345123451234.75 | exact | `0.0` | 12345123451234.7 | same |
| 12345123451234.55 | ….55078125 | `0.0` | 12345123451234.6 | above the tie rounds up |
| 123451234512345.5 | exact | `0` | 123451234512345 | 15 integer digits: tie down |
| 123451234512345.52 | ….515625 | `0` | 123451234512346 | above the tie |
| 123451234512345.56 | ….5625 | `0` | 123451234512346 | above the tie |
| 1234512345123455.25 | exact | `0` | 1234512345123460 | ….455.25 is above the tie at the 16th digit |
| 1234512345123454.5 | exact | `0` | 1234512345123450 | ….454.5 is below it |
| 999999999999999.5 | exact | `0` | 999999999999999 | tie down, no carry |

## `leap_year_1900`

**Excel**: in the 1900 date system serial 60 displays as February 29, 1900, a day that did not
exist, inherited from Lotus 1-2-3. Serials 1 to 59 therefore map to January 1 to February 28,
1900 and serial 0 displays as "January 0, 1900"; from serial 61 on, dates are correct. Weekdays
come from the serial (`(serial + 6) mod 7`, Sunday = 0), so January 1, 1900 (serial 1) shows as
a Sunday although it was a Monday, and serial 0 shows as a Saturday.

**Strict**: serial `d` maps to `1899-12-30 + d` for every `d` (LibreOffice's model), weekdays
are the true ones, and there is no February 29, 1900. Dates in January and February 1900 then
differ from Excel by one day, which is the price of a correct calendar.

**Evidence** (2023 capture, formats `[$-x-sysdate]dddd, mmmm dd, yyyy`, `ddd, m/d/yy`, `m/d/yy`):

| serial | Excel (`dddd, mmmm d, yyyy`) |
|---|---|
| 0 | Saturday, January 0, 1900 |
| 1 | Sunday, January 1, 1900 |
| 59 | Tuesday, February 28, 1900 |
| 60 | Wednesday, February 29, 1900 |
| 61 | Thursday, March 1, 1900 |
| 62 | Friday, March 2, 1900 |
| 123456 | Wednesday, January 3, 2238 |
| 44927 | Sunday, January 1, 2023 |

Serials 59 to 62 come from the `datetime` suite; the rest from the 2023 capture.
Under the 1904 system (`date1904` suite) serial 0 is Friday, January 1, 1904 and there is no
leap quirk; negative serials render as a minus sign followed by the magnitude's date or time.

## `fraction_denominators`

**Excel**: the fraction a `?/?`-style section shows is not the closest one.

- *Free denominators* (`# ?/?`, `# ??/??`, `# ???/???`): a continued-fraction expansion of the
  double that stops when the remainder drops below 5e-8 or the next denominator would exceed
  the placeholder limit, taking the last convergent that fits. 0.91 under `# ?/?` shows `1`,
  not `8/9`, the closest fraction with a one-digit denominator, and 0.123 under `# ??/??` shows `8/65`.
- *Fixed denominators* (`# ?/10`, `# ??/16`, `# ???/1000`): a nudged half-up in double
  arithmetic. With `W = floor(x)` and `f = x − W` (exact), `f' = fl(f · (1 + 2⁻⁵²))`,
  `t = fl(f' · D)`, and the numerator is `floor(t)`, plus one when `t − floor(t) ≥ 0.5`. The
  nudge is one relative epsilon (DBL_EPSILON exactly: the window that fits every row is
  0.995 to 1.005 times `2⁻⁵²`) applied to the fraction part, before the product. Because the
  nudge adds one ulp of `f` below a mantissa of 1.5 and two above, a product two ulps below a
  half step rounds up only in the upper half of each binade, which is why no tolerance fitted
  the data (`CAPTURING.md` §2 item 22).

**Strict**: the closest fraction. Free denominators use `fractions.Fraction.limit_denominator`;
fixed denominators round the exact product half-up.

**Evidence** (the `fraction` suite, 2,205 rows; `fraction_ties`, 237 rows at half steps;
`fraction_threshold`, 710 rows, every value as `repr` text and as a formula pinning the double;
`fraction_random`, 30,300 rows predicted before capture; the 5,310 fraction rows of the 2023
capture and of `capture2026`; and 6,351,456 free-denominator rows of 2023 captures
that are not in this repository, `CAPTURING.md` §2 item 22): zero misses in every suite.

| value written | format | Excel | strict | note |
|---|---|---|---|---|
| 1.15 | `# ?/10` | `1 1/10` | `1 1/10` | `1.15 · 10` is exactly 11.5 in doubles, yet Excel rounds down: the nudged fraction part times 10 is 1.4999… |
| 1.515 | `# ??/100` | `1 52/100` | `1 51/100` | the fraction part times 100 is 51.49999…, the nudge carries it over the half |
| 0.9499999999999997 | `# ?/10` | `1` | `9/10` | 3.55e-15 below the half step, rounds up |
| 0.8499999999999996 | `# ?/10` | `8/10` | `8/10` | the same deficit in the same binade rounds down: the nudge is relative to `f` |
| 0.7504999999999997 | `# ???/1000` | `751/1000` | `750/1000` | lower bound of the constant's window |
| 0.09374999999999997 | `# ??/16` | `1/16` | `1/16` | upper bound of the window: two ulps below 1.5, rounds down |
| 0.03124999999999999 | `# ??/16` | `0` | `0` | 1.5 ulp below 0.5; `floor(t + 0.5)` would show `1/16` |
| 0.031249999999999997 | `# ??/16` | `1/16` | `0` | half an ulp below 0.5, rounds up |

## Known deviations

Seventeen: six in rendering, five in wrapped text, three in text placement, one in `General` in
cells under 3 points on Windows and two in `rule_metrics`' lines. Four of those in wrapped text
are counted by group in `tests/test_wrap_lines.py` (`CAPTURING.md` §2 items 109 and 110). Two are
on Windows, in text under 8 points (`CAPTURING.md` §2 item 144), the second of them the fifth in
wrapped text, each counted on every run. A test that allows one names it with a
`# known deviation:` comment and the deviation's title.

No other row is known to differ. Such rows would be listed in `tests/test_captures.py` or the test
of their function and here, with the evidence, and counted on every run. Seventeen color rows of the
`colors` suite are skipped under `tests/test_captures.py: DISPLAY_FORMAT_COLOR_MISREPORTS`: Excel's
DisplayFormat API reports automatic black for them. Where the sheet was checked on screen it paints
the section color, as the package does (`CAPTURING.md` §2 item 21). Two cases have not been seen on
screen: text under `[Red]General` and text under a lone `[Red]`, which parses as that General. The
package colors both by the rule the screen shows for `[Blue]General` (item 60).

### Buddhist-year codes on the clipboard

This one concerns the clipboard only: a Buddhist-year code (`b`, `bbbb`) renders the Buddhist year without a width, as the sheet and `TEXT`
do at every width, while Excel's clipboard gives the plain year: `03` where the sheet shows `46`
(`letters`, `letters_upper`, `letters1904`; `CAPTURING.md` §2 item 35). The package follows the
sheet and does not model that medium; `full_text` says so, and the capture test compares these rows
with the plain year code, so a change on either side fails it.

### An elapsed code after a date code

An elapsed code after a date code is not modeled: `d [s].00` with half a second shows `0
4363200.50` in Excel, numbers no rule here explains, and the package shows the elapsed count (`0
0.50`). `[s]*-.00` has no capture (`CAPTURING.md` §2 item 42).
Minutes after an elapsed code are the same case: `[s] mm` shows `27 39600` at 13:30:27 (item 167).

### Other calendars and digits a language tag asks for

A tag's digits above its language's four ask for another calendar or other digits: `[$-1070409]yyyy`
is `2569` in Excel and `[$-D000409]0` has Thai digits. The package shows the language's names, the
Gregorian year and the digits `0` to `9`; `g`, the Japanese era, shows nothing. 190 of the 480 rows
of `language_calendars` on the Mac and 187 on Windows differ so (item 166).

### Tags Excel misreads

`[$-de_DE]`, `[$-german]` and `[$-wen-DE]` are no language's tags, and Excel shows January in March
under them and stray characters in other months; the package shows the viewer's names. `[$-407 ]`, with
a space, is no tag to Excel and German to the package (4 rows of `language_tags`, item 166).

### The system date's and time's names in a few regions

`[$-F800]` shows the system's long date with names of its own where Excel's month or day names are not
the system's: `Δευτέρα, 1 Ιανουάριος 2024` in Greece on Windows, where `mmmm` is `Ιανουαρίου`, `января`
in Russia, and on the Mac the days of Arabic, Urdu, Tamil and Hong Kong Chinese and the months of Māori. The
package shows the settings' names.

`[$-F400]` on the Mac has the half days of the region's own language tag: `p. m.` in Mexico, as under
`[$-80A]`, where `AM/PM` is `p.m.` in `TEXT`. The package shows those, but the settings' in English
and where the tag has `AM` and `PM`. That is what fits the captures, not a rule known to be Excel's, and these still
differ: Australia, and Britain and Ireland with a 12-hour time, show `PM` where the package shows the settings' `pm` or `p.m.`, and France
shows `PM` for a customized `pm`.

Reached only with settings of such a region (`CAPTURING.md` §2 item 169;
`tests/test_system.py`).

### Letters that are no code in TEXT, in a few regions

`TEXT` shows letters of another language beside codes, and the package reads a few of them otherwise (item 174): in Hungarian and
German a month's own letter after an hour as a minute (`h:mm A. M.`), in Greek and German a point beside
letters as a separator, in Czech and Hungarian `a./p.` as refused, and in Korean on the Mac `am/pm` in capitals.

### A point before AM/PM alone

`.AM/PM` is a number to Excel, `46087.PM`: the package shows `.PM` (item 167).

### A column of two characters or fewer

One Mac check of `wrap_lines` in a column so narrow (`tests/test_wrap_lines.py`, group `narrow`).

### AutoFit of a cell whose row would pass 409.5 points

For an upright Calibri 11 cell: on Windows under the Aptos Narrow 12 Normal font Excel's column is
1 or 2 pixels wider (11 rows of `wrap_capped`); on the Mac Excel's is 1 to 4 points narrower (22 rows, 11 under each Normal font).

### The Mac's rows within a few points of the maximum

The row model is 1 to 4 points taller than
Excel's (8 rows of `wrap_capped`: 384 where Excel fits 380 in Calibri 11, 399 against 398 in Arial
14 bold), past the heights its row captures cover (about 320 points).

### AutoFit of a wrapped text holding a tab or a carriage return on the Mac

17 of the 384 columns of `wrap_breaks` are a few points off (item 131); every row matches, and on
Windows every row and column.

### Comic Sans MS at 36 points on Windows

One size of one face: Excel for Windows draws Comic Sans MS at 36 points 2 pixels lower
than its row's ascent and descent place it, at every alignment (12 rows of `screen_vertical_more`,
item 138); the other 528 rows of that capture, the face's other sizes among them, match.

### `General` in cells under 3 points on Windows

Excel counts a `General` number's characters there by a digit a pixel wider than the `0`, so it keeps fewer of them than the package in a column of one
or two units: 120 of 1,728 captured rows at 1 to 2.5 points (`tests/test_captures.py:
TINY_GENERAL`, `CAPTURING.md` §2 item 144). From 3 points up every captured row matches.

### Text past 24 points on Windows, between Excel's font sizes

At 26, 28, 36, 48 and 72 points every glyph's width is captured. At another size over 24, such as 32 or 44,
`text_width`, `autofit_width`, `wrap_lines` and `autofit_height` estimate it by the face's own
proportions, which hinting moves by a pixel or more in some glyphs. Measured on the captured sizes with
that estimate alone (item 170): none of 2,028 rows of wrapped text at an ordinary column width
is a line off, and 332 of 5,408 (6%) are where a line ends within a pixel of the column's width; by family from
none to 19% (Haettenschweiler and Times New Roman; Arial 14%). Aptos Narrow, Arial Black, Calibri, Candara,
Consolas, Lucida Console and Tahoma have no such glyph,
but Aptos Narrow bold's middle dot and Candara's dagger.
`measured_fonts()` lists the sizes that are no estimate. Courier and MS Sans Serif, where the estimate
is clearly worse (60% and 18%, and a row at an ordinary width), wrap at the captured sizes alone.

### AutoFit of a wrapped, accented text in italic under 8 points on Windows

One of 360 captured columns is 4 pixels wider in Excel (`CAPTURING.md` §2 item 144); the rows all match.

### Placement: Candara centered below 11 points

Not a format row but a placement one: `vertical_metrics` puts Candara's baseline where its rows'
ascent and descent do, and on screen Candara text centered at 6, 7 and 9 points sits a point lower
(5 of 503 rows of `vertical_split.layout.tsv`, `CAPTURING.md` §2 item 94; listed in
`tests/test_vertical_metrics.py: SPLIT_MISSES`). Its top- and bottom-aligned rows at those sizes
are half a point lower, within the half point every placement is checked to, and from 11 points
every row matches.

### Placement: lines in text boxes at zoom 100

`drawing_baselines` places a text box's lines by one rule (`CAPTURING.md` §2 item 156) from a first
baseline fitted per face; each baseline it misses is a grid step off, a point on the Mac or a
pixel on Windows, and the misses are counted by face in `tests/test_shapes.py: MISSED`. On the
Mac: 8 of 1,910 captured baselines, 6 of them Comic Sans MS. On Windows: 306 of 14,114, of which
229 are Comic Sans MS (of its 472), which lies a pixel either way of the rule with no pattern by
size; no other face misses more than 22 (Calibri, of 852). Under a sheet gridline (item 159) one
Windows baseline of 90 misses, Calibri 11's sixth line, and none of the Mac's 90. Every baseline of item 156 on the Mac and 712 of
its 720 on Windows are placed.

### `rule_metrics`: doubles at whole screen sizes not captured

The rule misses a double underline at 57 of the captured screen sizes, which `tests/test_rule_metrics.py: RULE_MISSES` lists (70 of 369 rows):
the first line is drawn one to three screen points higher than the rule gives in Arial at most
screen sizes from 29, in Times New Roman at 14 sizes from 46, in Calibri from 80 and in Georgia at
128 and 144; in Arial at some sizes (36 to 40, 58 and 60, 80, 112, 136) the lines are also a
screen point thicker than `floor(P · yStrikeoutSize / em)`. Aptos Narrow 9 misses through its
accounting underline, drawn a point lower than its table gives. Neither a stricter fit, a fit in
the font's own units, nor a step of the single underline's thickness explains the higher lines.

### `rule_metrics`: screen sizes that are not whole

Excel draws the lines as at the nearest whole screen size (a half up) in all but 23 of 400 captured rows (`rules_zoom`, zoom 100 and 150;
`tests/test_rule_metrics.py: ZOOM_MISSES`), where a line sits a screen point off: Courier New at
several sizes and Calibri from screen size 51. At those sizes Courier New also draws its lines a
screen point lower at zoom 150 than at zoom 100, so they do not depend on the screen size alone.

## Between captured sizes: `rule_metrics`' rule

`rule_metrics` returns the lines Excel drew at every whole screen size captured (`rules_double` and `rules_courier`, `CAPTURING.md` §2 items 62
and 63), and matches every captured row the reader can take as whole lines. Elsewhere it computes
from the font's tables, with two known deviations (above: doubles at whole screen sizes not
captured, and screen sizes that are not whole).

Courier New's double underline gap has no closed form: it is captured at every screen size from 6
to 144, and `rule_metrics` raises `LookupError` outside that range rather than extend a table no
rule explains.

## Candidates (evidence needed before they become switches)

- `[$-x-sysdate]`: the canned format says `dd` but Excel displays the day without a leading zero.

Matched unconditionally as Excel semantics, not as quirks (no caller would want otherwise):
scientific zero rendering (`0` under `##0.0E+0` shows `000.0E+0`, every placeholder a zero;
`scientific` suite), the section-selection sign rules, the last `*` fill winning, `General`
inside a date section, and no subnormal numbers (a magnitude below 2.2250738585072014e-308 is
zero; `subnormal` suite).
