# Capturing Excel's output: regenerating and extending the suites

Section 2 records probe results in the order they were found; a later item that overturns an
earlier one notes it in both places. Section 3 describes the capture pipeline.

## 1. The 2023 capture

`tests/captures/capture2023.tsv.gz` (89,680 rows) is a 2023 clipboard capture made with an earlier
prototype that is not in this repository: openpyxl wrote one row per (value, format) pair with
the format applied to column A as a real number format, columns B and C carry `"<type> <repr>"` and
`repr(format)`; the workbook was opened in Excel for Mac, the cells selected and copied, and the
clipboard text saved. The clipboard text is the displayed text with padding spaces but without
column-width effects: `1234567.911` under `General` is in the file although it cannot fit a
column of the default width. So the clipboard is not `Range.Text`, and width needs a different
capture.

## 2. Driving Excel (Excel for Mac with AppleScript, Excel for Windows by capture jobs), and what each probe found

Excel 16.113.4's scripting dictionary (`sdef "/Applications/Microsoft Excel.app"`) has what the
capture needs on `range`:

| property | meaning |
|---|---|
| `string value` (read-only, `any`) | "Returns the text for the range": the `Range.Text` equivalent |
| `value`, `formula`, `number format` | read/write |
| `column width` | read/write, in characters, per column |
| `horizontal alignment`, `display format` | alignment and the effective display format object (its font color reflects number-format colors, item 5) |

and on `workbook`: `date 1904` (read/write). Commands `open workbook`, `close ... saving no`,
`copy range`, `autofit`.

**Running scripts against Excel for Mac.** The terminal that runs `osascript` needs macOS
Automation permission for Microsoft Excel; without it the first script fails with `-1743`.
What the scripts in `capture/` do, and why:

- scripts are non-interactive: `display alerts` off, no dialogs; every script that turns alerts
  off turns them back on before exiting, on the error path too (body wrapped in
  `try ... on error ... end try`, restore in both branches). The setting set from AppleScript
  persists until Excel quits (VBA's automatic reset applies only to macros), and while it is
  off Excel silently fails to open or repair files opened by hand;
- workbooks to be opened live inside Excel's sandbox container,
  `~/Library/Containers/com.microsoft.Excel/Data/Documents/xlformat/`, and are opened by that
  resolved path. Excel for Mac is sandboxed: opening a file anywhere else makes macOS show a
  "Grant Access" dialog per file, which a script cannot dismiss. Verified 2026-10-23: three
  workbooks built there opened and captured in 4.6 s, 0.9 s and 0.8 s with nobody at the keyboard, so no
  dialog was pending; the Launch Services fallback (`open -a "Microsoft Excel"`) was not needed.
  `capture/build/` keeps manifests, generated scripts and logs only;
- captures use the clipboard for width-less text; `capture/capture.py` saves the text clipboard
  before the run and restores it after, so anything copied meanwhile is lost;
- `CAPTURE_LOCALE` says which settings Excel was started under, for the scripts that depend on them. It
  is an environment variable, set by whatever starts Excel, that holds a JSON object: `region`, a tag
  (`{"region": "es-ES"}` beside an Excel started with `-AppleLocale es_ES`), and `regional_settings`,
  the individual settings given as further launch arguments; an en-US run has neither key. A suite
  captured in a region is refused under another (`capture/capture.py`, `capture/regional.py`).
  `capture/countries.py`, `capture/viewer_rules.py` and `capture/chart_axis.py` quit Excel and start it
  again in each locale, so they refuse to run unless the variable is set, which says that this Excel
  may be quit: `{}` is enough;
- Excel's dictionary claims many ordinary words as terms (`row`, `lines`, `clip`, `tab`, `text`
  behave unexpectedly inside a `tell` block); prefix script variables with `xl` and build output
  with ASCII 30/31 separators, never `tab`;
- a script operates only on workbooks it creates or opens by path, closes them without saving
  unless saving is the point, and never touches any other open workbook.

**Probe results (2026-10-23, Excel 16.113.4, macOS en_US).** Scripts: `capture/probe_behavior.applescript`,
`capture/probe_timing.applescript`, `capture/probe_file.applescript` and
`capture/probe_file_many.applescript`, which read the workbooks `capture/build_probe_workbook.py`
writes (items 8 and 9); raw output under `capture/build/*.out` (gitignored).

1. **`string value` is `Range.Text` and reflects column width.** In a new workbook, column
   width 6 versus 30: `-1` under `m/d/yy` gives `######` versus thirty `#`; `1234567.911` under
   `General` gives `1E+06` versus `1234567.911`; `1234.5` under `0.00*-` gives `######` versus
   `1234.50` followed by 35 dashes; `123456789` under `0.00` gives `######` versus
   `123456789.00`; text `hello world text` is returned whole at both widths (text never
   overflows); `123456789012` under `General` gives `1E+11` versus `1.23457E+11`.
2. **Width-less overflow is the clipboard's 255 `#`, not `string value`'s.** `string value` gives
   as many `#` as fit the column (30 at width 30), so the 255 of the 2023 capture is the
   clipboard rendering, equal to a 255-wide column (Excel's maximum). The library's
   `width=None` answer stays 255 `#`.
3. **Fill and overflow are glyph-measured, not character-counted.** 35 dashes at width 30, 53
   spaces in the accounting format at width 30, six `#` at width 5 for an overflowing number:
   Excel fills pixels with the glyph's advance width. Character mode will therefore differ from
   Excel on fill counts by design; Excel mode needs the glyph tables.
4. **Bulk reads work and are 75 times faster.** 1,000 cells: per-cell `string value` 16.8 s
   (16.8 ms each); `string value of every cell of range` 0.22 s; the multi-cell
   `string value of range "A1:A8"` also returns a list (unlike VBA's `Null`); `value of range`
   0.018 s; `copy range` plus `pbpaste` 0.034 s. Capture is bulk only.
5. **Number-format color is readable**: `color of font object of display format of range` gave
   `{0, 0, 255}` for `-1234.5` under `[Red]0.00;[Blue]-0.00` while the cell's own font color
   was black. Color capture goes through `display format`. `horizontal alignment` reports
   `general` for everything (the setting, not the resolved alignment), so alignment is derived
   by the library, not captured.
6. **Fonts.** Excel for Mac's standard font is Calibri 12; workbooks written by openpyxl have
   Calibri 11 as the Normal style, and `string value` and autofit in those workbooks use it.
   Column width to points in the Calibri 12 workbook: `points = 6 * width + 5` (width 1 → 11,
   8.43 → 56, 10 → 65, 30 → 185), so one width unit is a 6-point digit and padding is 5 points.
7. **Autofit measures text in width units.** Calibri 11 workbook, `General`: `1` → 1.33, `12` →
   2.33, `12345678` → 8.33, `12345678901` → 11.33 (digits are one unit each plus 0.33 padding);
   `-12345678` → 8.83 (`-` is half a unit); `1E+15` → 5.0, `1.23457E+11` → 11.0 (`E`, `+`, `.`
   are narrower than a digit); `hello world text` → 12.33 (16 characters); `TRUE` → 4.17. In the
   Calibri 12 workbook: `Tuesday, January 4, 2000` → 21.0 and `Sunday, December 3, 2000` →
   22.33, which matches what the sheet shows by hand. Every width-general value has its measurement in
   `tests/captures/width_general.measure.tsv`; that file is the seed for the Calibri 11 glyph table.
8. **Rounding at 15 digits.** Workbook `probe_halfdown.xlsx`, formats `0`, `General`,
   `0.0`:

   | value (exact binary) | `0` | `0.0` |
   |---|---|---|
   | 123451234512344.5 | 123451234512344 | 123451234512344.0 |
   | 123451234512345.5 | 123451234512345 | 123451234512345.0 |
   | 123451234512345.52 (…345.515625) | 123451234512345 | 123451234512345.0 |
   | 123451234512345.48 (…345.484375) | 123451234512345 | 123451234512345.0 |
   | 123451234512345.6 (…345.59375) | 123451234512346 | 123451234512346.0 |
   | 999999999999999.5 | 999999999999999 | 999999999999999.0 |
   | 1234512345123455.5 | 1234512345123460 | 1234512345123460.0 |
   | 1234512345123454.5 | 1234512345123450 | 1234512345123450.0 |
   | 1234512345123456.5 | 1234512345123460 | 1234512345123460.0 |
   | 12345123451234.5 | 12345123451235 | 12345123451234.5 |
   | 99999999999999.5 | 100000000000000 | 99999999999999.5 |
   | 2.5 / 0.125 / 1.0625 / 1234.5 | 3 / 0 / 1 / 1235 | 2.5 / 0.1 / 1.1 / 1234.5 |

   `General` shows `1.23451E+14` and friends for all large values (no information). Models
   tested against these 48 rows and the 1,695 float rows of the 2023 capture under `0`, `0.00`
   and thirty decimals (`capture/rounding_models.py`):
   - correct rounding of the exact binary value to 15 significant digits, ties up: fits every
     2023 row, fails 8 of the 48 probe rows (all values with 15 or more integer digits);
   - ties down at 15 digits, or truncation: fail both sets;
   - round the exact value to 16 significant digits, then to 15 with ties down: fits all 48
     probe rows, fails 23 2023 rows such as `0.1234512345123455` (exactly
     0.12345123451234550626…, which Excel shows as `…346`, so for small values the 16th digit is
     not what decides);
   - **hybrid, fits everything seen**: below 1e14 round the exact value to 15 digits with ties up;
     at or above 1e14 round to 16 significant digits first, then to 15 with ties down.
   **Grid run (suite `rounding_15digit`, 135 rows, script `capture/rounding_models.py`).** 14, 15
   and 16 integer digits with fractions `.25 .4999 .5 .5001 .51 … .59 .75` under `0`, `0.0`,
   `0.00`. Decisive rows: `12345123451234.25` under `0.0` shows `….2` and `.75` shows `….7`, so
   exact ties round **down** even below 1e14 (ties-up was wrong; the 2023 rows never contained
   an exact tie at the 16th digit). `123451234512345.51` to `.55` (exact `.515625` to `.546875`)
   show `…345` while `.56` (`.5625`) shows `…346`. Model failure counts, grid / 2023 floats:

   | model | grid | 2023 |
   |---|---|---|
   | exact value → 15 digits, ties up | 34 | 6 |
   | exact value → 15 digits, ties down | 18 | 0 |
   | exact value → 15 digits, ties even | 32 | 6 |
   | truncate to 15 digits | 64 | 281 |
   | exact → 16 digits (even) → 15 digits ties down | 2 | 11 |
   | hybrid: ties up below 1e14, 16-then-15-down above | 4 | 0 |
   | **best fit: ties down below 1e14; 16 digits then 15 ties down at or above** | **0** | **0** |

   **Superseded by items 15 and 16**: the 16-digit step fitted number texts openpyxl had rounded
   to 16 digits, not Excel. With exact inputs the rule is plain: the exact double rounded to 15
   significant digits with ties down, zero misses on every numeric row. `QUIRKS.md` carries the
   settled table.
9. **Formats Excel refuses in a file.** 21 formats the dialog rejects were each written
   with openpyxl into their own workbook and opened with alerts off. Seventeen made Excel refuse
   to open the file (`open workbook` fails with "Parameter error (-50)"): `0.00e+00`,
   `0.00e-00`, `##0.0e+0`, `0.00E+00;0.00e+00`, `0;0;0;0;0`, `[Red`, `0.00"`, `[Red][Blue]0`,
   `[>1][<5]0`, `@;@`, `0;@;0`, `yyyy 0`, `0 yyyy`, `0.00E+`, `# ?/`, `[hh]:mm:[ss]`,
   `General General`. These are `FormatError`. **Confirmed by hand**: after relaunching Excel,
   double-clicking one of these workbooks brought up the repair dialog ("We found a problem
   with some content in 'inv_01.xlsx'. Do you want us to try to recover as much as we can?"),
   so `-50` is Excel refusing the file with the dialog suppressed. What the recovered cell shows
   was observed later: General, the other cells keeping their formats (item 33). Four opened
   and rendered, so they are formats to match, not errors: `*-0*-` (two fills; the second one fills: `1235` then dashes), `e+` (`e`
   is a year code: `1234.5678` → `1903+`, `0` → `1900+`, `-0.5` → `#` run), `0.0.0` (the second
   point is a literal inside the decimal digits: `1234.5678` → `1234.5.7`), `0%E+0` (`%` is a
   literal here and does not scale: `1234.5678` → `1%E+3`, `-0.5` → `-5%E-1`). Setting
   `0.00e+00` through the AppleScript `number format` property (the dialog path) is accepted but
   the cell reads back as `General`.

   **Second run (same day, `capture/invalid.py`, 17 candidates, one workbook each from the
   container, no dialogs).** Refused, now `FormatError` with unit tests: `[Color57]0`,
   `[Color0]0`, `[]0`, `[abc]0`, `ss.0000` (four fractional-second digits), `yyyy @`, `0 @`,
   `@ 0`, `# ?/?/?`, `[>1]0;[>2]0;[>3]0` (condition in section 3), `[>1]0;[>2]0;[>3]0;@`,
   `0;0;0;[>1]@` (condition on the text section). Every refusal the parser had marked
   "unverified" is confirmed. Rendered, so behavior to match: `[Color 3]0` (Excel keeps it as
   `[Color3]0`, the space is dropped); `0 x` → `1235 x`, `-1 x` (a bare unknown letter is a
   literal); `x0` → `x1235`, `-x1` (the sign precedes the literal); `[Red]` alone is kept as
   `[Red]General`; `[>1]` alone is kept as `[>1]General` and shows General for values that pass
   the condition and a `#` run (`#########` at the probe's column width) for values that fail it:
   a lone condition that fails renders like an invalid value, not as General (the earlier prototype,
   not in this repository, rendered General here; captured width-less in `numeric_core` as `[>1]`, `[>100]0.00` and `[<0]0.0`).
10. **Pipeline validation.** `capture/capture.py capture2023_sample --diff-2023`: 1,993 rows (every
    45th of the 2023 capture, all 152 formats) rebuilt with openpyxl, captured with `copy range`
    plus `pbpaste`: **0 differences**. The clipboard method is reproduced exactly and the 2023
    build and 16.113.4 agree on every sampled row.
11. **`width_general` captured**: 58 values × (clipboard + 17 widths) = 1,044 rows plus 58
    autofit measurements, in `tests/captures/width_general.tsv` and `.measure.tsv`. First reading of
    the data: General drops decimals one at a time (rounding; `999.9999999` becomes `1000` as
    soon as one decimal is dropped) until the text fits; when the integer part itself does not
    fit, scientific with as many mantissa decimals as fit, down to `1E+07`; when not even that
    fits, `#` to the width (`####` at width 4, `##` at 2). Values below one reduce to `0` rather
    than overflow (`0.000123` at width 4 is `0`, at width 5 `1E-04`, at width 6 `0.0001`).
    Negative values need one more unit for the sign (`-12345678` is `######` at width 5 where
    `12345678` is `1E+07`). Booleans overflow to `#` like numbers (`TRUE` at width 3 is `###`);
    text never does. The exact reduction rule was derived from this file (item 23).
12. **Conditions and rounding (2026-10-24, suite `conditions_rounding`, 187 rows, 11 formats).**
    The hypothesis "a condition sees the value after rounding to the section's precision" is
    false: `[=0]"zero";0` shows `0` for 0.001 and `[<>0]0;"zero"` shows `0` for it, so the
    unrounded value is compared. Two sign rules came out instead. The "everything else" second
    section drops the sign when the failing range can only hold non-positive values
    (`[>0]0;"neg"` shows `neg` for -0.001; `[>100]0.00;0` shows `-1`). A lone `[<=0]` section
    whose rendering of a negative value rounds to zero shows General of the magnitude
    (`[<=0]0` shows `0.001` for -0.001 and `-1` for -0.5; `[<=0]0.0` shows `0.001` for -0.001 and
    `-0.1` for -0.05), while `[<0]0`, `[<1]0`, `[>=-1]0`, `[<=0]0;0` and `0;[<=0]0` all show
    `0`. Both are implemented as observed; the second is narrow (one section, `<=`, bound 0)
    and its mechanism is unknown. The four `[<=0]0` known deviations are gone.
13. **Clock boundaries (2026-10-24, suite `clock_boundaries`, 186 rows).** Ten half-second times
    built four ways (sum of fractions, nested products, total seconds, and on serial 44927)
    under `ss`, `[mm]:ss`, `h:mm:ss`, plus 66 serials under `m/d/yy General`. For fractions
    below one day, three of the four constructions give the same double and Excel agrees with
    `((frac*24)*60)*60` rounded half-up in every case but one (`06:30:30.5` as a sum of
    fractions rounds up where its neighbor, one ulp away, rounds down). On serial 44927 plus a
    time, Excel rounds `.5` down in seven of ten cases regardless of the sign of the exact
    distance from the half (+1.1e-7 s rounds down, +2.2e-7 s rounds up). Nine candidate
    computations were tried (direct, nested, fraction-first, peeled hours/minutes/seconds,
    millisecond-first, single precision); the best, fraction-first nesting, fits 248 of 264
    seconds-bearing rows across the suites and is what the package uses; the 21 remaining rows
    (7 values x 3 formats) are known deviations. The leaked `General` noise is a step function of
    the serial (`0.5` to 100, `0.499999999` from 200 to 3000, `0.500000038` at 5000 to 7000,
    `0.49999996` at 10000 to 15000, `0.500000117` at 20000 to 30000, `0.499999803` from 36526 to
    200000, `0.500002317` at 500000, `0.499997288` at 1e6 to 2e6, `0.500017405` at the limit): the
    size of double rounding error on total seconds, but no formula tried (multiplying by 86400
    or by 24, 60, 60 in any order; dividing by 1/86400, 1/1440 or 1/24; from the fraction or the
    whole serial) reproduces it. Those 54 rows plus the 24 in `datetime` stay known deviations.
    **Resolved by items 15 and 16**: the noise is the peel of day, hour, minute and second from
    successive fractions of a biased serial, and the half-second misses were doubles openpyxl had
    written with 16 digits.
14. **Fraction formats refused in a file**: of 22 candidate fraction formats, only
    `#,##0.00 ?/?` (a decimal point before the bar) is refused; `?/?`, `0/0`, `#/#`, `0 0/0`,
    `# ???/1000`, `?/?%` and `# ?/?;(# ?/?)` all render. `%` scales in a fraction section
    (`-0.5` under `?/?%` is `-50/1%`), unlike in a scientific one.
15. **Formula-written boundary cases (2026-10-24, suite `clock_formulas`, 642 rows; comparison
    script `capture/formula_diff.py`).** Every boundary value of `clock_boundaries` and
    `rounding_15digit` written twice: as the constant and as a formula with literals of at most
    15 digits (`=44927+(6*3600+30*60+30.5)/86400`, `=123451234512345*10+5.25`) that Excel
    evaluates in IEEE arithmetic, so the formula's double is exactly Python's (`Case.formula`;
    the tag carries `formula:` plus the text, the schema is unchanged). First capture: 16 of 210
    constant/formula pairs differed, and the formula rows contradicted the package on 71 rows.
    Taking the formula rows as truth, a brute-force fit over operation orders, scored against
    the leaked `General` seconds (nine digits per row over 66 serials) and every date and time
    row in every suite, gave Excel's clock arithmetic exactly (`ARCHITECTURE.md` §7):
    `d = x + (0.5/scale)/86400`, then day, hour, minute and second peeled from successive
    fractions and truncated; elapsed codes `floor((x / (1/86400) + 0.5/scale) / unit)`; a
    `General` token shows the biased seconds before truncation. Zero misses on 41,266 date and
    time rows. The 59.5-second rows separate `x / (1/86400)` (59.5) from `x * 86400`
    (59.49999999999999); the day-44927 rows separate a bias in days from a bias in seconds. The
    number display rule is likewise plain: the exact double rounded to 15 significant digits
    with ties down, zero misses on 69,690 numeric rows; the 16-digit step of item 8 was an
    artifact of item 16. After the recapture of item 16 the 210 pairs agree in every case.
16. **openpyxl writes floats with 16 significant digits (suite `parser_check`, 600 rows).**
    `openpyxl.compat.strings.safe_string` formats numbers with `"%.16g"`, so for about half of
    all floats the text in the file denotes a double one ulp from Python's (1,240 rows across
    the suites at the time, 456 of them in the 2023 capture, which used the same writer). The
    suspected parser error does not exist: `parser_check` writes 100 values both as the
    16-digit text and as `repr` and reads the loaded significand back bit-exactly through
    `=INT(B*2^P/2^30)` and `=B*2^P-INT(B*2^P/2^30)*2^30` (exact in IEEE arithmetic, shown
    exactly by `General`); all 200 loaded doubles are the correctly rounded parse of their
    text. Fix in `capture/build.py`: floats are written as `repr(value)` text with
    `data_type = "n"` (`Case.written` overrides the text), recorded as `numbers: repr` in the
    suite header; `tests/test_captures.py` compares suites without that header against
    `float("%.16g" % value)`, the double Excel actually loaded. Recaptured with exact texts:
    `datetime` (0 of 3,630 texts changed), `clock_boundaries` (4 of 186), `rounding_15digit`
    (18 of 135), `clock_formulas` (22 of 642). Known deviations went from 99 to 0.
17. **Negatives that round to zero (2026-10-24, suite `lone_zero`, 96 rows, 12 formats × 8
    values).** The model holds: Excel renders a negative as its magnitude plus a
    minus sign, and when the magnitude renders as zero it renders the positive magnitude again
    from section selection onward. `[<=0]0` shows `0.001` for -0.001, `[<=0.1]0` shows `0.3`
    for -0.3 (the re-rendered 0.3 fails the lone condition and falls to General), `[<=0.5]0`
    shows `0`, `[<>0]0` and `[=0]"zero";0` show `0`, `[<=0]0.0` shows `0.04` for -0.04;
    `[<0]0` and `[<=-0.2]0` show `0` because their sign was dropped before rendering, so there
    is nothing to re-render. One new fact: when both conditioned sections of a two-section
    format fail (`[<=0]0;[>1]0` with 0.3, or with -0.3 after the re-render), Excel shows a `#`
    run, not General; a lone failing condition still falls to General. The narrow
    `_lone_zero_admitting` rule (since removed) is replaced by the general re-render step in `_render.py`.
18. **Fraction rules against exact texts (2026-10-24, `fraction` recaptured: 0 of 2,205 texts
    changed).** With every fraction row (2,205 plus the 5,310 of the 2023 capture) scored, the
    15-digit rounding of the value before the denominator search changes nothing and was removed.
    The plain rules for the fixed-denominator numerator do not fit: `1.15` under `# ?/10` shows
    `1/10` although `1.15 * 10` is exactly 11.5 in double arithmetic (so the double product rounded
    half-up gives `2/10`), while `1.515` under `# ??/100` shows `52/100` although the fraction
    part times 100 is 51.49999999999999 (so the fraction-part product gives `51/100`); `1.115`
    shows `12/100` and `0.15` shows `2/10`. Half-up on the exact product with the tolerance
    `5e-18 * D**2` fitted all 7,515 rows of the time (superseded by item 22). The whole part
    of a value with 15 or more integer digits is rounded half-down (`123451234512345.9` under
    `# ??/??` shows `123451234512346 29/32`); without it 12 rows fail.
19. **Section selection with a conditioned second section (2026-10-24, suite
    `selection_fallback`, 40 rows, 5 formats × 8 values).** `[<=0]0;[>1]0;0.0`: a value failing
    both conditions takes the third section (`0.3` shows `0.3`). `0;[>1]0`: the unconditioned
    first section takes positives only; `0` and negatives show a `#` run (`0;[>1]0;0.0` sends
    them to the third section with the sign kept: `-0.3`, `0.0`). `[>1]0;0;0.0`: after the
    failed condition the second section is the negative one (`-2` shows `2`, sign dropped) and
    the third takes zero and the positives that failed (`0.3` shows `0.3`, `0` shows `0.0`),
    whereas with two sections (`[>100]0.00;0`) the second is "everything else" with the sign
    kept. `[<=0]0;[>1]0;"else"` confirms the re-render of item 17 (`-0.3` shows `else`).
    `_render.py: select` was rewritten from this table.
20. **`capture2026` (2026-10-24, 89,680 rows, Excel 16.114).** All cases of the 2023 capture
    rebuilt with exact number texts and captured in 3.1 s of Excel time. `capture/diff_captures.py`
    compares two suites row by row and classifies a difference as `text16` (the older suite wrote
    16-digit texts and the value's double differs under them) or `drift` (Excel build or method).
    Result: **zero differences** in 89,680 rows. The 456 rows whose 2023 double was a neighbor
    of Python's displayed the same text, and Excel 16.114 agrees with the 2023 build on every
    case. Both files stay, full-tier only.
21. **Colors (2026-10-24, suite `colors`, 170 rows).** Bulk reads do not work:
    `color of font object of display format of every cell of range` returns `missing value` for
    every cell (`capture/probe_color_bulk.applescript`), so the capture template loops over the
    cells of column B with one Apple event each, about 10 ms per cell (170 cells in 4.5 s with
    the text capture). `Suite.colors` switches the loop on; the TSV stores `RRGGBB`; a cell with
    no section color reads `0,0,0`. Agreement on 155 rows: the eight names, all 56 indices
    (`src/xlformat/_palette.py: DEFAULT_PALETTE` is the legacy palette, confirmed value by
    value; `Color25` = `Color11` and other duplicates included), `[color 3]` and `[COLOR3]` as
    `Color3`, color in sections 2 to 4, color with conditions in either order (`[<0][Red]` is
    kept as `[Red][<0]`), `[Red]` alone and `[Red];[Blue]` (kept as `[Red]General;[Blue]General`),
    scientific, fraction, date, elapsed and percent bodies, and the re-rendered `-0.3` under
    `[Red][<=0]0;[Blue]0` in blue. Fifteen rows read as automatic black where the section has a
    color, in three patterns: a value of exactly zero rendered by section 1 or 2 (`[Red]0` with
    0; `[Red][<0]0;[Blue]0` with 0; `[Green][=0]"zero";[Red]0` with 0), while zero in the third
    section is colored (`0;0;[Green]0`); text or a boolean through a colored text section
    (`[Cyan]@`, `0;-0;0;[Magenta]@`); and a `#` run (`[Red]m/d/yy` with -1234.5). Checked by eye on the
    sheet (2026-10-24): B9 (zero under `[Red]0`) is red, B132 (`abc` under `[Cyan]@`) is cyan and
    B147 (the `#` run under `[Red]m/d/yy`) is red. **The DisplayFormat font color is unreliable
    for exactly these three cases**: zero rendered by section 1 or 2, text and booleans through a
    colored text section, and `#` runs; the sheet paints the section color and so does the
    package. The fifteen rows are skipped under `tests/test_captures.py:
    DISPLAY_FORMAT_COLOR_MISREPORTS`; a future color capture needs another source for them. Two
    more joined the list with item 60: text under `[Red]General` and text under a lone `[Red]`,
    which parses as that General. The screen has shown neither; the package colors both by the
    rule the screen shows for `[Blue]General`.
22. **Fixed-denominator numerators at half steps (2026-10-24, suite `fraction_ties`, 237 rows).**
    For D in 10, 100, 1000, 16, 7, 3 and whole parts 0, 1, 12, 1000, doubles whose fraction part
    times D sits a measured number of ulps below or above a half step (the tag records the
    distance; whole parts above zero reach only coarse distances, so the generator varies the
    numerator k to land near each target), plus exact binary ties for D in 2, 4, 8, 16, 32 (all
    round up). Exact texts. Models scored on these and on every other fixed-denominator row
    (7,770 in all): the current rule (half-up on the exact product with the tolerance
    `5e-18 · D²`) misses 32, all in this suite; half-up on the double product `x·D` misses 98;
    half-up on the fraction part times D misses 30; a tolerance of c ulp of `k + 0.5` misses 11
    at best (c = 2); comparing after rounding the scaled fraction to 15 digits misses 33. The
    threshold is relative, not a number of ulps: two rows in the same binade with the same
    deficit (`0.9499999999999997` and `0.8499999999999996` under `# ?/10`, both 3.55e-15 below
    the half) round opposite ways, up for 9.5 and down for 8.5. Half-up on the double product of
    the fraction part with a tolerance of `c · 2⁻⁵² · (k + 0.5)` for c between 1.7 and 1.8 misses
    exactly one row (`0.03124999999999999` under `# ??/16`, 1.5 ulp below 0.5, rounds down);
    division by `1/D` instead of multiplication changes nothing. Decision: the
    current tolerance stayed and the 32 rows were known deviations.
    **Resolved 2026-10-25 by a larger capture of half-step values**, included as
    `fraction_threshold` and `fraction_random`. The rule, with `W = floor(x)`
    and `f = x − W` exact: `f' = fl(f · (1 + 2⁻⁵²))`, `t = fl(f' · D)`, numerator `floor(t)`
    plus one when `t − floor(t) ≥ 0.5`. Only DBL_EPSILON fits (window 0.995 to 1.005 times
    `2⁻⁵²`: `0.7504999999999997` under `# ???/1000` rounds up, `0.09374999999999997` under
    `# ??/16` rounds down); `2⁻⁵³` misses 172 rows, `2⁻⁵¹` 377; nudging `x` instead of `f`
    misses 105, nudging after the product 52, dividing by `1/D` 29; phrasing the half-up as
    `floor(t + 0.5)` misses 17 rows at k = 0 where `t + 0.5` rounds up to 1. The nudge adds
    `round(m)` ulps of `f` for a mantissa `m`, one below 1.5 and two above, which is the
    non-monotone pattern no tolerance fitted. The two suites (Excel 16.114, `repr` texts, full
    tier only):
    `fraction_threshold` (710 rows: k = 0 ladders for D = 2 to 32, every k of D = 16, a D = 1000
    sweep, whole parts 0, 1 and 12, each value as text and as a formula `=(mh·2^27+ml)·2^e`
    pinning the double; all 353 pairs agree) and `fraction_random` (30,300 rows: 3,000 doubles
    log-uniform over [1e-3, 1e6] under ten fixed-denominator formats plus 300 doubles within ten
    ulps of a half step; the texts were predicted before the capture and matched on every row).
    Scored over 38,904 fixed-denominator rows of every suite: the new rule misses none, the
    tolerance missed 484. `_fraction.py: fixed_numerator` carries the rule; the 32 known
    deviations and `capture/fraction_models.py` (since removed) are gone. The free search was scored against
    6,351,456 rows of 2023 captures that are not in this repository: the continued-fraction walk misses none,
    SheetJS's mediant walk and `limit_denominator` miss about three million each.
23. **Width, character mode (2026-10-24; suites `width_fill`, 1,650 rows at widths 3, 6, 9, 12
    plus the clipboard, and `numeric_core_width`, 32,832 rows at widths 6, 10, 14).** The General
    reduction was derived from the 986 `width_general` rows: decimals drop one at a time with
    half-up rounding and trailing zeros stripped (`1234.5678` at width 6 is `1234.6`); the rounded
    integer is shown when it fits (`1234567.891` at width 7 is `1234568`, preferred over
    `1.2E+06`); when the integer part does not fit, scientific notation keeps as many mantissa
    digits as fit down to `dE+ee` (`12345678` at width 5 is `1E+07`); a value whose unconstrained
    form is scientific stays scientific (`1E+15` at every width) and, when not even `dE+ee` fits,
    shows `0` below width 5 if it is below one and `#` otherwise (`1E-100` is `0` at width 4 and
    six `#` at width 5); below one, a decimal whose digits all round away goes scientific if that
    fits and shows `0` (`-0`) otherwise (`0.000123` at width 5 is `1E-04`, at 4 is `0`; `-1.5E-07`
    at width 5 is `-0`), and a decimal that carried into a new power of ten (`0.00005` at width 6
    as `0.0001`) or shows fewer significant digits than the scientific form that fits
    (`0.0000002` against `1.5E-07` at width 9) loses to it, while `0.99999` at width 6 is `1`.
    Booleans overflow like numbers (`TRUE` at width 3 is `###`), text never does, except through a
    section with a `*` fill (`@*-` with `Hello World` at width 6 is `#`). A negative whose
    `General` reduces to zero drops its sign when literals surround it (`General"x"` with -0.001 at
    width 6 is `0x`, `( General )` is `( 0 )`) and keeps it when bare (`-0.05` at width 3 is
    `-0`). Excel's `#` count is glyph-measured (`#`, `##`, `###`, `####`, then six at width 5 and
    seven at 6 in Calibri 11); character mode shows `width` of them and the test equates `#` runs.
    Glyph slack and tightness: Excel fits `1,000.0` in width 6 and `-12345678` in 8.43 and
    overflows `10000%` at width 6 because `,` `.` space and `-` are narrower than a digit and `%`
    is wider; the test skips such rows (2,224 + 11 + 16) as Excel-mode evidence. Result: every
    other width row passes (986 + 1,639 + 30,608).
24. **Glyph advances (2026-10-24, suites `measure11` and `measure12`, 523 texts each).** Every
    printable ASCII character in runs of 1, 2, 5 and 10, the digit pairs, month and day names in
    full and abbreviated, `AM`, `PM`, `E+07`, `####` and a dozen mixed strings, each autofitted
    in its own column (CAPTURING.md item 7 method) with the column width read back in units and in
    points (`width of range`), in an openpyxl workbook (Calibri 11) and one whose Normal style is
    Calibri 12 (`Suite.font_size`). Points are whole numbers; units and points obey
    `points = 6 · units + 5` at both sizes, so the maximum digit width is 6 points for Calibri 11
    and 12 alike. The autofit width is the floored sum of the glyph advances plus 7 points; a
    glyph's advance is the ten-run less 7 over 10. Advances are hinted per size: digits 6 at both,
    `.` `,` `:` `i` 3 at both, `-` `(` `)` 3 then 4, `+` `E` `#` `a` 5 then 6, `/` 4 then 5, `%` 8
    then 9.1, `W` 10.1 then 11.1, `M` `m` 9.1 then 10.1. Taken then for hinting per size, these
    went into per-size tables (`_glyphs_calibri.py`, since removed); item 82 found one em
    fraction per glyph, rounded half up at each size, gives them all, the tenths being
    autofit's bonus (the digit, 1038/2048 em, is 5.58 and 6.08 points, 6 at both).
    `capture/glyph_fit.py` fitted the tables: 518 of 519 texts exact at each size (the
    exception at 11 and the two at 12 are the long day-name strings, one point off). The space
    is ambiguous in the autofit data (2.0 to 2.4 fit the mixed strings equally); the accounting
    fills decide it (item 25). A blank text autofits to the default width and is ignored.
25. **Excel mode against every width row (2026-10-24).** Column budget `6 · w` points with `w`
    the snapped width (`round(6w + 5) − 5` points); fit when the measured text is at most the
    budget: `1,000.0` (36) fits width 6, `-12345678` (51) fits 8.5, `10000%` (38) overflows 6.
    The `#` run holds `floor(budget / advance('#'))` characters: 1, 2, 3, 4, 6, 7 at widths 1 to
    6 in Calibri 11, all 5,254 overflow rows. The `*` fill repeats `floor((budget − text) /
    advance)` times: 35 dashes at width 30 in Calibri 12; the accounting format's fills at widths
    6, 10 and 14 pin the space advance at 2 points (12 fill spaces around 11 points of text in
    36) and show `_x` pads and `?` blanks measuring as spaces. `General` alone does not use the
    glyph measure: it reduces by characters against the width in units, a leading minus counting
    half (refined in items 27 and 29: the minus costs its own advance in digits, which is half
    only at Calibri 11, and a glyph test decides the last resort) (`-1234.6` and `1,000.0` both
    measure 36 points at width 6, Excel reduces the first and keeps the second; `-12345678` shows at 8.5; `-2E-07` needs 6, `-1.5E-07` needs 8); all 1,107
    shown General rows fit that budget and none is reducible further. Among literals the General
    token's budget is the units less the literals' and the sign's advances in digit units (`( `
    and ` )` cost 1.67: `( 1234 )` shows at width 6, `( 12345 )` is `#`, `( 0.125 )` becomes
    `( 0.13 )`), and the scientific form of a value whose integer part does not fit is admitted
    without the sign's cost (`-1E+05x` at width 6) while a value that rounds to zero pays it
    (`-0.001` shows `0x`). Text overflows only through a section whose `*` fill follows it
    (`@*-` with `Hello World` at width 6 is `#`, `*-@` shows the text). Result: 35,174 width rows
    in `width_general`, `width_fill` and `numeric_core_width` pass in Excel mode with no skip, the
    2,251 glyph-slack rows included; character mode is unchanged.

26. **Calibri at 9, 10, 14 and 16 points (2026-10-25; suites `measure9`, `measure10`,
    `measure14`, `measure16`, 523 autofit texts each; `space_fill9` to `space_fill16`, six suites
    of 200 rows, one per measured size including 11 and 12; `width_general14`, 1,044 rows).**
    The item-24 method at four more Normal-style sizes (`Suite.font_size`), each one Excel run
    of about 19 s for the autofit of 523 columns. The autofit padding is 7 points at every size
    (`2 · points(5 digits) − points(10 digits)`, the same for all ten digits), the maximum digit
    width is 5, 5, 6, 6, 7 and 8 points at 9, 10, 11, 12, 14 and 16, and the column obeys
    `points = MDW · w + 5` at every size (`column_points` headers: width 6 is 35, 35, 41, 41, 47
    and 53 points; 8.43 at 14 is 64). `capture/glyph_fit.py` now loops over every
    `measure*.measure.tsv`, reads the size from the header and derives the padding from the digit
    runs; 515 of 515 space-less texts are exact at every size, and of the four spaced texts the
    two long day-name strings are one point off at every size, as before. Hinting per size
    again: `-` is 3, 3, 3, 4, 4, 5; `%` 6, 7, 8, 9.1, 10, 11; `W` 8.1, 9.1, 10.1, 11.1, 12.1,
    14.1; `.` 2, 3, 3, 3, 4, 4; so the tables at 9 and 10 share the digit width and differ
    elsewhere. **The space** cannot come from autofit (item 24), so each size has a `space_fill`
    suite: the two accounting formats, `0* ` and `* 0` over ten values at widths 6, 10, 14 and
    20 plus the clipboard. The fit script renders those 160 width rows through `xlformat` in Excel
    mode with every candidate advance from 1.0 to 8.0 in tenths and keeps the one that matches:
    a single candidate matches all 160 rows at every size, 2, 2, 2, 3, 3 and 4 points (the 11- and
    12-point values agree with the item-25 reading from `numeric_core_width`). `_measure._advances`
    uses any measured table and scales the nearest one, larger on a tie, for other sizes.
    **Validation**: `width_general14` passes in Excel mode on all 986 width rows with the Calibri
    14 table; General's character budget holds at the new size, including one row that differs
    from Calibri 11: `-12345678` at width 8.43 fits at 11 (the column snaps to 8.5 units, 56
    points) and reduces to `-1.2E+07` at 14 (64 points is 8.43 units of 7, below the 8.5 the sign
    and eight digits cost). Nothing in the model changed for the new sizes.

27. **General at every whole-point width (2026-10-28; suites `general_points9`, `11`, `12`, `14`,
    `16`, the 58 `width_general` values at every point from MDW + 5 to 100 points, 25,984 width
    rows; `general_literals_points`, the same values under `General"x"`, `( General )`,
    `"$"General`, `General" units"` and `General;-General` at every point from 11 to 100 at
    Calibri 11, 26,100 width rows).** The earlier General suites use whole dialog widths, where
    a character count and a glyph measure agree; columns read from files are mostly fractional
    (an openpyxl `8.43` is 7.67 units). The earlier model missed 158 bare rows and 637 among
    literals, all now matched:
    - When no reduced form fits by characters, the shorter of the rounded integer and the
      one-digit scientific form shows if its glyph measure fits the points budget: `1E+06` is
      28 points and shows at 4.67 units (28-point budget), `-1E+06` at 5.17, `1E+100` at 5.67,
      `1E-100` (a value below one: always the scientific form) at 5.33. On a tie the format
      `General` keeps the integer (`12345` at 4.67 is `#####`: 30 points) while a General
      section takes the scientific form (`( 1E+04 )` at 6.33, `1E+04` under `General;-General`
      at 4.67). This also explains the earlier model's "scientific form admitted without charging the sign"
      among literals (`-1E+05x` at width 6: 36 points of 36), which is removed.
    - A leading minus costs its own advance in digits: 3 / 6 at Calibri 11 (the earlier model's half unit),
      4 / 6 at 12, 4 / 7 at 14, 5 / 8 at 16; at x.57 units the cost at 14 ties the width, so
      cost and budget are compared rounded to nine places (as is `8.17 − 25 / 6` = 4, which fits
      `3.14 units`).
    - Among literals, with less than one character left, a value from 0.0001 to under 10 shows
      `0` (`( 0 )` for -1.5 and -0.05 at 2.67 units, where the sign takes the last half unit;
      `0` for -1.5 under `General;-General` at width 1) and any other value shows nothing
      (-12345678 and -1.5E-07 are `###`; only -1.5E-07 decides the lower bound, which is
      General's existing 0.0001 threshold). A General that reduced to zero drops the sign and
      a `-` literal just before it; bare General keeps `-0`.
    - Every General text passes the glyph test as well (`0 units` is `#` at width 1).
    Character mode: 2 rows of `general_literals_points` where Excel's literals cost less than a
    character each leave room that character mode does not have (`( 0 )` for -1.5E-07 at width
    5) are skipped as glyph slack.

28. **The column model (2026-10-28; suites `column_file9` to `column_file16`, 137 widths
    written into the file as `<col width>` by openpyxl and a column without one, 19 cases each, at the six measured
    sizes; `column_default_base10_11`, `column_default_base10_14`, `column_default_dcw12_11`,
    `column_default_dcw843_14`, a column without `<col>` under those `<sheetFormatPr>`
    settings; `column_narrow11`, `column_narrow14`, dialog widths below one unit set by the
    script; `limits`, fills and `#` runs near 255 characters).** The script reads back each
    column's `column width` and `width` without setting it (method `file_width`, or
    `file_default` for no `<col>`; the header's `width_source: file`, `sheet_format`).
    - Points of a file width: `trunc((256 · w' + trunc(128 / MDW)) / 256 · MDW)` with
      `w' = trunc(256 · w) / 256`, ECMA-376's pixel formula with MDW in points: 828 of 828
      columns at Calibri 9, 10, 11, 12, 14 and 16, including widths placed just past a half to
      separate it from rounding half down (which misses 6 to 8 per size) and the formula
      without the 1/256 step (one miss at 14). openpyxl's `8.43` is 51 points at Calibri 11,
      `60` is 360, `3.7109375` is 22.
    - A column without `<col>`: `baseColWidth · MDW + 5` points when `defaultColWidth` is
      absent (openpyxl writes `baseColWidth="8"` only): 53 points at Calibri 11 and 12, the
      dialog showing 8.0, not 8.43; `baseColWidth="10"` is 65 points. A present
      `defaultColWidth` is an ordinary file width (12 is 72 points, 8.43 is 51).
    - The dialog shows `(points − 5) / MDW`, and `points / (MDW + 5)` below one unit (3 points
      is 0.27 at Calibri 11), to two decimals half up (1.125 shows as 1.13 at 16).
    - Below one unit a width set in the dialog is `round(w · (MDW + 5))` points (0.09 is 1
      point at Calibri 11). A column too narrow for one `#` shows nothing for a number, a date,
      a boolean, a literal or a text through `@*-`; the General format shows one `#`, and a
      one-character result even where its glyph does not fit (`1` for 1 and 0.5 in a 1-point
      column; 12 and -1 are `#`).
    - A `#` run is at most 255 characters (1529 points at width 254 hold 304), and a text
      that would exceed 255 characters with its `*` fill shows a `#` run instead, text too
      (`* 0` with 1 at width 86: 255 spaces and the digit make 256; `@*-` and `*-@` with `abc`
      at width 130). A number whose text exceeds 255 characters is 255 `#` without a width
      (`1E+300` under `0`, 301 digits). Read with `string value`; whether the screen shows the
      same is not yet checked.

29. **Cell font different from the Normal font (2026-10-28; suites `cell_font`, 132 cases in
    Calibri 9, 10, 12, 14 and 16 cells and Normal-style cells of a Calibri 11 workbook at every
    whole point from 11 to 100; `general_cell_font`, the `width_general` values in those cell
    fonts at the same widths; `cell_font_numeric`, every `numeric_core` case in Calibri 9 and 14
    cells at widths 6, 10 and 14, 65,664 rows; `general_zero_sign`, 8 formats with 5 negatives
    at every point from 11 to 50 at Calibri 11).** A case's `font` is set on its cells and its
    tag ends in the font's label (`[Calibri 14]`; `[normal]` for the Normal style). Probe first
    (Calibri 9, 14, 16, 11 bold, italic and bold italic cells, 13 widths): budget and units from
    the Normal font with the text measured in the cell font matched every non-General row;
    everything in the cell font or everything in the Normal font failed 111 to 172 rows per
    size. Rules, all rows matched:
    - The column (unit, points, budget) comes from the Normal font; fit, `#` and fill counts
      measure the text in the cell font: eight digits fit width 8 at Calibri 11 and are `######`
      (seven-point `#`, 48 points) in a Calibri 14 cell.
    - General counts characters against the budget in the cell font's digits (36 / 5 = 7.2 at
      Calibri 9: `1234568` at width 6) and a leading minus by the cell font's advance (5 / 8 in a
      Calibri 16 cell: `-12345678` at width 10 is `-1E+07`, the last row the half unit missed).
    - Only the plain General format, and the empty format, keep `-0` and charge the minus inside
      the General text; `[Red]General`, `General;General`, `@`, `@" x"` and `[>100]0.00`
      (reached through a failed condition) render the magnitude after a sign piece, so -0.05 at
      1.5 units is `-0` under `General` and `0` under the others, and -1.5 at width 1 is `0`
      under them (less than one character left, General's 0.0001-to-10 rule). In a Calibri 14
      cell at width 1 a value below 0.0001 gets no form under plain General either (`1E-05` is
      `#`; 6 points of a 7-point digit).
    - Autofit measures in the cell font with the same 7-point padding, so style tables can be
      measured in a workbook whose Normal style is the regular face (Calibri 11 bold: 515 of 515
      space-less texts exact). A Calibri 14 cell in a Calibri 11 workbook autofits one point
      wider than in a Calibri 14 workbook on 14 ten-runs of glyphs with a tenth (readback through
      other column units), so tables are measured with the Normal style in the same family and
      size.
    Character mode skips cell-font rows (characters of another font than the column's).

30. **Bold, italic, bold italic and Aptos Narrow (2026-10-28; 42 `measure_<family>_<style><size>`
    suites of 523 autofit texts and 42 `space_fill_...` suites of 200 rows, for Calibri bold,
    italic and bold italic and Aptos Narrow in all four styles at 9, 10, 11, 12, 14 and 16;
    validation suites `cell_font_styles` and `general_cell_font_styles`, styled and Aptos Narrow
    cells in a Calibri 11 workbook at every point from 11 to 100, and `column_file_aptos_narrow11`,
    `general_points_aptos_narrow11` and `numeric_core_width_aptos_narrow11` in an Aptos Narrow 11
    workbook).** The Normal style is the regular face of the family at the size (written without
    the theme scheme for Aptos Narrow, so Excel does not substitute the theme's Calibri; the
    header reads it back), and the cells carry the style, as item 29 found best. Results:
    - Every one of the 48 faces fits its 515 space-less texts exactly with `floor(sum) + PAD`,
      and one space advance matches all 160 of its fill rows. Bold has the regular digit width
      and padding at every size, with wider letters (Calibri 11: `A` 7 against 6, `e` 6 against
      5). Aptos Narrow's digit widths equal Calibri's at every size (5, 5, 6, 6, 7, 8); its space
      is 2, 2, 2, 2, 3, 3.
    - Italic faces autofit with a padding of 9, 11 or 13 points, and with the plain advances no
      space advance matched more than 107 of 160 fill rows; an italic cell held exactly one fill
      space fewer than an upright one at every width (Calibri 11, `0* `: 14, 26, 38, 56 against
      15, 27, 39, 57). Taking `(PAD − 7) / 2` points (the overhang: the slant reaching past the
      advances on each side) off the cell's budget matches all 160 rows of every italic face,
      the overhang unique among 0 to 6. Overhangs: Calibri 1, 2, 2, 2, 2, 3 from 9 to 16; Aptos
      Narrow 1, 1, 2, 2, 2, 3. General in an italic cell loses the overhang too (`1E-04` shows
      `0` in a Calibri 11 italic cell at width 5: 28 points, 4.67 characters).
    - The regular Calibri tables regenerated by the generalized `capture/glyph_fit.py` are
      identical to the earlier tables.

31. **Default alignment (2026-10-28; `capture/alignment.py`, `tests/captures/alignment.layout.tsv`,
    196 rows).** Neither `horizontal alignment` (which reports `general`) nor `string value`
    says where Excel puts a value, so this uses Excel's PDF export, the method of sheetmosaic's
    [`capture/layout.py`](https://github.com/sheetmill/sheetmosaic/blob/main/capture/layout.py): one case per row in a column 40 file units wide (240 points at Calibri 11),
    gridlines printed, 100 % scale, so a PDF point is a sheet point; pdfminer.six (the
    `capture` dependency group, never a package dependency) gives each row's characters, and
    the run's place between the gridlines gives the alignment: left when it starts within 6
    points of the left gridline (left text starts 3 points in), right when it ends within 6 of
    the right one, center when its middle is within 2 points of the column's. No clipboard is
    used. Seven values (12345, 1.5, -1, 0, a date serial, TRUE, `abc`) under 22 formats and the
    seven classic errors under 6.
    - A number under a format with only a text section (`@`, `@" units"`, `"x"@`, `[Red]@`,
      `@@`, `_(@_)`, `*-@`, `@*-`) is left-aligned and shows General, the section's literals
      not applied; under formats with numeric sections (`0;0;0;@`, `General;General;General;@`)
      it is right-aligned, and through a failed condition (`[>100]0`) too. Booleans stay
      centered and text left under every format; dates right.
    - Errors are centered and show their own text under every format, `;;;` included.
    - The printed text is the text at the column width: 47 `#` for -1 under `m/d/yy`, fills
      across the column; the PDF draws no pad spaces. All 154 non-error rows match `text` at
      that width (spaces aside), and all 134 whose alignment can be read (text present, no fill,
      not a `#` run) match `align`.

32. **Error values (2026-10-28; suite `error_width`, 1,638 rows).** Formulas produce the seven
    classic codes (`=1/0`, `=NA()`, `=SQRT(-1)`, `="a"+1`, `=XYZZY()`, `=#REF!`,
    `=SUM(A1:A2 B1:B2)`) under `General`, `0`, `@`, `[Red]0`, `;;;`, `0;-0;0;@`, `"x"0`,
    `0.00*-` and `[Blue]General`, in Normal-style and Calibri 14 cells of a Calibri 11 workbook,
    width-less and at widths 1 to 12, with each width-less cell's display-format color. A case's
    value is a `CellError`, written with `value_type` `error`. An error shows its own text under
    every format (`;;;` included) in the automatic color (also under `[Red]0`), and at a width
    overflows to `#` like a number, by glyph width: `#DIV/0!` (35 points) shows at width 6
    (36) and is six `#` at 5; `#N/A` shows at 4; in a Calibri 14 cell `#DIV/0!` needs width 8
    and a 6-point budget holds no 7-point `#`. Every row matches. `#SPILL!` and `#CALC!` need
    dynamic-array metadata openpyxl does not write and are not captured; the rule is the same
    for every code, only the text differs.

33. **What the repair does (2026-10-28; `capture/repair.py`, `tests/captures/repair.layout.tsv`,
    248 rows).** The one interactive capture: two workbooks opened with alerts on, the repair
    dialogs accepted by hand. The first holds all 29 refused formats of item 9, one per row,
    each between rows of valid custom formats (`0.000`, `[Red]0.00`, `"x"0`, `#,##0.0`,
    `m/d/yy`); the second a single refused format between two controls. Four values per row
    (1234.5678, -0.5, 0, `abc`), no column widths. After the repair every cell with a refused
    format reads back with the format `General` and shows General in its 8-unit column (120 of
    120 cells match the package's `General`), and every control keeps its format and shows it
    (128 of 128); the single-format workbook behaves the same. So the repair resets only the
    offending cells, and catching `FormatError` and rendering General reproduces it.
    The dialogs, per workbook: "We found a problem with some content ... Do you want us to try
    to recover as much as we can?" (yes), then a notice offering to view the repair details or
    delete them. The details are a `recoveryLog` XML file whose only entry, for both workbooks
    (29 refused formats or one), is `Repaired Records: Format from /xl/styles.xml part
    (Styles)`. A second run of the single-format workbook read back the same cells.

34. **General with long exponents, and subnormal numbers (2026-11-03; suites
    `general_exponent3`, 31 values under `General`, `[Red]General`, `General"x"`, `( General )`,
    `General;-General` and `@` at every point from 11 to 100 at Calibri 11, 16,926 rows;
    `general_exponent_sweep`, five mantissas at exponents from 5 to 307 of either sign under
    `General` and `General"x"` at every point from 11 to 90, 51,840 rows; `subnormal`, nine values
    under eight formats, 72 rows).** The values in earlier suites with three-digit exponents were
    round (1e100, 1.5e300), so none showed this.
    - The mantissa keeps five decimals up to an exponent magnitude of 98 and four from 99,
      read from the value before the mantissa rounds: `1.23456789e98` is `1.23457E+98`,
      `1.23456789e99` is `1.2346E+99` (ten characters, so the rule is not "what fits 11"),
      `1.23456789e-99` is `1.2346E-99`, `2.2250738585072014e-308` is `2.2251E-308`. `9.99995e98`
      stays `9.99995E+98` and `9.99995e-99` rounds to `1E-98`.
    - Reducing at a width, such an exponent is charged three digits, 99 included: `1.2E-99` at
      8.67 units, where `1.23E-99` would fit by its own eight characters.
    - A negative whose scientific form has no room shows `-0` while `-0` fits and a
      five-character form does not, then the `#` run: -2.2250738585072014e-308 is `#` to 1.33
      units, `-0` from 1.5 to 5.33, `######` at 5.5 and 5.67, `-2E-308` from 5.83.
    - Below the smallest normal double every value is zero under every format, with no sign:
      `2.225073858507201e-308` shows `0` under `General`, `0.00E+00` under `0.00E+00`, `zero`
      under `0;"neg";"zero"`, and its negative `1/0/00` under `m/d/yy` where
      -2.2250738585072014e-308 shows a `#` run. A value written below that limit is read as 0.
    Character mode: 5 rows of `( General )` where Excel's narrow literals leave room for the
    longer form are skipped as glyph slack.

35. **What a bare letter means (2026-11-03; `capture/letters.py`, 351 candidates checked one
    workbook each, 73 refused; suites `letters`, `letters_upper`, the rendered ones with eight
    values, width-less and at widths 6 and 12, 6,504 rows; `letters1904`, ten formats under the
    1904 system, 80 rows).** Every letter of either case alone, doubled, after `0` and after
    `yyyy `, and the forms of the year code. Excel refuses a workbook holding 259 of the rendered
    formats while either half of them opens, hence two suites.
    - Literal: `a c f i j k l o p q r t u v w x z` in either case (`0c` shows `1235c`, `-1c`).
    - Refused wherever it stands, outside quotes, escapes, `_x` and `*x`: `n` and `N`.
    - Refused: `E` in any run without a sign and digits (`E`, `EE`, `Ee`, `eE`, `yyyy E+`), while
      `e` and `ee` are the year.
    - `b` and `bb` show the last two digits of the Buddhist year (Gregorian + 543) and longer runs
      all four, in either case: 12.5 under `abc` is `a43c`, under `bbbb` it is `2443`; also under
      the 1904 system. After any `[$...]` tag it is the plain year (`[$-409]bbbb`, `[$€]b`,
      `[$-41E]b`), before one it is not (`b[$-409]`). A date code: digits with it are refused
      (`0 b`, `b0`), and a negative shows `#`.
    - **The clipboard gives the plain year** for all these width-less rows (`03` where the sheet
      shows `46`), under both date systems; `string value` at any width and `TEXT` show the
      Buddhist year. The package follows the sheet and the capture test compares these rows with
      the plain year code.
    - A format whose last character is a lone code `B` is refused: `B`, `bB`, `BbB`, `yyyy B`,
      `0;B`, `[Red]B`. `BB`, `BBB`, `Bb`, `bBB`, `B;0`, `B_)` and `B yyyy` render.
    - `g` in any run and case is a date code that shows nothing in en-US (`yyyy g` is `1903 `; a
      negative shows `#`; `0g` and `@g` are refused).
    - `b1` and `b2` (either case) print nothing, before every other code of the section: `b1`
      shows nothing and `-` for a negative, `b1 x` shows ` x`, `b1@` and `b1General` show what
      `@` and `General` do. After another code, or with digit placeholders, they are refused
      (`yyyy b1`, `"x"b1`, `b1 0`, `b10`, `b1b2`), and so is any other digit after `b` (`b3`,
      `bb1`). `b1bbbb` is the Buddhist year.
    - Left out of the suite, since other calendars and digits are out of scope (item 166): `b2yyyy` is the Hijri year (1321 for 1234.5678), `b2bbbb` that year plus 543,
      `[$-1070000]yyyy` the Buddhist year and `[$-D07041E]yyyy` the same in Thai digits.
    - Found on the way: a clock section reached as the negative section shows a `#` run
      (`0;yy`, `0;h:mm`, `0;m/d/yy`, `x;yy` with -0.5), and an elapsed one the magnitude (`0;[h]`
      shows `12`). `General` in a date section reduces at a width as among literals (`General
      yyyy` with 45000.75 is `0.499999803 2023` width-less, `0.5 2023` at 12, `0 2023` at 6).

36. **Values too large for fraction and elapsed arithmetic (2026-11-03; suite `huge_values`, 20
    formats with values from 1e15 to the largest double of either sign, width-less and at width
    12, 360 rows).** A fraction's whole part and an elapsed count print 15 significant digits and
    then zeros (`# ?/?` with 1e100 is `1` and 100 zeros, `[h]` is `24` and 100 zeros); past 255
    characters they are `#` runs. An elapsed count past the largest double is 0, judged per unit:
    1e304 under `[s]` is `0` and under `[ss]` `00`, under `[h]` (2.4e305) and `[m]` it is a `#`
    run; the largest double is `0` under all of them, and its negative `-0`. `?/?%` with the
    largest double is `0/1%`, `%` having scaled it past the limit, and `?/10` is `0/10`, the
    product with the denominator having done so.

37. **The empty text, and the numerator's limits (2026-11-03; suites `empty_text`, 19 formats in
    cells holding `=""`, width-less and at widths 6 and 12, 57 rows; `fraction_percent`, 15 formats
    and 32 values, width-less and at width 12, 960 rows).** The `TEXT` capture of item 38 showed
    both, and these show the cell does the same.
    - A real empty text is ordinary text: `@" units"` shows ` units`, `"<"@">"` shows `<>`,
      `_(@_)` two spaces, a fourth section `"text"` its literal, and `@*-` and `*-@` a run of
      dashes at a width. `@` and `General` show nothing. Every earlier `""` row was a blank cell,
      as openpyxl writes the empty string so, and the capture test reads such a row as `None`.
    - A fixed denominator's numerator shows up to 32767 and then a `#` run, with or without a
      percent and whatever the placeholders: 3276.7 under `?/10` is `32767/10` and 3276.8 is `#`,
      32.767 under `?/10%` is `32767/10%` and 32.768 is `#`. A free denominator's reaches at least
      1073741824/5 and 2147483647/1 is `#`.

38. **The `TEXT` function (2026-11-03; suites `text_function`, every format of every other suite
    with the empty format and the formats Excel refuses in a file, under 29 values, 24,737 rows;
    `text_function1904`, 24 date formats in a 1904 workbook, 696 rows).** Each cell holds
    `=TEXT(inputs!$A$n,inputs!$B$n)`, its value and format read from a second sheet, so no literal
    is rounded to 15 digits, no format needs quoting, and a refused format only makes the cell an
    error instead of the file unopenable (`Case.text_function`; the tag starts with `text:`, the
    schema is unchanged). The result is text in a General cell, read from the clipboard, so the
    clipboard's plain year of item 35 does not arise. Every row is the width-less rendering except:
    - A blank value is 0 (`0.00` shows `0.00`, `m/d/yy` shows `1/0/00`).
    - An error value passes through, under a refused format too (`#N/A` under `0n`).
    - A format Excel refuses in a file gives `#VALUE!`, and so does every value whose rendering is
      a `#` run (a negative date, 1e300 under `0`). A literal `#` is not one: `1` under `"#"` is `#`.
    - The empty format gives the empty text for a number and `-` for a negative one
      (-0.0004 included), and leaves text and booleans as they are.
    Text reading as a number is not part of the corpus: `TEXT("12","0.00")` converts first, which a
    caller of `text_function` does itself. It found the crash of item 36 and the rules of item 37.

39. **General that is not the General format, in narrow columns (2026-11-03; suites
    `general_text_narrow`, 15 values under 8 formats at every point from 1 to 30 at Calibri 11,
    3,600 rows; `general_sign_narrow`, 71 negatives under `@` and `[Red]General` at 1, 1.33 and 1.5
    units, 426 rows).** A probe of merged cells showed single columns behaving this way too.
    - A column too narrow for one `#` shows nothing for a number through `@`, `@*-`, `*-@`, `_(@_)`,
      `@" x"`, `[Red]General` or `General;General`. Only the plain `General` shows one `#`.
    - At 1 to 1.33 units, where a minus leaves less than a character, the value decides: `0` from
      0.0001 to under 0.5 (-0.49) and from 1 to under 10,000 with a leading digit under 5 (-1, -4.5,
      -49.5, -100, -1000); nothing, so a `#` run, for -0.00009, -0.5 to -0.99, -5 to -9.9, -50, -999,
      -9999 and from -10000 on. At 1.5 units the form fits (`-1`, `-9`) until `-9.5` rounds to two
      digits. The earlier rule, "from 0.0001 to under 10", had been fitted to -1.5 and -0.05.

40. **Merged cells (2026-11-03; suites `merged11`, `merged14`, 33 blocks of one to five columns
    written into the file as `<col width>`, wide and narrow, mixed, with a hidden column, 90 cases
    each, Calibri 11 and 14, 2,970 rows each; `Suite.merged`, the width column holding the block's
    total points).** `string value` of the first cell of a merged range formats it for the whole
    range. Every row matches one column of the summed points through
    `column_metrics_from_points`: the padding of 5 is charged once, General counts characters
    against that width, and the narrow rules apply to the sum (two 1-point columns behave as one
    of 2 points, and six of them as one of 6). The blocks include single columns of the same point
    widths as controls, and a hidden column adds nothing (`(0, 5)` and `(5, 0)` are 30 points).

41. **Fit and fill use whole advances (2026-11-03; suites `advance_tenths11`, `advance_tenths12`,
    runs of 1 to 30 glyphs and `*` fills of the glyphs that carry a tenth in the tables (`W @ M m`
    at Calibri 11, `W % w` at 12) and of a whole one (`H`) at every point up to 400 and every 37 to
    1,500, 41,481 rows, in about 11 minutes).** The tables hold 10.1 for `W` at Calibri 11 because
    the autofit of ten of them is 101 points. Decisions do not use that tenth: in a 111-point column
    (budget 106) ten `W` and a digit show, where 101 + 6 would overflow, and `*W0` holds ten `W`,
    not nine. Every row matches the sum of the floored advances; only autofit keeps the tenth. Excel
    draws them whole as well, 10 points apart in a PDF export at Calibri 11 (the `WWWWWWWWWWWW` rows of
    sheetmosaic's [`tests/captures/layout.tsv`](https://github.com/sheetmill/sheetmosaic/blob/main/tests/captures/layout.tsv)). Character mode skips these suites: the glyphs are wider than digits.

42. **A point and zeros after a date or time code (2026-11-03; `capture/elapsed_forms.py`, 74 forms
    one workbook each, 18 refused; suite `elapsed_decimals`, 59 forms under 13 values, width-less
    and at widths 8 and 30, 2,301 rows).** `[s].00` raised `FormatError` although Excel renders it.
    - The zeros are fractions of the second, whatever the unit: 1234.5678 under `[h].00` is
      `29629.92`, under `yyyy.00` `1903.92`, under `s x.00` `37 x.92`, under `AM/PM.0` `PM.9`, and
      `s.00.0` is `37.92.9`. Literals may stand between (`[s]_).00`, `[s]".".00`). `m` before the
      fraction is a minute (`m.00` is `37.92`). A negative under an elapsed code with a fraction is
      a `#` run, where `[s]` shows `-43200`; `[s].` keeps the sign, its point being a literal.
    - Refused: more than three zeros (`[s].0000`), another placeholder (`[s].#`, `[s].0#`), an
      escaped point (`[s]\.00`), a point and zeros before any code (`.00 s`), and beside an elapsed
      code `%`, `AM/PM` and `/` before a digit.
    - `[h]h` and `[s]s` are stored as `[h][h]` and `[s][s]` and show the count twice (`3636.0`).
    - Not modeled, left out of the suite: `d [s].00` and `yyyy [s].00` show numbers no rule here
      explains (`0 4363200.50` for half a second).
    - A batch stopped with `AppleEvent timed out` (-1712) on the workbook holding `[s]*-.00`. Excel
      did not answer scripts for some time; when looked at later no dialog showed, that workbook
      was open and alerts were on, and it answered once the workbook was closed by hand. Whether
      the format is the cause is not established. `capture/probe_file_many.applescript` now limits each workbook to 30 seconds and stops at the
      first timeout, naming the format. The form has no capture.

43. **Every suite again, on Microsoft 365 (2026-11-12; Excel 16.115 (26110837), Microsoft 365
    Subscription, update channel Current; every suite but the 2023 capture).** The suites before
    this were captured on Excel 16.114 under Office Home & Business 2021; both the build and the
    edition changed, so a difference could have come from either. None did: every row of all 166
    suites (597,582 rows, about 35 minutes of Excel) has the same text, color and reported column
    width, the autofit widths of the `measure*` suites are the same, the glyph tables refit from
    them are unchanged, the alignment layout of the PDF export is the same on all 196 rows, and
    so is what the repair leaves on all 248 rows of `repair.layout.tsv`.
    - Excel's standard font is now Aptos Narrow 12, where it was Calibri 12. The suites set the
      workbook's Normal font (Calibri 11 unless a suite says otherwise), which is what widths
      follow, so no row moves; the header's `standard_font` records it.
    - Setting a column's width is faster: `advance_tenths11` and `advance_tenths12` took about 55
      seconds each, where they took about five minutes.
    - Refitting showed a fault in `capture/glyph_fit.py`: it scored every candidate space advance
      with the first table, a cached column measure surviving the table's change, so every
      candidate tied and the lowest won. With that cache cleared each face matches all 160 of its
      fill rows, and the tables come out as committed.
    - `text_function` grew to 1,010 formats (29,290 rows): its corpus is every format of every
      suite at build time, so it takes in the suites added since its first capture, and it now
      also holds every refused form of `capture/letters.py`, `capture/elapsed_forms.py` and the
      parser tests. Each still gives `#VALUE!`, so no refusal changed and none needed a file.
    - **Refusals after a build change** are re-checked this way: one workbook of `TEXT` cells
      settles that a format is still refused; only a format `TEXT` now accepts is opened in a file.
      Files hold at most about 120 custom formats: Excel takes between 200 and 250 per workbook
      (item 35's workbook of 259 was refused while either half opened), so batches of a thousand
      formats, as a formula probe might use, would fail on the count alone.
    - **The repair dialog** comes up after an AppleScript open has returned, so the workbook is
      not there to read until a person has answered, and a request sent while a person answers
      a dialog can crash Excel. `capture/repair.py` therefore opens each case through Launch
      Services and exits; once the dialog is answered (Yes) and `read` is run, it finds the workbook
      by name (a repaired workbook keeps its file's name, its window's caption ending
      "- Repaired") and reads it. A second open and read of the same case gave the same cells.
      Excel was restarted before this capture, since one capture can leave Excel altered for the next.
    - **Headers** now record the full build (`excel_build`), the edition and update channel
      (`edition`; `capture/edition.py`, which refuses to run until the edition is stated in
      `capture/build/excel_edition.txt` or `XLFORMAT_EXCEL_EDITION`) and whether the display was
      kept awake (`display`). Requests go through `capture/excel_watch.py`: a window of Excel's
      own (the About window, a dialog) stops a run before its first request, a request past its
      time limit saves evidence under `capture/build/excel_hangs/` and closes its workbook once
      Excel answers, and the long captures run under `caffeinate -d -i`.

44. **Row heights (2026-11-14; `capture/row_heights.py`, 48 workbooks, one per Normal font:
    Calibri and Aptos Narrow at 9, 10, 11, 12, 14 and 16 points in four styles, 147 rows each,
    7,056 heights and 48 standard heights in `row_height.layout.tsv.gz`, 7,488 since (below); five minutes;
    Excel 16.115 under Microsoft 365, restarted first).** Excel fits each row when it opens the file.
    - **The font height** F of a face, the height of a row in that Normal font, does not depend on
      bold or italic: Calibri 9 to 16 give 12, 14, 15, 16, 19 and 21 points, Aptos Narrow 13, 14,
      15, 16, 19 and 22. The sheet's standard height and a row without an element are the Normal
      font's F (the sheet keeps openpyxl's `<sheetFormatPr>`, without `customHeight`).
    - **A row is as tall as its tallest font:** the larger of the Normal font's F and that of every
      cell font in the row, an empty cell styled with a font included, in all 48 workbooks.
    - **Wrapped text** (one to six lines joined by line feeds, wrap on): in the Normal font, k lines
      are k(F + 1) points, so even one wrapped line is a point taller than the row. In another cell
      font, k lines are the larger of the Normal font's F and k(F_cell + 1) + c, where c depends
      on the Normal font and the cell font, not on their styles, and is p(normal) - p(cell) or 0,
      whichever is larger, with one whole number p per face: 0 for Calibri 9; 1 for Calibri 10, 11
      and 12 and Aptos Narrow 9 to 12; 2 for Calibri 14 and 16 and Aptos Narrow 14; 3 for Aptos
      Narrow 16. The rule matches all 3,456 wrapped rows and all 144 pairs of faces; c is 0 for
      102 of them. p behaves like a part of the Normal font's line that a smaller font's line
      does not fill, the descent being the likely candidate.
    - **Wrapped text beside another font** (2026-11-15, eight more rows a workbook, 7,488 heights in
      all; the 7,104 earlier ones repeated exactly): the other cell's font counts as the Normal
      font's does, both for the row's height and for p. k lines in face f beside unwrapped cells
      are the largest of every font's F and k(F_f + 1) + max(0, P - p_f), P the largest p of the
      Normal font and the row's other cell fonts; all 384 such rows match. Several cells with
      wrapped text in one row are not captured.
    - **18, 20 and 24 points** (2026-11-15, 72 workbooks of 222 rows, 15,984 heights; the 7,488
      earlier ones repeated exactly): F is 24, 26 and 31 at Calibri and 24, 27 and 32 at Aptos
      Narrow, in every style, and p is F - size - 3 as item 47 found (3, 3, 4 and 3, 4, 5); the
      rules above match every row.

45. **A sheet that hides zeros (2026-11-15; probe suites `hidden_zeros`, on a sheet with
    `<sheetView showZeros="0">`, and `hidden_zeros_control`, the same 425 cases on a sheet that
    shows zeros: 25 formats under 17 values, width-less and at width 12, 850 rows each; Excel
    16.115 under Microsoft 365).** The control matches the package on every row, and the hiding
    sheet matches `show_zeros=False`. The case `=0.1+0.2-0.3` holds 0, the value Excel stores for
    it (its first capture, as a probe, recorded the Python double and gave the same texts). On the
    hiding sheet:
    - **A cell whose value is exactly 0 shows nothing, under a format without a zero section**
      (fewer than three sections): `General`, `0`, `0.00`, `0%`, `0.0E+00`, `# ?/?`, `m/d/yy`,
      `h:mm`, `[h]:mm`, `@`, `0;-0`, `0;"neg"`, `"x"0`, `[Red]0`, and conditional formats whose
      condition takes the zero (`[=0]"z";0`, `[<1]"small";0`), width-less and at a width alike.
    - **A format with a zero section shows it as usual:** `0;-0;"zero"`, `0;-0;;@`,
      `General;General;General`, `#,##0;(#,##0);"-"` and the accounting format are unchanged.
    - **Only the stored value counts:** 0.4 under `0` still shows `0`, and 1e-10, the text "0" and
      the booleans are unchanged. -0.0 and 5e-324 are loaded as 0 and hidden, and so are formulas
      giving 0, `=0.1+0.2-0.3` included, which Excel calculates as exactly 0.
    One rule matches all 1,700 rows: render the value as usual, except that a number equal to 0
    under a format of fewer than three sections becomes the empty text.

46. **Vertical placement in the print layout (2026-11-15; `capture/vertical_pdf.py`, a probe:
    two workbooks, Normal font Calibri 11 and Aptos Narrow 11, 168 rows each of "Hxg" in the 12
    regular faces aligned top, center and bottom in rows of the face's F, F + 10 and 2F, rows Excel
    fits, two and three wrapped lines, and the styles at 11 and 16; Excel's PDF export read with
    pdfminer.six, baselines from the text origins; written to `capture/build/probes/`).**
    - **Placement depends on the face and the row's height only.** Every row of a stated height is
      placed the same under both Normal fonts, and bold and italic place as regular.
    - **Two constants per face:** with top alignment the baseline is a fixed distance below the
      row's top (Calibri 9 to 16: 9, 10, 10, 11, 13, 15 print points; Aptos Narrow: 8, 9, 10, 11,
      13, 15), with bottom alignment a fixed distance above its bottom (Calibri: 4, 4, 4, 4, 5, 5;
      Aptos Narrow: 4, 4, 4, 4, 5, 6), at every row height tried; centered text sits midway between
      the two placements, to half a point.
    - **The print layout is not the screen:** rows print smaller than their height (15 points as
      14, 25 as 23, 30 as 28) and wrapped lines closer (14 points apart at Calibri 11, where the
      sheet gives 16), so these distances are print points. The screen gives the sheet's.

47. **Vertical placement on screen (2026-11-15; `capture/screen_vertical.py`, a probe: the cases
    of item 46 with column A filled magenta and cyan in turn, Excel's window captured at zoom 100
    on a 2x display, 10 views, 336 rows in `vertical.layout.tsv`, every measured distance in
    pixels; the images stay in `capture/build/`).** Measured from each
    row's top in sheet points, the baseline being the bottom of "H":
    - **Top-aligned text has its baseline the face's size below the row's top** (Calibri 9 at 9
      points, Aptos Narrow 16 at 16), at every row height. Item 54 corrects this and the gap G
      below by 1 point: the origin used here was 2 pixels below each row's own top.
    - **Bottom-aligned text has its baseline a gap G above the row's bottom:** Calibri 9 to 16 4,
      4, 4, 4, 5, 5; Aptos Narrow 4, 4, 4, 4, 5, 6. G is F - size except at Calibri 9 (4, where
      F - size is 3), and the row model's p is F - size - 3 for every face.
    - **Centered text sits midway**, to half a point; **wrapped lines are F apart** (Calibri 11:
      15 points), the last one placed as a bottom-aligned line.
    - **The Normal font and the style move nothing**, with one exception that follows the row
      model: wrapped text in a face whose p is below the Normal font's sits c = p(normal) - p(face)
      higher, the extra height of item 44 lying below the last line (Calibri 9 under Calibri 11:
      1 point). All 336 rows match these rules to half a point.
    - The print layout of item 46 gives the same gaps and order with smaller distances; the screen
      is the sheet's measure.
    - **The ink** of "H" above the baseline and of "g" below it depends on the family and the
      size only (Calibri 11: 7 and 2 points; Aptos Narrow 16: 10.5 and 3), in every style.
    - **18, 20 and 24 points** (2026-11-15, 480 rows; the 336 earlier ones repeated, the band
      columns aside, which depend on where a row falls in a view): the baseline is the size below
      the top, G is F - size (Calibri 6, 6, 7; Aptos Narrow 6, 7, 8), and the ink is 11.5/3,
      13/3.5, 15.5/4.5 (Calibri) and 12/3.5, 13.5/3.5, 16/4.5 (Aptos Narrow).
    - Traps of the method: Excel draws no gridline between cells of one fill, so the marker
      column alternates two colors; the screen draws cyan as about (117, 251, 253); and italic
      glyphs touch, so a single ink run gives H's foot from its leftmost columns and its top
      from the run's highest ink.

48. **18, 20 and 24 points (2026-11-15; the `measure*` and `space_fill*` suites at those sizes in
    both families and four styles, 48 suites; `column_file18` to `24`, `column_file_aptos_narrow18`
    to `24` and `general_points18` to `24`, 35,612 rows; Excel 16.115 under Microsoft 365).**
    - **A column's padding grows with the digit width:** the default column (8 units) is 79, 87
      and 103 points at Calibri 18, 20 and 24, eight digits plus 7, where it is eight plus 5 up to
      16 points. `2 * ceil(MDW / 4) + 1` gives 5 for a maximum digit width of 5 to 8 and 7 for 9
      to 12, and with it every row of the new suites matches: dialog widths, budgets, `#` runs,
      fills and General. Autofit pads by the column's padding plus 2, so the regular faces at the
      new sizes have no overhang (their autofit padding is 9), and the italic overhang is 3, 3 and
      4 points at 18, 20 and 24.
    - **The glyph tables** at the new sizes fit every autofit text (515 of 515 per face) and every
      fill row (160 of 160); the digit is 9, 10 and 12 points and the space 4, 5, 5 (Calibri) and
      3, 4, 4 (Aptos Narrow). The tables at 9 to 16 come out unchanged.
    - **One file width** converts to a point more than ECMA-376's formula gives: 10.7109 at a digit
      width of 12 is 129 points, 128 by the formula; the 136 other widths at 24 points follow it, and
      rounding the width to 1/256 or `128 / MDW` instead of truncating breaks other rows. A known
      deviation (`QUIRKS.md`). Overturned by item 53: the width written was 10.7109375, which the
      formula converts to 129 points as Excel does; the suite file recorded it as "10.7109".
    - Two faults of the fitting script surfaced: it wrote an italic face's overhang only when not
      zero, so a style listing only the new sizes made the sizes below scale from them; it now writes
      every measured size. And it took the autofit padding beyond 7 as overhang, which held only
      while the column's padding was 5.

49. **The built-in number format ids (2026-11-16; `capture/builtin_formats.py`, a probe: every id
    from 0 to 163 as a style naming the id with no format string, as Excel writes a typed date,
    under a date and time, 1234.5678, -1234.5678, 0.25, 0, 1.5 and a text; Excel 16.115 under
    Microsoft 365, en-US; written to `capture/build/probes/`).** Excel opens every id; `number
    format` and `number format local` agree for all of them, and the package renders every one of
    the 1,148 texts from Excel's own format string.
    - 0 to 22, 37 to 40, 45, 46, 48 and 49 are the strings ECMA-376 lists, except **14, which is
      `m/d/yy`** (a typed 1 January 2024 shows `1/1/24`), and 5 to 8, the dollar formats, which
      read `$#,##0_);($#,##0)` and the like with the dollar unquoted.
    - 41 to 44 are the accounting formats, the dollar unquoted and the parentheses plain; 47 is
      `mm:ss.0`.
    - 23 to 26 are `General`; 27 to 31 and 36 are `m/d/yy`; 32 to 35 are `h:mm:ss` (ids defined for
      East Asian locales, shown in en-US as these).
    - 50 to 58 are `m/d/yy`, 59 to 81 repeat 1 to 8, 9, 10, 12 and 13, then `m/d/yy` twice, 15
      to 17, 20, 21, 22, 45, 46 and 47; 82 to 163 are `General`.
    - **The sources:** ECMA-376 Part 1 §18.8.30 lists 14 as `mm-dd-yy`, 22 as `m/d/yy h:mm` and 47 as
      `mmss.0`; Microsoft's [MS-OI29500] §2.1.712 says Excel defines 14 as `m/d/yyyy`, 22 as
      `m/d/yyyy h:mm`, 37 to 40 with `_)` and 47 as `mm:ss.0`, for en-US. Excel for Mac agrees with
      Microsoft at 37 to 40 and 47 and differs at 14 and 22 (`m/d/yy`, `m/d/yy h:mm`); neither
      source says an id follows the system's settings.
    - openpyxl's table differs at 14 (`mm-dd-yy`), 47 (`mmss.0`) and 44 (its sections lack the
      semicolons); its 5 to 8 and 41 to 43 differ only in quoting and escapes, rendering the same.
    - **macOS's settings** (2026-11-16; ids 5 to 8, 14 to 22 and 37 to 47 captured three more
      times, Excel restarted before each, one change each): (a) the United States region with a
      custom short date `y-MM-dd`: id 14 shows `2024-01-01` and 22 `2024-01-01 13:30`, their `number
      format` still `m/d/yy` and `m/d/yy h:mm` and their `number format local` `yyyy-mm-dd` and
      `yyyy-mm-dd h:mm`, and 15 and 16 pad the day (`01-Jan-24`, `01-Jan`); nothing else changes.
      (b) The United Kingdom region with its default formats (`en_US@rg=gbzzzz`): nothing changes,
      dates and the dollar alike. (c) The United States defaults restored: every id as first
      captured. What a cell under 14, 15, 16 or 22 shows depends on the viewer's custom short date.

50. **Section colors under a workbook palette (2026-11-16; `capture/screen_palette.py`, a probe:
    a workbook whose `<indexedColors>` holds 64 colors far from the default ones, and a control with
    the default palette; one row per color name and per `[Color1]` to `[Color56]`, bold 20-point
    text on a brown fill; window captures converted to sRGB; each cell's text color its most
    frequent pixel away from the fill, at least 2,080 pixels a cell; Excel 16.115 under Microsoft
    365).** Every measured color is within 3.2 of one candidate (Euclidean distance in sRGB):
    - **`[ColorN]` is drawn in the workbook's palette entry N + 7**, all 56 of them.
    - **The eight names (`[Black]` to `[Cyan]`) are drawn in their standard colors**, `FF0000` for
      `[Red]` and so on, whatever entries 0 to 7 of the palette hold, as the screen shows where
      Excel's scripting reports the palette's color.
    - With the default palette every cell is the default color.
51. **Line breaks and tabs in text (2026-11-16; suites `line_breaks` and `line_breaks_aptos_narrow`:
    `first`/`second`, `0`/`0` and `ab`/`cd` joined by 1, 2, 5 or 10 carriage returns, line feeds,
    CR LF pairs or tabs, as formula cells so that each character is the one intended (the XML
    parser turns a stored CR into LF), beside the joined text and a stored LF; under `@`, `@* `
    and `@*0` at widths 8, 12, 20 and 30, with each case's autofit width; Calibri 11 and Aptos
    Narrow 12 workbooks; Excel 16.115 under Microsoft 365).**
    - **A line feed and a tab take the space's advance; a carriage return takes none.** So CR LF
      measures one space. Every fill count and every `#` in the 1,296 rows matches that, where
      measuring them as a digit failed 335 rows in Aptos Narrow alone.
    - Autofit agrees: in Calibri 11 `firstsecond` fits 57 points and each added LF, CR LF or tab
      adds about 2.4 (81 for ten); in Aptos Narrow 12, 61 points and about 2.2 for each (83 for
      ten). Any number of CRs leaves Aptos Narrow's autofit at 61. In Calibri 11 it is one point
      narrower than the joined text (56, for every count). Item 129 has the rule, and
      Windows' own.
    - The capture runner read osascript's output in Python's text mode, which turns CR and CR LF
      into LF. It now decodes the bytes itself. `text_overflow`, recaptured as a control,
      came back with every row unchanged.
52. **Column-width edges (2026-11-17; 20 suites, 8,098 rows: `column_default_base6_*`,
    `base10_*` and `base12_*` at 9, 11, 14, 16, 18 and 24 points where not captured before, a column
    without `<col>` under that `baseColWidth` beside file widths 8, 8.43 and 10; `column_boundary11`,
    `16` and `24`, 120 file widths each, 50 written to four decimals just below a 1/256 step, 50 just
    above and 20 on a step; `long_fills`, six fills at widths 40 to 255 in a Calibri 9 workbook;
    Excel 16.115 under Microsoft 365).** Every row matches the model as it stands: a column without
    `<col>` is `baseColWidth · MDW + P` points at every base width and size; a file width is
    truncated to 1/256 before ECMA-376's formula on both sides of a step; a fill whose text would pass
    255 characters shows a `#` run.
53. **The width that was not a deviation (2026-11-17; `column_boundary11`, `16` and `24` recaptured,
    every expected text and read-back width unchanged).** The capture wrote a width's text with six
    significant digits (`f"{width:g}"`), so a file width of 10.7109375 (a 1/256 step) was recorded
    as "10.7109", and the test converted that text: 128 points at a digit width of 12, where Excel's
    129 is what ECMA-376's formula gives for the width written. The known deviation of item 48 was
    this, not Excel. Width texts are now exact (`repr` where six digits lose the value; header
    `widths: exact`), and for older suite files the test takes the 1/256 step whose six-digit text
    the row holds. The three `column_boundary` suites, whose widths just off a step could share a
    six-digit text with the step itself, were recaptured with exact texts.
54. **The row's top on screen (2026-11-17; no new capture: item 47's images and
    `vertical.layout.tsv`, and the window images of sheetmosaic's
    [`text_style`](https://github.com/sheetmill/sheetmosaic/blob/main/tests/captures/text_style.tsv)
    capture, group `align`: top- and bottom-aligned "Hxg" in 60-point rows; both Excel 16.115; the
    window images are in neither repository, and this file's `band_shift` column carries the
    result).** Item 47 took each row's top from the view's first marker band
    plus the row heights. That band starts below the column header's separator, while every other
    band starts on the top pixel of its own top gridline (the file's `band_shift` is -2 pixels for
    all 464 such rows): a row's fill covers the gridline above it, so a row runs from the top of that
    gridline to the top of the next. Measured against the gridline pixels directly in sheetmosaic's
    images, top-aligned Calibri 11 has its baseline 12 points below that top and bottom-aligned 3
    above the bottom; item 47's frame was 1 point low throughout. Corrected: top-aligned text has
    its baseline the face's size plus 1 below the row's top, and the gap G is one less (Calibri 9 to
    24: 3, 3, 3, 3, 4, 4, 5, 5, 6; Aptos Narrow 3, 3, 3, 3, 4, 5, 5, 6, 7). Line pitch, centering,
    cap height, descender and the Normal-font exception are distances within a row and stay. The
    test applies the 2-pixel origin to the file's rows; all 480 placements match.

55. **Arial (2026-11-19; 72 `measure_arial[_<style>]<size>` and `space_fill_...` suites in four
    styles at 9, 10, 11, 12, 14, 16, 18, 20 and 24; `column_file_arial9` to `24`,
    `general_points_arial10` and `11`, `numeric_core_width_arial10` in Arial workbooks;
    `cell_font_arial` and `general_cell_font_arial`, Arial cells in a Calibri 11 workbook at every
    point from 11 to 100; `row_height.layout.tsv.gz` recaptured with Arial as a third family, 108
    workbooks of 324 rows; 121,000 cells and 35,000 heights in 32 minutes; Excel 16.115 under
    Microsoft 365, which bundles Arial's four faces).** The Normal style is written without the
    theme scheme, as for Aptos Narrow (item 30), and the headers read Arial back.
    - **Widths:** every face fits its 515 space-less texts with `floor(sum) + PAD` and all 160
      fill rows with one space advance, as Calibri's and Aptos Narrow's do. The digit is 5, 6, 6,
      7, 8, 9, 10, 11 and 13 points from 9 to 24 (wider than Calibri's from 10), the space 3, 3, 3,
      3, 4, 4, 5, 6, 7, and the italic overhang 1, 1, 2, 2, 2, 2, 3, 3, 4. A digit of 13 gives
      a column padding of 9, as `2 * ceil(MDW / 4) + 1` predicts: the default column of an Arial
      24 workbook is 8 digits plus 9.
    - **General by glyphs:** Arial's `E` (7 at 10 points) and `+` (6) are at least a digit wide,
      where Calibri's are narrower. A General form that fits by characters can then overflow by
      glyphs: `1234567.891` in an Arial 10 file column of 5.875 (5 units, 30 points of text)
      shows `#####`, where `1E+06` measures 31; also at 5.75 and 5.875 in Arial 24, and `1E+100` at
      width 6 in `numeric_core_width_arial10`. So the glyph test applies to the General format as
      well, except for the one character it keeps with less than one left (`'1'` in a 1-point
      column, `column_narrow`). Every earlier suite agrees with this.
    - **Row heights:** the Arial faces are 12, 13, 14, 16, 18, 20, 23, 25 and 30 points from 9 to
      24, in every style. All 15,984 heights of the earlier capture came back unchanged. Of the
      rows mixing families, 11 pairs of faces, each Arial with a Calibri or Aptos Narrow face
      just under it, are a point taller than the taller face (Arial 11 with Calibri 10, 14 points
      each: 15; Arial 24 with Aptos Narrow 20: 31); Calibri with Aptos Narrow never is. A row takes
      its fonts' largest ascent plus largest descent, rounded up, where a face's ascent is its
      height less its descent. With the fonts' own `hhea` descents rounded every way, 60 rows or
      more miss; a descent per face in quarter points matches every row, and the table kept is the
      one nearest the fonts' descents (Arial 2 to 5.5 points from 9 to 24, within 0.71 of
      `434 / 2048` of the size). A wrapped cell's font counts too: one wrapped line of Aptos
      Narrow 9 under Arial 11 is 15 points. Arial's line insets are 0, 0, 0, 1, 1, 1, 2, 2, 3.
    - **Placement** (2026-11-19, `capture/screen_vertical.py` with Arial 10 as a third Normal font
      and Arial among the faces, 1,080 rows; the 480 earlier rows reproduced exactly, the band
      columns aside): top-aligned Arial has its baseline the size plus 1 below the row's top, as
      the other families do. Bottom-aligned, Arial 9 to 24 sit 2, 2, 2, 3, 3, 3, 4, 4, 5 points
      up, but Arial 9 to 11 sit 3 up in the Calibri 11 and Aptos Narrow 11 workbooks: a
      bottom-aligned baseline is at least the Normal font's distance up. Calibri 9 shows the same
      in the Arial 10 workbook (2 points, where every earlier workbook's Normal font gave 3, so
      item 54's 3 for Calibri 9 was Calibri 11's floor). The ink of "H" and "g" is 6.5/2, 7.5/2,
      8/2.5, 9/2.5, 10/3, 11.5/3, 13/4, 14.5/4, 17.5/5; at 11 and 16 points the descender is half a
      point shorter or longer by the alignment (the baseline's pixel position), in every workbook.
      Four rows were read where a view's last row lay under the sheet-tab bar; the script now
      starts each view at the previous view's last row, and the test lists the four.

56. **Padding and fills in angled text (2026-11-19; `capture/angled_formats.py`: 16 formats of
    "Total", 1234.5 and 12345678901, with `_)` padding, `*` fills of spaces and dashes, the
    built-in accounting format or neither, turned 15, 30, 45, 60, 75 and 90 degrees and -45 and
    -90, in Calibri 11 at the default width; 128 rows Excel fits on opening, heights read through
    AppleScript, in `angled_formats.layout.tsv`).** A fitted row of angled text grows with the
    text's width (`W·|sin θ| + S·|cos θ| + 7`), so the rows show which text Excel turns. At every
    angle, formats whose width-less texts are equally wide get the same row, and the rows rise
    with that width only: `_)` adds its space, a fill adds nothing (`0.0* `, `* 0.0` and `0.0*-`
    fit as `0.0` does, where a fill expanded to the 53-point column would be far wider), and
    12345678901, a `#` run upright in that column, is turned whole. At 90 and -90 degrees every
    row is exactly the width-less text's width plus 7 (`0.0` 40 points, `0.0_)` 42), and each
    negative angle fits as its positive one. So angled text is the width-less rendering, as
    `format_value` gives it without a width (`tests/test_angled_formats.py`).

57. **A face's height at any size (2026-11-19; `capture/font_heights.py`: one workbook per face,
    Calibri, Arial, Aptos Narrow, Times New Roman, Courier New and Georgia, its Normal style the face
    at 1 point; a number in the face at every size from 1 to 72 in half steps, and the face at 9,
    11, 14 and 20 beside Calibri at 9 to 24; 1,074 rows in `font_height.layout.tsv`; then `wrapped`:
    one to three wrapped lines of every face at 9, 11, 14 and 20 under a Calibri 20 and a Calibri 9
    Normal font, 144 rows in `wrapped_height.layout.tsv`; both read through AppleScript, Excel
    16.115).** The rule tested, `F(S) = floor(a · ceil(S) + 1.5)` with a slope `a` per face, was
    written down with its predictions before the run (slopes Calibri 1.2689, Arial 1.2120, Aptos
    Narrow 1.2820, Times New Roman 1.2155, Courier New 1.3013).
    - **From 7.5 to 72 points** every face fits one slope at every whole and half size, a half size
      taking the next whole one. The windows the rows allow: Calibri 1.2685–1.2692, Aptos Narrow
      1.2812–1.2818, Arial 1.2119–1.2125, Times New Roman 1.2159–1.2164 (three rows refuted the
      predicted 1.2155), Courier New 1.3000–1.3014, Georgia 1.2188–1.2192 (no prediction). The
      package takes each window's middle. The slope is not the font's ascent plus descent.
    - **Below 7.5 points** no slope fits: 1 point gives 4, 1.5 to 3 give 7, 3.5 and 4 give 8, 4.5
      and 5 give 9, 5.5 gives 10, in every face; 6 to 7 differ by face (Calibri 9, 10, 10; Arial
      10, 11, 11). The package keeps these captured heights.
    - **Rows mixing faces:** a row is the largest ascent `ceil(S) + 1` plus the largest descent
      `B = F − ceil(S) − 1` of its fonts: all 144 rows beside Calibri predicted before the run, and
      all 35,100 rows of `row_height.layout.tsv` with it, replacing the descent per face that item
      55 fitted. `B` is item 55's bottom offset (`vertical_metrics`), and the line inset is `B − 2`
      at all 27 faces measured before; under a Calibri 20 Normal font (inset 3) wrapped text in each
      new face sits higher by `3 − (B − 2)` where that is positive: all 144 wrapped rows predicted
      before the run.

58. **Underlined rows (2026-11-19; `capture/font_heights.py underlines`: one workbook per face, its
    Normal style Calibri at 1 point, the face at every whole size from 6 to 72 under no underline,
    single, double, single accounting and double accounting, one line, and three wrapped lines of
    "H" with no underline and with single accounting; 2,814 rows in `underline_height.layout.tsv`;
    font numbers read by `capture/font_tables.py`).** The prediction written before the first run,
    that an accounting underline adds 3 points to a row and to each wrapped line, held only up to
    about 30 points.
    - **Single and double underlines change no row**, wrapped or not, in any face (1,206 rows).
    - **An accounting underline adds `E` points to the row and to each wrapped line** (402 of 402
      wrapped rows add `E` a line). For Calibri, Arial, Aptos Narrow and Georgia,
      `E = 3 · max(1, floor(S · underlineThickness / unitsPerEm))` at every size (268 of 268; the
      thickness from the font's `post` table: Calibri 134, Arial 150, Aptos Narrow 50, Georgia 101
      of 2048). Times New Roman follows it except at 37 to 40 points (4, not 3); Courier New grows
      by single points (3 at 6 to 17, then 4, 5, 6, 7, 9, 10, 11 at 72), which a term from the
      accounting line's position (`round(S · usWinDescent / unitsPerEm)`) does not reproduce
      either. Double accounting adds what single does, except in Arial at 28 to 35 and from 41
      points, where it adds 3 less, and 6 less from 69 (9 at 72, where single adds 15).
    - **A workbook may hold no more than about 1,400 rows** for this route: in a first run with all
      faces in one workbook, every row from 1,406 on read 16, the default height of a row Excel
      had not fitted. Each face now has a workbook of its own.

59. **Placement of more faces and sizes (2026-11-19; `capture/screen_vertical.py` with Times New
    Roman, Courier New and Georgia at 9 to 24 points, and Calibri and Aptos Narrow at 13, 15, 17
    and 22, appended to item 55's cases: 780 rows a Normal font, 2,340 in `vertical.layout.tsv`).**
    The 1,080 earlier rows reproduce; the four item 55 lists as read under the sheet-tab bar now
    read clean, since each view starts at the previous view's last row. Every one of the 1,260
    new rows matches the placement predicted before the run from the row model (top baseline
    `ceil(S) + 1`, bottom `B = F − ceil(S) − 1`, at least the Normal font's, line inset `B − 2`).
    The ink, per face and size (the same in every row of it): Times New Roman 6/2, 7/2, 7.5/2.5,
    8/2.5, 9.5/3, 11/3, 12/4, 13.5/4, 16/5 from 9 to 24; Courier New 5.5/1.5, 6/2, 6.5/2, 7/2.5,
    8/2.5, 9.5/3, 10.5/3.5, 11.5/4, 14/4.5; Georgia 6.5/2, 7/2, 8/2.5, 8.5/2.5, 10/3, 11.5/3.5,
    12.5/4, 14/4, 17/5; Calibri 8.5/2.5, 9.5/2.5, 11/3, 14/4 and Aptos Narrow 8.5/2.5, 10/3,
    11.5/3, 14.5/4 at 13, 15, 17 and 22. The descender is half a point either way by alignment at
    Times New Roman 11, 16 and 20 and Georgia 11 and 20, as at Arial 11 and 16.

60. **Rules and text color on screen (2026-11-19; `capture/screen_rules.py`: "HHHH" in the six
    faces at 9, 11, 14, 20 and 36 points without a rule and under each underline and a
    strikethrough, at zoom 100 and 200; "Total" and 12 in Calibri 11 under nine formats; 396 rows
    in `rules.layout.tsv`; predictions written before the run in `capture/build/`).** Positions
    are in screen points at the screen size `P = S · zoom / 100`, from the font's tables:
    - **Thickness:** an underline's is `max(1, floor(P · post.underlineThickness / unitsPerEm))`
      (119 of 119 single and accounting rules, where `round`, predicted, gave a thicker line at
      zoom 200), a strikethrough's `max(1, round(P · OS/2.yStrikeoutSize / unitsPerEm))` (58 of
      60; the two others are a one-pixel read at the top of a 36-point row at zoom 200, the strike
      itself measured as predicted below it).
    - **Position:** the single underline's top `floor(P · −underlinePosition / unitsPerEm)` below
      the baseline in 51 of 59 rows (six of the misses are Courier New's, whose underline sits
      higher than its table says); the strikethrough's top `round(P · yStrikeoutPosition /
      unitsPerEm)` above it in 57 of 60 (one real miss, Calibri 9 at zoom 200); the accounting
      rule's top `round(P · usWinDescent / unitsPerEm)` below it in 58 of 60 (Aptos Narrow 9 and 20
      at zoom 100, a point lower).
    - **Doubles:** the second line lies two thicknesses below the first in 100 of 120 rows, and
      the first line of a double underline sits higher than a single one's in 24 of 60. Settled by
      item 62; read with item 62's baselines and its cut lines, every row of this capture but
      Calibri 9's single underline at zoom 100 (joined to the stems) matches `rule_metrics`.
    - **Text color:** text under `[Blue]General` shows blue and under `[Blue]@` blue, through a
      four-section format's `[Red]@` red; under `[Red]0.0`, two or three numeric sections, a fourth
      section `@` without a color, or a condition, text stays black. The numbers' colors match the
      package's in all nine formats. The `colors` suite's read-back gave black for text under
      `[Red]General`: one of the read-back's known misreports of colored text.
    - **Display (2026-11-21):** captured again in a macOS virtual machine (item 61), twice (the
      second time with the capture recording the display's profile in the header): all 360 rule
      rows match the first capture's, and the 20 colored ones of the 36 text-color rows read the specified
      colors (Excel's blue as `53 53 255` and `36 36 255` where the first capture read `50 50 246`
      and `33 33 245`, its red `255 37 37` where it read `235 70 57`). The first capture's display
      has the Display P3 profile, and its window captures are converted to sRGB, which pulls
      saturated colors a few units off. The VM's display profile ("Apple Virtual") has sRGB's primaries
      (its red, green and blue colorants equal the system sRGB profile's to four decimals).
      `rules.layout.tsv` is the VM's capture since, its header recording `display_profile`;
      every color reads as the same named color as before.

61. **Times New Roman's accounting rows at 36 to 41 points (2026-11-21; `capture/font_heights.py
    accounting`, Times New Roman and Georgia at every half point from 36 to 41, plain and under
    single and double accounting, one line and three wrapped, 132 rows in
    `accounting_height.layout.tsv`; the first capture of this repository run in a macOS virtual
    machine with Excel 16.115 (26110837), after the `wrapped` part of item 57 reran there with
    all 144 data lines identical to its committed capture).** All 132 rows were predicted before
    the run: Times New Roman's accounting underline adds 4 points from 36.5 to 40, single and
    double alike and per wrapped line, where item 58's rule gives 3, and 6 from 40.5 as the rule
    says; Georgia, with nearly the same thickness (101 of 2048 against 100), follows the rule. A
    half size takes the next whole one. No rule explains the 4: in both faces the accounting line's
    top (`round(S · usWinDescent / unitsPerEm)`) equals the face's descent `B` at every size from 7
    to 72, so its position adds nothing there, and the thickness does not tell the two faces apart.
    The package keeps the four sizes as captured.

62. **Where a double underline's lines go (2026-11-21; `capture/screen_rules.py rules_double`:
    "HHHH" in Calibri, Arial, Aptos Narrow, Times New Roman and Georgia at every size from 9 to
    36 points and from 40 to 72 in steps of 4, under each underline and a strikethrough, at zoom
    100 and 200, then 20 small rows; 1,850 rows in `rules_double.layout.tsv`, captured in the
    macOS virtual machine, display profile with sRGB's primaries).** Predictions were written
    before the run (`capture/build/`), with a third of the 370 face, size and zoom combinations
    held out (seed 20261121): the placement as it stood (a double's first line at the single
    underline's top) and the stepped double below, from the font's tables. Read with each size's
    baselines from rows no rule touches: the strikethrough row for the plain rows, the single
    accounting row for the accounting rows. The first run, with column B 30 characters wide, read
    no accounting underline where "HHHH" overflowed the cell (24 rows from 56 points): the
    underline spans the cell, so it was shorter than the text and not taken as a rule. The run
    used here has a 60-character column and differs from the first only in those rows and in 8
    strikethrough rows that gained the line described below.
    - **Screen size alone:** wherever the same screen size `P = size · zoom / 100` occurs at both
      zooms (95 face and screen sizes), the lines are equal.
    - **Single and accounting:** a single accounting underline has the single's thickness; a
      double accounting underline's first line is at the single accounting line's top, and its
      lines have the double underline's thickness and gap. The font tables give the single
      underline in 357 of 369 rows, the single accounting underline in 335 of 370 (Aptos Narrow's
      a point lower at 20 screen sizes, Calibri's from 80), the strikethrough in 361 of 370. From
      80 screen points Calibri's lines fall on half screen points.
    - **The double's first line** starts at the single underline's top and steps up by its line
      thickness until the double (three thicknesses) ends at or above the accounting underline's
      top, as Calibri 11 at zoom 100 shows (single at 1 point, double at 0 and 2, accounting at
      3); the second line lies two thicknesses below (366 of 369 rows; three thicknesses in
      Times New Roman at screen sizes 38 and 40). The first line can rise above the baseline:
      Arial 9 at zoom 100 a point above, as Calibri 9 at zoom 100 in item 60.
    - **The double's thickness** is `max(1, floor(P · min(underlineThickness, yStrikeoutSize) /
      unitsPerEm))`, 232 of 246 selection rows, against 215 for the single's thickness. Arial
      alone tells them apart: its strikeout size is 102 units, its underline 150, and its doubles
      are thinner than its single underline.
    - **Scores, the double's two lines exact:** the placement as it stood, 238 of 369 readable
      rows; the stepped double from the tables, as predicted, 282; the same with the captured
      single, thickness and accounting lines, 298. The rule adopted (the stepped double with the
      double's own thickness and no stop at the baseline, chosen on the selection rows) scores
      198 of 246 selection rows and, scored once, 98 of 123 held out (88 for the prediction).
      Exact in Aptos Narrow but for 9 points and in Georgia but for 128 and 144 screen points.
    - **Not explained:** in Arial at most screen sizes from 29, in Times New Roman at about half
      of those from 38 and in Calibri from 80, the first line is drawn one to three screen points
      higher than the rule gives, and in Arial at some sizes the lines are a screen point thicker
      than `floor` gives. A stricter fit test, a fit in the font's own units, a fit against the
      row's bottom and a step of the single's thickness were tried; none explains them. The
      package returns the drawn lines at every captured screen size (`capture/rule_table.py`
      writes `src/xlformat/_rules_drawn.py`) and the rule elsewhere; `QUIRKS.md` lists the misses.
    - **A double accounting underline outgrows its row at zoom 200:** at zoom 100 every double
      accounting underline ends 2 pixels above its row's bottom (the row is fitted to it); at
      zoom 200 the second line reaches that point and runs on into the row below in 55 of 185
      rows, the next row showing its end at its top. The rows' heights are sheet points, fitted
      at the sheet's size, and the lines are placed at the screen size.

63. **Courier New's rules and screen sizes that are not whole (2026-11-21; `capture/screen_rules.py
    rules_courier`: Courier New at every size from 6 to 72 points and every half size from 36.5
    to 71.5, Times New Roman from 36 to 41 in half steps, Calibri at 9, 14, 20, 36 and 48 as
    controls, each under every underline and a strikethrough, zoom 100 and 200, 1,190 rows;
    `rules_zoom`: Courier New and Calibri at 20 sizes from 8 to 70.5, zoom 100 and 150, 400
    rows; both in a macOS virtual machine).** Predictions and their scorer were committed before
    the runs (`capture/courier_predict.py`, `capture/predictions/`): Courier New's double with
    its second line at the single's table position `u = floor(P · 477 / 2048)` and its first a
    gap above it, the gap a table by screen size (2 up to 17, then 3 from 18, ... 9 at 65 to
    72), one point lower at `P` = 12; the single at `u` while the gap is two thicknesses, on the
    double's first line above that; accounting at `round(P · 615 / 2048)`, a double accounting
    underline's second line the gap below. For a fractional `P`, four candidates: the nearest
    whole size (a half up), `floor`, `ceil`, and the formulas fed the fraction.
    - **Courier New at whole screen sizes:** 488 of 490 rows as predicted; the two others,
      Courier New 6 at zoom 100, show no line to the reader. Zoom 200 at a size equals zoom 100
      at twice that size in 155 of 155 pairs. At the odd screen sizes from 73 to 143, measured
      here, the gap rises from 10 to 19, one value at each size. The double is drawn a point
      lower at `P` = 12 at both zooms, the single not. The predictions' gap table came, up to
      72, from Courier New's accounting rows (item 58), and above that from an earlier screen
      reading at even sizes; every one of the 66 accounting rows readable on screen grows by
      the drawn gap plus the line's thickness, single and double accounting alike.
    - **Times New Roman, not predicted:** from 36.5 to 40 points at zoom 100 (screen sizes 37 to
      40; 36.5 rounds to 37) its double behaves as Courier New's: second line at the single's
      table position, first line three thicknesses above it, the single on the double's first
      line, a double accounting underline's lines three thicknesses apart. That is the 4 points
      its accounting rows add there (item 61) and the three-thickness gaps of item 62.
    - **One law for accounting rows:** in every face, an accounting row grows by its line's
      thickness plus the gap of a double drawn in that line (`rules_double` and
      `underline_height`): three thicknesses where the gap is two, Arial's double accounting
      with its thinner double lines (the 3, 6 and 9 points of item 58), Times New Roman's 4 at
      37 to 40, Courier New's gap and thickness. Every captured row height is unchanged.
    - **Screen sizes that are not whole:** at zoom 100's half sizes (Courier New 36.5 to 71.5)
      the nearest whole size and `ceil` fit 180 of 180, the fraction 147, `floor` 129. In
      `rules_zoom` the nearest whole size fits best: Courier New 170 of 180 fractional rows,
      Calibri 156 (`ceil` 162 and 143, the fraction 145 and 141, `floor` 127 and 126). With the
      drawn lines at that whole size in place of the tables, 23 of 400 rows differ by a screen
      point (`QUIRKS.md`). At screen size 34.5 Courier New draws a point lower at zoom 150 than
      at zoom 100; Calibri draws alike.
    - **The reader at other zooms:** at zoom 50 (one pixel a sheet point) it stopped at its first
      view of large rows, so `rules_zoom` runs at 150. There Excel rounds each row to whole
      pixels, so the reader takes the known 3 pixels a point and each row's own band, and the
      zoom-150 rows were read again from the run's screenshots after that change; the zoom-100
      rows read identically both times. The scorer's cut of a line at the row's bottom, from the
      row's height, was corrected after the run for the same rounding: equal lines had counted as
      different.
64. **A cell font whose padding passes the Normal font's (2026-11-22; `capture/cases.py
    cell_font_large`: the cell-font values in Calibri 16, 18, 20, 24, Aptos Narrow 18, 20, 24
    and Arial 14, 16, 18, 20, 24 cells of a Calibri 11 workbook, at every point from 11 to 100,
    26,026 rows, in a macOS virtual machine).** A column's padding is `2·ceil(MDW/4)+1`, 5
    points up to a digit of 8, so no earlier suite had a cell font whose padding differed from
    the Normal font's. Predictions and their scorer were committed before the run
    (`capture/padding_predict.py`, `capture/predictions/cell_font_large.tsv.gz`) with two
    candidates: the cell's budget the column's (the model then), and the budget less
    `max(0, P(cell) − P(normal))` points, General's units less that over the cell font's digit.
    They differ on 3,906 of the 25,740 rows with a width; the Normal font's rows and the digit-8
    controls (Calibri 16, Arial 14) are not among them. The second candidate fits 25,740 of
    25,740 rows; the first misses all 3,906 where they differ (a cell one character short:
    `###` where Excel shows `##`). Calibri and Aptos Narrow from 18 points and Arial from 16
    lose 2 points, Arial 24 (digit 13, padding 9) 4.
65. **Excel for Windows by capture jobs (2026-11-22; `capture/job.py`, `tests/captures/windows/`).**
    A group of suites runs as one job in sheetmill's capture-job format (version 1, as defined
    at <https://github.com/sheetmill/sheetmill/blob/dda138fddfd5e341e7f3853ac60876f0c3386413/docs/capture-jobs.md>
    with every operation and argument the committed manifests use), one workbook per suite, each
    built as for the Mac with fixed zip times and document dates. The
    steps are the Mac capture script's: `copy_text` for a width-less column, `set_size` and a
    `read` of each cell's text for a column at a width (with its width read back in units and
    points), `autofit` and a width read for a measure sheet, and the display format's font color
    per cell for a suite that reads colors. Each suite file in `tests/captures/windows/` has the
    Mac schema and holds the job's result header whole (`job_header`); the manifest is beside
    them as `<group>.job.json`, and `tests/test_windows_captures.py` writes each job again from
    its `job_id` and requires the same manifest and input checksums.
    - **Glyph tables, 96 dpi** (groups `tables_calibri`, `tables_aptos_narrow`, `tables_arial`;
      Excel 16.0.20527.20196, Microsoft 365, Current Channel): every `measure*` and `space_fill*`
      suite of the three families, four styles, nine sizes, 216 suite files.
66. **Windows rules at 96 dpi (2026-11-22; group `rules`, the build of item 65).** 50 suites,
    119,776 rows: columns without a width under base widths 6 to 12 (`column_default_*`), file
    widths on either side of a 1/256 step (`column_boundary*`), fills past 255 characters
    (`long_fills`), file widths at every size (`column_file*`), cell fonts against a Calibri 11
    Normal font (`cell_font_styles`, `cell_font_large`, `cell_font_arial`) and error values
    (`error_width`). The package's own Windows rendering of every row other than the error values'
    was committed before the run. The package missed 358 of those 116,768 width rows, all at a half
    width (2.5, 4.5, ...), each one character or `#` short: Windows rounds a column's half pixel up,
    where the package rounded it to even (36.5 pixels is 37 at a digit of 7 and width 4.5). With
    that rounding every row of the 50 suites matches, among them the 28 `General` rows under a
    larger cell font. The Mac rounds a half point up too (item 67). The group confirms on Windows:
    the default column rounded up to a multiple of 8 pixels at every base width and size; a fill
    past 255 characters showing 255; every 1/256 boundary width truncated, as on the Mac; and a cell
    font losing the padding it has beyond the Normal font's (item 64).
67. **A column of a half point on the Mac (2026-11-22; `capture/cases.py column_half_points_*`:
    the cell-font values in eight Normal fonts, Calibri 9, 11, 14, 18 and 20 and Arial 16, 20
    and 24, at every width from 1 to 20 whose column `MDW · w + P` is a half point, 4,180 rows
    and 190 columns, in a macOS virtual machine).** No earlier Mac suite set a width giving a
    half point. Predictions and their scorer were committed before the run
    (`capture/half_predict.py`, `capture/predictions/column_half_points.tsv`) with two
    candidates, the package's rounding to even and rounding up, as Windows rounds a half pixel
    (item 66). They differ on 96 columns' points and 143 rows' texts. Rounding up fits all 96
    columns and all 143 rows, to even none of them; the 94 columns and 4,037 rows where the two
    agree fit both. One rule for both platforms: a half rounds up (12.5 points is 13 at Calibri
    9 and width 1.5).
68. **Windows validation at 96 dpi (2026-11-22; groups `validation_numbers` and
    `validation_general`, the build of item 65).** Rows the Windows tables were not fitted on: 32
    suites and 337,117 rows, among them `numeric_core_width` in Calibri 11, Aptos Narrow 11 and
    Arial 10, `cell_font_numeric`, `General` at every point from 9 to 24 and among literals,
    `General` in cell fonts, narrow columns, fills, letters and elapsed decimals. The package's
    Windows rendering of every row was committed before the runs. Every one of the 331,786 rows at
    a width is as predicted. Of the 5,331 width-less rows, read through the clipboard, 189 differ,
    all in `letters`, `letters_upper` and `elapsed_decimals`: the Mac's two known deviations of the
    clipboard (a Buddhist-year code's plain year, an elapsed code after a date code), the same on
    Windows. In character mode 23 rows of Arial 10 and `width_fill` show a fill one character
    shorter than the width, because the text's glyphs are wider than a digit; they are
    glyph-slack rows (`tests/test_captures.py`). The merged-cell suites, whose rows hold the
    block's width in the Mac's points, are captured on Windows by their own group (item 71).
69. **Windows row heights at 96 dpi (2026-11-22; group `rows`, the build of item 65).** The
    workbooks of the Mac's row capture (item 44), one per Normal font (Calibri, Aptos Narrow and
    Arial, four styles, nine sizes), each row's height read by the job: 34,992 rows in
    `tests/captures/windows/row_height.layout.tsv.gz`, without the Mac's standard-height lines (the
    job format reads no sheet property; the row without an element gives the same height). In
    pixels, a face has a height H and a descent D, and a row is `max(lines · H − D) + max D` over
    its cells, the Normal font a one-line cell among them: `capture/windows_rows.py` takes H from
    each face's own row and searches D, and the table fits all 34,992 rows, each D the only value
    that does. Calibri and Aptos Narrow are the same in every style; Arial's bold and italic differ
    from its regular at 11, 12, 14, 20 and 24 points (bold Arial 11 is 20 pixels, regular 19).
70. **Windows built-in formats (2026-11-22; group `builtin`, the build of item 65).** The Mac's
    probe of item 49 as a job: ids 0 to 163 in four workbooks, each id's format read as stored and
    as shown locally and seven values' texts at a column width of 40, in the Windows
    `tests/captures/windows/builtin_formats.layout.tsv`. No group was refused. Every format string
    is the Mac's except the 20 ids whose Mac string is the short date: 14, 27 to 31, 36, 50 to 58,
    71 and 72 are `m/d/yyyy`, and 22 and 78 `m/d/yyyy h:mm`, the en-US Windows short date; the
    stored and local strings agree for every id. The package's Windows rendering of each format
    Windows reports gives all 1,148 texts.
71. **Windows merged cells (2026-11-22; group `merged`, the build of item 65).** `merged11` and
    `merged14` as a job, 5,940 rows: each block's anchor column read as any other, and every
    column of the block read in row 1, its width the sum of their points as Excel for Windows
    measured them (a hidden column reads 0). The package's Windows rendering, committed before
    the run with each block's points predicted from its columns' file widths, holds for every
    row, block widths included: a merged block formats as one column of its columns' pixels
    with one padding, as on the Mac (item 40).
72. **Windows TEXT (2026-11-22; group `text_function`, the build of item 65).** The
    `text_function` suite as a job: Excel's `TEXT` over every format of the other suites, 29,580
    cells computed when the workbook opens, read through the clipboard. The prediction committed
    before the run was the package's `text_function`, which follows the Mac: every row is as
    predicted, so `TEXT` gives the same text on both platforms in en-US.
73. **Window pictures on Excel for Windows: the pilot (2026-11-23; group `screen_pilot`,
    `capture/screen_windows.py`, the build of item 65, ClearType font smoothing as the header
    records it).** Calibri and Arial at 9, 11 and 20 points under no rule, each underline and a
    strikethrough at zoom 75, 100 and 200, and Calibri and Arial 11 placed top, center and bottom
    in rows of the face's height H, H + 13 and H + 14 pixels and 2H, fitted and wrapped, at zoom
    100: 9 pictures, in `screen_pilot_rules.layout.tsv` and `screen_pilot_vertical.layout.tsv`.
    - **The frame.** The column headings' border covers the top pixel of a view's first row, so
      that row is never whole; row 1 is every first view's first row and is not measured (the
      groups after the pilot put a filler there). Every other band of every view begins where
      the rows above it end, each row's height drawn as whole pixels rounded half up and the
      rows stacked: at zoom 100 and 200 the pixels are exact, at 75 a row of 16.5 pixels is 17.
      The reader anchors each view on those bands and stops when one disagrees.
    - **A light blue ribbon icon** (155, 222, 255) passes the reader's cyan marker test, so a
      marker column is now one whose fill runs down 8 pixels or more.
    - **Placement, in the 27 rows measured (baseline: the H stems' last ink row, from the row's
      first pixel row).** Top-aligned text has its baseline at H − D, centered text at
      ⌊(R − H)/2⌋ + H − D in a row of R pixels, and bottom-aligned text at R − max(D, D'), D'
      the Normal font's descent: Arial 11 (D 4) in a Calibri 11 workbook (D 5) sits a pixel
      higher than its own D would put it, as the Mac's rule of item 55 does in points. These
      are the pilot's rows only; `screen_vertical` decides the rules.
    - **Rules, findings only.** At zoom 75 and 100 every line, the strikethrough's too, lies a
      pixel lower against the measured baseline than the Mac's lines of item 60 read in device
      pixels at the ppem rounded to a whole pixel; at zoom 200 the lines are thicker than the
      Mac's floor gives (2 or 3 pixels). Neither is applied to `rule_metrics` until
      `screen_rules` measures it across the faces and sizes. Two rows read as the Mac's do at
      their edges: a double accounting underline whose second line would pass the row's last
      pixel shows one line (zoom 75), and a line on a row's first pixel row is the row above's.
74. **Text placement on Excel for Windows (2026-11-23; group `screen_vertical`, the build of item
    65).** "Hxg" in Calibri, Aptos Narrow and Arial at the nine table sizes, fitted, wrapped to two
    and three lines, and placed top, center and bottom in rows of H, H + 13 and H + 14 pixels and
    2H, with bold, italic and bold italic at 11, 12 and 20 points, in a Calibri 11 workbook; and
    the three faces at 9, 11 and 20 points in workbooks of Calibri 9 and 20, Arial 9 and 11 and
    Aptos Narrow 11: 693 rows from 33 pictures at zoom 100, in `screen_vertical.layout.tsv`.
    Every band after a view's first lies at the view's one offset from the rows (760 of 760). In
    pixels from the row's first pixel row, H and D the cell face's height and descent (item 69)
    and D' the Normal font's descent, the baseline of every row is:
    - **top:** H − D; **center:** ⌊(R − H)/2⌋ + H − D in a row of R pixels; **bottom:**
      R − max(D, D');
    - **wrapped (bottom-aligned):** lines H apart, the last one D' − D higher still where the
      face's descent is smaller than the Normal font's (Calibri 9 and 10, Aptos Narrow 9, Arial 9
      to 12 in the Calibri 11 workbook: a pixel), as the Mac's wrapped lines sit by the difference
      of their insets (item 55).
    These are the Mac's placement rules in device pixels. The reader now also drops a marker run
    under 4 pixels: with the Arial 9 Normal font, column A's marker column lay under the same
    light blue ribbon icon as in item 73, above the cells.

75. **Rules on Excel for Windows (2026-11-23; groups `screen_rules` and `screen_rules_zoom`, the
    build of item 65).** "HHHH" in Calibri, Aptos Narrow and Arial at every size from 9 to 36 and
    from 40 to 72 in steps of 4 under each underline and a strikethrough at zoom 100 and 200
    (1,110 rows from 144 pictures), and Calibri and Arial at the nine table sizes at zoom 75, 90,
    100, 110, 125 and 150 (540 rows from 27): `screen_rules.layout.tsv`,
    `screen_rules_zoom.layout.tsv`. Every view's bands lie at its one offset. Measured from the
    baseline (the H stems' last ink row), the lines follow no candidate closely: the Mac's rule
    formulas of item 60 read in device pixels at the ppem rounded to a whole pixel give 62 of
    1,650 rows; every line a pixel lower, 958; that with the thicknesses rounded, 1,133 (at zoom
    200 a single underline is often two pixels where the floor gives one). No rule is taken into
    `rule_metrics` for Windows from these rows; they are what a Windows rule or table is fitted
    to. A double accounting underline's second line that ends on the row's last pixel row is cut
    there (item 78 draws it whole in taller rows): its thickness in these rows is no evidence.
76. **Wrapped text under a larger Normal font on Excel for Windows (2026-11-23; group
    `screen_wrapped`, the build of item 65).** Bottom-aligned cells wrapped to two and three lines
    in Calibri 11, Arial 11, Aptos Narrow 14 and Arial 18 in a Calibri 20 workbook and Arial 9
    and Calibri 9 in an Arial 14 one, faces whose descent D is smaller than the Normal font's
    D', with Calibri 24, Calibri 14 and Arial 16 beside them as controls: 18 rows from 2
    pictures, `screen_wrapped.layout.tsv`. Written as a prediction from item 74's wrapped rows
    before the run, the last line's baseline at R − max(D, D') − max(0, D' − D), lines H apart,
    holds for all 18; without the second term, for the 6 controls only. Wrapped lines sit the
    difference of the descents higher, as the Mac's do by the difference of their insets.

77. **Rules on Excel for Windows at new sizes and zooms (2026-11-23; group `screen_rules_fresh`,
    the build of item 65).** Calibri, Aptos Narrow and Arial at 37, 38, 39, 41, 43, 45, 49, 53
    and 57 points under each underline and a strikethrough at zoom 80, 120, 140 and 175, none of
    which items 73 and 75 hold: 540 rows from 87 pictures, `screen_rules_fresh.layout.tsv`.
    Rules written from the rows of item 75 and frozen before this run hold for every row, with P
    the ppem rounded to a whole pixel (size · 4/3 · zoom / 100), em the face's units per em and
    every rounding half up, positions in pixels below the baseline (the H stems' last ink row):
    - thickness of a single underline, a single accounting underline and a strikethrough:
      max(1, round(P · thickness / em)), from `post.underlineThickness` and
      `OS/2.yStrikeoutSize`;
    - single underline: round(P · −`post.underlinePosition` / em) + 1;
    - strikethrough: round(P · `OS/2.yStrikeoutPosition` / em) − 1 above the baseline;
    - accounting underline (single, and a double's first line): the hinted descent + 1, the
      descent being Arial's `VDMX` yMin at P and round(P · `OS/2.usWinDescent` / em) for
      Calibri and Aptos Narrow, which have no `VDMX`;
    - a double underline's two lines (both kinds): twice a line's thickness apart, a double
      accounting line as thick as a double's;
    - Aptos Narrow's double underline: the single's top and thickness, stepped up a thickness at
      a time until it ends at or above the accounting underline's top, the Mac's rule of item 62.
    A double accounting underline's second line past the row's last pixel is not measured (10
    rows), and one ending on the row's last pixel row is cut there (item 78): its thickness is
    no evidence. The font numbers are the Mac's copies of the faces (Calibri 6.20, Arial 6.80i,
    Aptos Narrow 2.01), where Windows draws Calibri 6.27 and Arial 7.07; they agree at the ppems
    measured here (39 to 133). Calibri's and Arial's double underline (its top and thickness)
    follows none of these rules.

78. **Rules by ppem on Excel for Windows, a row holding every rule (2026-11-23; group
    `screen_rules_table`, `capture/screen_table.py`, the build of item 65).** "HH" in Calibri and
    Arial, a row a face and size, its cells under a single underline, a double, a strikethrough,
    a single accounting and a double accounting underline side by side (three to five to a row,
    as fit the window at the zoom), one workbook per zoom at 16 zooms from 15 to 400: 4,370
    cells from 372 pictures, `screen_rules_table.layout.tsv`. Each cell gives its own baseline
    (the H stems' last ink row) and the row's, from its single underline's cell, since a double's
    first line can lie on the stems' last row (at ppem 9 and 10 in items 73 and 75).
    - Zoom 15: column A is about 5 pixels wide and the reader finds no marker in it; its 10
      cells are written unmeasured.
    - In the workbooks of zoom 150 and 200, which define 1,431 fonts each, every cell from F201
      on (Arial 29's double accounting, then Arial from 29.5 to 72 points) is drawn in the
      default font, without its underline: F201 is the first cell whose font is number 1,000
      in the file's list (counting from 0), and the cells before it in its row are drawn in
      their own fonts. Rows from 202 on keep 15 points, fitted to that font: 172 rows, a gap
      in this capture. The other 14 workbooks define at most 301 fonts and are drawn as built.
      Observed on Excel for Windows: in that workbook, cells whose font is number 1,000 or later
      in the font list were drawn in the default font.
    - Against items 73 and 75 at the sizes and zooms both hold (zoom 75, 100, 150 and 200,
      measured from the baseline, a double from its single's): every top, thickness and gap
      of the single, strikethrough, single accounting and double underlines agrees (90 of 90
      rows), and the double accounting's tops and first lines too. The double accounting's
      second line, which ended on or past the row's last pixel row there, is drawn whole here,
      in rows about 2 points taller.

79. **The cells of item 78 drawn in the default font, again (2026-11-23; group
    `screen_rules_table_arial`, the build of item 65).** Arial from 29 to 72 points under the
    five rules at zoom 150 and 200, in four workbooks of at most 220 fonts: 870 cells from 57
    pictures, `screen_rules_table_arial.layout.tsv`, every row fitted. They agree with items 75
    and 78 at every size, zoom and rule both hold, but for the double accounting's second line
    cut there by the row's last pixel row. Over items 78 and 79 together (the cells of this item
    in place of those item 78 drew plainly), with P the ppem:
    - item 77's rules hold for every thickness (every measured cell) and every double's gap of
      two thicknesses; the single underline's, the strikethrough's and the accounting
      underlines' tops hold in Arial at P 11 to 384 and in Calibri at P 11 to 170. In Calibri
      from P 171 (171 to 192, and every eighth P to 384), every one of those lines is a pixel
      higher, measured from the H stems' last ink row; below P 11 both faces miss by a pixel
      here and there (P 9 and 10 as in item 75's rows);
    - an equal P draws equal lines: 5,976 face, rule and part keys drawn at two zooms or more
      agree but for 58, each the thickness of Calibri's double accounting second line where the
      row's last pixel row cuts it (72 of the 73 cells where that line is thinner than the first
      end on the row's last pixel row).
    At zoom 15 nothing is measured (item 78), and 14 double gaps, all at P 14 or less, are not.

80. **Rules at the large ppems items 78 and 79 left out, and Aptos Narrow (2026-11-23; group
    `screen_rules_table_high`, the build of item 65).** Calibri and Arial at every ppem P from
    193 to 383 not a multiple of 8, once each (both doubles; Calibri's single, strikethrough and
    single accounting underlines too), and Aptos Narrow under every rule at every P to 11 (zoom
    25 and 75) and every eighth P from 200 to 384 (two zooms each, 384 at zoom 400): 1,521 cells
    from 555 pictures in 23 workbooks of at most 161 fonts, `screen_rules_table_high.layout.tsv`.
    At zoom 25 Excel draws no vertical gridlines; the reader places those cells from the columns'
    points. Written from items 78 and 79 before this run, these hold for every measured cell:
    - Calibri from P 171: item 77's tops of the single, strikethrough and accounting underlines
      a pixel higher, their thicknesses as item 77's (168 cells of each);
    - Aptos Narrow from P 200: item 77's rules for every line and the Mac's stepping rule for its
      double (47 cells of each part);
    - Arial: the double accounting's top as item 77's accounting top, but at P 255, a pixel
      higher (167 of 168); and in both faces a double's gap of two thicknesses.
    Aptos Narrow below P 12 misses item 77's tops here and there, at zoom 25 and 75 alike, as
    the other faces do (item 79); its accounting lines at zoom 25, in rows of about 5 pixels, are
    mostly past the row. With items 78 and 79, Calibri's and Arial's double underlines (both
    kinds) are now measured at every P from 1 to 384, and 6,416 face, rule and part keys drawn
    at two zooms or more agree but for 67, each a line cut by its row's last pixel row (58 of
    item 79's, 9 of Aptos Narrow's double accounting at zoom 25). Such a line is not cut where
    Excel draws it: it goes on into the row below, under that row's top gridline. Of the 53
    double accounting second lines of item 78 that end on their row's last pixel row thinner
    than their first, 35 lack one pixel row, the row below's gridline row; of the 18 that lack
    two or three, 13 show the rest on the row below's next pixel rows (5 do not, unexplained).
    At zoom 25, which draws no gridlines, Aptos Narrow's lines show on the next row's first
    pixel rows.

81. **Text insets on screen, both platforms (2026-11-23; `capture/screen_insets.py`; Windows
    group `screen_insets`, the build of item 65; the Mac in a macOS virtual machine, 16.115).** "HH" in
    Calibri, Arial and Aptos Narrow at every size from 9 to 36 points and every fourth from 40
    to 72, left- and right-aligned under a single underline (which runs from the text's origin
    to its end) and under a single accounting underline (which spans the cell), in workbooks of
    two Normal fonts (Calibri 11, Aptos Narrow 20), at zoom 100 and 150: 444 rows each,
    `windows/screen_insets.layout.tsv` and `insets.layout.tsv`. The clear space between each
    gridline and the text is `ceil(D / 4)` screen units (pixels on Windows, screen points on the
    Mac), `D` the width of the cell font's digit at its screen size (Windows' ppem, the Mac's
    rounded screen size), `round(screen size * digit advance / em)`; on Windows Calibri and Aptos
    Narrow hint the digit at ppem 72 to 37 pixels, a pixel wider. Every row of both platforms
    holds it, the right side as the left, a seeded third of the face, size and Normal font keys
    held out from the fit and scored after it (148 of 148 on each platform). The Normal font
    moves nothing. An accounting underline's cell places its text as a plain one (the Mac's
    gridline is two device pixels wide, one screen point; counted from its first pixel column,
    the accounting cell's text and line, in column D, start where the plain one's do, in column B
    from the end of column A's fill). Counted from the cell's left boundary, its gridline
    included, the left inset is a screen unit more than the clear space. In the
    Mac's first face row of each workbook (Calibri 9 and 40) the right accounting cell's ink
    reads up to 25 pixels past its line, unexplained; its line agrees. The same rule for the
    Normal font is the column padding's, two insets and the gridline; for Calibri 11 on the Mac,
    3 points from the left boundary and 2 before the right, as Excel's print layout places it
    (`capture/alignment.py`). The table pictures of item 78 read one pixel wide on column B's left (the
    gridline there is under column A's fill); this capture's reader takes that edge from the
    fill.

82. **Glyph advances per face, from autofit widths (2026-11-23 and 24; `capture/faces.py`,
    `capture/face_fit.py`; Excel for Mac 16.115 in a macOS virtual machine; files in
    `tests/captures/faces/`).** Four groups of autofit captures (the measure method, one
    workbook per suite, each style a cell font over the Normal style), for 27 families: Calibri,
    Arial, Aptos Narrow, Aptos, Arial Black, Arial Narrow, Book Antiqua, Bookman Old Style,
    Calibri Light, Cambria, Candara, Century Gothic, Comic Sans MS, Consolas, Courier, Courier
    New, Garamond, Georgia, Haettenschweiler, Helvetica, Impact, Lucida Console, Rockwell,
    Tahoma, Times New Roman, Trebuchet MS and Verdana, in regular, bold, italic and bold italic.
    - **Check** (`faces_c10_<family>`, `faces_c13_<family>`; 58 workbooks, 59,624 columns, 35
      minutes): each of 218 characters (space, printable ASCII, the cp1252 code page's others)
      ten times, a digit five-run, twelve texts mixing ASCII and other characters
      (`1.234,56 €`, `naïve résumé`), and long texts (14 to 31 digits, a sentence cut at 20 to
      55 characters). MS Sans Serif, which the Mac lacks, autofits as Times New Roman at every
      text of both sizes (1,028 of 1,028 each). Segoe UI, also absent, autofits as none of the
      families (the closest, Tahoma, matches 104 of its 257 ten-runs at 10 points).
    - **Recovery** (`faces_r383_<family>`, `faces_r397_<family>`, `faces_r409_<family>`; 84
      workbooks, 79,968 columns, 46 minutes): every ASCII character `g` as `é + g·N + é`, every
      other as `g·N`, `é` alone `M` times, every digit's five- and ten-run; N and M the longest
      runs under 13 digit widths of the Normal font, from the 13-point check. A text holding a
      non-ASCII character is summed unrounded, so a width W gives `S · (2t + N·g)` within half a
      point of `W - P` (P the padding). For each face the paddings the digit runs allow, the
      padding rule and the three sizes leave one solution: every character pins to one multiple
      of `1/E` (E 2048; Consolas and Lucida Console 1024; Haettenschweiler 1000) but three, off
      every grid, which the face lacks (Haettenschweiler's `·` and `Ž`, Lucida Console's `€`).
      The space of an italic monospace face (Consolas, Courier, Courier New, Lucida Console)
      comes out half a unit past the grid there, while the check's spaced texts take the
      advance the face's other characters share (Consolas 10 italic: the sentence texts, 4 to
      10 points narrower with the space off the grid); it is given that advance. Segoe UI has no
      solution: its digit runs give 0.5379 em at 409 points, 0.5390 at 397 and 0.5379 at 383,
      not one ratio, so its widths are not proportional to the size.
    - **Padding** (`faces_p6` to `faces_p30`, `faces_p32` to `faces_p192`, `faces_phalf`,
      `faces_p1to5`; 38 workbooks, 10,080 columns, 6 minutes; Normal Calibri at the size): `0`
      five and ten times in every face. The five-run less five whole digits is the padding,
      `2·ceil(d/4) + 3` for an upright face (d its widest digit) at every size from 6 to 192,
      more by twice the overhang for an italic one; the ten-run is ten digits, the padding and
      the bonus below, which a wide digit earns against Calibri's (Verdana bold 12: 90 points
      are 15 of Calibri's 6-point digits, one point). A half size autofits exactly as the whole
      size it rounds to, half up (Calibri 8.5 as 9, Garamond 9.5 as 10). Under a Calibri 6
      Normal font every width of sizes 1 to 5 is a multiple of 5 points, so that workbook gives
      no padding.
    - **Switch** (`faces_s193` to `faces_s320`; 128 workbooks, 5,279 columns, 5 minutes; Normal
      Calibri at the size): in Calibri, Arial, Times New Roman, Verdana, Candara and Georgia,
      `0` and the six ASCII characters whose per-character rounding and whole-run rounding
      disagree most, five times each. Calibri rounds each character through 285 points and
      sums the run unrounded from 286 (228 of 228 deciding rows); the other five round each
      character at every size to 320. No row fits neither. Where the rounding stops is a
      property of the face, not one size. Sizes above 192 points are answered by the same
      per-character rule, unverified: this group measures autofit only, and no capture shows
      fit, `#` or fill decisions above 192 points, where the rounding of each character could
      stop as autofit's does (Calibri from 286). Item 88 later captured fit and `#` decisions of
      digit runs in Calibri and Arial from 194 to 318 points: each character rounds there too.
      Fill decisions above 192 points and the other faces' fit there stay uncaptured.

    The rule, on every check row but the runs of spaces, no-break spaces and soft hyphens
    (56,896 of 56,896): an ASCII character's advance is `u · S / E` rounded half up to whole
    points, and an ASCII text the sum; a text holding any other character sums every advance
    unrounded, one character at a time in double precision, and rounds the total half up
    (ten Haettenschweiler 10 `‰`, 5.05 points each, add up to 50.49999999999999, and Excel's
    width is 50 plus the padding, not 51). The autofit width adds the padding, twice the
    italic overhang and a bonus of `max(0, floor(W / D / 5) - 2)` points, W the text's width
    plus one overhang and D the Normal font's digit: a point at 15 digit widths and one more
    every 5. The bonus is item 41's tenth (ten `W` at Calibri 11 measure 101). Every glyph entry
    and overhang of the 108 per-size tables of items 24, 26, 30 and 48 follows from the
    recovered advances. Fit, `#` and fill decisions round every character, non-ASCII ones too:
    the euro rows of `numeric_core_width_arial10` and `cell_font_numeric` (`€ 99.00 ` in Arial
    10 shows `######` at width 6) fit only so.

83. **Text insets in more faces (2026-11-24; `capture/screen_insets.py`, `run faces`; Excel for
    Mac 16.115 in a macOS virtual machine; `insets_faces.layout.tsv`, 30 rows).** Item 81's
    workbook design under a Calibri 11 Normal font, at zoom 100 and 150, with Times New Roman,
    Verdana, Georgia, Courier New and Verdana italic at 11, 36 and 72 points. Every upright row
    holds item 81's rule with `D` the face's widest digit from its recovered advances (item 82):
    24 of 24, plain and accounting cells, the left and right insets alike. In Verdana italic the
    left inset and the accounting line hold it too, but right-aligned text ends further in, by
    the face's overhang at the screen size: 2, 7 and 14 points at zoom 100, 3, 10 and 21 screen
    points at zoom 150 (screen sizes 17, 54 and 108), an accounting cell's text as a plain
    one's while its line still runs to the clear space. The overhang at 54 is not measured
    (item 82 measures 48 and 56) and scales to 11 there, a screen point more than the capture
    shows. The face row read first in the workbook, Times New Roman 11, reads its right
    accounting cell's ink past its line, as item 81's first rows did.

84. **Italic text insets in the three default faces (2026-11-24; `capture/screen_insets.py`,
    `run italics`; Excel for Mac 16.115 in a macOS virtual machine; `insets_italics.layout.tsv`,
    18 rows).** Item 83's workbook with Calibri, Aptos Narrow and Arial italic at 11, 36 and 72
    points, zoom 100 and 150. Every row holds item 83's italic rule: the left inset and the
    accounting line by item 81's rule, right-aligned text (plain and accounting) further in by
    the face's overhang at the screen size (Calibri 11 italic: 2 points of clear space and 2 of
    overhang, 4 in all). One row, Arial 36 italic at zoom 150 (screen size 54), reads a screen
    point less than the overhang scaled from 56's, as Verdana's did in item 83. The face row read
    first in the workbook, Calibri 11 italic, reads its right accounting cell's ink past its line,
    as the first rows of items 81 and 83 did.

85. **Whole-pixel advances per ppem on Windows (2026-11-24; group `faces_windows`,
    `capture/faces_windows.py`, `capture/face_fit_windows.py`; Excel 16.0.20527.20196, Microsoft
    365, Current Channel, 96 dpi; files in `tests/captures/windows/faces/`).** One workbook per
    face and whole size from 8 to 24 points, for Aptos Narrow, Calibri, Arial and Times New
    Roman (68 workbooks, 120,912 columns, 15 minutes), its Normal font the face's regular style
    at that size; its cell fonts the four styles at the size and at the half size above it
    (none above 24), 528 cell fonts reaching every ppem from 11 to 32. Per cell font, autofitted
    one per column: every one of the 218 characters (space, printable ASCII, the cp1252 code
    page's others) five times (`W M @ % Æ Œ … ‰` three times), the space, the no-break space
    and the soft hyphen five times between two `x`, `0` ten times, and ten texts mixing ASCII
    and other characters. The job's header records Arial 7.07 and Times New Roman 7.13.
    - **Whole pixels.** Every run is a whole number of advances: no character, ASCII or not,
      sums unrounded as the Mac's autofit does (item 82). Each text's width is its advances,
      the padding of its cell font and the bonus below, in all 120,912 columns, the ten mixed
      texts included. The padding is item 82's rule in pixels, `2·ceil(d/4) + 3` for an upright
      face (d its widest digit), more by twice the overhang for an italic one.
    - **A ppem per size.** A size draws at ppem `size · 96 / 72`, a half rounded up: the eleven
      ppems that two sizes reach (8 and 8.5 at 11, 9.5 and 10 at 13, 23 and 23.5 at 31) give the
      same advances and overhang in every glyph, face and style.
    - **The bonus.** A text gains one pixel once its advances and the overhang reach 12 widths of
      the Normal font's widest digit (92 columns: from 12.00 widths every one, below 11.93 none),
      where the Mac's autofit starts at 15. The `0` ten-runs of ten italic cell fonts at ppem 13 and
      14 reach it (70 pixels and an overhang of 2 against a Normal digit of 6: Aptos Narrow and
      Calibri 9.5, Times New Roman 9.5 to 10.5), so the padding is the one that makes every run
      whole, not twice the five-run less the ten-run. Every text of the first four families stays
      under 14 widths; with the other families (below) texts reach 15.7 widths (Lucida Console
      9.5 bold italic, `naïve résumé`) and still gain a single pixel, so no second step falls
      below that.
    - **Hinting.** The advances follow the faces' units (item 82) scaled to the ppem and rounded
      in all but 0.7% to 3.3% of a style's advances in Aptos Narrow and Calibri, 7% to 14% in
      Arial and 7% to 23% in Times New Roman (98 of 218 glyphs at its regular ppem 29). The
      overhang of the italic styles is 2 pixels at ppem 11 and grows to 5 or 6 at 32.
    - **Earlier tables.** The 216 per-size suites of item 65 (Calibri, Aptos Narrow and Arial
      at 9 to 24 points, ASCII only) give the same whole advance for every glyph and the same
      overhang (`tests/test_glyph_tables.py`); their tenths are this bonus on a wide glyph's
      ten-run. With these advances every committed rendering is unchanged; before them a
      character outside ASCII measured as the widest digit on Windows.
    - **The other families** (groups `faces_windows_probe` and `faces_windows_2` to `_4`, the
      same build). A probe workbook naming the Mac's 23 other families in four styles at 11 points
      (`facesw_probe`): its job header lists Courier and Helvetica as missing (no font file on
      the machine) and the other 21 present, Arial Black, Haettenschweiler, Impact and Lucida
      Console in their regular file alone, Calibri Light in regular and italic, Garamond
      without bold italic and Tahoma in regular and bold; Windows draws a style without a file
      by synthesizing it. The 21 present then as above, seven to a job (357 workbooks, 634,788
      columns, 69 minutes): every run a whole number of advances, every pair of sizes at one
      ppem alike, every check text its advances, padding and bonus, in every style, synthesized
      ones included. The bonus is taken against the Normal font's widest digit: Bookman Old
      Style's and Impact's widest digit is wider than `0` at some sizes, and against `0` their
      longest texts would gain a pixel they do not.

86. **Windows row heights from 6 to 72 points (2026-11-24; group `rows_wide`,
    `capture/rows_wide.py`; the build of item 85; `windows/row_height_wide.layout.tsv.gz`).** One
    workbook per family and style, its Normal font Calibri 11 (item 69: H 20, D 5 pixels): Calibri
    at 6 to 40 points and the half sizes between and at 41 to 72, Aptos Narrow, Arial, Times New
    Roman and Courier New at 6 to 40, four styles each (964 faces, 20 workbooks, 4,840 rows). Per
    face a cell wrapped to 1, 2, 3 and 4 lines, and the face beside a Normal-font cell wrapped tall
    enough to set the row's top. Every row holds item 69's model, `max(lines · H − D) + max D`
    pixels: the wrapped rows step by H, the row beside the tall cell gives `max(Dn, D)` and the
    two-line row D, and the one-, four-line and beside rows all agree (4,840 of 4,840). The 108
    faces item 69 measured agree in H and D; sizes that draw at one ppem have one H and one D (872
    ppems, half sizes included).

87. **The padding at every size from 31 to 192, and the overhang's rule (2026-11-24;
    `capture/faces.py`, group `padding_more`; Excel for Mac 16.115, Microsoft 365 Subscription,
    in a macOS virtual machine; files `tests/captures/faces/faces_p<size>`).** Item 82's padding
    workbook at each of the 151 whole sizes from 31 to 192 it had not captured (33,824 columns,
    21 minutes), so that every whole size from 6 to 192 is captured. Every upright face's
    padding holds item 82's rule at every new size. For each italic face the 187 overhangs are
    one rule, `floor(a · S + b)` points: every pair of sizes bounds a, their intersection is
    an open interval for all 54 italic faces, and `capture/face_fit.py` stores the fractions of
    smallest denominator in it (Calibri italic `19/100 · S + 1/7`, Arial italic
    `21/116 · S + 1/10`, Verdana italic `20/99 · S + 1/50`; item 95 refits four faces' rules to
    383, 397 and 409 as well, Calibri italic to `55/289 · S + 1/9` and Verdana italic to
    `31/154 · S + 1/12`). Before this capture the captured
    sizes left two values possible at some sizes between them; the rule now answers every size
    and is unverified only below 6 and above 192. It gives the overhangs items 83 and 84 saw at
    screen size 54, which scaling the nearest measured size missed by a screen point: Verdana
    and Arial italic 36 at zoom 150 (10 and 9 points), and Verdana italic at 108 (21).

88. **Fit and `#` decisions above 192 points (2026-11-24; `capture/cases.py fit_large_*`; Excel
    for Mac 16.115, Microsoft 365 Subscription, in a macOS virtual machine; 10 suites, 2,160
    rows).** Item 82 found Calibri's autofit summing a run unrounded from 286 points, and no
    capture showed what a cell's fit does there. One workbook per face and size, its Normal
    font the face: Calibri at 194, 198, 287, 291 and 318 points and Arial at 195, 213, 292, 310
    and 317, the sizes from 193 to 320 where rounding each digit and rounding the run's sum
    decide the most rows differently. Runs of 1 to 12 nines in `0` and of 4 to 9 in `#,##0`,
    at column widths of 1 to 12 units: at width n the budget is n whole digits, so the two
    roundings part where a digit's advance is under its whole points. Every row is the package's
    text, each glyph rounded, in both faces at every size (2,160 of 2,160), Calibri from 287
    included: fit and `#` decisions keep rounding each glyph where Calibri's autofit stops. In
    character mode three rows a suite are glyph-slack rows (`#,##0` runs, the comma narrower
    than a digit).

89. **Windows row heights at every ppem from 1 to 96 (2026-11-25; group `rows_ppem`,
    `capture/rows_wide.py`; the build of item 85; `windows/row_height_ppem.layout.tsv.gz`).**
    Item 86's design for each ppem from 1 to 96 (1 to 72 points at 96 dpi) that it left out, one
    half-point size a ppem (whole sizes first), in Calibri, Aptos Narrow, Arial, Times New Roman
    and Courier New, four styles each, and three half sizes a face at ppems item 86 holds (6.5,
    12.5 and 30.5; Calibri 50.5, 60.5 and 66.5): 1,108 faces, 20 workbooks, 5,560 rows. So that
    a small face's wrapped rows rise past the Calibri 11 Normal row, they start at `ceil(28 /
    ppem)` lines (28 at 1 point, 4 at 6). Every row holds item 69's model (5,560 of 5,560); the
    60 half sizes give exactly the H and D of the whole size at their ppem, and with items 69 and
    86 each face and style has one H and one D at each of the 96 ppems (1,920 ppems, none with two
    pairs). So the row table is looked up by ppem, and every size from 1 to 72 points answers,
    half sizes included.

90. **The autofit bonus of long texts on Windows (2026-11-25; group `autofit_windows`,
    `capture/autofit_windows.py`; Excel 16.0.20527.20196, Microsoft 365, Current Channel, 96 dpi;
    files in `tests/captures/windows/autofit/`).** One workbook per Normal font, Calibri 9, 11,
    12, 13, 14, 16, 18, 20 and 24, Arial 10, Times New Roman 12 and Verdana 11 and 20 (widest
    digits of 6 to 17 pixels; 13 workbooks, 6,914 columns, 47 seconds). Each autofits, one text a
    column, ASCII texts (a run of `0` and up to three letters) whose advances (item 85) reach every
    whole pixel from 10 to 45 widths of the Normal font's digit, in the Normal font; in Calibri 11,
    16 and 24 and Arial 10 also in the face's italic, in Calibri 11 also in Calibri 20 cells and in
    Calibri 20 in Calibri 11 cells.
    - **The rule, 6,914 of 6,914 columns:** the advances W, the padding `2·ceil(d/4) + 3` (d the
      cell font's widest digit), twice the italic overhang, and a bonus of
      `max(0, floor((W + overhang) / D / 4) - 2)` pixels, D the Normal font's widest digit: a
      pixel from 12 widths (item 85's step) and one more every 4, to 9 pixels at 44 widths. Every
      workbook steps at exactly 12, 16, 20, ... 44 widths of its Normal digit.
    - **The Normal font's digit, not the cell's:** Calibri 20 cells (digit 14) in the Calibri 11
      workbook (digit 7) step at multiples of 7 pixels, and Calibri 11 cells in the Calibri 20
      workbook at multiples of 14. In italic the steps count the text and one overhang, as on the
      Mac.
    - The Mac's ladder is `max(0, floor(W / D / 5) - 2)` points (item 82): one more every 5 widths
      from 15. Its faces captures reach 55 widths (a bonus of 9 points) under Normal digits of 4 to
      9 points with no miss at sizes 6 to 320.

91. **Rows of the faces with widths but no rows, both platforms (2026-11-27).** The faces
    `measured_fonts()` lists without `row_metrics` rows: 21 on the Mac, 20 on Windows (Georgia
    among them), with MS Sans Serif and Courier on Windows and a lower-case `arial` on both.
    - **Mac** (`capture/font_heights.py more`; Excel 16.115 (26110837), Microsoft 365, in a macOS
      virtual machine; `font_height_more.layout.tsv`, 22 workbooks, 3,938 rows, 92 seconds):
      item 57's design. Fifteen faces fit one slope each at every size from 7.5 to 72 points and
      item 57's ascent `ceil(S) + 1` in every row beside Calibri: Aptos 1.2812-1.2818, Arial
      Narrow 1.2119-1.2125, Book Antiqua 1.2818-1.2823, Bookman Old Style 1.2317-1.2321, Calibri
      Light 1.2685-1.2692, Cambria 1.2214-1.2231, Century Gothic 1.2200-1.2206, Courier
      1.3000-1.3015, Garamond 1.2627-1.2636, Helvetica 1.2297-1.2300, Lucida Console
      1.2109-1.2111, Rockwell 1.2283-1.2288, Tahoma 1.2065-1.2071, Trebuchet MS 1.2214-1.2231,
      Verdana 1.2097-1.2100; the package takes each window's middle. Every face has item 57's
      common heights from 1 to 5.5 points and its own at 6, 6.5 and 7. Arial Black, Candara,
      Comic Sans MS, Consolas, Haettenschweiler and Impact fit no one slope, and their rows beside
      Calibri show an ascent other than `ceil(S) + 1` (Arial Black 20 beside Calibri 24 is 33
      points, where that ascent gives 35); the design does not split their heights, so they stay
      without rows. `arial` fits Arial's slope window and gives each of Arial's 179 rows of item
      57: Excel matches a face's name ignoring case.
    - **Windows** (group `rows_more`, `capture/rows_wide.py`; Excel 16.0.20527.20196, Microsoft
      365, Current Channel, 96 dpi; `windows/row_height_more.layout.tsv.gz`, 89 workbooks, 42,809
      rows, 135 seconds): item 89's design at a size for each ppem from 1 to 96, four styles a
      face (`arial` regular only). Every row is item 69's model, `max(lines·H − D) + max D`, with
      one (H, D) per face, style and ppem (8,544), except 55 four-line rows of Arial Black and
      Comic Sans MS from 67.5 points, which read 546 pixels: Excel stops a fitted row at 409.5
      points. The job's header lists Courier and MS Sans Serif among the fonts the machine has no
      file for, so their rows are of the faces Excel draws for them there. `arial` gives Arial's
      (H, D) at all 96 ppems.
92. **The six Mac faces without one slope, and descents below 7.5 points (2026-11-28;
    `capture/font_heights.py split` and `split2`; Excel 16.115 (26110837), Microsoft 365, in a macOS
    virtual machine; `font_height_split.layout.tsv.gz`, 36 workbooks, 42,954 rows, 788 seconds with
    `wrapped_height_split.layout.tsv`, 144 rows; `font_height_split2.layout.tsv.gz`, 8 workbooks,
    6,524 rows, 120 seconds; run from commits e35083f and 5b955c8; the repository keeps the two
    larger files gzipped).** Each of Arial Black, Candara, Comic Sans MS, Consolas,
    Haettenschweiler and Impact at every half size from 1 to 72 points, its workbook's Normal style
    the face at 1 point, alone and beside Calibri at every whole size up to `ceil(1.25 · S) + 3`
    (93 points at most); then the faces from 8.5 to 36 points beside Arial from `ceil(S) − 2` to
    `ceil(1.25 · S) + 3`, and 28 faces at 1 to 8.5 points beside Calibri 9 to 12 (the 27 measured on
    the Mac and `arial` in lower case, whether Excel matches a name ignoring case) under a
    Calibri 1-point Normal font.
    - **Item 57's row holds for the six faces with an ascent of their own.** Every face and size
      has a height F (its row alone, the same as item 91's at all 858) and an ascent A such that
      every row is the largest ascent plus the largest descent: as Calibri grows, the first row
      taller than F shows which of Calibri's ascent and descent passed the face's. Where Calibri's
      two pass at the same size, the Arial rows decide (Arial's descent grows more slowly). Arial
      Black 20 is 31 points with an ascent of 23 and a descent of 8, where `ceil(S) + 1` gives 21;
      Haettenschweiler's descent is 2 points up to 20 points and 11 at 72. `capture/mac_rows.py`
      writes the 858 pairs to `_rows_mac.py`; the 144 wrapped rows follow from them with item
      57's line inset (`B − 2`) unchanged.
    - **Below 7.5 points no face's descent exceeds 2 points** (Arial Black and Comic Sans MS at 6
      to 7, 3): beside Calibri 9 (ascent 10, descent 2), every face at 1 to 7 points makes a row
      of 12, where item 57's descent `F − ceil(S) − 1` gave a 2-point face 4 and a row of 14. From
      7.5 points the 21 slope faces keep that descent (Aptos Narrow 8.5 beside Calibri 9 is 13).
      A descent smaller than 2 shows in no row beside a font whose descent is 2 or more, so the
      package keeps 2: below 7.5 points the descent is the smaller of 2 and `F − ceil(S) − 1`.
    - Calibri above 72 points, solved with the faces: its ascent stays `ceil(T) + 1`, and its height
      leaves the slope from 80 points (102, where the slope gives 103). The package still models
      Calibri to 72 points only.
93. **Windows below ppem 11, and Courier (2026-11-28; groups `faces_windows_small` and
    `faces_windows_courier`, `capture/faces_windows.py`; Excel 16.0.20527.20196, Microsoft 365,
    Current Channel, 96 dpi; 75 and 20 workbooks).** Item 85's design: every family at 5, 6 and 7
    points with the half sizes above (ppem 7 to 10), and Courier, which the machine has no TrueType
    file for (item 85's probe), from 5 to 24 points.
    - **Below ppem 11 every family's autofit widths are the same**: all 25 TrueType families give one
      set of widths at each of 5, 5.5, 6, 6.5, 7 and 7.5 points, in each style (Courier too). Item
      144 reads them: whole advances, bold's and italic's with an overhang, which was first taken
      for a part of a pixel.
    - **Courier is one advance for every glyph at a ppem**, the soft hyphen included: 8 pixels at
      ppem 11 to 13 (10 points is ppem 13, a digit of 8 pixels), 9 at 16, 12 at 20 to 24, 18 at 32.
      It is not Courier New, whose advances differ at every ppem. Its regular style fits
      item 85's model at every ppem from 11 to 32 and is in `_faces_windows.py`; its bold and italic,
      which Windows synthesizes, take paddings the rule does not give (bold one pixel more, italic 7
      more at 10 to 12 points) and are left out: they raise `LookupError`.
94. **The split faces' placement on screen (2026-11-28; `capture/screen_vertical.py split`; Excel
    16.115 (26110837), Microsoft 365, in a macOS virtual machine at a display scale of 2;
    `vertical_split.layout.tsv`, 504 rows from 29 window captures, 414 seconds).** Item 47's method
    for Arial Black, Candara, Comic Sans MS, Consolas, Haettenschweiler and Impact at 6, 7, 9, 11,
    14, 20, 28, 36, 48 and 72 points and Calibri at 5, 6 and 7, under a Calibri 11 Normal font:
    natural, top, center and bottom in rows of the face's height and twice it, and two wrapped lines.
    - **498 of the 503 rows below Excel's 409.5-point cap place their baseline where item 92's
      ascent and descent put it**, to half a point: top-aligned text the ascent below the row's top,
      bottom-aligned the descent above its bottom, wrapped lines a height apart. Calibri at 5 to 7
      points, with item 92's descent of at most 2, matches every row. Comic Sans MS's "H" reaches
      83/2048 em below its baseline (the glyph's yMin), so the bottom of its ink lies that many
      pixels lower (3 points at 72); with that taken off, every one of its rows matches.
    - **Candara centered at 6, 7 and 9 points sits a point lower** (5 rows); its top- and
      bottom-aligned rows at those sizes are half a point lower, within the tolerance, and from 11
      points every row matches. Left as a known deviation.
    - Arial Black 72 in two wrapped lines asks for more than 409.5 points; Excel's capped row is
      left out, as `row_metrics` leaves the cap to the caller.
95. **Mac autofit at 383 to 409 points, from the recovery captures (2026-11-28; no new run:
    `faces_r383`, `faces_r397`, `faces_r409` of every face, item 82).** The 3,170 of 76,464 texts
    there that the rule missed come from two rules, each fitted to the committed rows:
    - **The italic overhang.** One rule `floor(a · S + b)` per italic face holds every captured
      size from 6 to 192 and 383, 397 and 409 together, in all 54 italic faces; the rules fitted to
      6 to 192 alone gave a point too many or too few at one of the large sizes in Calibri,
      Calibri Light, Century Gothic and Verdana (italic and bold italic). `capture/face_fit.py`
      now fits the overhang to the recovery sizes too.
    - **Which texts sum unrounded.** At these sizes every face's text in the workbook's Normal
      font (each recovery workbook's Normal font is the face's regular style at the size) sums
      its ASCII advances unrounded, and its bold and italic cell fonts round each glyph, Calibri's
      included; but the monospaced faces (Consolas, Courier, Courier New, Lucida Console: every
      ASCII glyph one advance) round each glyph as the Normal font too. Calibri's switch at 286
      points (item 82) is the same rule: there Calibri was the Normal font, and the five other
      faces, cell fonts, rounded at every size. Between 321 and 382 points the switch of a face
      other than Calibri as the Normal font is not captured.
    With both, all 76,464 texts match, and every other autofit capture still does.
96. **Mac autofit below 6 points (2026-11-29; `capture/faces.py small`, `faces_small`; Excel 16.115
    (26110837), Microsoft 365, in a macOS virtual machine; one workbook, 504 texts, 20 seconds).**
    Calibri, Arial, Times New Roman, Courier New, Verdana and Consolas at 1, 2, 3, 4, 5, 5.5 and 6
    points under a Calibri 6 Normal font, ten glyphs of different widths five times each, a space
    between two `x` and `0` ten times.
    - **The digit runs from 1 to 5 points take one width in all 27 faces** (`faces_p1to5`, under a
      Calibri 6 Normal font): a digit is 1 point at 1 and 2 points, 2 at 3 and 4, and 3 at 5
      (`ceil(S / 2)`), and the padding is 5 points, whatever the face's own digit, where the
      per-face rule gave some faces 0 or 4.
    - **Below 6 points every face measures as Times New Roman**: the six faces give the same widths
      at each size, the monospaced ones too, and they are Times New Roman's own advances at every
      size from 1 to 5.5 (`i` and `W` differ, so not one width for every glyph), with Times New
      Roman's padding (5 points). The digit runs above are the same fact: Times New Roman's digit
      is `ceil(S / 2)` points there. `autofit_width` now measures a cell font below 6 points as
      Times New Roman in its style; every text of `faces_p1to5` (1,080, four styles, 27 faces) and
      of `faces_small` matches.
    - **At 6 points every face measures as itself** (66 of 66 texts by the rule).
    Only autofit is captured below 6 points; how Excel fits a cell's text there is not.
97. **What Excel measures a face it lacks as (2026-12-02; `capture/substitutes.py`; Excel for Mac
    16.115 (26110837), Microsoft 365, in a macOS virtual machine: `substitutes`, 16 workbooks, 16,448
    columns, 575 seconds, and `fallback`, 2 workbooks, 3,168 columns, 111 seconds; Excel for Windows
    16.0.20527.20196, Microsoft 365, Current Channel, 96 dpi: `substitutes_windows`, 24 workbooks,
    43,968 columns, about 4 minutes, job `xlformat-20261202-172426-substitutes-windows`, and
    `fallback_windows`, 2 workbooks, 3,168 columns, job `xlformat-20261202-172819-fallback-windows`;
    files `tests/captures/substitutes/` and `tests/captures/windows/substitutes/`).** Eight names
    from old and LibreOffice-made files (MS Sans Serif, Helv, P-TIMES, Geneva, Arial MT, CG Times,
    Carlito, Liberation Sans), each as its own Normal font with its four styles as cell fonts (Mac
    at 10 and 13 points with every glyph; Windows at 9, 11 and 16 and the half sizes above); then
    two made-up names and the eight under every `<family val>` from 0 to 5, regular and bold, and
    the made-up names under charsets 0, 2 and 128, under a Calibri and a Times New Roman Normal
    font. Every cell font's widths are compared with every measured face's (`report`; a run of
    spaces left out, as item 82 found autofit gives it no glyph width).
    - **Windows decides by the family class, not the name.** The Windows machine has none of the
      eight. Under family 2 six of them measure as Arial at every text, style and size; under
      family 1 the same names measure as Times New Roman and under family 3 as Courier New. The
      made-up names give one face per family value, in both styles and under both Normal fonts:
      0, 2, 4 and 5 Arial, 1 Times New Roman, 3 Courier New (Lucida Console ties with it in the
      regular style at 11 points; bold separates them). Charset 0 changes nothing; charsets 2 and
      128 measure as no measured face. One exception: CG Times under family 0 measures as Times
      New Roman, where P-TIMES there is Arial. MS Sans Serif and Helv measure alike, as no measured
      face, under every family value: the name decides for them (a face not measured here).
    - **The Mac decides by the name, then by the style.** Helv measures as Helvetica and Arial MT
      as Arial in every style, size and family value; Geneva, which macOS has, as itself (no
      measured face). Every other name, the made-up ones included, measures as Times New Roman in
      its regular style and as Helvetica in bold (Arial ties with it in the fallback workbooks'
      short texts; the substitution workbooks separate them), whatever its family value, charset
      or Normal font; in italic as Helvetica's advances at 13 points, but at 10 points 2 points wider than
      Helvetica italic (its overhang a point more a side), so as no measured face.
    - **MS Sans Serif is one of those names under 16.115.** Its check workbooks of item 82 (Excel
      16.114, on another Mac) measured every style as Times New Roman; at 16.115 its regular style
      is Times New Roman and its bold Helvetica, as for every name the Mac lacks. The package
      follows 16.115: the 16.114 files stay as captured and are no longer tested.

    `src/xlformat/_substitutes.py`, written by `capture/substitutes.py fit` from these files, holds
    the names Excel resolves by name (Mac: Helv, Arial MT, and Geneva as itself; Windows: Helv as
    MS Sans Serif, measured by item 98) and the rule for any other name: the face each style takes
    on the Mac, the face each family value takes on Windows. Every function measures the table's
    names, and MS Sans Serif on the Mac by its style; `fallback_font` applies the rule. Their rows
    and lines are item 141's.
98. **MS Sans Serif on Windows, as Excel draws it (2026-12-02; group `faces_windows_ms_sans_serif`,
    `capture/faces_windows.py`; Excel 16.0.20527.20196, Microsoft 365, Current Channel, 96 dpi; 17
    workbooks, 30,228 columns, about 2.5 minutes, job
    `xlformat-20261202-182346-faces-windows-ms-sans-serif`).** Item 85's design for the face Excel
    for Windows draws for MS Sans Serif and Helv (item 97: no measured face, the two alike), 8 to 24
    points with the half sizes, four styles.
    - **The regular style fits item 85's model at every ppem from 11 to 32**: whole-pixel advances
      and the rule's padding, every text. `capture/face_fit_windows.py` adds it to the tables, so
      Helv, whose widths at 9, 11 and 16 points equal it, resolves to it.
    - **Bold and italic do not**: bold runs are not whole pixels a glyph (five `€` are 39 pixels at
      11 points) and the italics take paddings the rule does not give, as Courier's synthesized
      styles did (item 93). They are left out and raise `LookupError`.
99. **Insets and lines of four more faces on Windows (2026-12-02; groups `screen_insets_more`, 4
    workbooks, about 3 minutes, and `screen_rules_more`, 1 workbook of 761 cells, about 6 minutes,
    `capture/screen_windows.py`; Excel 16.0.20527.20196, Microsoft 365, Current Channel, 96 dpi;
    jobs `xlformat-20261202-211152-screen-insets-more` and
    `xlformat-20261202-211445-screen-rules-more`).** Items 81 and 75's designs for Times New Roman,
    Arial Narrow, Tahoma and Verdana: the insets at every size from 9 to 36 points and every fourth
    to 72, under a Calibri 11 and an Aptos Narrow 20 Normal font, at zoom 100 and 150; the lines of
    `rules_double` at zoom 100 and 200.
    - **The insets follow item 81's rule in all four faces**, 590 of 592 rows with the digit
      rounded from the face's advance (the Mac's recovered ones: 1024, 934, 1118 and 1302 of 2048).
      The two others are Times New Roman 19 at zoom 100 (ppem 25), a pixel narrower: its digit is
      half an em, and its Windows glyph tables (item 85) give it rounded down at every odd ppem
      from 13 to 29, which the package takes for those ppems; with them every row matches.
    - **Times New Roman's single underline and strikethrough follow its font tables** at every row
      (74 of 74 each). Its accounting underline's top does not: in 67 of 74 rows it lies a pixel off
      the rounded descent, and not at the row model's descent either. Not fitted; the package keeps
      `rule_metrics` on Windows to Calibri, Aptos Narrow and Arial. Arial Narrow's, Tahoma's and
      Verdana's lines need their fonts' tables, not yet read. Item 101 reads them and fits all four
      faces' lines, this accounting underline included (the font's `VDMX`).
100. **Insets of 18 more faces on Windows (2026-12-02; group `screen_insets_rest`,
    `capture/screen_windows.py`; Excel 16.0.20527.20196, Microsoft 365, Current Channel, 96 dpi;
    16 workbooks, about 13 minutes, job `xlformat-20261202-212929-screen-insets-rest`).** Item 99's
    insets design for every family Windows measures widths in but the seven above, Courier and MS
    Sans Serif, five faces a workbook. 2,652 of the 2,656 rows the reader could measure follow item
    81's rule with the digit rounded from the Mac's recovered advance; the reader measured no
    cells in 8 Haettenschweiler rows. The four others are Georgia 10 at zoom 100 (ppem 13), a
    pixel wider, where its glyph tables (item 85) hint the digit at 9, not 8, and Calibri Light 36
    at zoom 150 (ppem 72), a pixel wider, as Calibri and Aptos Narrow are there (item 81's digit
    of 37). With those digits every measured row matches.

101. **Lines of four more faces on Windows, and the rule they follow (2026-12-02; group
     `screen_rules_more_ends`, `capture/screen_windows.py`; Excel 16.0.20527.20196, Microsoft 365,
     Current Channel, 96 dpi; 11 workbooks, about 8 minutes, job
     `xlformat-20261202-225440-screen-rules-more-ends`; with item 99's `screen_rules_more`).** Times
     New Roman, Arial Narrow, Tahoma and Verdana under the five rules as `screen_rules_table_high`
     draws Aptos Narrow (item 80): every ppem to 11 and every eighth from 200 to 384, each at two
     zooms (384 at one): 1,380 cells, 2,451 values, 33 cells unread. Their font numbers are read
     from the Mac's copies of the files (`capture/font_tables.py`; Windows draws Times New Roman
     7.13, Arial Narrow 2.40, Tahoma 7.05 and Verdana 5.33). Rules written from item 99's rows
     before this run hold for every value of both groups from ppem 12 to 384 (2,664 values of item
     99's group, all of this group's above ppem 11):
     - the single underline and the strikethrough: item 77's rules with each face's numbers (`post`
       −223/100, −217/150, −170/130, −180/120; `OS/2` 530/102, 530/102, 689/130, 679/120);
     - the accounting underline's top: the face's hinted descent, `−yMin` of its `VDMX` group for a
       1:1 aspect ratio and `bCharSet` 1 at the ppem (Times New Roman, Arial Narrow and Verdana,
       whose groups run from ppem 8 to 255), else round(P · `usWinDescent` / em) (Tahoma, whose only
       group is for `bCharSet` 0, which its lines do not follow: 21 of item 99's 55 ppems would miss
       by it). Item 99's "pixel off the rounded descent" for Times New Roman is its `VDMX`. Arial's
       tabled accounting underline (items 78 to 80) is its `VDMX` too at every ppem from 8 to 254
       but 9 and 10;
     - the double underline, with s and t the single's top and thickness and A the accounting top:
       where s + 3t ≤ A, the single's line; else lines u = max(1, A // 4) thick, the double (3u)
       centered in the room A − 3u above A, the odd pixel above it, or ending at A when that room is
       negative; two thicknesses apart. Times New Roman's doubles on the single's line (item 99's
       rows at P 23 to 29, 40, 41, 44 to 51, 67, 69, 85 and 91) are the first case. The same rule
       gives Aptos Narrow's stepped double (item 77) and Arial's tabled double at every ppem from 1
       to 384; Calibri's it misses at 133 of the ppems from 174 (its lines are a pixel higher from
       171, item 79).

     Up to ppem 11 the lines follow none of these rules (150 values off, as in Calibri, Arial and
     Aptos Narrow there): `_screen_windows.py` tables them from this group, the taller row's value
     where the two zooms differ. They differ only in the double accounting underline at zoom 25 at
     ppem 2 to 7 and 9, in rows of 5 to 12 pixels, where the reader finds the row above's lines, as
     item 80 found for Aptos Narrow. Bold and italic are not captured; their files' numbers differ
     from the regular face's in Times New Roman, Tahoma and Verdana (bold), and in Arial and Calibri
     too, whose Windows lines items 75 to 80 captured in the regular style alone. Item 104 captures
     them: the rules hold with each style's own file, but at a few ppems of five face and style
     pairs.

102. **Insets of Courier and MS Sans Serif on Windows (2026-12-02; group `screen_insets_last`,
    `capture/screen_windows.py`; Excel 16.0.20527.20196, Microsoft 365, Current Channel, 96 dpi; 4
    workbooks, about 2 minutes, job `xlformat-20261202-225312-screen-insets-last`).** Item 99's
    insets design for the two families Windows measures widths in that have no Mac face to give a
    digit: 296 rows, every one measured. At every captured ppem from 12 to 32 the rows follow item
    81's rule with the digit their Windows width tables give at the ppem (item 93 and item 98:
    Courier 8, 9, 12, 15, 16 and 18 pixels, MS Sans Serif 6 to 18), 96 of 96 rows. Above ppem 32,
    where the tables measure nothing, the clear space steps unevenly and not always upward with the
    ppem (Courier's is 12 pixels at ppem 112, 15 at 104 and 120, 19 at 128 and 136 and 15 at 144; MS
    Sans Serif's 18 at 128 and 136 and 17 at 144): no rule is taken. `text_insets` answers the two
    families at ppem 11 to 32 and raises above.

103. **The column width Excel stores for a width set in dialog units (2026-12-02;
     `capture/col_widths.py`; Excel for Mac 16.115 (26110837), Microsoft 365 Subscription, Current
     channel, in a macOS virtual machine, about 25 seconds; Excel for Windows 16.0.20527.20196,
     Microsoft 365, Current Channel, 96 dpi, job `xlformat-20261202-232422-col-widths`).** Six
     Normal fonts (Calibri 11, Aptos Narrow 11, Arial 10, Times New Roman 12, Calibri 14, Arial 20),
     a workbook each, whose columns from B take 30 widths from 0.08 to 255 the way a user sets them
     (the Mac's `column width` through AppleScript, Windows' `ColumnWidth` through the job's
     `set_size`); each width read back, the workbook saved as an xlsx copy and the copy's `<col>`
     read: 180 rows a platform, `col_widths.layout.tsv` and `windows/col_widths.layout.tsv`. With D
     the column's width in device units that the dialog width gives (item 28's rule) and MDW the
     Normal font's digit width in the same units, every written column stores `width` = trunc(256 ·
     D / MDW) / 256 with `customWidth="1"`, below one character as above (Calibri 11: 10 is stored
     10.7109375 on Windows and 10.83203125 on the Mac; 0.5 is 0.85546875 on Windows and, read back
     as 0.55, 1 on the Mac); item 28's file rule gives D back from each. A column whose D is the
     default column's (8 on the Mac in every font; 8.43 on Windows in the four fonts whose default
     column it is) gets no `<col>`: 6 and 4 rows. The width read back is D in dialog units shown to
     two decimals, a half rounded up (7.125 as 7.13).

104. **Lines in bold and italic on Windows (2026-12-02; group `screen_rules_styles`,
     `capture/screen_windows.py`; Excel 16.0.20527.20196, Microsoft 365, Current Channel, 96 dpi; 7
     workbooks, about 31 minutes, job `xlformat-20261202-232434-screen-rules-styles`).** Item 99's
     rules design (`rules_double` sizes, zoom 100 and 200, ppem 12 to 192) in bold, italic and bold
     italic for the seven faces with Windows lines, a workbook a face: 7,770 cells. Until now
     `rule_metrics` gave every style the regular face's lines, though the bold files' numbers differ
     (Arial and Times New Roman bold underlines 215 and 195 thick against 150 and 100, Calibri
     bold's strikethrough 186 against 134, Tahoma and Verdana bold every line); the regular numbers
     give Arial bold italic's underline thickness at 6 of 55 ppems.
     - With each style's own file (the Mac's copies; `capture/font_tables.py`, `STYLE_RULE_TABLES`
       and the `VDMX` descents of the styles that have one) and items 77 and 101's rules, every
       captured value matches in 16 of the 21 face and style pairs: Calibri, Aptos Narrow and
       Verdana in all three, Arial and Arial Narrow bold and italic, Times New Roman italic and bold
       italic, Tahoma bold. Calibri's styles keep its lines a pixel higher from ppem 171 (item 79)
       and its tabled double underline (at ppem 192 the rule gives 8 pixels and Excel 6).
     - Five pairs match every captured value but at a few ppems, which are not fitted (their files:
       Arial and Arial Narrow bold italic, Times New Roman bold, and for Tahoma's italic and bold
       italic, which have no files of their own on the machine (the job header lists Tahoma regular
       and bold only), Tahoma and Tahoma Bold): Arial bold italic's single underline at ppem 15, 16
       and 25 (higher and thinner: top 0 or 1 and 1 pixel, where the file gives 2 or 3 of each);
       Arial Narrow bold italic's at ppem 44 (2 pixels at 2, not 5 at 5); Times New Roman bold at
       ppem 15 and 16, where the reader finds a further run on the row's sixth pixel row and the
       double and accounting lines read 9 or 10 pixels above the baseline; and Tahoma's italic and
       bold italic strikethrough (italic 3, 4 and 1 or 6 pixels thick at ppem 56, 72 and 96 where
       the file gives 4, 5 and 6; bold italic 6 or 7 at ppem 69 and 7 or 9 at 96, where it gives 7
       and 9; at those the two zooms disagree).

     `rule_metrics` answers every style of the seven faces at ppem 12 to 192, the ppems captured,
     and raises outside them and for the five pairs at their missed ppems; a ppem not captured may
     miss as well.

105. **Rows fitted to their cells, from sheetmosaic's captures (2026-12-03; no new run: the
     renderer's public captures, made when it was named sheetpeek, Excel 16.115 for Mac and Excel
     16.0.20527.20196 for Windows, copied byte for byte under `tests/captures/sheetpeek/`;
     `sources.json` names each file's commit and SHA-256, all at its `ce3325e`; sheetmosaic's
     repository holds the same commits).** `autofit_height` puts the renderer's row-fit rule beside
     the row model it rests on. Its rows: `wrap_band` and `wrap_steps` (wrapped texts near each
     width at many column widths, under Calibri 11 and Courier 10 Normal fonts), `wrap_rows` (lines
     and explicit breaks), `row_height_fitted` (text at 90, -90, 88 and 89 degrees, superscripts,
     subscripts, a superscript beside a subscript, accounting underlines and four more faces, at
     whole and half sizes) and `row_height_more` (cell fonts under 17 Normal fonts), Excel's fitted
     height beside each.
     - Every row matches on both platforms (2,018 on the Mac, 1,443 on Windows) but six: text at 88
       and 89 degrees, which the renderer fits within 2 points and `autofit_height` does not answer
       (it raises for any angle but 0, 90 and -90). Left out: `wrap_band`'s indented cells
       (`RowCell` has no indent) and `row_height_more`'s wrapped rows, whose texts the file does not
       record.
     - Where the two rules differ on a captured row: a subscript at 6 to 8 points, alone or beside a
       superscript (10 rows on the Mac), which the renderer fits a point taller than Excel and lists
       as a known deviation; `autofit_height` takes each font's ascent and descent from the row
       model, whose descent below 7.5 points is at most 2 (item 92), and matches Excel there.

     The files' public addresses: `row_height_fitted.tsv`
     https://github.com/sheetmill/sheetpeek/blob/5ecdadcc3952e3331f9dcc40086cf84ae66299b3/tests/captures/row_height_fitted.tsv;
     `row_height_more.tsv`
     https://github.com/sheetmill/sheetpeek/blob/08839b87342cb9b5d3a2e5438afa43a6b12878c5/tests/captures/row_height_more.tsv;
     `windows/row_height_fitted.tsv`
     https://github.com/sheetmill/sheetpeek/blob/9dbb35c38ba39bd5d79931e37d8bf498a0494bd0/tests/captures/windows/row_height_fitted.tsv;
     `windows/wrap_band.tsv`
     https://github.com/sheetmill/sheetpeek/blob/100f7947cd3829d20855b3d06959eb5e8dc416c2/tests/captures/windows/wrap_band.tsv;
     `windows/wrap_rows.tsv`
     https://github.com/sheetmill/sheetpeek/blob/9dbb35c38ba39bd5d79931e37d8bf498a0494bd0/tests/captures/windows/wrap_rows.tsv;
     `windows/wrap_steps.tsv`
     https://github.com/sheetmill/sheetpeek/blob/ae5ecddbfac32dd71a17cbd9b270a74770abd9e2/tests/captures/windows/wrap_steps.tsv;
     `wrap_band.tsv`
     https://github.com/sheetmill/sheetpeek/blob/100f7947cd3829d20855b3d06959eb5e8dc416c2/tests/captures/wrap_band.tsv;
     `wrap_rows.tsv`
     https://github.com/sheetmill/sheetpeek/blob/51306dc099d56142e7cc4e4548d29f97d1d743be/tests/captures/wrap_rows.tsv;
     `wrap_steps.tsv`
     https://github.com/sheetmill/sheetpeek/blob/ae5ecddbfac32dd71a17cbd9b270a74770abd9e2/tests/captures/wrap_steps.tsv.

106. **Rows of text at 90 and -90 degrees on Windows (2026-12-03; group `turned_rows`,
     `capture/turned_rows.py`; Excel 16.0.20527.20196, Microsoft 365, Current Channel, 96 dpi; 2
     workbooks, about 10 seconds, job `xlformat-20261203-211849-turned-rows`).** Three texts at 90
     and -90 degrees in Calibri at every size from 5 to 36 points, and in Arial and Times New Roman
     at 8, 9, 11, 14 and 20, under a Calibri 11 and an Aptos Narrow 11 Normal font, each row fitted
     by Excel on opening: 444 rows, `windows/turned_rows.layout.tsv`. Item 105's rule, the larger of
     the Normal font's row and the text's `autofit_width`, holds for all 264 rows whose font's ppem
     the Windows width tables measure (11 to 32, item 85); of the 180 others (5 to 7 and 25 to 36
     points), 132 are off the estimate those widths were scaled to. By the advances of items 132 and
     144 all 444 follow; past 24 points `autofit_height` answers in the families of item 170.

107. **Rows Excel fits and the descent it stores, both platforms (2026-12-04; `capture/row_fit.py`;
     Excel for Mac 16.115 (26110837), Microsoft 365 Subscription, Current channel, in a macOS
     virtual machine, six runs of 5 to 15 seconds; Excel for Windows 16.0.20527.20196, Microsoft
     365, Current Channel, 96 dpi, jobs `xlformat-20261204-160424-row-fit`,
     `xlformat-20261204-160352-row-fit-faces` and
     `xlformat-20261204-164110-row-fit-accounting`).** Workbooks without stored row heights, opened by
     Excel and saved as xlsx copies; each copy's `<row>` gives `ht`, `customHeight` and
     `x14ac:dyDescent`.
     - Wrapping (sheets `wrap_open`, wrapped in the file and fitted on opening, and `wrap_set`,
       wrapped by Excel after opening, which refits the row; 171 texts a sheet under Calibri 11,
       Aptos Narrow 11 and 12 and Arial 10 Normal fonts in the default column of `baseColWidth`
       10): texts whose first two words make a line a few device units on either side of the
       column's points by `autofit_width`, without and with the space after them. A word joins a
       line when the line up to the word fits; the space after it is not counted. Every row on
       both platforms and in both sheets follows that rule, and the two sheets agree on every
       row; the earlier rule, which counted the space, misses 33 Mac rows, among them
       "a long text that wraps over several lines" (Aptos Narrow 12: 68 points, four lines, where
       it gave 85). `row_fit.layout.tsv`, `windows/row_fit.layout.tsv`.
     - Descent (sheet `descent`: one cell of `Hg` a row in ten faces at sizes from 1 to 409
       points, rows of two fonts, an empty styled cell, stored heights of 10 and 40 points, a
       wrapped cell). The value is the row's largest part below the baseline, the Normal font's
       included, in twentieths of a device unit: on Windows the row model's descent D in pixels,
       `D / 20` (Calibri 11 0.25, Calibri 24 0.5); on the Mac a font's height less its ascent, in
       points, plus the point below, `(D + 1) / 20` (Aptos Narrow 12 0.2, Calibri 24 0.35). It
       follows the fonts, not the height: a stored height, an empty cell's font, the number of
       wrapped lines and the order of the cells change nothing. Underlines (`row_fit_accounting`:
       Calibri, Arial, Times New Roman and Georgia from 6 to 72 points under each style, 224
       rows): a single or double underline changes nothing; on the Mac an accounting underline
       adds the row model's accounting part to its own font's part (224 of 224), and on Windows
       a single accounting underline adds three underline thicknesses (42 of 42) and a double
       one less than that model from 16 points (10 of 42 off), so Windows' accounting rows stay
       outside the row model as before. Every row the row model measures matches: 2,523 on the
       Mac (Calibri, Aptos Narrow, Arial, Times New Roman, Courier New, Georgia, Verdana, Tahoma,
       Cambria and Consolas from 6 to 72 points, half sizes, bold, italic and underlined, under
       five Normal fonts) and 2,908 on Windows; rows above 72 points (160 and 200) and Windows'
       accounting rows (112) are outside the row model. Excel for Mac stores no `x14ac:dyDescent` at all, on any row or
       in `<sheetFormatPr>`, in a workbook holding a font below 6 points: the two workbooks with
       the full size sweep and each of `row_fit_ranges.layout.tsv`'s two small-size workbooks;
       the same sizes without those fonts store it. Excel for Windows stores it in every workbook.
       `row_fit_descent.layout.tsv`, `row_fit_ranges.layout.tsv`, `row_fit_faces.layout.tsv`,
       `row_fit_accounting.layout.tsv` and their `windows/` twins.

108. **Padding under autofit and at widths, both platforms (2026-12-04; suites `padding` and
     `padding_aptos_narrow`, Calibri 11 and Aptos Narrow 12 workbooks; Excel for Mac 16.115 in a
     macOS virtual machine; Excel for Windows 16.0.20527.20196, job
     `xlformat-20261204-160431-padding`).** 24 formats with `_x` pads of narrow and wide
     characters (`_i`, `_)`, `_W`, `_M`, `_é`, a pad of a space and of `_`), leading, trailing and
     repeated, beside fills, in number, General and text sections, over four numbers and two
     texts, at widths 3 to 24 and autofitted: 602 rows and 86 autofit widths a suite and platform.
     Excel's displayed text treats a pad as one space whatever its character: every width row (the
     fit, the `#` run and the fill count) and every clipboard row matches the renderer, which
     measures a pad as a space; measuring a pad as its character instead fails 213 suites of the
     earlier captures (`_(` and `_)` in the accounting and fill suites). Autofit measures a pad as
     its character: all 172 autofit widths on each platform are the `autofit_width` of the text
     with each `_x` written as `x` (fills left out), and 161 of them on the Mac and 162 on
     Windows differ from the width of the clipboard text. `FormattedCell.autofit_text` is that
     text.

109. **Wrapped cells at set widths and the columns AutoFit gives them, both platforms
     (2026-12-04; `capture/wrap_fit.py`, Excel for Mac 16.115 in a macOS virtual machine, two
     runs; Excel for Windows 16.0.20527.20196, jobs `xlformat-20261204-183246-wrap-fit` and
     `xlformat-20261204-183825-wrap-lines`).** One wrapped cell alone in its row and column, under
     Calibri 11 and Aptos Narrow 12 Normal fonts; its column set to a width in dialog units, its
     row's height read, the columns autofitted, each column's width and each row's height read
     again.
     - `wrap_fit.layout.tsv` (114 cases a Normal font, the cells wrapped in the file): Excel does
       not refit a row when its column's width changes, so every row kept the height fitted on
       opening. AutoFit in that state wraps at the column's width or the width the row was fitted
       at, whichever is wider: with the lines' end spaces dropped, 207 of 228 Mac and 216 of 228
       Windows widths match wrapping at the larger of the column and the default column.
     - `wrap_lines.layout.tsv` (97 cases a Normal font, the cells written unwrapped, wrap turned on
       once the widths are set, which refits each row at its column's width): every row is the row
       model's lines as `wrap_lines` breaks them, and every AutoFit width the widest line's
       `autofit_width` as wrapped at the column's current width, but in italic text (8 Mac and 21
       Windows checks of 388, a line or a few device units off) and in columns of two characters or
       fewer (3 Mac and 2 Windows checks). Item 110 finds the italic rule and the AutoFit of rows
       past the maximum, which leaves one of the narrow-column checks, on the Mac. Spaces at a break
       and at the end of a text belong to no line: `"words  with"` autofits as 60 points where the
       line with its spaces would be 62, and `"trailing spaces here   "` keeps one line where its
       trailing spaces were taken for a second. A word wider than the column is broken between
       characters and leaves the column at its width (a Calibri 11 column of 2 to 6 units: 17 to 41
       points, the column's own). Rows and widths at pixel steps from 7 to 9 units show no floor:
       AutoFit wraps at the current width however narrow.

110. **Italic wrapping and AutoFit past the row maximum, both platforms (2026-12-04;
     `capture/wrap_fit.py` designs `held` and `capped`, Excel for Mac 16.115 in a macOS virtual
     machine; Excel for Windows 16.0.20527.20196, jobs `xlformat-20261204-200910-wrap-held` and
     `xlformat-20261204-200938-wrap-capped`).** The `lines` design of item 109 over 240 cases a
     Normal font kept apart from the item 109 checks the italic rule was found on (hence `held`,
     held out), in italic cell fonts (Calibri 9 to 20, Calibri 11 bold italic, Aptos Narrow 11 and
     14, Arial 11, Times New Roman 12, Georgia 11; three texts at widths 6 to 25) and 147 of long
     texts whose rows would pass Excel's 409.5-point maximum (seven fonts upright and italic, widths
     4 to 30), under Calibri 11 and Aptos Narrow 12 Normal fonts: `wrap_held.layout.tsv`,
     `wrap_capped.layout.tsv` and their `windows/` twins.
     - An italic line breaks on its `autofit_width` less one italic overhang, on both platforms:
       every row and AutoFit width of `wrap_held` (960 checks a platform), and item 109's 8 Mac and
       21 Windows italic checks.
     - When the lines at the column's width would need a row past 409.5 points (lines times the
       line height, unclamped), AutoFit widens the column to the narrowest width at which they fit
       and takes the widest line there: 240 of 251 capped rows on Windows and 222 of 244 on the Mac.
       The residuals are known deviations (QUIRKS.md): upright Calibri 11 cells, 11 on Windows under
       the Aptos Narrow 12 Normal font (Excel 1 or 2 pixels wider) and 22 on the Mac (1 to 4 points
       narrower), and the Mac's 8 row heights near the maximum (the row model 1 to 4 points over).

111. **Where Excel puts a note's box, both platforms (2026-12-05; `capture/note_box.py`, Excel for
     Mac 16.115 in a macOS virtual machine; Excel for Windows 16.0.20527.20196, jobs
     `xlformat-20261205-172208-note-box` and `xlformat-20261205-173825-note-box-more`).** Notes
     added by Excel (the Mac's `add comment`, Windows' `AddComment`) to sheets under six Normal
     fonts (Calibri 11 and 14, Aptos Narrow 11 and 12, Arial 10, Times New Roman 12): cells across
     the sheet and at its last rows and columns, columns from 0.5 to 30 units and rows from 3 to 80
     points under the box, hidden columns and rows, tall last rows and wide last columns, merged
     areas, and sheets whose `<sheetFormatPr>` sets `defaultColWidth` or `baseColWidth`; each
     workbook saved and its VML read: 336 notes a platform, `note_box.layout.tsv`,
     `note_box_more.layout.tsv` and their `windows/` twins. Every note's `x:Anchor` and box follow
     one rule, `note_metrics`:
     - The box is 144 by 79 pixels on Windows (108 by 59.25 points) and 104 by 69 points on the Mac,
       under every Normal font. Its left edge is 15 device units past the cell's right edge and its
       top 10 above the cell's top, at least 2.
     - Past the sheet's last column it goes left of the cell, its right edge 15 units before the
       cell's left. When it would pass the sheet's bottom its bottom is 10 units below the cell's
       top, at most 8 into the last row.
     - Its anchor counts the columns and rows it starts and ends in, hidden ones taking no space,
       in the stored sizes: a column by `file_column_metrics`, a row in whole pixels on Windows and
       in whole points on the Mac, both cut (7.5 points counts 7 on the Mac; item 112). A merged area is measured from its
       top and right edges.
     - Excel writes a margin in inches when it is large (`189325in`).
112. **Where Excel anchors a picture it inserts, both platforms (2026-12-05;
     `capture/picture_anchor.py`, Excel for Mac 16.115 in a macOS virtual machine; Excel for
     Windows 16.0.20527.20196, job `xlformat-20261205-223840-picture-anchor`).** A 40 by 20 pixel
     PNG inserted at cells of sheets under the six Normal fonts of item 111 (the Mac's `make new
     picture` at the cell's `left position` and `top` plus an offset, its size then set with the
     aspect ratio unlocked; Windows' `Shapes.AddPicture2` at the cell's corner at the size given):
     sizes from 0.4 to 300 points, columns from 0.5 to 30 units and rows from 3 to 80.1 points under
     the picture, hidden columns and rows under it and at its corner, tall last rows and wide last
     columns, the sheet's last rows and columns, and sheets whose `<sheetFormatPr>` sets
     `defaultColWidth`, `baseColWidth` or `defaultRowHeight`; each workbook saved and its drawing
     read: 276 pictures on the Mac and 234 on Windows (offsets are Mac only),
     `picture_anchor.layout.tsv` and its `windows/` twin. Every anchor follows one rule,
     `SheetGrid.anchor`:
     - The picture's `a:ext` is its size in EMUs (12,700 a point); its `a:off` is the cell's
       corner, walked in device units, plus the offset, in EMUs. Its `twoCellAnchor` (written
       `editAs="oneCell"`) names the columns and rows its corners fall in, with offsets in EMUs
       that need not be whole device units.
     - Columns take `file_column_metrics`' width in whole device units; rows are cut to whole
       device units: on Windows a stored 33.4 points is 44 pixels, 9.6 is 12 and 80.1 is 106; on
       the Mac 12.75 points is 12 (the object model's `top` of a cell is that walk). Hidden
       columns and rows take no space.
     - A corner on a line's start belongs to the first line starting there, hidden or not: a
       picture at D5 with column C hidden is anchored at column C, offset 0, and one ending on a
       hidden row's start ends in that row. At the sheet's end a corner is the last line at its
       full size.
     - A picture that would pass the sheet's last column or row is moved back to end there.
     - Placed through the object model, a position passes through a Single number on both
       platforms (near the sheet's last rows, 19,922,887 points became 19,922,888), and on the Mac
       resizing a picture moved it by up to an EMU; the test applies both to the place given.
       Excel's own move at the sheet's edge is exact in EMUs.

     xlio's `picture_add` captures (a picture by the Insert dialog and by script, at B2 and D5 on
     each platform:
     [Mac](https://github.com/sheetmill/xlio/blob/7e7bab51f74a5077bd510d3127c05b32efdc4822/tests/captures/picture_add.tsv)
     and
     [Windows](https://github.com/sheetmill/xlio/blob/7e7bab51f74a5077bd510d3127c05b32efdc4822/tests/captures/windows/picture_add.tsv))
     give the same anchors.
113. **Pictures at offsets inside cells, and edges just after hidden lines, both platforms
     (2026-12-06; `capture/picture_anchor.py`, Excel for Mac 16.115 in a macOS virtual machine;
     Excel for Windows 16.0.20527.20196, jobs `xlformat-20261206-073723-picture-offsets` and
     `xlformat-20261206-081936-picture-hidden`).** The groups `picture_offsets` (the sheets of
     item 112 under its six Normal fonts, 204 pictures a platform: offsets of a third or a quarter
     of a pixel, offsets ending on hidden lines' starts and just before them, the sheet's last
     columns and rows) and `picture_hidden` (the hidden-lines sheet under Calibri 11 and Arial 10,
     36 pictures: left, top, right and bottom edges 0.1 to 1.5 points after a hidden column's or
     row's start). Windows places each picture through `add_picture`'s `left`
     and `top` (points on the sheet), the cell's corner as `SheetGrid` walks the sheet's stored
     sizes in item 112 plus the offset; the Mac as in item 112. `picture_offsets.layout.tsv` and
     its `windows/` twin, `picture_hidden.layout.tsv` and its `windows/` twin. A third group,
     `picture_dialog` (Mac, the same sheet and fonts, 20 pictures), inserts PNGs without a
     resolution as a person does, through Insert > Picture > Place over Cells > Picture from
     File... with the cell selected (System Events), at their own size, sized so that their right
     or bottom edge ends on a hidden column's or row's start, just past it, and well past:
     `picture_dialog.layout.tsv`. Every anchor follows `SheetGrid.anchor`:
     - Offsets that are not whole device units are kept exactly in EMUs (0.25 points is 3,175).
     - A corner's line is found from its position cut to whole device units, the offset being the
       exact remainder: a corner less than a device unit past a hidden line's start lies in the
       hidden line, past its size. On Windows a picture at D2 plus 0.25 points with column C hidden
       starts in column C at 3,175 EMUs, where it was placed; 0.75 points (one pixel) starts in D.
       The same holds after two hidden columns (in the first of them), for rows, and for the
       `to` corner (a picture 48.25 points wide at B2 ends in column C at 3,175).
     - Excel for Mac moves a picture whose top-left corner is so placed back to the hidden line's
       start: at D2 plus 0.1 to 0.75 points with column C hidden it starts in column C at 0, its
       left edge C's start; at plus 1 point it starts in D.
     - At the sheet's edge a picture moved back keeps its offset in the other direction.
     - Excel for Mac's Insert dialog inserts a PNG without a resolution at half its pixels in
       whole points, cut (107 pixels wide is 53 points, 31 tall is 15). A Mac cell starts on a
       whole point, so such a picture's right or bottom edge falls on a line's start or a whole
       point past it, never a fraction past; on a hidden line's start it ends in that line at 0.
     - Sizing a picture through the Mac's object model so that it ends less than a point past a
       hidden column's start cut it to end there (53.25 points wide at B2 stored as 53, ending in
       column C at 0), while one sized to end 0.25 points past a hidden row's start kept its
       height and its offset in that row. This is a property of the script route, which the
       dialog does not show; the test takes the size Excel stored for those two pictures.

114. **Rows beside thick, medium and double borders, both platforms (2026-12-08;
     `capture/border_rows.py`, Excel for Mac 16.115 in a macOS virtual machine; Excel for Windows
     16.0.20527.20196, job `xlformat-20261208-162521-border-rows`).** Under Calibri 11, Aptos
     Narrow 11 and Arial 10 Normal fonts, a border (thick, medium, double, and thin as a control)
     on the top or bottom edge of a cell or a whole row, over a text in the Normal font, in Arial
     16 or wrapped; three sheets: Excel sets each border (`set`), sets it and fits every row with
     AutoFit Row Height (`fit`), or opens a file with the borders written, with and without the
     rows' `thickTop`/`thickBot` marks and no stored height (`open`); each saved copy's rows read:
     `border_rows.layout.tsv` and its `windows/` twin, 1,773 rows a platform.
     - Every row's height is `autofit_height` of its cell plus one device unit (a point on the
       Mac, a pixel on Windows) per mark Excel stores on it, in all three sheets: 648 marked rows
       a platform. AutoFit Row Height gives the same heights as setting the border, and the fit on
       opening goes by the file's marks: borders written without marks add nothing, and marks
       beside a thin border add their units.
     - The marks Excel stores, the same on both platforms: a thick or double edge marks both rows
       beside it (a bottom edge its row `thickBot` and the row below `thickTop`; a top edge its row
       `thickTop` and the row above `thickBot`); a medium edge marks only the row above it
       (`thickBot`); a thin edge marks nothing. A file's marks are kept as written.
     - Every case's text is in the Normal font or larger. Item 117 adds fonts below it and whole
       rows with a style of their own.

115. **Columns fitted under drop-down buttons, both platforms (2026-12-08; `capture/drop_down.py`,
     Excel for Windows 16.0.20527.20196, job `xlformat-20261208-163608-drop-down`; Excel for Mac
     16.115 in a macOS virtual machine, on the job's saved copies).** Under Calibri 11, Aptos
     Narrow 11, Arial 10 and Calibri 14 Normal fonts: six headers over short data (one column's
     data longer than its header) with AutoFilter turned on (Windows: Ctrl+Shift+L; Mac:
     `autofilter range`), their columns fitted with AutoFit beside the same headers without it;
     and two compact pivot tables (Windows' `pivot_table`, autofit on update, the default style),
     one of short items and one of long, built on Windows and refreshed on the Mac:
     `drop_down.layout.tsv` and its `windows/` twin. The Mac's inputs here and in items 123, 125,
     126 and 129 are copies the Windows jobs save. They are not committed: running the committed job
     again makes the same tables (not the same bytes: Excel writes new ids and times), which
     `capture.job read` puts in `capture/build/files/<suite>/`, where the suite's script looks
     (`capture/job_copies.py`).
     - A cell drawing a drop-down button fits its text's `autofit_width` plus the button, 16
       pixels on Windows and 15 points on the Mac, under every Normal font; its column is its
       widest cell's: a filtered column is one 16 pixels or 15 points wider than its twin where
       the header decides, less where the data comes within a button of it, and the same where
       the data is wider.
     - A pivot table's columns are their widest cells' by that rule, the `Row Labels` and
       `Column Labels` cells with the button and the default style's header rows and grand total
       row measured bold: all 32 columns on each platform.
     - Every column, filtered and unfiltered, is `autofit_width`'s with the workbook's Normal font
       passed as `normal_font` (whose digit counts the long-text bonus): 24 of each a platform.

116. **Autofit of word texts under larger Normal fonts, both platforms (2026-12-08;
     `capture/autofit_normal.py`, Excel for Windows 16.0.20527.20196, job
     `xlformat-20261208-170543-autofit-normal`; Excel for Mac 16.115 in a macOS virtual machine).**
     Twenty texts (words, letter runs, digits, up to about 40 widths of the Normal digit) fitted one
     a column under Calibri 12, 13, 14, 15 and 16 and Aptos Narrow 14 Normal fonts, and in a Calibri
     14 cell font under a Calibri 11 Normal font: `autofit_normal.layout.tsv` and its `windows/`
     twin. Every column is `column_metrics_from_points` of the text's `autofit_width` with the
     workbook's Normal font: 140 of 140 on each platform. It extends item 90's runs of zeros to word
     texts.

117. **Marked rows whose fonts fit lower than the Normal font's row, both platforms (2026-12-09;
     `capture/border_fonts.py`, Excel for Mac 16.115 in a macOS virtual machine; Excel for Windows
     16.0.20527.20196, job `xlformat-20261209-093045-border-fonts`).** Under Aptos Narrow 12 and
     Calibri 11 Normal fonts, a text in a font below, at and above the Normal font's size (Aptos
     Narrow 8, 10, 11 bold, 12 and 14; Calibri 8 to 12) in one cell, or in a whole row given that
     font as its own style, under no border, a thin, medium, thick or double bottom edge, or thick
     top and bottom edges; the three sheets of item 114 (`set`, `fit`, `open`, the last with the
     marks Excel stores and no stored height): `border_fonts.layout.tsv` and its `windows/` twin,
     1,110 rows a platform, 1,110 of 1,110 matched on each.
     - A row with a style of its own counts the style's font where a row without one counts the
       Normal font: its cells without a record take the style. Such a row fits by the style's
       font and its cells' fonts, so it can be shorter than the sheet's default row (an Aptos
       Narrow 8 row under an Aptos Narrow 12 Normal font: 11 points on the Mac, 11.25 on Windows),
       and its marks add a device unit each to that fit as item 114 says (12 points beside a
       medium bottom edge on the Mac).
     - A cell in a smaller font in a row without a style keeps the Normal font's row and adds its
       marks to it, as in item 114 (17 points beside a medium edge under Aptos Narrow 12 on the
       Mac).
     - A row style's border marks the rows as a cell's does (item 114), on both platforms.
     - The platforms agree. A whole row given `Heading 3` (bold Aptos Narrow 11, a medium bottom
       edge) under the Mac's default Aptos Narrow 12 Normal font fits 15 + 1 = 16 points, the
       default row's height, so Excel writes it without a height; under Windows' Aptos Narrow 11
       it fits 20 + 1 pixels, 15.75 points, and the height is written.

118. **Rows with a style of their own: wrapped cells, styled columns, stored descents, both
     platforms (2026-12-09; `capture/row_styles.py`, Excel for Mac 16.115 in a macOS virtual
     machine; Excel for Windows 16.0.20527.20196, job `xlformat-20261209-095145-row-styles`).** Under
     Aptos Narrow 12 and Calibri 11 Normal fonts, files written without heights, read as opened
     and after AutoFit Row Height: rows given a style in a font of 8, 10 or 14 points of the
     Normal font's face holding a wrapped cell (a long or a short text, in the style's font or the
     Normal font, with or without a medium bottom edge), or no cell; and under column B given a
     style in a 16 or 8 point font, rows with no style or one of those styles holding a text in
     column D or nothing. `row_styles.layout.tsv` and its `windows/` twin, 612 rows a platform,
     each row's `x14ac:dyDescent` read too. `border_fonts.layout.tsv` (item 117) was captured
     again with descents; its heights and marks were unchanged.
     - Every height is `autofit_height(..., row_font=<the style's font>)`: a wrapped cell breaks
       at the column's width converted in the Normal font, and its rows lie above the style
       font's row. Taking the style's font for the Normal font misses 24 rows on the Mac and 28 on
       Windows, all long wrapped texts.
     - A styled row's height ignores a styled column it has no cell in. (An unstyled row's does
       not: item 119; an earlier reading of this capture took a row without a stored height for
       the Normal font's row, where the sheet's default row is raised by the styled column.)
     - The stored descent is `row_metrics(...).file_descent` with the row's fonts and `row_font`,
       plus 0.05 (one device unit, in twentieths) on a row marked `thickBot`; `thickTop` adds
       none (`border_fonts`: rows marked `thickTop` alone, `thickBot` alone and both).
     - In a row without a style under a column styled in a 16 point font, the stored descent and
       the height are that font's: item 119 has the rule.

119. **Rows and sheet defaults under columns with a style of their own, both platforms
     (2026-12-09; `capture/column_descents.py`, Excel for Mac 16.115 in a macOS virtual machine;
     Excel for Windows 16.0.20527.20196, job `xlformat-20261209-101357-column-descents`).** Under
     Calibri 11 and Aptos Narrow 12 Normal fonts, files written without heights, read as opened
     and after AutoFit Row Height: column B given a style in the Normal face at 8, 10, the Normal
     size, 14, 16 and 20 points or in Arial 16 (also column Z in 16 points, beyond the rows'
     cells, and B and C in two fonts); rows without a style or with one of their own (8 points),
     holding a text in column D, or a text in column B in the column's font or the Normal font.
     `column_descents.layout.tsv` and its `windows/` twin, 828 rows a platform: every height
     (828), stored descent (216) and sheet default (36, height and descent) matched on each.
     - A cell without a record takes the row's style if the row has one, else its column's style
       if the column has one, else the Normal font; the row fits, its height and its stored
       `x14ac:dyDescent`, by every cell's font so taken. An unstyled row under a 16 point column
       is a 16 point row whether its cells are in column B or not (column Z included); a styled
       row is not; a cell of its own in column B in the Normal font replaces the column's font.
     - The sheet's default row, `defaultRowHeight` and its `x14ac:dyDescent`, is the Normal
       font's with every styled column's: 21 points on Windows under a 16 point column.
     - With `autofit_height` and `row_metrics`: an empty cell in each styled column's font for an
       unstyled row; `row_font` for a styled one.

120. **Columns fitted under tables' header buttons, both platforms (2026-12-09;
     `capture/table_buttons.py`, Excel for Mac 16.115 in a macOS virtual machine; Excel for
     Windows 16.0.20527.20196, job `xlformat-20261209-101410-table-buttons`).** Twelve headers over
     short data under Calibri 11, Aptos Narrow 11, Arial 10 and Calibri 14 Normal fonts: tables
     written in the file in `TableStyleMedium2` and `TableStyleMedium9`, on Windows also one Excel
     made (`ListObjects.Add`), an AutoFilter written in the file, and a plain control; AutoFit
     Column Width over each. `table_buttons.layout.tsv` and its `windows/` twin.
     - A table's header fits in bold, as its style draws the header row, plus the button of item
       115 (16 pixels on Windows, 15 points on the Mac): 48 of 48 columns a sheet, every table
       sheet on both platforms. The AutoFilter's headers fit in their own font plus the button and
       the control without it (48 of 48 each, but on the Mac two below).
     - Excel for Mac left column B of the AutoFilter sheet unfitted (no `<col>`) under Calibri 11
       and Calibri 14 while it fitted every other column; under the other two Normal fonts it
       fitted B as the rule says. Not explained.
     - Excel stores neighboring columns of one width as one `<col min max>`.

121. **The columns Show Details widens, Excel for Windows (2026-12-09; `capture/drill_widths.py`,
     Excel for Windows 16.0.20527.20196, job `xlformat-20261209-101950-drill-widths`).** A compact
     pivot table built by the job (`pivot_table`) over records of thirteen columns, its grand total
     drilled (`drill_down`, `Range.ShowDetail`) under four Normal fonts:
     `windows/drill_widths.layout.tsv`, 52 columns. Excel makes a table in `TableStyleMedium9` and
     fits every column (`bestFit`): each is the AutoFit width of the table (its header bold with
     the button, item 120, and its values), but never less than the default width plus a pixel
     (9.28515625 under Calibri 11): 52 of 52. Whether Show Details always widens so (for a pivot
     table opened from a file rather than built by the job, say) is not captured here.

122. **Show Details' two routes under ten Normal fonts, Excel for Windows (2026-12-09;
     `capture/drill_headers.py`, job `xlformat-20261209-113649-drill-headers`;
     `capture/drill_pass.py`, job `xlformat-20261209-114338-drill-pass`).** As item 121, under
     Calibri 11, Aptos Narrow 11, Arial 10, Calibri 14, Arial 12, Times New Roman 11,
     Verdana 10, Aptos Narrow 16, Tahoma 9 and Georgia 12 Normal fonts, the records' values short:
     `drill_headers` with eighteen headers up to 44 characters, `drill_pass` with headers that fit
     the default column by themselves but not with the button (12 to 24 a font).
     `windows/drill_headers.layout.tsv` and `windows/drill_pass.layout.tsv`.
     - Where Excel marks the columns `bestFit` (every `drill_headers` sheet, five `drill_pass`
       sheets) they follow item 121's rule: 180 and 99 columns of 180 and 99.
     - Otherwise Excel widens only a column whose header outgrows it, to the AutoFit width of the
       header in bold (as the table style draws it) with its button, less a pixel: the bold
       header's advances plus 22 pixels. 121 of 121 columns under five Normal fonts, the two not
       widened included. Measured in the Normal font, not bold, the same columns are 1 pixel
       under to 7 over (Calibri 11, where bold and regular mostly agree, a pixel under).
     - Which route Excel took: the five `drill_pass` sheets whose Normal font's digit is 7 pixels
       took the header pass, the five whose digit is wider (8 to 11 pixels) the fitted route,
       though no header was wider than its column. Item 123 has the rule.

123. **How Show Details chooses its route, both platforms (2026-12-09; `capture/drill_trigger.py`,
     `capture/drill_groups.py`, `capture/drill_edge.py` and `capture/drill_sizes.py`; Excel for
     Windows 16.0.20527.20196, jobs `xlformat-20261209-133529-drill-trigger`,
     `xlformat-20261209-134533-drill-groups`, `xlformat-20261209-152052-drill-edge` and
     `xlformat-20261209-153411-drill-sizes`; Excel for Mac 16.115 in a macOS virtual machine,
     drilling the pivot tables the Windows jobs built, `drill_groups` aside).** One header of
     interest a table over short values, under 66 Normal fonts of 8 to 20 points on Windows and 36
     on the Mac: headers stepped across the default column, then at each device unit around the
     edges found, two regular widths to a bold one. 2,082 tables on Windows, 1,460 on the Mac.
     - The header pass gives a column its header's bold text and a constant, 22 pixels on Windows
       and 21 points on the Mac (the button's 16 and 15, a cell padding of 5, and 1), when that is
       more than the default column: 668 and 1,056 sheets. (Item 122's "AutoFit less a pixel" is
       the same width at the digits it had.)
     - Excel fits the whole table instead (item 121's widths, on the Mac too) when a header still
       needs all its column's room after that pass: its bold text, AutoFit's long-text bonus, the
       button and the cell padding of the Normal font's **bold** digit, `2 * ceil(digit / 4) + 1`
       device units, against the wider of the default column and the header pass's width. Every
       table on both platforms.
     - So with a bold digit of 5 to 8 units only the bonus does it, from a bold width of 12 of the
       Normal font's digits on Windows and 15 on the Mac, however far a shorter header outgrows the
       default column; with 9 or more (a padding of 7 or 9), any header that reaches the default
       column; and with a bold digit of 4 (four fonts on the Mac) no header up to 72 points did.
     - The default column of a sheet Excel for Mac makes is ten characters wide (`baseColWidth`
       10), eight on Windows.
     - The regular width of the header plays no part on either platform.

124. **What AutoFit gives numbers with a decimal point, both platforms (2026-12-09;
     `capture/general_fit.py`, Excel for Windows 16.0.20527.20196, job
     `xlformat-20261209-155819-general-fit`; Excel for Mac 16.115 in a macOS virtual machine).**
     Under ten Normal fonts, one cell a column: 26 numbers under `General`, 16 cells under other
     formats or as text, and four in each of three cell fonts; AutoFit Column Width.
     `general_fit.layout.tsv` and its `windows/` twin, 540 columns a platform, all matched.
     - Under the plain `General` format AutoFit counts every digit, and the decimal point, as wide
       as the cell font's widest digit, and the minus of an exponent as a plus; a leading minus
       and the `E` keep their advances (350 of 350). In most faces the digits are alike and only
       the point shows it, 3 pixels under Calibri 11; in Georgia a bare `5` does too.
     - Under any other format (`0.00`, `#,##0.00`, `0.00%`, `0.00E+00`, `h:mm:ss.0`, `#.##`, `@`,
       and `General;General` and `General" kg"`), and in text, every character keeps its own
       advance: `autofit_width` of the text (190 of 190).

125. **The room a pivot table's labels take in the column Excel fits, both platforms (2026-12-09;
     `capture/pivot_labels.py`, Excel for Windows 16.0.20527.20196, jobs
     `xlformat-20261209-160259-pivot-labels`,
     `xlformat-20261209-160447-pivot-labels-more`,
     `xlformat-20261209-161113-pivot-label-sizes`,
     `xlformat-20261209-214549-pivot-label-buttons` and
     `xlformat-20261209-221050-pivot-label-large`; Excel for Mac 16.115 in a macOS virtual
     machine, refreshing the tables the jobs built).** Compact tables of one to six row fields
     under twelve Normal fonts, the long label at each depth in eight widths half a digit apart,
     drawn regular and, in `PivotStyleLight16`, bold; subtotals at the bottom; the outer of two
     column fields' labels; and three depths under the 27 faces measured on the Mac at twelve
     sizes from 8 to 24 points, and ten of them at some half sizes. `pivot_labels`,
     `pivot_labels_more`, `pivot_label_sizes`, `pivot_label_buttons` and
     `pivot_label_large.layout.tsv` and their `windows/` twins, 2,382 columns a platform (on
     Windows, whose machine has no Helvetica, 36 of them are another face's).
     - A row label's column is its AutoFit width and a room: with two row fields or more, the cell
       padding of the label's own digit (`2 * ceil(digit / 4) + 1`, so a bold label may take 2
       units more), the expand button, and for each level down three spaces of the Normal font
       and half the button, rounded up. With one row field it takes none. How many fields there
       are past two plays no part.
     - AutoFit's long-text bonus counts the label and its spaces, not the button.
     - A bottom subtotal takes only its spaces, three a level. An outer column label takes the
       first level's room, its total none.
     - On Windows the button is half the Normal font's row in pixels, rounded down, less 1, and at
       least 9; at most three of the font's spaces; 8 in rows under 16 pixels and where three
       spaces are 9 pixels, 5 where they are 6. It is smaller than that, by the font's pixels an
       em (half sizes agree), in Courier to 15 (8), Consolas at 12 (8), Garamond at 11 (7) and
       Lucida Console to 14 (6, 7, 8 and 8 from 11). With those every column matches.
     - On the Mac the form is the same, and the button the same half row (at least 9 points) from
       14 point Normal fonts in 25 of the 27 faces, but for Courier and Courier New 16 (9),
       Haettenschweiler and Impact 14 (7) and Lucida Console 14 (8). Candara and Consolas have
       less at all six sizes (7 to 13 points) and follow no rule found.
     - Under 14 points it is 3 to 9 points by the face (at 11 points: Verdana 8, Arial 7, Courier
       New 6) and no rule was found: those are the captured values. A half size has the next whole
       size's button (24 of 24 fonts).

126. **The values that make Show Details fit its whole table, both platforms (2026-12-09;
     `capture/drill_values.py`, Excel for Windows 16.0.20527.20196, jobs
     `xlformat-20261209-185352-drill-values` and `xlformat-20261209-191823-drill-values-more`;
     Excel for Mac 16.115 in a macOS virtual machine, drilling the pivot tables the jobs
     built).** One value of interest a table under twelve Normal fonts, its header too short to
     choose the route (item 123) or widening its column alone: texts and dates at each device unit
     around the default column, and around a column its header widens; numbers under `General`; and
     long numbers beside a text that fits the table. `drill_values` and
     `drill_values_more.layout.tsv.gz` and their `windows/` twins, 841 tables a platform.
     - The sheet Show Details makes keeps short dates (number format 14), dates with a time (22)
       and times (19); every other number is `General`, whatever the source's format. On the Mac
       the two date formats show two-digit years (`m/d/yy`), so fewer dates are too wide there.
     - A value fits the whole table when its `autofit_width`, less two device units, reaches the
       room its column has, the default width or the width the header pass gives it: the rule the
       headers follow. The long-text bonus counts. Every text and date on both platforms.
     - A number under `General` does it too, by the width of item 127 (`general_number=True` for
       an integer or an exponent): `123456789012` fits the table, and `1234567.891`, which a
       default column shows rounded, does not.
     - A fitted column is the widest of its header (bold, with the button), the default width and a
       device unit, and its values: a number with decimals counts only as far as item 127 widens
       its column. Every column of the 679 fitted tables on Windows and the 336 on the Mac.
     - Under German settings (the job's `region`,
       <https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md#regional-settings>;
       `drill_german`, 213 tables a platform) the new sheet gives a time the format 21
       (`h:mm:ss`) in place of 19, and every choice and width is the one measured from the text shown.

127. **The width a column takes when a number is typed, both platforms (2026-12-09;
     `capture/typed_width.py`, real keystrokes; Excel for Windows 16.0.20527.20196, jobs
     `xlformat-20261209-175239-typed-width`, `xlformat-20261209-193156-typed-decimals`,
     `xlformat-20261209-203013-typed-repeats` and `xlformat-20261209-214730-typed-formats`; Excel for Mac 16.115 in a macOS virtual machine).**
     Numbers and formulas typed into columns without a width of their own: `typed_width` under
     twelve Normal fonts in columns of three and eight characters, with number formats and cell
     fonts given beforehand; `typed_decimals` under four in seven widths from two to ten
     characters; `typed_repeats`; and `typed_formats`, into cells with other formats, with logical
     values, errors and a text. `.layout.tsv` files and their `windows/` twins, 3,160 entries a
     platform. A number typed and the same number as a formula's result widen alike.
     - The column widens when the target's `autofit_width`, less two device units, reaches the
       column's width, and becomes the target's `autofit_width`, in the cell's own font.
     - The target of a number with any format but `General` is the text it shows. That of a
       `General` integer, or a number `General` shows with an exponent, is its `General` text,
       measured as item 124 says (`general_number=True`).
     - A `General` number of 1 or more with decimals widens its column only when the number rounded
       to an integer does not fit. Under 10,000 the target is that integer (`1234.5678` to `1235`,
       `9999.5` to `10000`); from 10,000 it is the number with the fewest decimals that leave one
       not zero (`123456.789` to `123456.8`, `12345678.04` whole), and the integer then needs a
       device unit more to fit.
     - Between -1 and 1 a number of 0.001 or more never widens its column. A smaller one does where
       the column has room for five digits (on the Mac a point more) and its sign but not for the
       number: to one digit (`0.0001`) from 0.0001, to the whole `General` text below. In a
       narrower column it shows `0` and nothing widens.
     - An entry typed straight after a number shown with an exponent can widen where the same
       entry elsewhere does not: on Windows `1234567.891` and `=10000000/3` in a column of eight
       characters (18 columns of 18), and in columns of three `=1/3` on the Mac (6 of 12) and
       `0.0001234` and `=-1.5*10^-20` on Windows (24 of 24). Typed after anything else they
       follow the rule.
     - Two entries are not explained: `1234567.891` in an Arial 16 cell under Arial 16, in eight
       characters on Windows, widened; `-0.0001234` in two characters under Courier New 10 on the
       Mac widened to `-0`.
     - `General` within a longer format (`General" kg"`, `General_)`, `[Red]General`,
       `General;-General`) shrinks its number to the column, so the column widens only when the
       shortest exponent form with the format's other characters does not fit, and to that form
       (`1E+04 kg` for 12345): numbers from 12,345 up; none smaller was typed.
     - A logical value or an error widens its column to its text. A text does not, nor does a
       negative number under a date format.
     - On the Mac `1234567%` typed into a `0%` cell is a text, on Windows a number.
     - Under German settings (the job's `region`,
       <https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md#regional-settings>;
       `typed_german`, 288 entries a platform) every column is the one measured from
       the text those settings show, but for `1234567,891` typed soon after `123456789012` on Windows (3
       entries), which en-US does in the same order.

128. **The blanks of `?`, both platforms (2026-12-09; suites `blanks`, `blanks_aptos_narrow12`,
     `blanks_arial10`, `blanks_courier_new10`, `blanks_verdana10` and `blanks_georgia11`; Excel for
     Mac 16.115 in a macOS virtual machine; Excel for Windows 16.0.20527.20196, job
     `xlformat-20261209-224551-blanks`).** The accounting formats 41 to 44 and one with `_-`, 19
     number formats with `?` before and after the point, and 8 fraction formats, over zeros,
     negatives and a text, under six Normal fonts (digits from as wide as a space to three times
     it; Georgia's digits of three widths) and in two cell fonts: 1,288 rows at widths and 184
     autofit widths a suite and platform.
     - In the cell a blank is a space: every fill count, `#` run and text at every width, and every
       clipboard text, match the renderer, which measures it so.
     - Autofit measures it as a `0`. The blank where `?,???` would have its separator is a comma.
       Every autofit width is the `autofit_width` of `FormattedCell.autofit_text`, 1,104 a platform.
     - A fraction that `# ?/?` leaves blank, for a whole number, is measured as the fraction it hides:
       `0/1`, or `0/8` and ` 0/16` with a fixed denominator. Georgia tells the `1` from a `0` (5
       points and 7).
     - In every face here the `0` is the widest digit, so "a `0`" and "the widest digit" are not
       told apart.

129. **Line breaks in a text, both platforms (2026-12-09; suites `line_breaks` and
     `line_breaks_aptos_narrow` on Windows, `line_feed_faces` and `carriage_return_faces` with their
     styles, `capture/drill_values.py`'s `drill_lines` and `drill_breaks`; Excel for Mac 16.115 in a
     macOS virtual machine; Excel for Windows 16.0.20527.20196, jobs
     `xlformat-20261209-224801-drill-lines`, `xlformat-20261209-230558-drill-breaks`,
     `xlformat-20261209-230705-line-breaks` and `xlformat-20261209-232756-carriage-returns`).**
     - On Windows a line feed or a tab takes a width of its own in each face, 0.23 to 1.02 em by the
       face and not the space's: that of the box a font draws for a character it lacks. Autofit and
       the width decisions count it alike: with it every fill count and `#` run of `line_breaks`
       matches, where a space misses 262 rows of one of them.
     - On the Mac it is the face's space, as item 51 found, and autofit sums a text with one
       unrounded: every text in every measured face and style at 22 sizes, and item 51's.
     - A carriage return has no width in Aptos, Aptos Narrow, Calibri, Calibri Light and Consolas.
       In the other faces it is a space on the Mac (Candara's italics: the regular face's) and the
       box on Windows, but about a space in Cambria and Candara there, and at five sizes of Tahoma
       bold under half the box. (Item 51 measured Calibri and Aptos Narrow.)
     - Show Details measures a text with line breaks whole, on one line, by these widths, though the
       cell it makes wraps; the rule of item 126 then decides, and `a`, a break and `b` leaves the
       table alone. The pass that widens columns for their headers counts a header's break as
       nothing, so such a header fits the whole table as soon as it outgrows its column. Every
       table and column: 427 tables a platform.

130. **The Mac's remaining suites on Windows (2026-12-10; Excel for Windows 16.0.20527.20196; jobs
     `xlformat-20261210-*`: groups `dates`, `rounding`, `fractions`, `texts`, `random_fractions`,
     `text_function_1904`, `all_formats`, `general_exponents`, `half_points` and
     `advance_tenths`).** 38 suites captured until then on the Mac alone, 259,630 rows: dates and
     times under both date systems, the fifteen-digit rule, fractions, section selection, the
     152 formats of `capture2026`, long exponents, wide glyphs.
     - Without a width Excel for Windows shows and copies the text Excel for Mac does, in every
       row, the section colors its object model reports among them. The 28 rows of a
       Buddhist-year code under the 1904 system have the plain year on the clipboard on both
       platforms (item 35).
     - At a width every row is the package's Windows rendering, which differs from the Mac's in
       25,886 rows: the count of `#`, fills, and General's digits in columns of other widths.

131. **Tabs, carriage returns and line breaks in wrapped cells, both platforms (2026-12-10;
     `capture/wrap_fit.py breaks`, Excel for Mac 16.115 in a macOS virtual machine; Excel for
     Windows 16.0.20527.20196, job `xlformat-20261210-095739-wrap-breaks`).** Item 109's second
     design over eight texts at six widths in four cell fonts under two Normal fonts:
     `wrap_breaks.layout.tsv` and its `windows/` twin, 384 cells a platform. The rule was found on
     the Mac's and then held on Windows.
     - Only a space or a line feed lets a line break. A tab is a character of the word around it,
       broken like any long word, and keeps its width (item 129) at a line's start and end; a
       carriage return likewise, and it starts no line.
     - AutoFit gives the widest line so measured: every row and column on Windows (768 checks),
       and on the Mac every row, measured in whole points (item 165), and 367 of 384 columns. The
       other 17 are a few points off, most where a line holding a tab or a carriage return ends at
       a space; no rule was found.

132. **Windows past 24 points (2026-12-10; groups `large_fits`, `faces_windows_large` and
     `faces_windows_large_more`; Excel for Windows 16.0.20527.20196, jobs
     `xlformat-20261210-095115-large-fits`, `xlformat-20261210-095756-faces-windows-large` and
     `xlformat-20261210-100430-faces-windows-large-more`).** The ten `fit_large_*` suites of item
     88, and item 85's design past its sizes: Aptos Narrow, Calibri, Arial and Times New Roman at ten
     sizes from 26 to 200 points, then the 21 other TrueType families at 28, 48 and 72, 103 workbooks.
     - A glyph's advance is the face's units, as recovered on the Mac (item 82), at the ppem:
       rounded to a 64th of a pixel, then to a whole pixel, a half up. Found on the first four
       faces and fixed before the others ran. All 2,160 `fit_large_*` rows follow.
     - A family without a bold file (Calibri Light, Haettenschweiler, Impact, Lucida Console) is a
       pixel wider a glyph in bold, as at the smaller ppems; Arial Black is not. Garamond's bold
       italic has its bold's advances. These two were read off the captures.
     - 86,577 of 89,816 advances are the rule's, every one in Arial Black, Calibri, Candara,
       Consolas, Garamond, Lucida Console, Tahoma and Trebuchet MS. The others are hinted, most by
       a pixel: 935 in Arial, 908 in Times New Roman, and 423 in Calibri Light's bold styles, where
       at 48 and 72 points about half the glyphs have no extra pixel.
     - The autofit width of 3,471 of 4,120 mixed texts is exact, and of 3,944 within 1%, an
       italic's overhang taken from the line of item 136.

133. **Filter buttons, numbers and Wrap Text under AutoFit, both platforms (2026-12-10;
     `capture/wrap_fit.py` designs `buttons`, `numbers` and `bare_buttons`; Excel for Mac 16.115 in
     a macOS virtual machine; Excel for Windows 16.0.20527.20196, jobs
     `xlformat-20261210-111042-wrap-buttons`, `xlformat-20261210-111054-wrap-numbers` and
     `xlformat-20261210-111527-wrap-bare-buttons`).** Texts, numbers and dates in an AutoFilter's
     headers, wrapped and not, and numbers and dates wrapped without one, in two cell fonts under
     two Normal fonts: `wrap_buttons`, `wrap_numbers` and `wrap_bare_buttons.layout.tsv` and their
     `windows/` twins, 508 columns a platform, every one as below.
     - A wrapped text in a header is fitted to its widest line, wrapped at the column's current
       width as without a button, plus the button of item 115.
     - A number or a date never wraps: its column is its one line's, whatever the width, for a
       format with spaces in it too. It makes no room for the button, wrapped or not.
     - A `General` number in a wrapped cell has its characters' own widths; item 124's wider digits
       are those of a cell that does not wrap.

134. **Four of the Mac's layout captures on Windows (2026-12-10; `capture/windows_layouts.py`,
     Excel for Windows 16.0.20527.20196, jobs `xlformat-20261210-111609-angled-formats`,
     `xlformat-20261210-111616-alignment-pdf`, `xlformat-20261210-111701-refused-formats` and
     `xlformat-20261210-111715-palette`).** Each `windows/<group>.layout.tsv`.
     - Angled text (item 56's 128 rows) is the width-less rendering on Windows too: rows of
       equally wide texts are equal at every angle, and at 90 and -90 degrees a row is the text's
       width and 7 pixels.
     - Alignment (item 31's 196 values): every value sits where it does on the Mac. The printed
       `#` runs and fills are not those of the sheet: the print has its own advances.
     - Every one of the 29 formats Excel for Mac refuses in a file (item 33) is refused, and ten
       others, odd ones such as `0.0.0`, `e+` and a bare `[>1]` among them, open and show what the
       package gives. What the repair dialog does to them, which takes a person, was not captured.
     - Section colors under a workbook palette (item 50's 128 cells, window pictures): the eight
       names keep their standard colors and `[Color1]` to `[Color56]` follow the workbook, every
       pixel color exact.
     - The Mac's font height, inset, descent and most line captures were already matched on
       Windows by captures of their own (items 69, 79, 81, 86, 89, 91, 99 to 102 and 107).

135. **Rows under accounting underlines on Windows (2026-12-10; `capture/windows_layouts.py
     underline_height`, Excel for Windows 16.0.20527.20196, job
     `xlformat-20261210-111745-underline-height`).** Item 58's rows, six faces at 6 to 72 points
     under each underline, one line and three, and Times New Roman and Georgia at the half sizes from
     36 to 41, 2,946 rows.
     - A single or double underline changes no row. An accounting underline adds three
       thicknesses of its own line to each line of text: of the single's for a single, of the
       double's thinner lines for a double (Calibri 18: 6 pixels and 3). Every one of the 1,258
       accounting rows. Courier New, whose double has a gap of its own (item 137), adds a thickness
       and that gap.
     - The addition is below the baseline: it is in the row's stored descent, and the
       accounting rows of item 107 in those faces follow the same rule (112 of 112).

136. **Italic text's insets and overhang on Windows (2026-12-10; `capture/screen_windows.py
     screen_insets_italics`, Excel for Windows 16.0.20527.20196, job
     `xlformat-20261210-111804-screen-insets-italics`).** Calibri, Aptos Narrow, Arial, Times New
     Roman, Verdana and Georgia in italic at 11, 20, 36 and 72 points, zoom 100 and 150.
     - Right-aligned italic text ends the face's overhang further in than upright text, with an
       accounting underline too, whose line runs to the clear space, as on the Mac (item 84). Left
       insets are the upright face's. All 48 rows.
     - The overhang is the one autofit adds: the two agree at every ppem both captured.
     - Past ppem 32 it follows a line a face, `floor(a * ppem + b)`, fitted to the overhangs of
       item 85's ppems, item 132's and these: 213 of 222 past ppem 32, the other 9 a pixel or two
       off.

137. **Underlines and strikethrough in Georgia and Courier New on Windows (2026-12-10;
     `capture/screen_windows.py` groups `screen_rules_last` and `screen_rules_rest`, Excel for
     Windows 16.0.20527.20196, jobs `xlformat-20261210-111830-screen-rules-last` and
     `xlformat-20261210-115026-screen-rules-rest`).** `screen_rules`' design, 37 sizes from 9 to 72
     points under each line at zoom 100 and 200; then, a cell a rule, Courier New at every ppem from
     1 to 384, and Georgia at every ppem to 11 and every eighth from 200 to 384.
     - Georgia follows item 101's rule, its accounting underline at the hinted descent of its
       `VDMX`; up to ppem 11 its lines are tabled as the other faces' are.
     - Courier New's strikethrough, thicknesses and accounting underline follow the same rule. Its
       double, as on the Mac (item 63), has its second line at the font's underline position and
       its first a gap above it, where the second then ends at or above the accounting underline;
       at the 28 ppems from 12 to 239 where it does not, the double is item 101's centered one.
       The single is drawn on the hanging double's first line from ppem 16, whichever way the
       double is drawn.
     - The gap is 2 pixels up to ppem 15 and grows by one at 51 ppems (16, 24, 33, 37, 46, ... 380).
       No sum of two roundings of fixed fractions of an em gives it, so the 51 are stored
       (`WINDOWS_COURIER_GAP_STEPS`).
     - At ppem 255 the accounting underline is at the rounded `usWinDescent`, not the `VDMX`'s
       value (77 pixels, not 70), as item 79 found Arial's a pixel off there: Excel takes the
       table below 255 only.
     - Every line of both faces matches but those cut by their row's last pixel row and, in rows
       of a few pixels at zoom 25 and 39, lines of the row above.

138. **Text placement in nine more faces on Windows (2026-12-10; `capture/screen_windows.py
     screen_vertical_more`, Excel for Windows 16.0.20527.20196, job
     `xlformat-20261210-112612-screen-vertical-more`).** Item 74's placements (fitted rows, top,
     center and bottom in rows of the face's height and 13 and 14 pixels more, two and three
     wrapped lines) in Times New Roman, Courier New, Georgia, Arial Black, Candara, Comic Sans MS,
     Consolas, Haettenschweiler and Impact at 9, 11, 14, 20 and 36 points under Calibri 11, 540
     rows. `vertical_metrics` was carried over to these faces from three others by their rows'
     height and descent: 528 rows are where it puts them. Comic Sans MS at 36 points is 2 pixels
     lower in all its 12 rows, though its rows give the descent the package has.

139. **Pictures inserted through the Insert dialog on Windows (2026-12-10;
     `capture/windows_layouts.py picture_dialog`, Excel for Windows 16.0.20527.20196, job
     `xlformat-20261210-112958-picture-dialog`).** The Mac's ten pictures of item 113 under its two
     Normal fonts, on the sheet with hidden columns and rows, each inserted with key presses
     (Insert > Pictures > Place over Cells > This Device): 20 pictures, in
     `windows/picture_dialog.layout.tsv`. A picture without a resolution goes in at 96 pixels an
     inch, and each is anchored where `SheetGrid.anchor` puts it, as through the object model.

140. **Insets of Courier and MS Sans Serif in bold and italic on Windows (2026-12-10; group
     `screen_insets_drawn`, `capture/screen_windows.py`, Excel for Windows 16.0.20527.20196, job
     `xlformat-20261210-134049-screen-insets-drawn`).** Windows draws these styles itself from the
     two regular faces. Item 102's design in bold, italic and bold italic at every half size from 8
     to 24 points, the regular style at 8 and 8.5, and Helv in the three styles at four sizes,
     zoom 100 and 150: 428 rows, every one measured.
     - Bold has a digit a pixel wider than the regular style's, from which item 81's rule gives the
       clear space, and right-aligned bold text ends one pixel further in than that space.
     - Right-aligned italic text ends an overhang further in, which steps with the bitmap Windows
       draws from: in Courier 6 pixels at ppem 11 to 15, 7 to 19, 9 to 24, 12 to 31 and 15 at 32;
       in MS Sans Serif 6 at ppem 11 and 12, 7 to 15, 9 to 17, 11 to 19, 12 to 22, 14 to 25, 15 to
       29, 17 to 31 and 18 at 32. Bold italic adds bold's pixel to it.
     - An accounting line runs to the clear space in every style, as in item 136, and text beside
       one ends where it does under a single underline. Helv's rows are MS Sans Serif's.
     - `text_insets` answers the three styles at ppem 11 to 32, every captured row; above, as for
       the regular style, it raises.

141. **Rows and lines of names Excel draws as another face, both platforms (2026-12-10;
     `capture/rows_wide.py` group `rows_names`, Excel for Windows 16.0.20527.20196, job
     `xlformat-20261210-150059-rows-names`; `capture/font_heights.py names` and `capture/screen_rules.py run
     rules_names`, Excel for Mac 16.115 in a macOS virtual machine).** Item 97 found the faces by
     their widths. Helv on Windows at every ppem from 1 to 96 in four styles (1,924 rows); Helv,
     Arial MT and MS Sans Serif on the Mac in four styles, at every half size to 72 points, beside
     Calibri, wrapped and under both accounting underlines (3,816 rows); and window pictures of the
     three beside their faces at five sizes under every line (480 rows).
     - **Windows draws Helv with MS Sans Serif's height and descent** at every ppem and style.
     - **The Mac gives each name its face's rows**: Helv Helvetica's, Arial MT Arial's, MS Sans Serif
       Times New Roman's in the regular style and Helvetica's in bold, italic and bold italic, every
       row. (The package gave it Times New Roman's in every style.)
     - Text and underlines sit where the face's do. Helvetica's lines follow item 60's rule with its
       own tables, the same in bold. A strikethrough under Arial MT or MS Sans Serif is drawn to
       half screen points, where the face's own is drawn to whole ones; Helv's is Helvetica's, a
       name macOS itself maps.
142. **Cells in very small fonts, fills without a width, and a cell's own padding, both platforms
     (2026-12-10; suites `tiny_cells`, `tiny_normal_calibri`, `tiny_normal_arial_narrow`,
     `fill_breaks`, `cell_font_small`, `cell_font_under_arial12` and `cell_font_under_calibri20`;
     Excel for Windows jobs `xlformat-20261210-150110-tiny-fonts`, `xlformat-20261210-150604-fill-breaks` and
     `xlformat-20261210-150408-smaller-cells`).** Twelve values under fills, number, date and `General` formats in six
     faces at 1 to 5 points in a Calibri 11 workbook and in workbooks whose Normal font is 1 point;
     fills with a tab, a line feed and a carriage return; and cells of 6 to 14 points under Calibri
     11, Arial 12 and Calibri 20 Normal fonts: 18,908 rows a platform.
     - **A fill whose character has no width draws nothing**, and the text before it never becomes a
       `#` run, as in a format without a fill: a space at 1 point, or a carriage return in Calibri
       at any size. A digit and a `#` are at least a point or a pixel wide.
     - **A cell's padding is its own font's**, `2 * ceil(d / 4) + 1` for its digit `d`, whether more
       than the Normal font's (item 64) or less: a Calibri 8 cell has 2 points more room in a Calibri
       11 workbook on the Mac, and a Calibri 11 cell 2 pixels more under an Arial 12 Normal font on
       Windows. Every row on the Mac, and on Windows every row at 8 points and up. The package
       took off a larger padding and never gave back a smaller one.
     - **Below 6 points the Mac fits every face as Times New Roman**, as its autofit does (item 96).
     - Under 8 points on Windows the widths are item 144's.
143. **Accounting underlines in bold and italic on the Mac (2026-12-10; `capture/font_heights.py
     styled`, Excel for Mac 16.115 in a macOS virtual machine).** The six faces with accounting rows
     in bold, italic and bold italic at every size from 6 to 72 points under both underlines: 2,412
     rows in `accounting_styles.layout.tsv`. Calibri and Aptos Narrow add the regular style's points
     in every style. Arial, Times New Roman, Courier New and Georgia add more in bold, whose
     line is thicker, and Georgia less in italic at some sizes: an Arial 36 row under a single
     accounting underline is 3 points taller in bold. `capture/accounting_fit.py` writes the points
     by size to `src/xlformat/_accounting_mac.py`. `rule_metrics` gives the regular style's lines on
     the Mac in every style, and bold's thickness is not captured there.

144. **Text under 8 points on Windows (2026-12-10; Excel for Windows 16.0.20527.20196; jobs
     `xlformat-20261210-162938-faces-windows-tiny`, `xlformat-20261210-163247-faces-windows-ms-sans-serif-small`,
     `xlformat-20261210-163326-small-text`, `xlformat-20261210-163448-wrap-small` and `xlformat-20261210-163500-screen-insets-small`).** Item 85's design at 1
     to 4 points in four families and for MS Sans Serif at 5 to 7, beside item 93's 78 workbooks;
     cells of seven faces at 5 to 7.5 points in four styles under Calibri 11 at 24 widths, with
     their autofit (`small_cells`, 28,224 rows); Calibri 6, Arial 7 and Verdana 5 as the Normal font,
     and file widths under Calibri 7 and Arial 6 (8,520 rows); wrapped cells in nine fonts
     (`wrap_small`, 360); and window pictures of seven faces' insets at 5 to 8.5 points (208 rows).
     - **Every family has the same advances**, whole pixels at each ppem: a digit is 4 pixels at
       ppem 7, 5 at 8 and 9 and 6 at 10. `capture/small_fit_windows.py` writes them, one row a ppem.
     - **Bold is a pixel wider a glyph and has an overhang of one pixel; italic has an overhang** of 3, 4,
       5 and 5 pixels at ppem 7 to 10 and the upright advances; bold italic adds both. Below 5 points
       a character past ASCII that has no width has none in bold.
     - Autofit counts the overhang on both sides for an ASCII text and once for a text with any other
       character, and its long-text bonus counts the advances alone: every text of the 97 workbooks
       from 3.5 points up. In a wrapped cell the bonus counts an overhang too.
     - A cell shows by the same advances, its budget less its own padding and one overhang: every one of
       36,744 rows. With these widths every row of item 142's suites matches but 120 of `General` at 1
       to 2.5 points, and 36 rows of item 106's turned text that were not answered before.
     - Insets follow the same digit and overhang at the screen's ppem: every row.
145. **Text boxes fitted to their text, both platforms (2026-12-13; `capture/shape_fit.py`; Excel
     for Mac 16.115 in a macOS virtual machine; Excel for Windows 16.0.20527.20196, job
     `xlformat-20261213-203220-shape-fit`).** Text boxes with insets of 0 and "resize shape to fit
     text" (`spAutoFit`), written 72 by 36 points: the paragraph and twenty `e` in eight faces,
     regular, bold and italic, at 11 sizes from 6 to 72 points; kerning pairs with no `kern`,
     `kern="1200"` and `kern="0"`; wrapped boxes a tenth of a point either side of a line's words;
     one, two and ten lines in each face and size. Each workbook opened and saved (`open`), and on
     the Mac with each box's resize set again through AppleScript (`fit`).
     - **Neither platform fits a box on opening:** every box of both `open` forms keeps the size
       written (690 on the Mac, 696 on Windows). The Windows rows record that alone.
     - **A line of a shape breaks by the glyph advances unrounded:** the advances of the Mac's
       tables (`_faces_mac.py`) times the size, with no rounding to points or pixels. A wrapped box
       a tenth of a point narrower than a line's words breaks before the last word, a tenth wider
       holds them, in Times New Roman 14 and Calibri 11; a following word moves to the next line
       either way, so the space at a break takes no room.
     - **The fitted size is the text's size times 1.0097:** every unwrapped box's width is its
       text's advances times between 1.0092 and 1.0105, every face, style and size (1.0097 to 1.0098
       at 72 points, where the stored EMUs give most digits); the breaks above are at the advances
       themselves.
     - **`kern="1200"` kerns from 12 points:** the pairs `AV To WA Ty LT Yo` are 4.9% narrower in
       Calibri, 6.3% in Arial and 8.4% in Times New Roman at 12, 14 and 24 points, and as wide as
       unkerned at 9 and 11; with no `kern` or `kern="0"` nothing is kerned.
     - **Lines add equal heights:** ten lines are ten times one line's height to a ten-thousandth of
       a point, and the height is in proportion to the size (Calibri 11: 13.5611 points a line).
146. **Kerning in text boxes on the Mac (2026-12-13; `capture/shape_fit.py pairs`; Excel for Mac
     16.115 in a macOS virtual machine).** Item 145's fitted boxes for every pair of 52 letters and
     12 punctuation marks, the space among them (4,095 pairs, two spaces left out), in Calibri,
     Aptos, Arial and Times New Roman, regular and bold, at 100 points with `kern="1200"` and
     without, and two sentences both ways (65,552 rows, `shape_kern.layout.tsv.gz`).
     - **Kerning is by pairs and adds up:** each sentence's kerned width less its unkerned width is
       the sum of its adjacent pairs' differences, to 0.0064 points at 100 points, in every face and
       style.
     - **Each pair's kern is a whole number of the face's units per em** (2,048 in all four): the
       difference over the size and item 145's factor of 1.0097, times 2,048, is within 0.07 of a
       whole number in every one of the 2,881 kerned pairs.
     - Calibri kerns 593 pairs in regular and 591 in bold, Aptos 648 and 651, Arial 95 and 92, Times
       New Roman 103 and 108; bold differs from regular in 498, 475, 46 and 79 pairs. Arial and
       Times New Roman kern a letter before a space (`A `, `L `, `P `, `T `), Calibri and Aptos no
       pair with a space.
147. **Where Excel for Mac draws a text box's lines (2026-12-14; `capture/shape_lines.py`; Excel for
     Mac 16.115 in a macOS virtual machine, display scale 2).** Two lines of `HHH` in a text box
     with insets of 0, anchored at the top, beside a black rectangle at the same top, in eight faces
     at 6 to 72 points and in bold at 11, captured at zoom 400 (6 to 18 points) or 200 (24 and 36)
     and at zoom 100 (`shape_lines.layout.tsv`, 182 of 184 rows: the last bold row is cut by the
     window at both zooms). Distances are from the rectangle's first ink row to the edge below each
     line's last ink row, in device pixels and in points by the row's band.
     - **At zoom 400 and 200 the lines are item 145's fitted line height apart:** every row within
       0.14 points above and 0.70 below it (one to three pixels at 8 or 4 a point; median -0.04).
       Bold places as regular.
     - **The first baseline lies 0.70 to 0.80 of the line height below the box's top,** by face:
       Courier New lowest at about 0.71, Arial about 0.79 to 0.80.
     - **At zoom 100 a line's pitch to 18 points is a whole point** (an even number of pixels at
       scale 2) within a point of the fitted height: the nearest whole point in 60 of 71 rows
       (Calibri 11's 13.56 points is 14, 28 pixels; Arial 11's 12.77 is 13), the next one up or down
       in the other 11 (Arial 9's 10.45 is 11, Georgia 6's 6.88 is 6), each line being placed on the
       grid by itself (items 154, 156 and 159); the lines from 24 points are drawn about 2% closer
       than the fitted height (Calibri 72: 174 pixels against 177.5).
148. **The other faces' lines in text boxes on the Mac (2026-12-14; `capture/shape_fit.py rest` and
     `capture/shape_lines.py`, workbook `rest`; Excel for Mac 16.115 in a macOS virtual machine).**
     One and ten lines fitted in the 19 faces of the Mac's tables not in item 145, at 12 sizes from
     6 to 72 points (`shape_fit_rest.layout.tsv`, 456 rows), and item 147's pictures of them at 8,
     11, 14 and 20 points at zoom 400 and 100 (150 rows; Verdana 20 is cut by the window).
     - **Every face's line height is a constant times its size:** within 0.001 of the size across
       the 12 sizes, from Helvetica's and Lucida Console's 1.0098 to Arial Black's 1.4238; ten lines
       are ten times one, as in item 145.
     - **Every face's first baseline is a constant times its size at zoom 400 and 200,** within a
       pixel: from Helvetica's 0.755 to Comic Sans MS's 1.133 (items 147 and 148, 27 faces).
     - **At zoom 100**, over the 162 rows of items 147 and 148 with both readings: the pitch is the
       fitted height rounded to a whole point in 129, and the first baseline the zoom-400 one
       rounded to a whole point, less a point, in 139. No placement of the two baselines on the
       display's pixels does better (70 and 48 rows); the other rows are not explained.
149. **Where Excel for Windows draws a text box's lines (2026-12-14; `capture/shape_lines.py`; Excel
     for Windows 16.0.20527.20196, job `xlformat-20261214-091129-shape-lines`).** Item 147's three
     workbooks (eight faces at 6 to 72 points and their bold at 11) at zoom 400 or 200 and at zoom
     100, one row at the top of each view, measured at the picture's 96 dpi (184 rows,
     `windows/shape_lines.layout.tsv`).
     - **The first baseline is the Mac's:** the median difference from item 147's is 0.002 points at
       zoom 400 and 200.
     - **The pitch at zoom 400 is a little under the Mac's fitted height:** from 0.28 below to 0.50
       above it, median 0.11 below (Calibri 11: 13.31 points against 13.56); at zoom 200, from 0.55
       below to 1.00 above. Windows' own fitted heights are item 150's.
     - **At zoom 100 every distance is whole pixels** (0.75 points): Calibri 9, 11 and 14 are 11.25,
       13.5 and 17.25 points apart.
150. **Text boxes fitted on Windows (2026-12-14; `capture/shape_fit.py`, job group `shape_fitted`;
     Excel for Windows 16.0.20527.20196, job `xlformat-20261214-104205-shape-fitted`).** Every box
     of items 145, 146 and 148 (the four fitting groups, the 19 other faces and the kerning pairs),
     each workbook opened, its boxes fitted by the job operation `fit_shapes`
     (<https://github.com/sheetmill/sheetmill/blob/dda138fddfd5e341e7f3853ac60876f0c3386413/docs/capture-jobs.md>)
     and saved (`windows/shape_fitted.layout.tsv`, 696 rows; `shape_fit_rest.layout.tsv`, 456;
     `shape_kern.layout.tsv.gz`, 65,552).
     - **Widths are the Mac's:** every unwrapped box of the eight faces, three styles and eleven
       sizes is the Mac's units times the size times 1.0092 to 1.0105 (median 1.00976), the same
       stored-size factor as on the Mac; the wrapped boxes break as on the Mac.
     - **Kerning is the Mac's but for two characters:** every pair kerns as on the Mac but those
       ending in a hyphen in Calibri (25 pairs, regular and bold) and those ending in a semicolon in
       Arial and Times New Roman (4 each), which Windows does not kern.
     - **Line heights are the Mac's in 25 faces;** Times New Roman's are 3.8% taller (1.161 of the
       size against 1.118), and Helvetica's are Arial's (Windows draws Arial for it).
     - Courier fits as Courier New, in width and height; MS Sans Serif's boxes are recorded, not
       compared with any face.
151. **The other faces' lines on Windows (2026-12-14; `capture/shape_lines.py`, job group
     `shape_lines_rest`; Excel for Windows 16.0.20527.20196, job
     `xlformat-20261214-105721-shape-lines-rest`).** Item 148's workbook `rest` (the 19 other faces
     at 8, 11, 14 and 20 points) at zoom 400 and 100 (152 rows,
     `windows/shape_lines_rest.layout.tsv`).
     - **The first baseline at zoom 400 is the Mac's within 0.27 points in 18 faces;** Helvetica's
       lies 1.3 to 3.3 points lower, Windows drawing Arial for it (item 150).
     - Every distance at zoom 100 is whole pixels. Over the eight faces of item 149 no rounding of
       the layout pitch or first baseline to pixels, at 4/3 a point or at the size's ppem, matches
       more than 57 of 88 rows, nor does the cells' height and descent at the ppem.
152. **A text box's lines on Windows at every ppem (2026-12-14; `capture/shape_lines.py`, job group
     `shape_lines_ppem`; Excel for Windows 16.0.20527.20196, job
     `xlformat-20261214-112855-shape-lines-ppem`).** The 26 faces with Windows' tables and widths in
     shapes at every ppem from 2 to 96 (sizes of three quarters of a point a pixel) at zoom 100, and
     Calibri, Arial and Times New Roman at 7.6, 11, 20 and 36.3 points, each on the ppem of a size
     of the table (2,449 of 2,482 rows, `windows/shape_lines_ppem.layout.tsv`; in the other 33, at
     1.5 to 6 points, the ink of the two lines is too faint or too broken to measure).
     - **A size does not place by its ppem:** of the 12 sizes sharing a ppem with a table size, 6
       place a pixel apart from it in the first baseline or the pitch (Calibri 11 has a pitch of 18
       pixels, Calibri 11.25 of 19, both at ppem 15; Arial 7.6 and 7.5 differ in both).
     - **Nor by the layout values snapped to pixels:** placing the first baseline and the next at
       the layout values (items 148 and 150) times 4/3, rounded, floored or ceiled, matches at most
       1,405 first baselines and 1,101 pitches of 2,449; the pitch floored alone, 1,628.
153. **A text box's lines on Windows at every whole and half point (2026-12-14;
     `capture/shape_lines.py`, job group `shape_lines_sizes`; Excel for Windows 16.0.20527.20196,
     job `xlformat-20261214-124320-shape-lines-sizes`).** Item 152's 26 faces at every whole and
     half point from 1 to 72 at zoom 100 (3,645 of 3,718 rows,
     `windows/shape_lines_sizes.layout.tsv`; in the other 73, 67 of them at 1 to 3 points, the ink
     is too faint to measure).
     - **The capture repeats:** the 1,234 rows at sizes item 152 also holds place to the same pixel.
     - The pitch rises with the size by none, one or two pixels a half point but in 3 rows.
     - `drawing_baselines`, by item 156's rule measured as item 159 places a row's top, places 7,129
       of these 7,290 baselines.
154. **Ten lines in a text box, both platforms (2026-12-14; `capture/shape_lines.py`, workbook
     `multi`; Excel for Mac 16.115 in a macOS virtual machine; Excel for Windows 16.0.20527.20196,
     job `xlformat-20261214-161042-shape-lines-multi`).** Ten lines of `HHH` in Calibri, Arial,
     Times New Roman, Aptos, Courier New and Georgia at 9, 11, 14 and 20 points, at zoom 200 and 100
     (`shape_lines.layout.tsv`, 46 rows; `windows/shape_lines_multi.layout.tsv`, 47 rows: Georgia 20
     is cut by the Mac's window, one Windows view lost column A).
     - **The layout pitch is the fitted line height over 1.0097:** over nine gaps at zoom 200 the
       mean pitch less the fitted height over 1.0097 has a median of +0.034 points on the Mac and
       -0.001 on Windows (against -0.108 and -0.143 for the fitted height itself). So a fitted box
       is stored 1.0097 times its text's height as it is its width (item 145), and items 145, 148
       and 150's line heights are 1.0097 times the pitch. Items 147 and 149's two lines read to an
       eighth of a point could not tell the two apart.
     - **At zoom 100 each line is placed on the grid by itself:** the gaps vary down the ten lines
       in 20 of 23 rows on the Mac and in all 23 on Windows (Calibri 11 on the Mac: 13 and 14
       points), so no single screen pitch describes them. Baseline k at the first baseline plus k
       times the layout pitch, each floored to the grid (a whole point on the Mac, a pixel on
       Windows) after a constant offset of the measuring reference, gives 211 of 230 baselines on
       the Mac and 208 of 230 on Windows; with the fitted height as the pitch, 143 and 50.
155. **The theme of a workbook Excel makes (2026-12-14; `capture/default_theme.py`; Excel for Mac
     16.115 in a macOS virtual machine).** A new workbook made through AppleScript and saved
     (`default_theme.layout.tsv`): the theme's minor (body) latin font is Aptos Narrow and its major
     (headings) Aptos Display; text in a shape that names no face takes the minor font. The text box
     Excel drew there took no text through AppleScript, so its run's attributes are not recorded.
156. **Ten lines at known distances below the grid, both platforms (2026-12-14;
     `capture/shape_lines.py`, workbook `offsets`; Excel for Mac 16.115 in a macOS virtual machine;
     Excel for Windows 16.0.20527.20196, job `xlformat-20261214-171948-shape-lines-offsets`).** Ten
     lines in Calibri, Arial and Times New Roman at 9, 11 and 14 points, the text box an eighth of a
     point further below its row's top each row (0 to 0.875) while the reference rectangle stays at
     the row's top, at zoom 200 and 100 (`shape_lines.layout.tsv`, 142 rows;
     `windows/shape_lines_offsets.layout.tsv`, 144).
     - **The box's top goes to the nearest device pixel first, a half down:** at zoom 100 every line
       of a box moves together, by a pixel when the offset reaches 0.375 points on the Mac (half a
       point a pixel) and 0.5 on Windows (0.75), by two at 0.875 on the Mac.
     - **Then each line is floored to the line grid from that top:** baseline k at the snapped top
       plus the floor of the first baseline plus k times the layout pitch (item 154), in whole
       points on the Mac and pixels on Windows, after a constant of about -0.40 and -0.33 of a step
       (the reference and the layout first baselines' error): 664 of 710 baselines on the Mac and
       696 of 720 on Windows. Rounding up instead gives 465 and 488; snapping to the sheet's grid
       without the box's own snap, 294 and 570.
     - At zoom 200 the lines are snapped too: a straight line through the first baseline misses
       later ones by up to 0.54 points on the Mac and 0.38 on Windows.
     - **The first baseline at zoom 100 is its own constant times the size, and the constant then
       half a step:** fitting each face's first baseline to every zoom-100 row of items 147 to 149
       and 151 to 156 (`capture/drawing_fit.py`), the rule places each baseline one grid step above
       the grid line nearest the first baseline plus k pitches: 1,274 of 1,280 baselines on the Mac
       (all 710 of this item) and 13,172 of 13,474 on Windows (712 of 720). The fitted values lie
       about 1.5% of the size below the zoom-400 and 200 first baselines (Calibri 0.951 and 0.952 of
       the size against 0.938 to 0.939), and agree between the platforms to 0.001 in every face
       Windows draws with the Mac's pitch (Times New Roman's, 3.8% taller there, is 0.934 against
       the Mac's 0.891). Comic Sans MS on Windows misses 229 of its 472, a pixel either way with no
       pattern by size.
157. **Italic lines in text boxes, both platforms (2026-12-14; `capture/shape_fit.py italic` and
     `capture/shape_lines.py`, workbook `italic`; Excel for Mac 16.115 in a macOS virtual machine;
     Excel for Windows 16.0.20527.20196, jobs `xlformat-20261214-192043-shape-fitted-more` (boxes
     fitted by `fit_shapes`,
     <https://github.com/sheetmill/sheetmill/blob/dda138fddfd5e341e7f3853ac60876f0c3386413/docs/capture-jobs.md>)
     and `xlformat-20261214-192731-shape-lines-italic`).** One and ten lines fitted in the eight
     faces of item 145, italic and bold italic, at the twelve sizes of item 148
     (`shape_fit_italic.layout.tsv` and `windows/shape_fit_italic.layout.tsv`, 384 rows each), and
     ten lines of each at 9, 11, 14 and 20 points pictured at zoom 200 and 100
     (`shape_lines.layout.tsv`, 126 rows, Consolas bold italic 20 cut by the Mac's window;
     `windows/shape_lines_italic.layout.tsv`, 128).
     - **Italic places as regular:** every fitted line is the regular one's height within 0.001 of
       the size on both platforms, ten lines ten times one; at zoom 200 every first baseline is the
       regular layout one within item 147's tolerance and the gaps are the regular layout pitch
       (median +0.031 points on the Mac, +0.0005 on Windows).
     - **At zoom 100 item 156's rule with the regular face's values** places 628 of 630 baselines on
       the Mac and 636 of 640 on Windows.
158. **More kerning pairs, both platforms (2026-12-14; `capture/shape_fit.py pairs_more`; Excel for
     Mac 16.115 in a macOS virtual machine; Excel for Windows 16.0.20527.20196, job
     `xlformat-20261214-192043-shape-fitted-more`).** Item 146's pairs in Aptos Narrow and Arial
     Narrow, regular and bold, and in Calibri, Aptos, Arial and Times New Roman, italic and bold
     italic (`shape_kern_more.layout.tsv.gz` and `windows/shape_kern_more.layout.tsv.gz`, 98,328
     rows each).
     - **Every kern is a whole number of units per em**, and the two sentences add up, as in item
       146. Aptos Narrow kerns 651 pairs in regular and 648 in bold, none with a space; Arial Narrow
       95 and 92, with a letter before a space as Arial. Italic and bold italic kern Calibri 550 and
       549 pairs, Aptos 632 and 635, Arial 89 and 89, Times New Roman 102 and 98, each set differing
       from its face's regular one in 62 to 583 pairs on the Mac.
     - **Windows kerns as the Mac with the same values** but no pair with a hyphen in Calibri (20 in
       each italic style; item 150's 25 regular pairs are of the same kind, five of them starting
       with the hyphen) and no pair ending in a semicolon in Arial, Arial Narrow and Times New Roman
       (3 or 4 a style). Aptos and Aptos Narrow kern the same on both.
159. **Where a shape at a row's top is drawn, both platforms (2026-12-15; `capture/shape_lines.py`,
     workbook `frame`; Excel for Mac 16.115 in a macOS virtual machine; Excel for Windows
     16.0.20527.20196, job `xlformat-20261215-091350-shape-lines-frame`).** Ten lines in Calibri,
     Arial and Times New Roman at 9, 11 and 14 points, each case's row below a 12-point spacer row
     and viewed second in its window, so that a sheet gridline lies above it, at zoom 200 and 100;
     measured in device pixels: the gridline above the row in column B, the first row of column A's
     fill, the reference rectangle's first ink row and each line (`shape_frame.layout.tsv`,
     `windows/shape_lines_frame.layout.tsv`, 26 rows each).
     - **A shape anchored at a row's top starts on the first pixel row of the gridline above it,**
       where the row's fill starts too, in every row of both platforms (the Mac's gridline is two
       device pixels, Windows' one).
     - **Measured from there, every line lies one grid step lower than items 147 to 157 found** (a
       point on the Mac in 90 of 90 baselines at zoom 100, a pixel on Windows in 89 of 90): those
       views had the row at the window's top edge, where the reference rectangle is drawn a grid
       step lower against the text. So item 156's rule places each baseline on the grid line nearest
       the first baseline plus k pitches (a half up), not one step above it; the fitted first
       baselines do not change.
     - **Lines not of one font at single spacing (Calibri 11, six lines; evidence only, the same on
       both platforms at zoom 200):** a space before of 12 points adds 12 points to each gap (25.5
       against 13.4) and none above the first line; line spacing of 150% gives gaps of 20.1 to 20.25
       points (1.5 times the pitch) and an 18-point spacing gaps of 18, each with the first line
       lower than at single spacing (4.5 and 3 points); lines alternating 11 and 20 points lie 22
       and 16 points apart, each gap the line above's part below its baseline (the pitch less the
       zoom-100 first baseline) plus the line below's first baseline.

160. **Each face's ascent, descent and line gap in drawings, both platforms (2026-12-20;
     `capture/face_metrics.py read`; the font files of Excel for Mac 16.115 and macOS, read without
     Excel; Excel for Windows 16.0.20527.20196's files named in the header of job
     `xlformat-20261220-193549-shape-fitted-chart`, item 161).** The vertical numbers of every file
     of the 27 families of the drawing tables, in each style (`face_metrics.layout.tsv`, 88 rows):
     units per em, the `hhea` ascender, descender and line gap, the `OS/2` typographic ones,
     `usWinAscent`, `usWinDescent` and `USE_TYPO_METRICS`; the file Excel for Mac draws with is its
     own bundled one where it has one (Rockwell's differs from macOS's), else the system's (Arial
     Narrow's regular).
     - **The line pitch of items 145 to 156 is the ascent, the descent and the line gap of one
       rule,** the one Office's text uses on both platforms: the typographic ascender and descender
       where the file sets `USE_TYPO_METRICS` (Aptos and Aptos Narrow, 1,923 and 577 units of 2,048,
       where `usWinAscent` is 2,068), else `usWinAscent` and `usWinDescent`, and as the line gap
       what the `hhea` total exceeds them by, at least 0. The three add up to every face's captured
       pitch within 0.0002 of an em on both platforms; only Windows' Times New Roman has a gap the
       Mac's file lacks: 87 units, which its pitch (1.15007 against the Mac's 1.1075) and its first
       baseline both show; Windows draws its own file, 7.13 (item 101), where Excel for Mac bundles
       7.00, with no gap, and its ascent and descent are the same in both. `hhea` alone fails Book
       Antiqua, Candara and Consolas: Book Antiqua's `hhea` total is 2,469 units, its pitch 2,545,
       its Windows numbers' sum.
     - **The first baseline at zoom 100 is the ascent and the gap below the box's top** (the gap
       lies above each line): within 0.0006 of an em in every face but Comic Sans MS (0.051 low on
       the Mac, 0.028 on Windows, the face the zoom-100 rule fits worst) and Helvetica on the Mac,
       which follows macOS's own `hhea` numbers (1,577 and 471; the pitch exactly, the baseline
       0.009 high). Courier is drawn as Courier New on both platforms, Helvetica as Arial on Windows
       (their tables are the same).
     - Bold and italic files may differ (Arial Narrow's `usWinAscent` is 1,888 to 1,916 by style),
       but every style places as regular (items 147 and 157): the regular file's numbers hold.

161. **Kerning pairs of numbers, and five more faces, both platforms (2026-12-20;
     `capture/shape_fit.py pairs_part` and `pairs_join`; Excel for Mac 16.115 in a macOS virtual
     machine; Excel for Windows 16.0.20527.20196, job
     `xlformat-20261220-193549-shape-fitted-chart`).** Item 146's method for every pair with a digit
     or one of `+%$/` in the twenty faces and styles of items 146 and 158, and for every pair of the
     letters, punctuation, digits and `+%$/` (the space among them) in Cambria, Tahoma, Verdana,
     Georgia and Courier New, regular and bold (`shape_kern_chart.layout.tsv.gz` and
     `windows/shape_kern_chart.layout.tsv.gz`, 201,280 rows each). The Mac fitted each of the five
     faces' workbooks in four parts. The Windows job's header lists the font files of every face
     either platform measures.
     - **Every kern is a whole number of units per em, and the check texts add up,** as in item 146.
     - **Digits kern little:** Arial, Arial Narrow and Times New Roman kern one pair of digits, `11`
       (Arial 152 units of 2,048 in regular, 113 in bold; Times New Roman 76 in regular), and no
       other pair with a digit; Tahoma kerns a 7 or a 4 before a point or a comma (`7,` and `7.` by
       150 units, `4,` and `4.` by 20) and a 7 after one (`.7` and `,7` by 49); Aptos and Aptos
       Narrow kern a hyphen before 1 and 7 (`-1` by 138 in Aptos Narrow) and the slash against
       letters, Calibri the slash against letters and `++`; Cambria `f%` and `f7` (apart, by 110 and
       170).
     - **Of the five faces, only Cambria (565 pairs in regular, 609 in bold), Tahoma (356) and
       Verdana (273) in regular kern;** Georgia, Courier New, and Tahoma and Verdana in bold kern no
       pair, on both platforms.
     - Windows kerns as the Mac, but no pair with a hyphen in Cambria either (25 a style, as
       Calibri), and no pair ending in a semicolon in Tahoma and Verdana (5 each), as in Arial.

162. **What a chart's value axis writes under General, both platforms (2026-12-20;
     `capture/chart_general.py`; Excel for Mac 16.115 in a macOS virtual machine; Excel for Windows
     16.0.20527.20196, job `xlformat-20261220-203348-chart-general`).** 150 value axes with fixed
     bounds and major unit, so that each label is a known number (`low + k * unit`, k from 0 to 4):
     units of 1, 1.25 and 2.5 times each power of ten from 1E-09 to 1E+15, the 1.25 ones also from
     minus four units to zero, thirds of each power, and each power from 123.456789 times it; each
     in a clustered column chart (a vertical axis) and a clustered bar chart (a horizontal one), 460
     by 300 points, the axis' format `General` not linked to the source, each chart on a sheet of
     its own, exported as PDF and its labels read with pdfminer.six (`chart_general.layout.tsv`,
     `windows/chart_general.layout.tsv`, 1,500 rows each).
     - **Every label is General in a cell nine characters wide** (`format_value(value, "General",
       width=9)`), 1,472 of 1,472 on each platform, on the vertical axis and the horizontal one
       alike: `1E+10`, `123456790`, `-3.75E-05`, `0.000025`, `3.333E-10`. Width 11 misses 496 of
       them (248 on each axis), 10 misses 426. The two platforms write every label the same.
     - In 28 axes, thirds of 100 and above, Excel draws no label at the fixed maximum: four labels.
     - The suite files now hold item 163's capture of the same axes, which adds axes linked to their
       source.

163. **General on axes linked to their source, and the properties that might change it, both
     platforms (2026-12-21; `capture/chart_general.py` and `capture/chart_factors.py`; Excel for Mac
     16.115 in a macOS virtual machine; Excel for Windows 16.0.20527.20196, jobs
     `xlformat-20261221-091212-chart-general` and `xlformat-20261221-092534-chart-factors`).** Item
     162's 150 axes again, each also with the axis' format linked to the source cells, which are
     General (`sourceLinked="1"`, as Insert > Chart writes it): 600 charts, 3,000 labels a platform
     (`chart_general.layout.tsv`, `windows/chart_general.layout.tsv`). Then 32 charts of two series
     whose labels General writes otherwise at 9 and 11 characters (values of 1.2E+09 to 4.1E+09, and
     of 1.2E-07 to 4.1E-07), under every combination of column or bar chart, the axis' own or a
     linked format, an automatic or a fixed scale, and the series' values cached with a `formatCode`
     of General or not (`chart_factors.layout.tsv`, `windows/chart_factors.layout.tsv`, 280 labels
     each). Predictions were committed before each run (`capture/predictions/chart_general.tsv` and
     `chart_factors.tsv`): 11 characters on a linked horizontal axis, then only on one whose series
     caches General.
     - **Every label is General nine characters wide, on both platforms, whatever the chart:** 2,944
       of 2,944 labels of the linked and unlinked axes and 280 of 280 of the factors; the
       predictions missed all 248 labels of linked horizontal axes that 11 characters would write
       otherwise, and all four charts predicted at 11. A linked horizontal axis with an automatic
       scale over a cached General writes `1E+09` to `5E+09`, not `1000000000`. The platforms agree
       label for label.
     - So the width of a chart's General depends on none of these.

164. **How wide a chart takes its category labels when it decides whether they stay level, both
     platforms (2026-12-21; `capture/chart_level.py`; Excel for Mac 16.115 in a macOS virtual
     machine at `81c92cc`; Excel for Windows 16.0.20527.20196, job
     `xlformat-20261221-164106-chart-level`).** 768 charts: 624 column charts over text categories
     (each label the same text of 3 to 8 digits and letters, no space and no kerned pair; 127
     without a digit) and 144 line charts over date axes of 4 to 10 days (`m/d/yyyy`, `mm/dd`,
     `dddd`), the labels in eight faces at 8, 10, 12, 14, 16 and 20 points, each chart's width set
     so that the labels' drawn width lies near their slot. Read from the PDF export: whether the
     labels stay level (Excel for Windows draws turned labels as outlines, not text) and the plot's
     inside width, the slot being that width over the categories (`chart_level.layout.tsv`, 768
     charts; `windows/chart_level.layout.tsv`, 752: 16 pages gave no title). The width of each label
     under seven forms was committed before the run (`capture/predictions/chart_level.tsv`), each
     form's one ratio to the slot to be fitted on every label without a digit (the `dddd` dates
     among them) and text and date labels scored together; so scored, the drawing width gets 553 of
     593 digit labels on the Mac and 544 of 581 on Windows, as does every character 1.15 times as
     wide (its ratio takes up the factor), and every other form fewer. After the run the fit was
     narrowed to the text labels without a digit and the two kinds scored apart, which gives the
     figures below, and the date rule of the second finding was found after the run: it is in no
     prediction. `python -m capture.chart_level score FILE [PLATFORM]` (a layout file and its
     platform, `mac`, the default, or `windows`) prints every figure of this item. The reader was
     corrected after the run, before scoring, three times: a label holding `c<k>x` was taken for a
     title, the data sheet's pages likewise, and Windows writes a character's size outside its
     matrix.
     - **On a text axis Excel takes the labels at their drawing width, digits too:** level while the
       width is at most 0.99 of the slot (0.98 on Windows), fitted on the 127 and 126 text labels
       without a digit; held out, 484 of 497 digit labels on the Mac and 475 of 488 on Windows,
       where a pad of 0.115 times the size per digit gets 354 and 345, 1.04 points per digit 388 and
       378, digits at 11 points 405 and 397.
     - **On a date axis the labels stay level while 1.2 times the first label's drawing width fits
       its slot** (no fitted ratio; every character widened alike; the first label standing for all;
       found after the run): 144 of 144 date charts on the Mac and 136 of 138 on Windows, every
       format (`dddd` 48 of 48 and 45 of 45). With the widest label in its place `dddd` falls to 33
       and 30 (the first label, Thursday, is narrower than Wednesday in 31 and 29 charts). The
       frozen forms, at the text axes' ratio, score below it: each digit 0.115 times the size wider
       135 and 129 (94 of 96 and 91 of 93 of the digit labels, `dddd` 41 and 38), digits 1.2 times
       as wide the same, 1.04 points a digit 87 and 85 of the digit labels, digits at 11 points 53,
       the drawing width 102 and 99. The digit forms come near only because a date label's digits
       are most of it.
     - The two platforms decide every chart read on both the same way.

165. **Wrapped rows on the Mac count whole points for every character, from a capture of
     sheetmosaic's (2026-12-22; no new run: `wrap_past_ascii` on both platforms, Excel 16.115 for
     Mac and Excel 16.0.20527.20196 for Windows, job
     `sheetmosaic-20261222-133621-wrap-past-ascii`, copied byte for byte under
     `tests/captures/sheetmosaic/`; `sources.json` names the commit and each file's SHA-256).** 642
     rows a platform, each one wrapped cell fitted on opening, its line within a few device units
     of the column: texts ending in an en dash, an ellipsis or a curly apostrophe, the same texts
     in ASCII, and accented letters, in Times New Roman 11 and 12, Calibri 10, 11 and 14, Arial 8
     and 10, and Carlito 11 under a Carlito Normal font, which neither platform had: Excel measures
     it as the face `fallback_font` gives. 470 rows hold a character outside ASCII.
     - The Mac's `autofit_width` sums such a text's advances unrounded (item 82); a fitted row
       rounds each glyph to whole points, as it does ASCII's, whether that makes the line longer or
       shorter. By the unrounded sum 178 of the 470 rows are a line off, 50 of them in Carlito;
       by whole points none is, and `autofit_height` gives every one of the 642.
     - A tab and a carriage return count in whole points in a row too: with them so, `wrap_breaks`
       (item 131) has every one of its 384 Mac rows, where 7 were a line off. This was found on
       those rows, not predicted.
     - AutoFit's own lines keep the unrounded sum: whole points there put 30 of `wrap_breaks`' 384
       columns off, where 17 are. So `wrap_lines` counts whole points, and with `autofit=True`, and
       in `autofit_width`, it does not. No capture holds AutoFit of a wrapped cell with a character
       outside ASCII on the Mac; it takes the tab's rule.
     - On Windows every advance is a whole pixel in both, and every row matches as before.
     - Not captured: a row of such a text below 6 points, where Excel measures Times New Roman
       (item 96), and from 286 points under a Normal font of the cell's, where ASCII is unrounded
       too (item 95) and so is any text here.

     The files' public addresses: `wrap_past_ascii.tsv`
     https://github.com/sheetmill/sheetmosaic/blob/48f76ae79884b5189fdfd9c9794d853d237243c2/tests/captures/wrap_past_ascii.tsv;
     `windows/wrap_past_ascii.tsv`
     https://github.com/sheetmill/sheetmosaic/blob/48f76ae79884b5189fdfd9c9794d853d237243c2/tests/captures/windows/wrap_past_ascii.tsv.

166. **What a language tag shows, both platforms (2026-12-24; `capture/regional_cases.py`, suites
     `language_tags`, `language_names`, `language_forms`, `language_cells` and `language_calendars`;
     Excel for Mac 16.115 in a macOS virtual machine; Excel for Windows 16.0.20527.20196, jobs
     `xlformat-20261224-185057-language-tags` and `xlformat-20261224-200226-language-names`), under en-US.** `TEXT` of a date under
     `[$-tag]` formats, since a workbook takes about 200 custom formats and a formula reads its own
     from a cell. The names themselves were not predicted; that March's and Thursday's of the first
     run would hold in the second was.
     - `language_tags`: 5 March 2026 under every language id with a language from 0 to 9F and a region
       from 0 to 1F (5,120 ids) and 364 tag names. Excel refuses none. On the Mac 4,767 and on
       Windows 4,733 show English, unknown ids among them; the others are 210 pairs of names.
     - `language_names`: every month, day and half day under the 753 tags that show another
       language on either platform, 24,849 rows a platform, from which `capture/language_fit.py`
       writes `_languages.py`; the package gives every row. The platforms differ in many: German's
       short March is `Mär` on the Mac and `Mrz` on Windows.
     - `language_forms`: a month has one form whatever stands beside it, 19 formats in 211
       languages: Polish shows `5 marzec`, not `5 marca`. This was predicted otherwise for
       Slavic and some other languages.
     - `language_cells`: 190 of the tags in cells show what `TEXT` gives; copied, the Arabic of `[$-401]`
       and `[$-801]` is English on both platforms, where the sheet shows Arabic.
     - `A/P` under a tag of another language is its `AM/PM`: `[$-407]h A/P` shows `6 PM`.
     - An id's low four digits name the language. `[$-400]` is the viewer's, as is `[$-800]` on the
       Mac; on Windows that is English. A name in a region that is none is its language's (`de-XX`),
       and a tag Excel does not know the viewer's (seen under German settings, `german_formats`).
     - The digits above the low four, or after a comma in a name, ask for other digits and another
       calendar (`language_calendars`, 60 tags): `[$-1070409]yyyy` is the Buddhist year,
       `[$-D000409]0` has Thai digits, `[$-30411]` the Japanese era's year. The package shows neither.
     - `[$-de_DE]`, `[$-german]` and `[$-wen-DE]` show January in March, and in other months
       characters that are no name: one ends Excel's clipboard text at that cell, on both platforms.

167. **What `TEXT` and a file refuse, and codes found on the way, both platforms (2026-12-24;
     suites `text_letters`, `text_codes` and `decimal_holes`, the same Excels; job
     `xlformat-20261224-185129-text-letters`, and `xlformat-20261224-194330-refused-codes` for the files), under
     en-US.** `text_letters` holds other languages' codes, points and commas before a code, and each
     letter; its rules were predicted for 1,230 of 1,253 rows on each platform, which agree in all.
     - Refused: a point or a slash before a section's first date or time code (`.mm`, `/yyyy`,
       `TT.MM.JJJJ`, `TT/MM/JJJJ`), a percent sign beside one anywhere, a slash with neither a
       fraction nor a date, and a digit after a leading bare colon (`:0`). After such a colon a point
       and a slash are characters (`:.mm`). `JJJJ-MM-TT` is taken: `JJJJ-03-TT`.
     - A file with a format `TEXT` refuses is refused, and one it takes opens: 23 of 23
       (`windows/refused_codes.layout.tsv`).
     - `aaa` is the weekday's short name and `aaaa` its long one, `aAa` three letters. `mm` after `s` is
       the first minute of its section, as before `s`.
     - `decimal_holes`: a `#` or `?` whose digit and every later one are zeros is blank, before a `0`
       too: `0.##0` shows `1234.50` for 1234.5. Predicted, and right in all 600 rows and 200 columns.
     - Not modeled: `.AM/PM` is a number (`46087.PM`), and minutes after an elapsed code (`[s] mm`).

168. **Regional settings, one at a time and German whole, both platforms (2026-12-24;
     `capture/regional.py`, `regional_settings.layout.tsv.gz` and its `windows/` twin, 14 runs on the
     Mac and 83 jobs on Windows, each named in the header; suites `german_formats`,
     `german_autofit` and `german_text`, job `xlformat-20261224-194351-german`; the same
     Excels).** Excel for Mac was started with each setting as a launch argument, Windows' set for the
     job, whose manifest names them in `region` and `regional_settings`
     (<https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md#regional-settings>).
     Each run holds the built-in ids named without a code, 33 formats a file states and `TEXT`
     under 26 codes. Predictions came from four pairs of currency patterns and the single settings
     read before; the package gives 13,818 of 13,818 cells on the Mac and 24,125 of 24,129 on
     Windows, the other four a blank off, since `č` has no measured width there.
     - Separators: every number, `General`, and the point of `mm:ss.0`; a later point of `0.0.0` too,
       a comma among literals (`0 , 0`) and an escaped point not.
     - The short date: the 20 ids of item 70; a `/` in any date format shows its separator; the ids 15
       to 17 take its separator, a slash as `-`, and its padded day. Blanks after its separators are
       dropped: `d. M. yyyy` shows `1.1.2024`. German sets the month's name between spaces (`dd. mmm yy`,
       and with an ISO short date `dd- mmm yy`); no single setting gives that.
     - The long date and the time: `[$-F800]` and `[$-F400]`. A time that pads the hour pads the ids 20
       to 22, 32 to 35 and 76 to 78.
     - `AM/PM`: the settings' texts in the ids 18 and 19, under the region's own tag (`[$-409]`), in
       `[$-F400]` and in `TEXT`. In a code a file states without a tag it stays English, which was not
       predicted.
     - Currency: the symbol and its place in the ids 5 to 8, 41 to 44 and 63 to 66; a stored `$` stays.
       Of the negative pattern only the sign counts, in four kinds: parentheses (Windows' 0, 4, 14 and
       15), a minus before everything (1, 5, 8, 9), between the symbol and the number (2, 6, 12, 13)
       and after everything (3, 7, 10, 11). The positive pattern places the symbol whatever the negative
       one says. The ids 37 to 41 and 43, without a symbol, follow both. All 64 pairs, on Windows; four
       were known before the run, and the rule drawn from them failed for the last two kinds, and for
       parentheses with a symbol right after the number.
     - `TEXT` reads the region's letters and separators (`german_text`, 2,360 rows a platform, all as the
       package gives them). `m` is always the minute, and `M` the month or, beside `h` or `s`, the minute;
       beside a date code the thousands separator and the comma are characters; `[<0.5]` ends its bound
       at the point; `General` and `[Rot]` are refused.
     - Under autofit the decimal comma of a `General` number counts as the widest digit, as the point
       does (item 124): 145 of 145 columns of `german_autofit` on each platform.
     - Excel for Mac's clipboard gives a cell as en-US shows it, whatever the region, but for the tags
       that ask for the viewer's settings; so the Mac's width-less rows of the German suites are
       en-US's, and the columns with a width are the evidence. A code equal to the region's form of a
       built-in id is copied as that id's (`hh:mm` as `h:mm`). Windows copies what the sheet shows.
     - Not captured: `[$-F400]` alone set apart from the shorter times on the Mac, the settings of a
       region other than these two, and `[$-407]` with other `AM/PM` texts under German.

169. **The countries: what Excel holds that no setting states, both platforms (2026-12-24, 25;
     `capture/countries.py`, `capture/country_fit.py`; `countries.layout.tsv.gz` and its `windows/`
     twin; Excel for Mac 16.115 in a macOS virtual machine, Excel for Windows 16.0.20527.20196, each
     Windows job in the header, its values in `regional_settings`,
     <https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md#regional-settings>).**
     A fresh Excel for each run. On Windows 547 jobs changed the country
     code with its locale's name, the short date with points or slashes, or every value of a
     region; on the Mac 371 locales, some with a value customized, were given as launch arguments, with
     their own language as the display language. Each run holds what the system held, Excel's `International`, 21 built-in ids and eight
     formats under seven values, and every month's and day's names. Predicted: that the letters
     follow Windows' country code alone, which failed for countries of several languages.
     - The format letters and `General`'s name: on Windows by the country code, and in Belgium,
       Switzerland and Canada by the locale's language too; on the Mac by the region in the same way. Some
       20 countries have their own, every other the English ones. The platforms agree wherever both show
       them, and so they do in the ids 15 to 17: a slash of the short date is shown as `-`, but as `/` in
       Dutch, Danish, Portuguese and Swedish; the month's name stands between spaces in German except
       in Austria.
     - The Mac's negative currency is no macOS setting: France shows `(1 234,57 €)`, Germany
       `-1.234,57 €`. Its symbol is cut at four characters (`F CF`), its list separator is a semicolon where
       the decimal separator is a comma, and in some countries elsewhere (Switzerland); a country whose own
       decimal separator is a comma keeps it under a point (Germany, France, the Netherlands, Russia, Sweden).
     - Names: Excel shows the short ones without the period at their end that the system and a language tag
       have (`janv`, `[$-40C]mmm` `janv.`). On Windows they are otherwise the tag's, in Czech `I` to
       `XII`. The locales that follow neither are listed in `_countries.py`.
     - The short date loses a text after its last code (`1.1.2024` for `d.M.yyyy г.`). A 12-hour time that
       pads the hour pads the ids 18 and 19 too. Every `:` of a time format, stored ones too, shows the
       separator of the system's time (`6.00` under `H.mm.ss`), but where the short date has the same
       separator, as in Danish and Finnish, it stays `:`.
     - A region set beside another language (`en_US@rg=dezzzz`) shows en-US, a customized short date
       included.
     - A language beside a region it is not the usual one of (`fr_US`, `de_US`, `ko_US`) keeps the
       region's letters on the Mac, English ones in the United States, and has its own currency form. On
       Windows the United States and Canada share the country code 1, under which French has `a m j` and
       `Standard`. Chinese in a region outside its own shows China's or Taiwan's formats on the Mac,
       and even the yuan sign for simplified Chinese, whatever macOS states.
     - A no-break space between thousands is shown as a space, on both platforms.
     - What Windows itself holds for 649 locales is in `windows/windows_locales.json.gz`, read on
       2026-12-24 in Windows 11 build 26300.9974 by `capture/windows_locales.py`: the locales
       `EnumSystemLocalesEx` gives that name a country, each value by `GetLocaleInfoEx`.
     - From what the system held in each run, the settings read show Excel's texts in 343 runs on the Mac
       (85,064 cells) and 502 on Windows (124,496), except for the names of the system date and time in a
       few regions, a known deviation.
     - The Mac's system time, `[$-F400]`, has in most regions the half days of the region's own
       language tag, not macOS': `p. m.` in Mexico, under customized half days too, and `p.<U+00A0>m.` in
       Colombia, Chile and Uruguay. That fails in English: Australia, and Britain and Ireland with a
       12-hour time, show `PM` where the tag has `pm` and macOS `pm` or `p.m.`, though Australia shows
       customized ones (`nachm.`, `p.m.`), as the United States do (`pm`). France shows `PM` under a
       customized `pm`. The package takes the tag's in every region but the English ones, where it
       shows the settings', as where the tag has `AM` and `PM`. That fits every run but those of Australia,
       Britain, Ireland and France named here; it is not known to be Excel's rule.
     - Left out: regions whose Excel shows another form than macOS states (Japanese, Taiwan's
       Chinese, Chinese beside another region, and locales Excel does not know, such as Andorra's Catalan, Asturian and
       Occitan), calendars but the Gregorian and Buddhist
       ones, Thai and Uzbek times on the Mac, whose two styles pad the hour differently. Not captured: `TEXT` reading a time
       separator other than `:`.

170. **Wrapped lines from 26 to 72 points on Windows (2026-12-25; `capture/wrap_fit.py` design
     `large`, `windows/wrap_large.layout.tsv`; Excel for Windows 16.0.20527.20196, job
     `xlformat-20261225-094859-wrap-large`, 26 workbooks).** Item 109's `lines` design over
     every family and style of the width tables: 26, 28, 36, 48 and 72 points, and 30, 40 and 60 too
     in Aptos Narrow, Calibri, Arial and Times New Roman; under a Calibri 11 Normal font, and those four
     families under Aptos Narrow 12 too. Four texts, three of them with accents, curly quotes, an en
     dash or an ellipsis, most at a column as wide as a line by item 132's rule or a pixel narrower:
     7,546 cases, each a row and an AutoFit width.
     - Lines break past 24 points as below it. With the advances and overhangs captured there (items
       132 and 136) every one of the 5,588 cases at a ppem that has them matches, whatever the
       family (`tests/test_wrap_lines.py`). Nothing else changes: not the padding, the bonus, nor the one
       overhang an italic line counts.
     - By item 132's rule alone 7,168 of the 7,546 rows match and 5,938 AutoFit widths. Of the 2,058
       rows at three fifths of the text's width one is off, and 377 of the 5,488 set within a pixel of a
       line's end.
     - Eight families match in every case by the rule. Seven of them, Aptos Narrow, Arial Black,
       Calibri, Candara, Consolas, Lucida Console and Tahoma, have no captured advance off it to 72
       points except Aptos Narrow bold's middle dot at 60, and `wrap_lines` and `autofit_height` answer
       for them. Georgia, the eighth, has italic `Ö`, `Ò`, `Ó` and `Ô` a pixel narrower than the rule,
       which no text here holds.
     - Courier and MS Sans Serif, whose widths past 24 points no rule gave, matched in 31 and 47 of 55
       rows by an estimate from 24. By item 171's widths they match in all, and so does every case.

171. **Every family's glyph widths at Excel's font sizes past 24 points, Windows (2026-12-25; groups
     `faces_windows_menu` and `faces_windows_menu_fixed`; Excel for Windows 16.0.20527.20196, jobs
     `xlformat-20261225-103631-faces-windows-menu` and
     `xlformat-20261225-103841-faces-windows-menu-fixed`, 52 workbooks).** Item 85's
     design for the families item 132 has at 28, 48 and 72 points, at 26 and 36, and for Courier and
     MS Sans Serif at all five: with item 132's, each family at 26, 28, 36, 48 and 72 points.
     - `_wide_windows.py` holds the advances and overhangs that are not the rule's (`uv run python -m
       capture.face_fit_windows`). With them all 7,546 cases of item 170, which
       they were not fitted to, match in row and AutoFit width, those at 26 and 36 points among them.
     - The seven families of item 170 follow the rule at 26 and 36 points too.
     - The lines of item 136, fitted again with these sizes, give 289 of the 304 overhangs past ppem 32,
       the others a pixel off.
     - Between those sizes the package answers by the rule, a known deviation. The rule alone on item
       170's cases: 2,028 of 2,028 rows at three fifths of a text's width, and 5,076 of 5,408 within a
       pixel of a line's end, in every family but Courier and MS Sans Serif.
     - One glyph's run is no whole number of advances: five of Candara's `†` in its regular style, 119
       pixels at 48 points and 174 at 72, 4 more than the package's.

172. **Presets for Spain and Mexico, both platforms (2026-12-25; the es-ES and es-MX runs among item
     169's).** The settings are what macOS and Windows state for the two locales. The runs give what no
     system states: the format letters `a m d h m s` and `Estándar` for General in both, and the Mac's
     currency forms. By the settings each run held, the package shows every one of the six runs' 1,488
     cells, those of `[$-F400]` on the Mac in Mexico by the language tag's half days (item 169). No rule is the regions' own: Mexico's half days on Windows, which its registry did not hold,
     are item 174's.
     - Spain's other locales on the Mac (Catalan, Galician, Basque, the Canary Islands, Ceuta and
       Melilla, English) have its letters and name for General, each its language's currency form.
     - Both have presets, equal to what `from_system()` reads on a stock machine.

173. **Formats, autofit and `TEXT` in Spain and Mexico, both platforms (2026-12-25; suites
     `spanish_formats`, `spanish_autofit`, `spanish_text` and their `mexican_*` twins; Excel for Mac 16.115 in
     a macOS virtual machine; Excel for Windows 16.0.20527.20196, jobs
     `xlformat-20261225-104932-spanish` and `xlformat-20261225-104955-mexican`, each run under its `region`,
     <https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md#regional-settings>).**
     The German suites'
     design (item 168) with the regions' own tags, currency and letters: 52,808 rows. By item 172's settings
     and item 174's rules every row is the package's, but for the clipboard's known differences on the Mac;
     the system time there has the language tag's half days in Mexico (item 169). Three rules German could not show came
     from these rows: the region's own tag (`[$-C0A]mmm` is `mar.` where `mmm` is `mar`), its half days as
     `TEXT`'s marker, and a separator in a condition's bound (`[>1234,4]` in Mexico).

174. **The viewer's own tag, half days and bounds, over eleven regions, both platforms (2026-12-25;
     `capture/viewer_rules.py`, `viewer_rules.layout.tsv.gz`; Excel for Mac 16.115 in a macOS virtual
     machine; Excel for Windows 16.0.20527.20196, each job in the header, its values in
     `regional_settings`,
     <https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md#regional-settings>).**
     en-US, de-DE, fr-FR, es-ES, es-MX,
     es-CO, cs-CZ, pt-PT, hu-HU, el-GR and ko-KR, then en-US, es-MX and fr-FR with the half days `vorm.`,
     `nachm.`, en-US with another thousands separator, and on the Mac two runs asked for other month and
     day names, which macOS did not take. 93 cell formats, 54 markers and 27 conditions a run.
     - **A language tag shows its own names, the viewer's own language's too,** whether by id or by
       name: `mmm` is `févr` in France and `[$-40C]mmm` `févr.`; on the Mac a Czech `mmm` is `úno` and
       `[$-405]mmm` `II`. No preset is needed: it is the tag's list (item 166).
     - Its half days are the tag's, but where those are `AM` and `PM` the viewer's: `vorm.` under
       `[$-409]` in en-US and `[$-40C]` in France, while `[$-80A]` in Mexico keeps `a. m.` on the Mac.
     - **`TEXT`'s marker is `AM/PM` or the viewer's half days,** customized ones too, joined by a slash,
       in either case, on the Mac one kind of blank read for another. One of them alone, the two exchanged or
       without their points are none. `A/P` is a marker only where the half days are `AM` and `PM`:
       elsewhere its letters are the region's codes or characters (`13:30 26/P` in Mexico, `13:30 A/P`
       in Colombia), and alone, without a code, it is refused. On Windows the blank must be the same one.
     - **Ten locales of Windows keep half days of their own** whatever the user's are, in `TEXT` and in
       the ids 18 and 19: en-IE, es-CL, es-CO, es-DO, es-GT, es-MX, es-PA, es-UY, ne-NP and ro-RO. Mexico shows
       `p. m.` under `vorm.`, `nachm.`, where France and the United States show these. They are item
       169's locales whose runs' registry held `AM` and `PM`, some 67 others of which showed those.
     - **A condition's bound is the number it starts with,** by the viewer's decimal separator, and
       whatever follows is dropped: `[>1,234]` is `>1` and `[>1234,4]` `>1234` in en-US, `[>1234x]` and
       `[>1234%]` `>1234` anywhere, `[>,5]` `>0` where the comma is no decimal separator. This is
       `TEXT`'s reading alone.
     - Left: a few letters of other languages beside codes in Hungarian, Greek, German, Czech and Korean, a
       known deviation.

175. **The narrow no-break space, both platforms (2026-12-25; suite `narrow_space`, one, five and ten
     U+202F between two `x` in six faces, Calibri at two sizes).** Spain's half days hold it on the Mac. In
     Calibri it is as wide as the no-break space on both platforms. In the other five, at 10 and 12 points:
     - On the Mac 1.7 (Verdana) to 2.7 points (Aptos Narrow) by ten copies, 0.17 to 0.23 of an em.
     - On Windows 2.25 points, three pixels, and 1.5 in Verdana: 0.19 to 0.23 of an em, and 0.15.
     - The package takes a fifth of an em, rounded to whole points on the Mac and pixels on Windows. One
       copy is then exact in all but Aptos Narrow on the Mac, a point short, and Verdana on Windows, a
       pixel wide. On Windows so are five and ten copies in every face but Verdana. On the Mac, where
       Excel sums such a text unrounded, ten are 2 to 7 points short, but exact in Arial and 3 wide in
       Verdana; `1:30 p.<U+202F>m.` is a point short in Calibri 11, 2 in Aptos Narrow and exact in the rest.
     It counted as a digit before.

176. **The no-break spaces in Windows' settings (2026-12-25; `capture/system_blanks.py`,
     `windows/system_blanks.layout.tsv.gz`; Excel for Windows 16.0.20527.20196, five jobs in the
     header, their values in `regional_settings`,
     <https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md#regional-settings>).**
     es-AR, es-VE, cs-CZ and fr-FR exactly as Windows holds them, and es-VE with a time and a
     long date holding both kinds: the workbooks of item 169, and eight formats in `TEXT`. The runs
     of items 169 and 174 held plain blanks in their place, so they could not show this.
     - **The half days are shown as held:** `1:30 p.<U+202F>m.` in Argentina and Venezuela, in the ids 18
       and 19, and `TEXT` takes them as its marker with that space alone, not U+00A0 nor a blank.
     - **So are the blanks in the time and the long date:** `[$-F400]` is `1:30:00<U+202F>p.<U+202F>m.` in
       Venezuela, where the Mac shows a blank before the half day.
     - **The thousands separator is shown as a blank,** whether held as U+00A0 (Czech) or U+202F (French). There
       `TEXT` groups under `# ##0,00` and under U+202F in the blank's place, but U+00A0 is a character
       (`1234<U+00A0>567,89`), even in Czech, whose setting holds it.
     - By the settings read from each run the package shows all 245 rows of cells and 120 `TEXT` results.

177. **The narrow no-break space in drawings, Mac (2026-12-26; `capture/chart_axis.py`,
     `chart_axis.layout.tsv`; Excel for Mac 16.115 in a macOS virtual machine).** One column chart in a
     fresh Excel for each of three regions, its plot area read through AppleScript. Labels of `h:mm AM/PM`
     in Calibri 10 on the value axis, whose width sets where the plot starts: 51.3259 points under en-US
     (`12:00 AM`), 57.0809 under es-MX (`12:00 a. m.`, a plain space, as in item 169's system time) and
     56.8208 under es-ES (U+202F in its place).
     - By `text_width(layout="drawing")` Mexico's label is 5.752 points wider than the English one, and its
       plot starts 5.755 further right. Spain's leaves 2.00 points for U+202F, a fifth of an em, where
       Calibri's own glyph, by which a cell shows it (item 175), has 2.26: a drawing takes another.
     - **No other face is captured in drawings, nor Windows.** The package assumes the proportion of
       cells there: a fifth of an em, and on Windows Calibri's no-break space. By the font files Arial, Times
       New Roman and Cambria have a glyph of that width (0.2002 em), Verdana (0.1709 to 0.1758), Tahoma
       (0.1562), Consolas (0.5498) and Calibri Light (0.2261) one of another; the others have none.

## 3. The pipeline

```
capture/cases.py              suites: tagged Case(value, format) lists plus the widths to capture at,
                             a measure flag, the date system and the fast-tier cap
capture/build.py              openpyxl -> <Excel container>/xlformat/<suite>.xlsx and
                             capture/build/<suite>.manifest.json; sheet "cases": A = row index,
                             one value column per width; sheet "measure" for autofit
capture/elapsed_forms.py      where a point and zeros are fractions of a second (item 42)
capture/letters.py            which bare letters Excel refuses or reads as codes (item 35)
capture/capture_template.applescript   filled per suite into capture/build/<suite>.capture.applescript
capture/capture.py            runs osascript, parses the output, assigns tiers, writes the TSV
capture/tiers.py, retier.py   fast-tier rule and the command that reapplies it without recapture
capture/schema.py             the TSV schema (frozen, see below), reader and writer
capture/convert_2023.py       the 2023 clipboard capture into the schema (capture2023.tsv.gz)
capture/rounding_models.py    model comparison for the 15-digit rule
capture/accounting_fit.py     the points accounting underlines add in bold and italic on the Mac (item 143)
capture/small_fit_windows.py   Excel for Windows' advances under 8 points (item 144)
capture/job_copies.py         where the copies a Windows job saves for the Mac go (item 115)
capture/glyph_fit.py          fits the per-size measure suites, for tests/test_glyph_tables.py
                             (items 26, 30)
capture/faces.py              Excel for Mac: the autofit runs from which each face's advances are
                             recovered (items 82, 87, 96)
capture/face_fit.py           the Mac advances and overhang rules -> src/xlformat/_faces_mac.py
                             (items 82, 87, 95)
capture/substitutes.py        what Excel measures a face it lacks as, by name and family class
                             -> src/xlformat/_substitutes.py (item 97)
capture/faces_windows.py      Excel for Windows: autofit runs per face, style and ppem (item 85)
capture/face_fit_windows.py   the Windows advances per ppem -> src/xlformat/_faces_windows.py and .bin
capture/autofit_windows.py    Excel for Windows: autofit of long texts, the bonus (item 90)
capture/mac_rows.py           the split faces' heights and ascents on the Mac -> src/xlformat/_rows_mac.py
                             (item 92)
capture/rows_wide.py          Excel for Windows: row heights per face from 6 to 72 points and
                             at every ppem from 1 to 96 (items 86, 89)
capture/alignment.py          default alignment through Excel's PDF export (item 31)
capture/row_heights.py        row heights per Normal font, cell font and wrapped line (item 44)
capture/vertical_pdf.py       vertical placement in the PDF export, a probe (item 46)
capture/screen_vertical.py    vertical placement on screen: window captures at zoom 100, a probe
capture/builtin_formats.py    what each built-in number format id shows, a probe
capture/screen_palette.py     section colors under a workbook palette, on screen, a probe
capture/angled_formats.py     the rows Excel fits for padded and filled angled text (item 56)
capture/font_heights.py       row heights per face at every size, wrapped, underlined (57, 58, 61, 91)
capture/font_tables.py        the numbers read from the font files (post, OS/2, head, hhea)
capture/face_metrics.py       each face's ascent, descent and line gap from its files (item 160)
capture/chart_general.py      what a chart's value axis writes under General, in a PDF (162, 163)
capture/chart_factors.py      which chart properties might change it (item 163)
capture/chart_level.py        how wide category labels count when they stay level (item 164)
capture/language_ids.py       Windows' language ids by region, from Microsoft's published list
capture/windows_locales.py    what Windows holds for each locale, read on Windows without Excel (item 169)
capture/chart_axis.py         where a plot starts beside its axis' labels, in three regions (item 177)
capture/screen_rules.py       underlines, strikethrough and text color on screen (items 60, 62, 63)
capture/rule_table.py         src/xlformat/_rules_drawn.py, the drawn lines, from items 62 and 63
capture/courier_predict.py    item 63's predictions (capture/predictions/) and their scorer
capture/padding_predict.py    item 64's predictions for cell_font_large, and their scorer
capture/half_predict.py       item 67's predictions for column_half_points_*, and their scorer
capture/job.py                Excel for Windows: suites as capture jobs (manifest and workbooks),
                             and the suite files a job's result gives (items 65 to 72)
capture/windows_rows.py       Windows row heights fitted into src/xlformat/_rows_windows.py (item 69)
capture/screen_windows.py     window pictures on Excel for Windows as capture jobs (screen_* groups:
                             the Mac's screen suites for the faces with Windows tables), and their reader
capture/screen_table.py       the rules table on Excel for Windows: each rule by ppem, the rules side by
                             side in a row (group screen_rules_table), and its reader
capture/screen_insets.py      where a cell's text starts and ends by its font, on screen: the Mac's
                             run (in a macOS virtual machine) and the reader of both platforms
                             (group screen_insets)
capture/windows_screen_tables.py  Excel for Windows' rules and ink into src/xlformat/_screen_windows.py
                             (items 74, 78 to 80)
capture/col_widths.py         the <col width> Excel stores for a width set in dialog units (item 103)
capture/turned_rows.py        the rows Excel fits for text at 90 and -90 degrees (item 106)
capture/row_fit.py            the rows Excel fits for wrapped text, and the descent it stores (item 107)
capture/wrap_fit.py           wrapped cells' lines and the columns AutoFit gives them (items 109, 110)
capture/note_box.py           where Excel puts a note's box (item 111)
capture/border_rows.py        rows beside thick, medium and double borders and their marks (item 114)
capture/border_fonts.py       marked rows in fonts below the Normal font's, cells and row styles (item 117)
capture/row_styles.py         wrapped cells in styled rows, styled columns under them, descents (item 118)
capture/column_descents.py    rows and sheet defaults under styled columns (item 119)
capture/table_buttons.py      columns fitted under tables' header buttons (item 120)
capture/drill_widths.py       the columns Show Details widens, Windows (item 121)
capture/drill_headers.py      Show Details under ten Normal fonts, its fitted route (item 122)
capture/drill_pass.py         Show Details' header pass, Windows (item 122)
capture/drill_trigger.py      which of its two routes Show Details takes (item 123)
capture/drill_groups.py       the same across six faces at eight sizes, Windows (item 123)
capture/drill_edge.py         the same at each device unit around the edges (item 123)
capture/drill_sizes.py        the same at small and large Normal fonts (item 123)
capture/drill_values.py       the values that make Show Details fit its table (item 126)
capture/line_feed_fit.py      Windows' line break widths, from the face suites (item 129)
capture/countries.py          what a country's settings give Excel that no system states (item 169)
capture/country_fit.py        those captures gathered -> src/xlformat/_countries.py
capture/typed_width.py        columns widened for numbers typed into them (item 127)
capture/general_fit.py        columns fitted to numbers with a decimal point (item 124)
capture/pivot_labels.py       the room a pivot table's labels take (item 125)
capture/drop_down.py          columns fitted under AutoFilter and pivot table buttons (item 115)
capture/autofit_normal.py     word texts fitted under larger Normal fonts (item 116)
capture/picture_anchor.py     where Excel anchors a picture it inserts: by script, by capture job and
                             through the Mac's Insert dialog (items 112, 113)
capture/excel_watch.py        a time limit on each request to Excel, and evidence when one passes
capture/edition.py            the Excel edition and update channel, for each capture's header
capture/invalid.py            which candidate format strings Excel refuses to open (item 9)
capture/repair.py             what Excel's repair does to refused formats (item 33): `open`
                             through Launch Services, a person answers the dialog, then
                             `read` finds the workbook by name; `write` gathers the TSV
tests/captures/*.tsv[.gz]      the suites; tests/conftest.py and tests/test_captures.py load them
```

How a capture works: `uv run python -m capture <suite>` builds the workbook, writes the
script, saves the text clipboard, runs the script, restores the clipboard, parses the output and
writes `tests/captures/<suite>.tsv` (gzipped when the file would exceed about 50 KB). The script
opens the workbook from Excel's container by path, switches on `date 1904` when the suite asks,
records Excel's version, the standard font and the workbook's Normal font, then for each
capture column either copies the column to the clipboard (width-less rendering, read back with
`pbpaste`, base64-encoded in transit) or sets the Excel column width, reads it back (the
`actual_width` column) and reads `string value of every cell` in one Apple event. With a measure
sheet it autofits every measure column and reads the widths back. It closes the workbook without
saving and restores alerts on every exit path. A suite takes about a second of Excel time per
10,000 rows read, and about 0.75 s more for each column whose width the script sets (the testing
page gives the same rates).

Choices that hold:

- **Values are written as numbers, never as dates**; the package's date-to-serial conversion
  is unit-tested against Excel-confirmed pairs. **Floats are written as `repr` text** (shortest
  exact decimal), not openpyxl's `"%.16g"`, and the suite header says `numbers: repr`; for suites
  captured before 2026-10-24 the test compares against the 16-digit double Excel loaded (§2
  item 16). A `Case.formula` writes a formula instead (Excel evaluates it in IEEE arithmetic);
  a `Case.written` sets the exact text.
- **Column widths are set by the script in Excel's units** and read back, because openpyxl's
  width unit differs slightly from Excel's.
- **Width-less rows come from the clipboard, width rows from `string value`.** The clipboard
  is Excel's own width-less rendering (`*` fills emit nothing, `#` runs are 255 long); `string
  value` is `Range.Text` and reflects the column. The 2023 capture used the clipboard, and the
  new clipboard capture reproduces it exactly.
- **Width suites in two flavors** (character mode with digit-only output, Excel mode with
  everything) plus autofit measurements for glyph tables; see `ARCHITECTURE.md` §8.
- **Invalid formats are captured rows or unit tests**: strings are written with openpyxl and
  opened; a refused file is a `FormatError` (unit test), a rendered one is a row to match.
- **Color** is read through `display format` one cell at a time (section 2 item 21; bulk reads
  return `missing value`); only suites with `Suite.colors` fill the column, and seventeen color rows
  the API misreports are skipped by the test.
- **The 2023 capture stays**, gzipped, as a full-tier-only suite; the diff between captures is
  evidence about Excel builds and about the method.
- **Header metadata** per suite: Excel version and full build, edition and update channel,
  whether the display was kept awake, standard font, workbook font, locale, capture
  date, generator (the `capture.cases` function), capture method per column, tier rule. A regeneration that
  changes any expected text is a reviewed diff.

**Schema (frozen 2026-10-23).** Columns: `suite tag value_type value_repr format width
actual_width date1904 expected_text expected_color tier`; `#`-prefixed header lines carry the
metadata. Changing the schema rewrites every suite and its history, so it is a reviewed
decision, not a convenience.

`TEXT()` formulas are used only by the suites of its own (§2 item 38): its result differs from
cell display for `####`, and it has no width.

The TSV carries `actual_width` (the width Excel reports after setting it; `8.43` snaps to
`8.5`). Tiers are recomputable: `uv run python -m capture.retier <suite>|--all` reassigns the
`tier` column from `capture/tiers.py` (first row per output shape per format and width, at most
15 per group; `capture2023`, `capture2023_sample` and `capture2026` are full-tier only);
captures call the same function.
