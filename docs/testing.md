# How the output is tested

Excel's documentation of number formats is incomplete and, in places, wrong, so xlformat treats
Excel itself as the specification. Every expected output in the test suite was captured from
Excel 16 for Mac, or by a capture job from Excel for Windows, and every rule in the code cites the
captured rows that pinned it.

## Capturing from Excel

A suite is a list of cases, each a value, a format string and the column widths to read it at,
defined in `capture/cases.py`. Capturing a suite takes four steps:

1. **Build.** openpyxl writes the cases into a workbook, one row per case and one column per
   width, with the format applied as the cell's real number format.
2. **Open.** An AppleScript opens the workbook in Excel for Mac, inside Excel's sandbox
   container so that no permission dialog appears, with alerts switched off and restored on
   every exit path.
3. **Read.** Width-less text comes from copying the column to the clipboard, which is Excel's
   own rendering without a width. Text at a width comes from setting the column width and
   reading each cell's displayed text, which reflects `#` overflow, `*` fills and `General`
   digit reduction. Section colors are read from each cell's display format, and autofit
   widths from Excel's own measurement of a text.
4. **Write.** The texts are written to `tests/captures/<suite>.tsv` with a header recording the
   Excel build, the fonts, the locale, the date and the generator function.

The test suite then renders every row with xlformat and compares the text exactly. A default
`pytest` run checks every captured row in seconds. Width rows are checked twice: in Excel
mode, which must match exactly, and in character mode, which skips the rows where Excel fitted
a text by glyph width; those skipped rows are counted per suite, and a change in a count fails
until `tests/captures/glyph_slack.json` is written again (`pytest --record-glyph-slack`). The
autofit captures are fitted again on every run: on Windows the result must equal the whole pixels
the package ships per ppem, and on the Mac the advances its rule gives (each platform's advances
are themselves re-derived from `tests/captures/faces/` and `tests/captures/windows/faces/`).

Excel for Windows' captures live in `tests/captures/windows/`, made by capture jobs: manifests
in a published format ([sheetmill's capture-job format, version
1](https://github.com/sheetmill/sheetmill/blob/dda138fddfd5e341e7f3853ac60876f0c3386413/docs/capture-jobs.md)),
committed beside the captures, that list every operation done to Excel.
They run in the same default `pytest` run, rendered with `platform="windows"`.

## Getting the input right

A test against Excel is only as good as the value Excel was given. openpyxl writes floats with
16 significant digits, which for about half of all doubles names a neighboring double, and
three early rules were fitted to those neighbors before this was found. The builder now writes
the shortest exact text of each double. A check suite reads the loaded value back bit for bit
through formulas, confirming that Excel's parser is correctly rounded. Cases that must pin a
computed double are written as formulas, which Excel evaluates in IEEE arithmetic.

## Evidence over guesses

Each behavior was probed before it was coded, usually with a small suite built for one
question: how a tie at the fifteenth digit rounds, which section a value reaches when two
conditions fail, how many points a hyphen takes at 12 points. Some findings came from
measurements with many digits rather than many rows. A `General` token inside a date format
leaks Excel's intermediate seconds to nine digits, which fixed the exact order of Excel's
floating-point operations for times. The fill count of an accounting format fixed the width of
a space, which autofit cannot resolve.

The fixed-denominator fraction rule came from a larger capture of half-step values, included as
`fraction_threshold` and `fraction_random`. The first wrote each value both as text and as a
formula and pinned the rule; the second holds 30,300 random rows whose texts were predicted
before Excel was asked, and every prediction matched.

## The suites

| suite | rows | what it covers |
|---|---|---|
| `capture2023`, `capture2026`, `capture2023_sample` | 89,680, 89,680, 1,993 | 152 formats across 584 values, captured in 2023 and again in 2026; no differences |
| `numeric_core`, `numeric_core_width`, `numeric_core_width_aptos_narrow11`, `numeric_core_width_arial10` | 109,440 | number sections, conditions, grouping, scaling, at three widths, in Calibri, Aptos Narrow and Arial |
| `fraction`, `fraction_ties`, `fraction_threshold`, `fraction_random` | 33,452 | denominators, half steps, the nudge's bounds, random doubles |
| `datetime`, `date1904`, `clock_boundaries`, `clock_formulas` | 4,794 | date codes, the 1904 system, rounding at second boundaries |
| `scientific`, `rounding_15digit`, `parser_check` | 1,695 | exponents, the fifteen-digit rule, the parser |
| `width_general`, `width_general14`, `width_fill`, `text_overflow`, 108 `space_fill` suites | 25,386 | `General` reduction, fills, overflow, the space of every measured face |
| `general_points9` to `24`, `general_points_aptos_narrow11`, `general_points_arial10`, `11`, `general_literals_points`, `general_zero_sign` | 85,334 | `General` at every whole-point column width, among literals, negatives that reduce to zero |
| `column_file9` to `24`, `column_file_aptos_narrow11`, `18`, `20`, `24`, `column_file_arial9` to `24`, four `column_default_*`, `column_narrow11`, `column_narrow14`, `limits` | 59,144 | widths written into the file, columns without a width, columns below one unit, the 255-character limit |
| 16 more `column_default_*` (base widths 6, 10 and 12 at 9 to 24 points), `column_boundary11`, `16`, `24`, `long_fills` | 8,098 | a column without `<col>` under other base widths; file widths on either side of a 1/256 step; fills past 255 characters |
| `cell_font_small`, `cell_font_under_arial12`, `cell_font_under_calibri20` | 6,534, 4,752, 4,400 | cells whose padding is smaller than the Normal font's: 6 to 9 points under Calibri 11, 8 to 14 under Arial 12 and Calibri 20 |
| `tiny_cells`, `tiny_normal_calibri`, `tiny_normal_arial_narrow`, `fill_breaks` | 3,024, 84, 84, 30 | cells of 1 to 5 points, Normal fonts of 1 point, and fills with a tab, a line feed or a carriage return: a fill without a width |
| `cell_font`, `general_cell_font`, `cell_font_numeric`, `cell_font_styles`, `general_cell_font_styles`, `cell_font_arial`, `general_cell_font_arial`, `cell_font_large` | 187,786 | cells whose font differs from the Normal font, in size, style and family, up to 24 points |
| `general_exponent3`, `general_exponent_sweep`, `subnormal` | 68,838 | `General` with long exponents, and doubles below the smallest normal one |
| `general_text_narrow`, `general_sign_narrow` | 4,026 | a number through `@` or `[Red]General` in narrow columns, and negatives with less than a character beside the sign |
| `merged11`, `merged14` | 5,940 | cells merged across columns, in Calibri 11 and 14 |
| `advance_tenths11`, `advance_tenths12` | 41,481 | long runs and fills of the glyphs that autofit measures with a tenth of a point |
| `fit_large_calibri194` to `318`, `fit_large_arial195` to `317` (ten suites) | 2,160 | fit and `#` decisions of digit runs above 192 points, where Calibri's autofit stops rounding each glyph |
| `error_width` | 1,638 | error values under formats and widths |
| `column_half_points_calibri9` to `_arial24` (eight Normal fonts) | 4,180 | columns whose width comes to a half point |
| `colors`, `lone_zero`, `conditions_rounding`, `selection_fallback` | 493 | section colors and section selection |
| `letters`, `letters_upper`, `letters1904` | 6,584 | what a bare letter means in a format, and the Buddhist-year code |
| `elapsed_decimals`, `huge_values`, `empty_text`, `fraction_percent` | 3,678 | fractions of a second after any date or time code, values too large for fraction and elapsed arithmetic, the empty text, a numerator's limits |
| `hidden_zeros`, `hidden_zeros_control` | 1,700 | a sheet that hides zeros (`show_zeros=False`) and the same cases on one that shows them: exact zeros, values rounding to zero, zero sections |
| `padding`, `padding_aptos_narrow` | 602, 602 | `_x` pads of narrow and wide characters at six widths, with autofit widths beside: a pad is a space in the cell and its character under autofit |
| `blanks` and 5 `blanks_<font><size>` | 1,288, 1,288, 1,288, 1,288, 1,288, 1,288 | `?` blanks in accounting, number and fraction formats under six Normal fonts at six widths, with autofit widths beside: a space in the cell and a `0` under autofit |
| `line_feed_faces`, `carriage_return_faces`, each with `_bold`, `_italic` and `_bold_italic` | 600, 556, 556, 556, 594, 550, 550, 550 | a text with a line feed or a carriage return in every measured face at 22 sizes, for its autofit width |
| `line_breaks`, `line_breaks_aptos_narrow` | 648, 648 | carriage returns, line feeds, CR LF and tabs in text under fills of spaces and digits, at four widths, with autofit widths beside |
| `text_letters`, `text_codes`, `decimal_holes` | 1,253, 384, 600 | other languages' letters under `TEXT`, what may stand before a date code, and a `#` before a later `0` in the decimals |
| `language_tags`, `language_names`, `language_forms`, `language_cells`, `language_calendars` | 5,484, 24,849, 8,018, 760, 480 | the names every language tag shows, by `TEXT` and in cells, and the calendars and digits some ask for |
| `german_formats`, `german_autofit`, `german_text` | 10,260, 160, 2,360 | cells at eight widths, their autofit and `TEXT`, in an Excel running in Germany's region |
| `spanish_formats`, `spanish_autofit`, `spanish_text`, `mexican_formats`, `mexican_autofit`, `mexican_text` | 10,800, 130, 2,272, 10,800, 130, 2,272 | the same in Spain's and Mexico's regions, with their own tags, currency and letters |
| `text_function`, `text_function1904` | 29,986 | Excel's `TEXT` over every format of the other suites, the empty format and those Excel refuses in a file |
| `narrow_space` | 84 texts | autofit widths of the narrow no-break space beside the plain and the no-break space, in six fonts, Calibri at two sizes (item 175) |
| `measure9` to `measure16` and 102 `measure_<family>_<style><size>` | 523 texts each | autofit widths of Calibri, Aptos Narrow and Arial in four styles at nine sizes, which the Mac's rule must reproduce (on Windows the same suites must agree with the per-ppem advances) |

`tests/captures/faces/` holds the Mac faces' autofit captures (`capture/faces.py`), one
`.measure.tsv` per workbook in five groups:

- 58 check workbooks (`faces_c<size>_<family>`): every character ten times, mixed and long
  texts, at 10 and 13 points; every row must be the rule's width.
- 84 recovery workbooks (`faces_r<size>_<family>`): runs at 383, 397 and 409 points from which
  `capture/face_fit.py` recovers each face's advances.
- 189 padding workbooks (`faces_p<size>`): digit runs at 1 to 192 points (every whole size
  from 6), the padding and the italic overhang.
- 128 switch workbooks (`faces_s<size>`): five-runs at 193 to 320 points, where Excel stops
  rounding each character.
- 1 small workbook (`faces_small`): six faces at 1 to 6 points, ten glyphs each, where every face
  measures as Times New Roman below 6.

`tests/captures/windows/faces/` holds Excel for Windows' autofit captures
(`capture/faces_windows.py`): one probe workbook (`facesw_probe`) naming every Mac family, whose
job header lists the two the machine lacks, and 425 workbooks (`facesw_<family>_<size>`), one per
family of the other 25 and size from 8 to 24 points, every character five times in four styles
at the size and the half size above; `capture/face_fit_windows.py` reads every advance from them
and every width must be those advances, the padding and the autofit bonus.
`faces_windows_small` adds 75 workbooks, every family at 5, 6 and 7 points with the half sizes
above, where every family measures alike, `faces_windows_tiny` 16, four families at 1 to 4 points, and
`faces_windows_ms_sans_serif_small` 3; `faces_windows_courier` 20, Courier from 5 to 24 points;
`faces_windows_large` and `faces_windows_large_more` 103, those 25 faces at 26 to 200 points, where
the advances follow a rule whose misses `tests/test_faces_windows.py` counts (item 132);
`faces_windows_menu` 42 and `faces_windows_menu_fixed` 10, the families not captured there at 26 and
36 points, and Courier and MS Sans Serif, so that all have Excel's font sizes to 72 (item 171).
`tests/captures/windows/autofit/` holds 13 workbooks (`autofitw_<family>_<size>`, one per Normal
font, `capture/autofit_windows.py`) of texts reaching every pixel from 10 to 45 widths of the
Normal font's digit; every width must be `autofit_width` (`tests/test_autofit.py`, which also
checks the Mac's faces captures).

Eighty-nine further files are not suites of the common schema:

- `alignment.layout.tsv` (196 rows, read from Excel's PDF export): where Excel places each value.
- `viewer_rules.layout.tsv.gz` (2,958 rows): the viewer's own language tag, half days and conditions
  in eleven regions (item 174).
- `repair.layout.tsv` (248 rows): what Excel's repair does to formats it refuses.
- `row_height.layout.tsv.gz` (35,100 rows): the height Excel gives each row for its Normal font,
  its cell fonts and its wrapped lines.
- `vertical.layout.tsv` (2,340 rows, measured in window captures): where the text sits in the row;
  `vertical_split.layout.tsv` (504 rows) the same for Arial Black, Candara, Comic Sans MS, Consolas,
  Haettenschweiler and Impact (CAPTURING item 92) and Calibri below 7.5
  points.
- `angled_formats.layout.tsv` (128 rows): the rows Excel fits for padded and filled text at eight
  angles.
- `font_height.layout.tsv` (1,074 rows): the rows Excel fits for six faces at every size from 1 to
  72 points, beside Calibri; `wrapped_height.layout.tsv` (144 rows) the same wrapped;
  `font_height_more.layout.tsv` (3,938 rows) the same design for 21 more faces and a lower-case
  `arial`.
- `font_height_split.layout.tsv.gz` (42,954 rows): Arial Black, Candara, Comic Sans MS, Consolas,
  Haettenschweiler and Impact at every half size from 1 to 72 points, alone and beside Calibri at
  each whole size up to a quarter above it; `font_height_split2.layout.tsv.gz` (6,524 rows) the same
  faces beside Arial, and every face at 1 to 8.5 points beside Calibri 9 to 12;
  `wrapped_height_split.layout.tsv` (144 rows) the six wrapped, as `wrapped_height.layout.tsv`.
- `underline_height.layout.tsv` (2,814 rows): the same under each underline style.
- `accounting_height.layout.tsv` (132 rows): Times New Roman and Georgia under accounting
  underlines at every half point from 36 to 41.
- `rules.layout.tsv` (396 rows, from window captures): where underlines and strikethrough are
  drawn, and what color text takes.
- `rules_double.layout.tsv` (1,850 rows, from window captures): the same lines in five faces at
  every size from 9 to 36 points and up to 72 in steps of 4.
- `rules_courier.layout.tsv` (1,190 rows, from window captures): Courier New at every size from 6
  to 72 and every half size from 36.5 to 71.5, Times New Roman from 36 to 41 in half steps.
- `rules_zoom.layout.tsv` (400 rows, from window captures): Courier New and Calibri at screen
  sizes that are not whole, at zoom 100 and 150.
- `builtin_formats.layout.tsv` (164 rows): what each built-in number format id stands for.
- `rules_names.layout.tsv` (480 rows, from window captures): the same lines under Arial MT, Helv and
  MS Sans Serif, each beside the face Excel draws for it.
- `font_height_names.layout.tsv` (3,816 rows): those three names' rows in four styles at every
  size, beside Calibri, wrapped and under accounting underlines.
- `accounting_styles.layout.tsv` (2,412 rows): rows under accounting underlines in bold and italic.
- `palette.layout.tsv` (128 rows, from window captures): the colors drawn under a workbook palette.
- `insets.layout.tsv` (444 rows, from window captures): where a cell's text starts and ends, by
  the cell's font, under two Normal fonts at zoom 100 and 150; `insets_faces.layout.tsv` (30
  rows) the same for Times New Roman, Verdana, Georgia, Courier New and Verdana italic, and
  `insets_italics.layout.tsv` (18 rows) for Calibri, Aptos Narrow and Arial italic.
- `row_fit.layout.tsv` (1,388 rows, from saved copies): the rows Excel fits for wrapped texts on
  either side of a line break, on opening and after wrap is turned on, and the descent it
  stores per row; `row_fit_descent.layout.tsv` (965 rows), `row_fit_ranges.layout.tsv` (124
  rows) and `row_fit_faces.layout.tsv` (1,950 rows) the descents of ten faces by size and style,
  `row_fit_accounting.layout.tsv` (224 rows) under each underline style (item 107).
- `wrap_fit.layout.tsv` (228 rows) and `wrap_lines.layout.tsv` (194 rows): wrapped cells at set
  widths, their rows and the columns AutoFit gives them (item 109); `wrap_held.layout.tsv` (480
  rows) the same in italic fonts, cases held out from those the italic rule was found on, and
  `wrap_capped.layout.tsv` (294 rows) for rows past 409.5 points (item 110);
  `wrap_breaks.layout.tsv` (384 rows) for tabs, carriage returns and line breaks (item 131);
  `wrap_buttons.layout.tsv` (174 rows), `wrap_numbers.layout.tsv` (170 rows) and
  `wrap_bare_buttons.layout.tsv` (164 rows) for filter buttons, numbers and dates (item 133).
- `note_box.layout.tsv` (300 rows) and `note_box_more.layout.tsv` (78 rows): where Excel puts the
  box of each note it adds, on sheets of many sizes, hidden columns and rows, merges and sheet
  defaults (item 111).
- `shape_fit.layout.tsv` (1,380 rows, from saved copies): the size Excel gives a text box that
  fits its text, in eight faces and three styles at 6 to 72 points, with and without kerning,
  wrapped at a line's width and in one to ten lines (item 145).
- `shape_kern.layout.tsv.gz` (65,552 rows, from saved copies): text boxes fitted to every pair of
  letters and punctuation in Calibri, Aptos, Arial and Times New Roman, regular and bold, at 100
  points with and without `kern="1200"` (item 146).
- `shape_lines.layout.tsv` (646 rows, from window pictures): where Excel for Mac draws two lines
  of a text box below its top, in eight faces at 6 to 72 points and the other 19 faces of the
  Mac's tables at 8 to 20, at zoom 400 or 200 and at zoom 100, ten lines in six faces and at
  eighths of a point below the grid, and ten italic and bold italic lines in eight faces (items
  147, 148 and 154 to 157).
- `default_theme.layout.tsv` (from a saved copy): the theme fonts of a workbook Excel for Mac
  makes (item 155).
- `shape_fit_rest.layout.tsv` (456 rows, from saved copies): one and ten lines of a text box
  fitted to its text in those 19 faces at 6 to 72 points (item 148).
- `shape_fit_italic.layout.tsv` (384 rows, from saved copies): one and ten lines fitted in the
  eight faces of `shape_fit`, italic and bold italic, at 6 to 72 points (item 157).
- `shape_frame.layout.tsv` (26 rows, from window pictures): where Excel for Mac draws a row's
  gridline, its fill, a rectangle at its top and ten lines of a text box, each row under a sheet
  gridline, and four boxes with paragraph or line spacing or mixed sizes (item 159).
- `shape_kern_more.layout.tsv.gz` (98,328 rows, from saved copies): `shape_kern`'s pairs in Aptos
  Narrow and Arial Narrow, regular and bold, and in its four faces in italic and bold italic
  (item 158).
- `shape_kern_chart.layout.tsv.gz` (201,280 rows, from saved copies): the pairs with a digit or
  one of `+%$/` in the faces and styles of `shape_kern` and `shape_kern_more`, and every pair in
  Cambria, Tahoma, Verdana, Georgia and Courier New, regular and bold (item 161).
- `face_metrics.layout.tsv` (88 rows, from the font files Excel for Mac draws with): each file's
  units per em and its `hhea`, typographic and Windows ascent and descent, in the 27 families of
  the drawing tables and their styles, from which the drawings' ascent, descent and line gap are
  written (item 160).
- `chart_general.layout.tsv` (3,000 rows, from a PDF export): each label of 150 fixed value axes
  under General, in a column chart and a bar chart, the axis' format its own and linked to the
  source (items 162 and 163); `chart_factors.layout.tsv` (280 rows) the labels of 32 charts under
  every combination of the properties that might change them (item 163).
- `chart_axis.layout.tsv` (3 rows): where a chart's plot starts beside its value axis' times, in three
  regions (item 177).
- `chart_level.layout.tsv` (768 rows, from a PDF export): per chart, whether its category labels
  stayed level and its plot's inside width, text and date axes in eight faces and six sizes (item
  164).
- `picture_anchor.layout.tsv` (318 rows, from saved copies): where Excel anchors each picture it
  inserts at a cell, on sheets of many sizes, hidden columns and rows, sheet defaults and at the
  sheet's last rows and columns (item 112); `picture_offsets.layout.tsv` (246 rows) the same
  sheets with pictures at offsets inside cells, `picture_hidden.layout.tsv` (38 rows) edges just
  after hidden lines' starts, and `picture_dialog.layout.tsv` (22 rows) pictures the Insert dialog
  inserts at their own size (item 113).
- `border_rows.layout.tsv` (1,782 rows, from saved copies): the rows Excel fits beside thick,
  medium and double borders, and the marks it stores (item 114).
- `border_fonts.layout.tsv` (1,116 rows, from saved copies): marked rows whose fonts fit lower
  than the Normal font's row, cells and whole rows with a style of their own (item 117).
- `row_styles.layout.tsv` (624 rows, from saved copies): rows with a style of their own holding
  wrapped cells or nothing, and under styled columns, with their stored descents (item 118).
- `column_descents.layout.tsv` (864 rows, from saved copies): rows and sheet defaults under
  columns with a style of their own (item 119).
- `drill_trigger.layout.tsv.gz` (771 rows), `drill_edge.layout.tsv.gz` (2,403 rows) and
  `drill_sizes.layout.tsv.gz` (1,206 rows), from saved copies: the sheets Show Details makes,
  fitted whole or widened for their headers (item 123).
- `drill_values.layout.tsv.gz` (1,800 rows) and `drill_values_more.layout.tsv.gz` (1,564 rows),
  from saved copies: the same sheets, fitted whole for their values (item 126).
- `drill_lines.layout.tsv.gz` (875 rows) and `drill_breaks.layout.tsv.gz` (1,260 rows), from
  saved copies: the same for texts and headers with line breaks (item 129).
- `typed_width.layout.tsv` (1,368 rows), `typed_decimals.layout.tsv` (1,288 rows),
  `typed_repeats.layout.tsv` (228 rows) and `typed_formats.layout.tsv` (276 rows), from saved
  copies: columns widened for numbers typed into them (item 127).
- `typed_german.layout.tsv` (288 rows) and `drill_german.layout.tsv.gz` (852 rows): the same two
  under German settings (items 126 and 127).
- `countries.layout.tsv.gz`: what macOS holds and Excel shows in each locale (item 169).
- `general_fit.layout.tsv` (540 rows, from saved copies): columns fitted to numbers under
  `General`, other formats and as text (item 124).
- `pivot_labels.layout.tsv` (672 rows), `pivot_labels_more.layout.tsv` (672 rows),
  `pivot_label_sizes.layout.tsv` (288 rows), `pivot_label_buttons.layout.tsv` (372 rows) and
  `pivot_label_large.layout.tsv` (378 rows), from saved copies: columns fitted to pivot
  tables' labels (item 125).
- `table_buttons.layout.tsv` (28 rows, from saved copies): columns fitted under tables' header
  buttons, beside an AutoFilter and a plain control (item 120).
- `autofit_normal.layout.tsv` (140 rows, from saved copies): word texts fitted under larger
  Normal fonts (item 116).
- `drop_down.layout.tsv` (156 rows, from saved copies): columns fitted under AutoFilter and pivot
  table buttons (item 115).
- `col_widths.layout.tsv` (180 rows): the `<col width>` Excel stores for a width set in Column
  Width dialog units, under six Normal fonts.

Six suites are on Windows alone, for text under 8 points, which it measures by widths of its own:
`small_cells` (28,224 rows: seven faces at 5 to 7.5 points), `small_normal_calibri6`,
`small_normal_arial7` and `small_normal_verdana5` (1,092 each: Normal fonts that small) and
`column_file_calibri7` and `column_file_arial6` (2,622 each: file widths under them).

Excel for Windows' layout files in `tests/captures/windows/` are the same kinds of record, each
beside the capture job it came from: `builtin_formats.layout.tsv`, `row_height.layout.tsv.gz`,
`row_height_wide.layout.tsv.gz` (4,840 rows: five faces' heights and descents at 6 to 72
points), `row_height_ppem.layout.tsv.gz` (5,560 rows: the same faces at every other ppem from
1 to 96), `row_height_more.layout.tsv.gz` (42,809 rows: 22 more faces in four styles and a
lower-case `arial` at every ppem), `row_height_names.layout.tsv.gz` (1,924 rows: Helv, item 141) and `turned_rows.layout.tsv` (rows of text at 90 degrees, item
106) from cell reads; and from window captures `screen_pilot_rules.layout.tsv`,
`screen_pilot_vertical.layout.tsv`, `screen_vertical.layout.tsv` and `screen_wrapped.layout.tsv`
(text placement), `screen_rules.layout.tsv`, `screen_rules_zoom.layout.tsv`,
`screen_rules_fresh.layout.tsv`, `screen_rules_table.layout.tsv`,
`screen_rules_table_arial.layout.tsv` and `screen_rules_table_high.layout.tsv` (underlines and
strikethrough), `screen_insets.layout.tsv` (text insets), and `screen_insets_more.layout.tsv` and
`screen_rules_more.layout.tsv` (the same for four more faces, CAPTURING item 99),
`screen_insets_rest.layout.tsv` (the insets of 18 more, item 100),
`screen_rules_more_ends.layout.tsv` (the four faces' lines at small and large ppems, item 101),
`screen_insets_last.layout.tsv` (the insets of Courier and MS Sans Serif, item 102) and
`screen_rules_styles.layout.tsv` (lines in bold and italic, item 104),
`screen_rules_last.layout.tsv` and `screen_rules_rest.layout.tsv` (lines in Georgia and Courier New,
item 137),
`screen_vertical_more.layout.tsv` (text placement in nine more faces, item 138),
`screen_insets_italics.layout.tsv` (italic text's insets, item 136),
`screen_insets_drawn.layout.tsv` (Courier's and MS Sans Serif's in bold and italic, item 140),
`screen_insets_small.layout.tsv` (insets under 9 points, item 144) and `palette.layout.tsv` (section
colors, item 134); `angled_formats.layout.tsv`, `alignment_pdf.layout.tsv` and
`refused_formats.layout.tsv` (angled rows, alignment in a PDF and the formats Excel refuses, item
134), `chart_general.layout.tsv` and `chart_factors.layout.tsv` (charts' value axes under
General, in a PDF, items 162 and 163), `chart_level.layout.tsv` (whether category labels stay
level, item 164) and `underline_height.layout.tsv` (rows under each underline, item 135); and from
saved copies
`col_widths.layout.tsv` (the widths Excel stores, item 103) and `row_fit.layout.tsv` and
`row_fit_faces.layout.tsv` and `row_fit_accounting.layout.tsv` (fitted rows and their stored
descents, item 107); and from cell reads `wrap_fit.layout.tsv` and `wrap_lines.layout.tsv`
(wrapped cells and their AutoFit, item 109), `wrap_held.layout.tsv` and `wrap_capped.layout.tsv`
(item 110), `wrap_breaks.layout.tsv` (tabs and line breaks, item 131), `wrap_buttons.layout.tsv`,
`wrap_numbers.layout.tsv` and `wrap_bare_buttons.layout.tsv` (filter buttons and numbers, item 133),
`wrap_small.layout.tsv` (cells under 8 points, item 144) and, on Windows, `wrap_large.layout.tsv`
(26 to 72 points, item 170), and from saved copies `note_box.layout.tsv` and `note_box_more.layout.tsv` (item 111),
`shape_fit.layout.tsv` (text boxes as written, which Excel does not fit on opening, item 145),
`shape_lines.layout.tsv`, `shape_lines_rest.layout.tsv`, `shape_lines_ppem.layout.tsv` and
`shape_lines_sizes.layout.tsv`, `shape_lines_multi.layout.tsv` and `shape_lines_offsets.layout.tsv`
(window pictures of a text box's lines, items 149, 151 to 154 and 156),
`shape_fitted.layout.tsv`, `shape_fit_rest.layout.tsv` and `shape_kern.layout.tsv.gz` (text boxes
fitted by the job, item 150), `shape_fit_italic.layout.tsv`, `shape_kern_more.layout.tsv.gz` and
`shape_lines_italic.layout.tsv` (italic lines and further pairs, items 157 and 158),
`shape_kern_chart.layout.tsv.gz` (pairs of numbers and five more faces, item 161),
`shape_lines_frame.layout.tsv` (shapes under a sheet gridline, item 159)
and `picture_anchor.layout.tsv` (item 112), `picture_offsets.layout.tsv` and
`picture_hidden.layout.tsv` (pictures at offsets, item 113) and `picture_dialog.layout.tsv` (inserted
through the Insert dialog, item 139), and `border_rows.layout.tsv` (rows
beside borders, item 114), `border_fonts.layout.tsv` (marked rows in small fonts, item 117), `row_styles.layout.tsv` (rows
with styles of their own, item 118), `column_descents.layout.tsv` (rows under styled columns, item
119), `table_buttons.layout.tsv` (tables' header buttons, item 120), `drill_widths.layout.tsv`
(the columns Show Details widens, item 121), `drill_trigger.layout.tsv.gz`,
`drill_groups.layout.tsv.gz`, `drill_edge.layout.tsv.gz` and `drill_sizes.layout.tsv.gz` (how it
chooses its route, item 123), `drill_values.layout.tsv.gz` and
`drill_values_more.layout.tsv.gz` (the values that decide it, item 126),
`drill_lines.layout.tsv.gz` and `drill_breaks.layout.tsv.gz` (with line breaks, item 129),
`typed_width.layout.tsv`, `typed_decimals.layout.tsv`, `typed_repeats.layout.tsv` and
`typed_formats.layout.tsv` (numbers typed, item 127), `general_fit.layout.tsv` (numbers, item 124),
`pivot_labels.layout.tsv`, `pivot_labels_more.layout.tsv`, `pivot_label_sizes.layout.tsv`,
`pivot_label_buttons.layout.tsv` and `pivot_label_large.layout.tsv` (pivot labels, item 125), `drill_headers.layout.tsv` and `drill_pass.layout.tsv`
(its two routes under ten Normal fonts, item 122),
`drop_down.layout.tsv` (columns under drop-down buttons, item 115), and
`autofit_normal.layout.tsv` (word texts fitted, item 116).

`regional_settings.layout.tsv.gz`, on both platforms, holds the built-in ids, stored formats and `TEXT` under
each regional setting alone and under German ones, and on Windows under all 64 pairs of currency
patterns (item 168, `tests/test_regional.py`); `refused_codes.layout.tsv`, on Windows, holds which of the
codes `TEXT` refuses Excel also refuses in a file (item 167). On both platforms
`viewer_rules.layout.tsv.gz` holds the viewer's own language tag, half days and conditions in eleven
regions (item 174, `tests/test_viewer_rules.py`), and `countries.layout.tsv.gz` a fresh Excel's texts in each country, beside what the system held, and
`windows/windows_locales.json.gz` what Windows itself holds for each locale (item 169,
`tests/test_system.py`): from them `RegionalSettings.from_system` is tested on any machine. On Windows alone
`system_blanks.layout.tsv.gz` holds what Excel shows, and `TEXT` reads, where the settings hold a
no-break space (item 176, `tests/test_system.py`).
`typed_german.layout.tsv` and `drill_german.layout.tsv.gz` are the German typing and Show Details.

`tests/captures/sheetpeek/` holds sheetmosaic's public row captures, made when it was named
sheetpeek, copied byte for byte from the commits its `sources.json` names (checked by SHA-256),
which `autofit_height` is tested against (`tests/test_autofit_height.py`, item 105).
`tests/captures/sheetmosaic/` holds a later one the same way: `wrap_past_ascii`, 642 wrapped rows a
platform with lines of characters outside ASCII (item 165).

In all, the Mac's 394 suite files (285 with rows, the others autofit measurements) hold 981,846
rows, and Excel for Windows' 398 suite files in `tests/captures/windows/` (289 with rows) hold
927,207 rows, the layout files of both apart. Every row passes, but for the
known deviations QUIRKS.md lists, whose rows each test counts. On each platform seventeen color readings are skipped because Excel's scripting interface reports
automatic black for them; where the sheet was checked by eye, it shows the section color, as the
package does. Two cases have not been seen on screen: text under `[Red]General` and text under a
lone `[Red]`, which the package colors by the rule the screen shows for `[Blue]General`.
Width-less rows of a Buddhist-year code are compared with the plain year, which is what Excel's
clipboard gives where the sheet shows the Buddhist year.

The full record of every probe, including the hypotheses that turned out wrong, is
[CAPTURING.md](https://github.com/sheetmill/xlformat/blob/main/CAPTURING.md) in the repository. The
rules themselves are summarized in
[ARCHITECTURE.md](https://github.com/sheetmill/xlformat/blob/main/ARCHITECTURE.md).

## Regenerating

Regenerating a suite needs Excel for Mac and permission for the terminal to control it:

```bash
uv run python -m capture numeric_core
```

A suite takes about a second of Excel for Mac's time per 10,000 rows, and about 0.75 s more for
each column whose width the script sets. The scripts never touch a workbook they
did not create.
