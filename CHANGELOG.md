# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [0.19.0] - 2026-12-26

### Added
- `RegionalSettings` takes a `region` first, a BCP 47 tag (`en_US`, as macOS writes it, is taken as
  `en-US`), and `RegionalSettings.resolve(platform)` gives the settings with every field filled in.
  `en-US`, `de-DE`, `es-ES` and `es-MX` have presets, each platform's own; another raises `ValueError`
  naming those there are. In ten locales `resolve("windows")` gives the half days Excel itself uses,
  whatever is stated (CAPTURING item 174). `[$-F400]` on the Mac shows the half days of the region's
  own language tag, `p. m.` in Mexico; in English regions, and where the tag has `AM` and `PM`, the
  settings' (CAPTURING item 169).
- `RegionalSettings.from_system(**overrides)` gives this computer's own settings as its Excel takes
  them, on Windows and on a Mac, with every field stated, in a region with or without a preset
  (CAPTURING item 169). A field stated is not read from the system. It raises `LookupError` elsewhere,
  for a country whose format letters are not captured and for the Macs of some locales (Japan's,
  Taiwan's and Vietnam's among them, and Chinese beside another region), and `ValueError` for a system
  date pattern that has no Excel code; each error names what to state. A known deviation in
  `QUIRKS.md`: "The system date's and time's names in a few regions".
- `RegionalSettings` takes a region without a preset when every other field is stated.
- Every field of `RegionalSettings` may differ from its region and is honored (CAPTURING item 168):
  separators, the short and long date and the time, `AM/PM`, names and currency. Raised before for
  every field but `short_date`. New fields: `list_separator`, `short_month_names`, `short_day_names`,
  `first_day_of_week`, `two_digit_year_max`, `general_name`, `format_letters` (a `FormatLetters`, a
  new class whose unstated parts are the region's), `currency_pattern` and
  `negative_currency_pattern`, whose values are all of Windows' patterns. `list_separator`,
  `first_day_of_week` and `two_digit_year_max` change no format: they are held for the packages that
  read them.
- `builtin_format(..., regional_settings=)` gives the region's own form of the ids 15 to 17, 20 to 22,
  the currency and accounting ids and 37 to 40 (and their twins above 31), beside the short date's. A
  code the file states is passed as it is: its currency and layout win. The ids 18 and 19 pad the hour
  where the settings' `time` has 12 hours and pads it, a text after the short date's last code is
  dropped, and every `:` of a time format shows the separator of the settings' `time`, unless the
  short date has the same one (CAPTURING item 169).
- `typed_width` and `show_details_widths` take `regional_settings=` and measure the texts the viewer's
  settings show.
- `text_function` reads its format by the settings' letters and separators, as `TEXT` does: under
  German ones `TT.MM.JJJJ`, `#.##0,00` and `Standard`, while `yyyy` is four letters. Its `AM/PM`
  marker is the settings' half days too, in either case (`h:mm a.m./p.m.`), and `A/P` is one only
  where they are `AM` and `PM` (CAPTURING item 174). On Windows a narrow no-break space stands for the
  thousands separator where that is a blank, as in French and Czech (CAPTURING item 176). A known
  deviation in `QUIRKS.md`: "Letters that are no code in TEXT, in a few regions".
- `wrap_lines` and `autofit_height` answer on Windows for wrapped text, and text turned to 90 degrees,
  from 24.5 to 72 points, where they raised `LookupError` (CAPTURING items 170 and 171): as Excel does
  at its own font sizes, 26, 28, 36, 48 and 72, in Arial and Times New Roman at 30, 40 and 60 too, and
  at every size in seven families, else by an estimate, a known deviation in `QUIRKS.md`:
  "Text past 24 points on Windows, between Excel's font sizes". Courier and MS Sans Serif raise still
  at the other sizes.

### Changed
- On Windows `text_width`, `autofit_width` and what is measured by them take Excel's captured widths
  at 26, 28, 36, 48 and 72 points (and at 30, 40 and 60 in Arial, Times New Roman and Aptos Narrow),
  where some glyphs were a pixel or more off, in Arial and Times New Roman most often (CAPTURING item
  171).
- `measured_fonts` lists for Windows the sizes past 24 points whose widths are Excel's: those five,
  with 30, 40 and 60 in Arial and Times New Roman, or every size to 72 in Aptos Narrow, Arial Black,
  Calibri, Candara, Consolas, Lucida Console and Tahoma. A size over 24 that is not listed is measured
  by an estimate.
- A language tag shows its language's month and day names and `AM/PM`, in every region: `[$-407]mmmm`
  is `März` and `[$-411]dddd` `木曜日`, each platform's own names, where they were English (CAPTURING
  item 166: 753 tags). The viewer's own language's tag does so too, where the region's short names
  have no point: `[$-40C]mmm` is `févr.` in France, `mmm` `févr` (CAPTURING item 174). Another
  calendar or other digits a tag asks for are still not shown, a known deviation in `QUIRKS.md`:
  "Other calendars and digits a language tag asks for". Two more there: "Tags Excel misreads" and
  "A point before AM/PM alone".
- Formats Excel refuses raise `FormatError`, and `text_function` gives `#VALUE!` for them (CAPTURING
  item 167): a point or a slash before a section's first date or time code (`.mm`, `TT.MM.JJJJ`), a
  percent sign beside one, a digit after a leading colon (`:0`), and a slash with neither a fraction
  nor a date.
- `RegionalSettings`' fields other than `region` are keyword-only, and one the caller doesn't state
  reads `None` instead of the Mac's en-US value: read it from `resolve(platform)`, or from
  `RegionalSettings.EN_US_MAC` and `RegionalSettings.EN_US_WINDOWS`, which state every field as
  before. Equality compares the stated fields, so `RegionalSettings()` no longer equals
  `RegionalSettings.EN_US_MAC`: resolve settings before comparing them or keeping results by them.
- Give xlrecalc 0.17.0 to 0.20.0 no bare `RegionalSettings()`: they read `short_date` from the object
  itself when they group a pivot table's dates. With xlformat 0.18.0 that was the Mac's short date,
  and some date groups for Excel for Windows silently had wrong texts; from this release on it is
  `None`, and they raise `TypeError`. A preset such as `RegionalSettings.EN_US_WINDOWS`, or
  `RegionalSettings().resolve(platform)`, avoids both.
- `regional_settings=` raises `TypeError` for anything but a `RegionalSettings`; the format functions
  ignored it, and `builtin_format` raised `AttributeError`.
- `wrap_lines` and `autofit_height` take a line's width from a running sum, and measure it exactly
  only near the column's width. The lines and their widths are unchanged by that.

### Fixed
- `text_function` reads a condition's bound as `TEXT` does, by the number it starts with: `[>1,234]`
  is `>1` and `[>1234x]` `>1234`, which gave `#VALUE!` (CAPTURING item 174).
- The narrow no-break space (U+202F), which some half days hold, was measured as a digit. In Calibri
  it is as wide as the no-break space, and in other fonts a fifth of an em (CAPTURING item 175). With
  `layout="drawing"` `text_width` and `glyph_widths` give it a fifth of an em, except in Calibri on
  Windows, where it has the no-break space's width: captured in Calibri on the Mac, assumed elsewhere
  (CAPTURING item 177).
- `aaa` and `aaaa` show the weekday, as `ddd` and `dddd` do, where they showed the letters; `mm` after
  `s` is the minute (`s mm`), where it was the month; a `#` or `?` in the decimals whose digit and
  every later one are zeros is blank before a later `0` too (`0.##0` shows `0.10` for 0.1, not
  `0.100`); characters between two decimal points are kept (`0.J.K` shows `4.J.K` for 4, not `4.K`); a
  grouped mantissa counts at least four integer digits (`0,00E+00` shows `001E+04` for 12345, not
  `012E+03`) (CAPTURING item 167).
- A `/` in a date format shows the separator of the `short_date` that `regional_settings` states, and
  the ids 15 to 17 follow it (CAPTURING item 168): with `d.m.yyyy`, `d/m` shows `5.3` and the id 15 is
  `d.mmm.yy`, where they gave `5/3` and `d-mmm-yy`.
- `RegionalSettings()` was the Mac's en-US settings whatever the platform, so Excel for Windows'
  output took the Mac's short date: `builtin_format(14, regional_settings=RegionalSettings())` gave
  `m/d/yy`. It gives `m/d/yyyy` now, and `m/d/yy` with `platform="mac"`: a field the caller doesn't
  state is the one of the call's platform.
- `wrap_lines` and `autofit_height` on the Mac measure a wrapped line in whole points for every
  character, as Excel fits its rows (CAPTURING item 165). A text with a character outside ASCII, a tab
  or a carriage return was summed unrounded, as `autofit_width` rightly does, and could take a line
  too many or too few: 178 of 470 captured rows outside ASCII, and 7 of 384 with tabs and carriage
  returns. `autofit_width` and `wrap_lines(..., autofit=True)` are unchanged, and so is Windows. What
  is left of the old known deviation is in `QUIRKS.md`:
  "AutoFit of a wrapped text holding a tab or a carriage return on the Mac".

## [0.18.0] - 2026-12-21

### Added
- `vertical_metrics(..., layout="drawing")` gives each face's `layout_ascent`, `layout_descent` and
  `layout_line_gap`, in points at the font's size: the room Excel lays out above and below a line's
  baseline in drawings, and the rest of the line pitch, which lies above each line. They are the
  font file's typographic numbers where it asks for them (Aptos, Aptos Narrow), else its Windows
  ascent and descent, with the `hhea` line height's excess as the gap; Helvetica on the Mac, macOS's
  own face, takes its `hhea` numbers (CAPTURING item 160, every face of the drawing tables on both
  platforms): the three add up to each face's captured line pitch within 0.0002 of an em. Most faces
  have no gap; Arial has 67 units of 2,048, and Times New Roman 87 on Windows, whose file differs,
  and none on the Mac. Cell layouts give `None`.
- A chart's value axis writes General as a cell nine characters wide does, on both platforms:
  `format_value(value, "General", width=9)` gives every label of the captured axes, vertical and
  horizontal, with the axis' own format or one linked to its source (as Insert > Chart writes it),
  with an automatic or a fixed scale (items 162 and 163; documented on the width page).

### Changed
- Kerning in drawings (`text_width(..., layout="drawing", kerning=...)` and `glyph_widths`) covers
  digits and `+%$/` in every kerned face, and Cambria, Tahoma, Verdana, Georgia and Courier New,
  regular and bold (CAPTURING item 161: 201,280 text boxes on each platform). Before, a pair with a
  digit or one of `+%$/` was measured unkerned in the faces kerned already; now such pairs kern as
  Excel kerns them, which is little: `11` in Arial, Arial Narrow and Times New Roman (Arial 152
  units of 2,048, so `1,111` in Arial 12 kerned measures 1.78 points narrower than before), a 7 or 4
  before a point or comma and a 7 after one in Tahoma, a hyphen before 1 or 7 in Aptos and Aptos
  Narrow. Georgia, Courier New, and Tahoma and Verdana in bold kern no pair. The five added faces,
  regular and bold, raised `LookupError` where kerning applied and no longer do; their italic styles
  still do.

### Fixed
- `CONTRIBUTING.md` and the help of pytest's `--tier` option pointed at test timings that
  `ARCHITECTURE.md` no longer gives; they no longer do.

## [0.17.1] - 2026-12-16

### Changed
- Measuring text is faster when the same fonts are measured again and again, as a layout or a
  column of cells does: each font is resolved once, and `text_width` (and Excel mode's measure in
  `format_value` and `format_cell`) keeps each font's table of widths after its first use.
  Every width, rendering and error is the same as before.
- The test suite rebuilds its Windows capture jobs faster (the job for the autofit suites most),
  and the capture tooling reads its window pictures faster; the captures are unchanged.

## [0.17.0] - 2026-12-15

### Added
- `text_width(..., layout="drawing", kerning=None)` and `glyph_widths(..., layout="drawing",
  kerning=None)`: the width of text as Excel lays it out in a shape or text box, each
  glyph's advance unrounded at the size given, by which a wrapped shape breaks its lines to a
  tenth of a point (CAPTURING item 145: text boxes fitted in eight faces, three styles and eleven
  sizes). `kerning` is the run's `kern` attribute in points: from that size up Excel kerns pairs
  of letters and punctuation, measured in Calibri, Aptos, Arial and Times New Roman in four
  styles and in Aptos Narrow and Arial Narrow, regular and bold (items 146 and 158: 81,900
  pairs; on Windows items 150 and 158, which kern no pair with a hyphen in Calibri nor one ending
  in a semicolon in Arial, Arial Narrow and Times New Roman); in any other face or style the
  kerning raises `LookupError` where it applies, as MS Sans Serif does on Windows.
- `vertical_metrics(..., layout="drawing", zoom=100)`: the layout of a shape's or text box's
  lines in every face of the platform's tables at any size, as `VerticalMetrics.layout_line_pitch`
  (a fitted box's line height over 1.0097, the factor a fitted box is stored larger than its
  text: CAPTURING items 145, 148, 150 and 154) and `layout_baseline_from_top` (the first baseline
  below the box's top inset edge at zoom 400 and 200, items 147 to 151), both `None` for cells;
  `line_height` and `font_height` are what a line adds to a fitted box. The screen fields
  `baseline_from_top`, `baseline_from_bottom` and `line_pitch` are `None` for a drawing: Excel
  places each line on the screen's grid by itself.
  For a drawing `zoom` changes nothing (where its lines fall on the screen is
  `drawing_baselines`' alone); for cells a `zoom` other than 100 raises `LookupError`. Bold,
  italic and bold italic place as regular (item 157: italic lines fitted and pictured in eight
  faces on both platforms).
- `drawing_baselines(font, lines, *, platform=None, zoom=100, top=0.0)`: where Excel draws the
  baselines of a text box's lines at zoom 100, in sheet points. The box's top inset edge goes to
  the nearest device pixel, a half down, then each baseline to the grid line nearest the
  face's zoom-100 first baseline plus the line's pitches, the grid a whole point on the Mac and a
  pixel on Windows (CAPTURING items 156 and 159), measured from the row's top: the first pixel
  row of the gridline above it, where a shape anchored there is drawn (item 159: 90 of 90
  baselines on the Mac, 89 of 90 on Windows). It places 1,902 of the 1,910 baselines
  captured on the Mac and 13,808 of 14,114 on Windows (items 147 to 149 and 151 to 157), every
  baseline of item 156 on the Mac and 712 of its 720 on Windows, and italic, not used in the
  fit, 628 of 630 and 636 of 640; 235 of the misses are Comic Sans MS. The misses are the known
  deviation "Placement: lines in text boxes at zoom 100" of `QUIRKS.md`.

### Changed
- `VerticalMetrics.baseline_from_top`, `baseline_from_bottom` and `line_pitch` are annotated
  `float | None`: they are `None` only for `vertical_metrics(..., layout="drawing")`, and a cell's
  values are unchanged. A type checker asks a caller that uses them as numbers to narrow them.
- `QUIRKS.md` (the Quirks page): each known deviation has its own heading, and the tests that
  allow one name it by that heading. `rule_metrics`' captured rows that its rule misses are known
  deviations, no longer described as limits of the rule:
  "`rule_metrics`: doubles at whole screen sizes not captured" (70 of 369 rows) and
  "`rule_metrics`: screen sizes that are not whole" (23 of 400 rows).

## [0.16.0] - 2026-12-11

### Added
- `row_metrics(..., thick_top=False, thick_bottom=False)` and `autofit_height(...,
  thick_top=False, thick_bottom=False)`: a row Excel marks `thickTop` or `thickBot` (beside a
  thick, double or medium border) fits one device unit taller per mark, a point on the Mac and a
  pixel on Windows (CAPTURING item 114: 1,773 rows a platform under three Normal fonts, borders
  set by Excel, fitted with AutoFit Row Height or fitted on opening). The docstrings say which
  borders Excel marks rows for. A whole row with a style of its own counts the style's font in the
  Normal font's place, marks included, on both platforms (CAPTURING item 117: 1,110 rows a
  platform, cells and row styles in fonts below the Normal font's).
- `autofit_height(..., row_font=None)` and `row_metrics(..., row_font=None)`: the font of a row's
  own style, which takes the Normal font's place in the row's height (its cells without a record
  take it), so a styled row can fit lower than the default row; column widths and wrapping stay
  in the Normal font (CAPTURING items 117 and 118: wrapped cells in styled rows and styled columns
  under them, 612 rows a platform).
- The row and width documentation says which fonts a row counts for cells without a record (the
  row's style, else the column's, else the Normal font; the sheet's default row counts every
  styled column) and that a table's header fits bold with its button (CAPTURING items 119 to 123,
  both platforms, Show Details' columns among them).
- `row_metrics(..., thick_bottom=True).file_descent` is 0.05 higher: Excel stores a `thickBot`
  mark's device unit in the row's `x14ac:dyDescent` too; `thickTop` adds none (CAPTURING item 118).
- On Windows `row_metrics` answers fonts with an accounting underline, where it raised
  `LookupError`, in the faces `rule_metrics` measures there, and fills `accounting_height`: three
  of the line's thicknesses a line of text, Courier New's a little more (CAPTURING item 135: 1,258
  rows).
- On Windows `rule_metrics` answers Georgia and Courier New in their regular style, at every size
  and whole zoom: underlines, double and accounting underlines and strikethrough (CAPTURING item
  137).
- `autofit_width(..., drop_down=False)`: a cell drawing a drop-down button (an AutoFilter header, a
  pivot table's `Row Labels` or `Column Labels`) fits its text plus the button, 16 pixels on
  Windows and 15 points on the Mac (CAPTURING item 115: AutoFilter headers and pivot tables under
  four Normal fonts on both platforms).
- `show_details_widths(headers, normal_font=None, *, default_points, values=None, platform=None)`
  and `ShowDetailsWidths`: whether the headers and values of the table Excel's Show Details makes
  have it fit the whole table or widen single columns, and each column's width (CAPTURING items
  123, 126 and 129: 6,078 tables on both platforms). Texts and headers may hold line breaks.
- `typed_width(value, number_format="General", font=None, *, column_points, normal_font=None,
  platform=None)`: the width in points a column takes when a number is typed into it, or `None`
  when it stays (CAPTURING item 127: 3,160 entries a platform, typed with real keystrokes).
- `pivot_label_width(text, font=None, *, level=0, subtotal=False, normal_font=None,
  platform=None)`: the column Excel fits to a pivot table's label, its room for the expand button
  and the level included (CAPTURING item 125: 2,382 columns a platform, every measured face from 8
  to 24 points). On the Mac a Normal font under 8 points, and Candara or Consolas from 14 points at
  a size not captured, raise `LookupError`.
- `autofit_width(..., general_number=False)`: a number under the plain `General` format, whose
  digits and decimal point Excel counts as the widest digit (CAPTURING item 124: 350 columns a
  platform).
- `autofit_width(..., wrap_at=None)`: for a cell with Wrap Text on, its column's current width, at
  which Excel wraps the text before it fits the widest line (CAPTURING items 109, 110,
  131 and 133).

### Fixed
- A number near its column's edge could show as `#` where Excel shows the number, and the other way
  around; a `*` fill could be a character too short or too long, and `General` could drop a digit
  Excel keeps. It happened in a cell whose font has a smaller padding than the workbook's Normal
  font: on the Mac a cell of 8 points or less in a Calibri 11 workbook, on Windows a cell of
  ordinary size under a Normal font whose digit is 9 pixels or wider (a Calibri 11 cell in an Arial
  12, Calibri 14 or Verdana 11 workbook). Excel pads a cell by its own font, and now `format_value`,
  `format_cell` and `NumberFormat.format` do too (CAPTURING item 142: 15,686 rows a platform).
- On Windows text under 8 points showed wrongly near a column's edge in more than half the rows
  captured: `#` for a number that fits, a number that does not, or a fill of another length. Excel
  measures every font alike at those sizes, by widths this package had only estimated. They are now
  Excel's, in all 36,744 rows captured, and so are `text_width`, `digit_width`, `overhang`,
  `autofit_width`, `text_insets` and columns under a Normal font that small. `wrap_lines` and
  `autofit_height` answer wrapped and turned text there, and `text_insets` Courier and MS Sans Serif,
  where they raised `LookupError`; `measured_fonts(platform="windows")` lists the sizes from 5
  points (CAPTURING item 144). What is left is in QUIRKS.md.
- Columns fitted to formats with `?` were too narrow, on both platforms. `autofit_width` of a cell's
  `FormattedCell.autofit_text` is now Excel's width: in Calibri 11, 8 pixels more on Windows (8
  points on the Mac) for an accounting zero (`"-"??`) or 5 under `??0`, and 11 pixels (10 points)
  for 5 under `# ?/?`. Excel's autofit measures the blank a `?` leaves as a `0`, though the cell
  shows a space, the separator blank of `?,???` as a comma, and a fraction left blank as the zero
  fraction it hides, so `autofit_text` now holds those characters (`(-00)`, `005`, `5 0/1`). What
  a cell shows is unchanged: `text`, `full_text`, `#` runs and fills (CAPTURING item 128).
- On Windows a text with a line feed or a tab measured too narrow: `text_width("a\tb")` in Calibri
  11 is 23 pixels, not 18, and in Verdana 10 29, not 21. A text followed by a `*` fill therefore
  showed a fill character too many (`Total`, a tab and `net` under `@*.` at width 20 in Calibri 11
  has 20 dots, not 21). Excel for Windows gives both characters the width of the box a font
  draws for a character it lacks; on the Mac they are as wide as a space, as before. A carriage
  return now has a width as well, on both platforms, except in Aptos, Aptos Narrow, Calibri,
  Calibri Light and Consolas, where it has none (CAPTURING item 129: every measured face and style
  at 8 to 24 points).
- `wrap_lines` and `autofit_height` with a tab in a wrapped text, on both platforms: Excel never
  breaks a line at a tab, and counts its width wherever it stands, where a tab was taken as a space
  that could end a line and vanish there. A column fitted to such a cell was a few points too
  narrow, and its row could be a line too tall or too short. A carriage return, which had no width,
  now has the one above. The lines' `text` still shows a tab as a space and leaves out a carriage
  return (CAPTURING item 131: every one of 384 cells on Windows, and 744 of 768 checks on the Mac;
  the rest are in QUIRKS.md).
- On Windows, text in a font over 24 points was measured by enlarging the 24-point widths, and could
  come out up to 7% too wide or too narrow. It is now measured from each face's own advances at the
  size, rounded to whole pixels, in `text_width`, `autofit_width`, `digit_width`, the `#` and `*` decisions and the
  columns of a workbook whose Normal font is that large: of 4,120 sample texts from 26 to 200
  points in 25 faces, 3,471 now get exactly Excel's column width, where 691 did, and the largest
  error is 3.7% (CAPTURING items 132 and 136). Sizes up to 24 points are unchanged, and so are
  Courier and MS Sans Serif.
- On Windows `text_insets(...).right` and `accounting_right` count an italic font's overhang: Excel
  ends right-aligned italic text that much further from the cell's edge (2 pixels in Calibri 11, 18
  at 72 points), as on the Mac, where it was already counted (CAPTURING item 136). Courier and
  MS Sans Serif (Helv too) take the overhang Windows draws them with, 6 to 18 pixels, and in bold
  a digit and an overhang a pixel wider, where they had the regular style's insets (CAPTURING item
  140: every row at 8 to 24 points).
- Every function knows the same font names. `row_metrics`, `autofit_height`, `vertical_metrics`,
  `rule_metrics`, `ink_metrics`, `note_metrics` and `SheetGrid` raised `LookupError` for Helv and, on
  the Mac, Arial MT, which the width functions answered; the width functions raised for MS Sans Serif on the
  Mac, which those answered. A face without figures of a kind still raises, and the message
  names the face Excel draws (CAPTURING item 141). MS Sans Serif in bold and italic on the Mac has
  Helvetica's rows and lines, not Times New Roman's.
- `ink_metrics` raises `LookupError` for MS Sans Serif in bold, italic and bold italic on the Mac, at
  the sizes from 9 to 24 points where it answered. It gave Times New Roman's ink; Excel draws Helvetica there, whose ink
  is not measured.
- A `*` fill whose character has no width at the font's size raised `ZeroDivisionError`: a space or
  a dash in fonts of 1 to 4 points, a carriage return in Calibri at any size. It draws nothing,
  as in Excel, and no format fails in a font whose digits are under half a unit wide. On the Mac a
  cell under 6 points is fitted with Times New Roman's widths, as Excel fits it (CAPTURING item 142).
- On the Mac a row under an accounting underline in bold Arial, Times New Roman, Courier New or
  Georgia was up to 9 points too low, and in italic Georgia 3 too high at some sizes (CAPTURING
  item 143). `rule_metrics` and `row_metrics` answer Helvetica's underlines there.
- On Windows `autofit_height` fits a double accounting underline by its own thinner lines. Its rows
  were 3 to 6 pixels too tall at many sizes, from 17 points in Calibri and 16 in Arial (CAPTURING
  item 135).

### Changed
- `autofit_width` of a text with a line break, a tab or a carriage return no longer raises
  `ValueError`. It gives what Excel gives a cell that does not wrap: the width of the whole text on
  one line. For a cell that wraps, pass `wrap_at`.
- The documentation names sheetmill's workbook renderer by its new name, sheetmosaic (published as
  sheetpeek up to 0.9), and lists xlcraft, which edits xlsx files, among the packages that require
  xlformat.

## [0.15.0] - 2026-12-07

### Added
- `SheetGrid(*, column_widths=None, row_heights=None, hidden_columns=(), hidden_rows=(),
  base_col_width=8, default_col_width=None, default_row_height=None, normal_font=None,
  platform=None)`: a sheet's columns and rows as Excel walks them to place a drawing, built once per
  sheet from its stored sizes, with `column_left(column)`, `row_top(row)` (points) and `anchor(row,
  column, width, height, *, column_offset=0.0, row_offset=0.0)`, which returns `DrawingAnchor(from_,
  to, left, top, width, height)`: where Excel anchors a picture it inserts at the cell, the corners
  `(column, column_offset, row, row_offset)` counting from 0 with offsets in EMUs, and the box in
  EMUs (CAPTURING item 112: every one of 276 pictures on the Mac and 234 on Windows, under six
  Normal fonts, among hidden and resized columns and rows, at the sheet's edges and under sheet
  defaults; item 113: 204 pictures a platform at offsets inside cells, 36 a platform with edges just
  after hidden lines, and 20 inserted by the Mac's Insert dialog). A corner lies in the line its
  position falls in, cut to whole device units, with an exact offset; Excel for Mac moves a picture
  starting less than a point past a hidden line's start back to that start. Rows and columns go in
  counting from 1, sizes and offsets in points. `note_metrics` is built on it.
- `note_metrics(row, column, *, column_widths=None, row_heights=None, hidden_columns=(),
  hidden_rows=(), base_col_width=8, default_col_width=None, default_row_height=None,
  normal_font=None, platform=None)` and `NoteMetrics(anchor, left, top, width, height)`: where Excel
  puts the box of a note it adds, as the file stores it (the note's `x:Anchor`, whose columns and
  rows count from 0, and the box in points), from the cell (counting from 1) and the sheet's
  stored column widths and row heights (CAPTURING item 111: every one of 336 notes a platform,
  under six Normal fonts, near the sheet's edges, among hidden, merged and resized columns and
  rows, and under sheet defaults).
- `wrap_lines(text, column_width, font=None, *, normal_font=None, platform=None, autofit=False)` and
  `WrappedLine(text, width)`: the lines Excel wraps a text into at a column width, each with its
  `autofit_width`; Excel's AutoFit gives a wrapped cell's column its widest line, and with
  `autofit=True` the lines are those AutoFit lays out, widened past the column when the row would
  pass Excel's 409.5-point maximum (CAPTURING items 109 and 110: a wrapped cell alone in its row and
  column, 1,196 cases on each platform under two Normal fonts, italic text in ten cell fonts of five
  faces and rows past the maximum among them). `autofit_height` counts these lines, so the two
  cannot differ. The break rule is what the captures showed: spaces at a break and at the end of a
  text belong to no line (trailing spaces never start one), and an italic line is measured with one
  of the two overhangs `autofit_width` adds. Known deviations, listed in QUIRKS.md: columns of two
  characters or fewer, AutoFit of an upright Calibri 11 cell past the maximum, and the Mac's rows
  within a few points of it.
- `RowMetrics.file_descent`: the `x14ac:dyDescent` Excel stores on a row when it saves the file, so
  that a program writing rows as Excel does can store it (CAPTURING item 107: 2,523 rows on the
  Mac and 2,908 on Windows, ten faces from 6 to 72 points in every style). It is the row's largest
  part below the baseline in twentieths of a device unit: `D / 20` pixels on Windows, `(D + 1) /
  20` points on the Mac with an accounting underline's part added to its font's. Excel for Mac
  stores none in a workbook whose cells use a font below 6 points; the docstring says how a
  caller checks. On Windows an accounting underline raises `LookupError`, as for the row's height.
  A new field at the end of the frozen dataclass, with a default of 0.0: its `repr` gains it.
- `FormattedCell.autofit_text`: the text Excel's autofit measures, to pass to `autofit_width`:
  `full_text` with each `_x` pad written as `x`, fills left out (CAPTURING item 108: every
  autofit width of 24 padded formats on both platforms). A pad stays one space in `text` and
  `full_text`, as Excel shows and copies it. A new field at the end of the frozen dataclass: code
  that builds a `FormattedCell` itself must now pass it.
- `BuiltinFormat`, an `IntEnum` naming the built-in number format ids Excel defines in every
  language (0 to 22 and 37 to 49), such as `BuiltinFormat.SHORT_DATE` for 14 and
  `BuiltinFormat.ACCOUNTING_DECIMAL_2` for 44. A member is its id: it passes wherever an id is
  taken (`builtin_format`, `BUILTIN_FORMATS`, a file's `numFmtId`). The names follow Excel's
  Format Cells dialog and ribbon where they name a format, and otherwise describe its code;
  neither ECMA-376 nor Microsoft's implementation notes name these ids. The ids reserved for East
  Asian locales (23 to 36, 50 to 81) have no member.
- `autofit_height(cells, *, normal_font=None, platform=None)`, `RowCell` and `Font.vert_align`: the
  height Excel fits a row without a stored height to when it opens a file, from its cells' texts,
  fonts, wrap flags, rotations and column widths, the rule sheetpeek has fitted rows by (CAPTURING
  item 105): fonts by their ascent and descent, superscripts and subscripts by their own parts,
  wrapped text by autofit's measure into the row model's lines (a word joins a line when the line up
  to it fits, the space after it not counted: CAPTURING item 107, texts at the column's edge on both
  platforms, fitted on opening and after wrap is turned on), text at 90 and -90 degrees by its
  autofit width, capped at 409.5 points. Every row of sheetpeek's public row captures matches on
  both platforms but text at 88 and 89 degrees, for which it raises `LookupError` as for any angle
  but 0, 90 and -90. On Windows, wrapped or turned text in a font outside the ppems its widths are
  measured at (8 to 24 points) raises too (CAPTURING item 106: text at 90 degrees matches there, 264
  of 264 rows, and is off the width estimate outside).
- `ColumnMetrics.file_width`: the `<col width>` Excel stores for the column when it saves the
  file, so that a program setting a width as the Column Width dialog does can write it (CAPTURING
  item 103: every written column of six Normal fonts and 30 widths on both platforms). Excel
  writes no `<col>` for a column at the default width. A new field at the end of the frozen
  dataclass: its `repr` gains it, and code that builds a `ColumnMetrics` itself must now pass it.
- `fallback_font(font, *, platform=None)`: the font Excel draws for a name it has no face for,
  by the rule it follows (CAPTURING item 97, autofit captures of eight names and two made-up ones
  on both platforms). On the Mac by the style, whatever the family class or charset: Times New
  Roman in the regular style, Helvetica in bold; italic draws no measured face and raises
  `LookupError`. On Windows by the font's family class: 1 Times New Roman, 3 Courier New, 0, 2,
  4 and 5 Arial, and CG Times without a family class as Times New Roman, as captured. A measured
  face, or a name Excel resolves by name, comes back as that face.
- On Windows `text_insets` answers every family it measures widths in (CAPTURING items 99, 100
  and 102): every captured row from 9 to 72 points at zoom 100 and 150 follows the rule the
  first three faces follow, with the digit hinted as Excel draws it where the glyph tables show
  it off the rounding. Courier and MS Sans Serif take their Windows width tables' digit and are
  answered only at the ppems those measure (11 to 32); above them Excel's digit steps unevenly
  and `text_insets` raises `LookupError`.
- On Windows `rule_metrics` answers Times New Roman, Arial Narrow, Tahoma and Verdana
  (CAPTURING item 101): the underlines and strikethrough follow the font's numbers rounded at
  the ppem, the accounting underline the font's hinted descent (its `VDMX`), and the double
  underline one rule from the single and accounting underlines, every captured line of the four
  faces from ppem 12 to 384; up to ppem 11, where Excel's lines follow no rule, the captured
  lines. Bold and italic as under Changed.
- `Font.family`: the family class a file records (`<family val>`), read only by
  `fallback_font`.
- Names Excel resolves by name measure as that face in every function (`font_substitutes()`):
  on the Mac Helv as Helvetica and Arial MT as Arial; on Windows Helv as MS Sans Serif.
- On Windows MS Sans Serif, the face Excel draws for it and for Helv, is measured in its regular
  style from 8 to 24 points (CAPTURING item 98); its bold and italic raise `LookupError`.

### Changed
- `Font.style` and the style keys of `measured_fonts()` spell bold italic `"bold_italic"`, where
  they gave `"bold italic"`: a value that names a state is spelled in lowercase snake case. Code
  that compares `font.style` with `"bold italic"`, or looks up that key in
  `measured_fonts()[family]`, now reads `"bold_italic"`. No function takes a style as an
  argument; `Font` takes `bold` and `italic`.
- On Windows `rule_metrics` draws bold and italic with the style's own font numbers (CAPTURING
  item 104): it gave every style the regular face's lines, which Excel draws differently where the
  bold file's numbers differ (Arial bold's underline is thicker; Calibri bold's strikethrough
  too). Every captured line matches from ppem 12 to 192 but at a few ppems of five face and style
  pairs (Arial and Arial Narrow bold italic, Times New Roman bold, Tahoma italic and bold italic).
  A bold or italic style outside those ppems, or at one of those few, raises `LookupError`.
- On the Mac MS Sans Serif leaves `font_substitutes()`, and the functions that take `font=` raise
  `LookupError` for it as for any name the Mac lacks: Excel for Mac 16.115 draws it exactly as
  it draws a made-up name (Times New Roman regular, Helvetica bold; CAPTURING item 97), where the
  table measured every style as Times New Roman from Excel 16.114's captures (item 82). A caller
  passes `fallback_font(font, platform="mac")` instead, which gives Times New Roman for its
  regular style as before. Its row heights and placement on the Mac are unchanged.

### Deprecated
- `Font.underline`'s `"singleAccounting"` and `"doubleAccounting"`, the file's spellings: a value
  that describes a font is spelled in lowercase snake case, `"single_accounting"` and
  `"double_accounting"`, which `Font` now takes and stores. The old spellings keep working until
  1.0 with a `DeprecationWarning` and are stored as the snake-case value, so `Font(...,
  underline="singleAccounting").underline` is now `"single_accounting"`.

## [0.14.0] - 2026-11-30

### Added
- `displayed_number(value, format_string, *, date1904=False, quirks=None)` and
  `NumberFormat.displayed_number`: the number a cell shows, as Excel stores a result with Set
  precision as displayed. A number section rounds to its digits half away from zero from the
  15-digit decimal (`1.005` under `0.00` is `1.01`), a percent and a trailing thousands comma
  scale back, a fraction gives the fraction shown and scientific notation its mantissa; General,
  a date or time, and a text format keep 15 significant digits. It shares each rounding step with
  the formatter, and a test checks that the number returned renders as the number shown for every
  captured row where both take the same section. Evidence: xlrecalc's capture `precision`, on both
  platforms, the first formats
  ([Mac](https://github.com/sheetmill/xlrecalc/blob/5255bcdbedafa1634eec41c534fb72464e977c92/tests/captures/precision.tsv),
  [Windows](https://github.com/sheetmill/xlrecalc/blob/5255bcdbedafa1634eec41c534fb72464e977c92/tests/captures/windows/precision.tsv)) and four more
  ([Mac](https://github.com/sheetmill/xlrecalc/blob/2a6f70823fc0a4023deff2e1c17ede3c289c93f2/tests/captures/precision.tsv),
  [Windows](https://github.com/sheetmill/xlrecalc/blob/2a6f70823fc0a4023deff2e1c17ede3c289c93f2/tests/captures/windows/precision.tsv)):
  the section is the one the value takes before rounding (`100.004` under `[>100]0.00` is `100`),
  and a value a lone condition refuses, drawn as General, takes that section's rounding (`1/3` under `[>100]0.00` is `0.33`).
- `row_metrics` and `vertical_metrics` on the Mac answer Arial Black, Candara, Comic Sans MS,
  Consolas, Haettenschweiler and Impact at every size from 1 to 72 points (CAPTURING item 92):
  each face's height and ascent, captured at every half size, where the other faces' ascent
  `ceil(size) + 1` does not hold for them. Arial Black 20 beside Calibri 24 is 33 points. Their
  placement is checked on screen (CAPTURING item 94): 498 of 503 rows to half a point, Candara
  centered at 6 to 9 points a point lower.
- On Windows, text in Courier is measured in its regular style at 8 to 24 points (CAPTURING item
  93): the face Excel draws for it on a machine without a Courier file, one advance for every glyph
  (8 pixels at 10 points). Courier bold and italic still raise `LookupError`.
- Captures of every face on Windows at 5 to 7.5 points (CAPTURING item 93): Excel measures every
  face alike there, in widths that are not whole pixels a glyph, so the glyph tables still stop at 8
  points and a smaller size scales the nearest measured one, as before.

### Changed
- `measured_fonts(platform="windows")` lists Courier, with its regular style only.
- Excel for Windows' glyph advances are packed one byte each in `_faces_windows.bin`, read on first
  use, in place of a 1.3 MB module of text: the same tables, glyph for glyph. The wheel is 258 KB
  (0.13.0: 330 KB), and importing xlformat allocates about 800 KiB less: 4,210 KiB from 5,013, the
  memory `tracemalloc` traces from its start to the end of `import xlformat`, on Python 3.11.

### Fixed
- On the Mac `autofit_width` matches every captured text at 383, 397 and 409 points (CAPTURING item
  95): four italic faces' overhang rules are refitted to those sizes as well (Calibri, Calibri
  Light, Century Gothic, Verdana), and an ASCII text sums its advances unrounded at large sizes only
  in the workbook's Normal font and not in a monospaced face; a cell font other than the Normal
  font, Calibri's included, rounds each glyph at every size.
- On the Mac `autofit_width` measures a cell font below 6 points as Times New Roman in its style,
  as Excel's autofit does (CAPTURING item 96): every captured text from 1 to 5.5 points in 27 faces
  matches, where 172 of 1,080 did not.
- On the Mac a face below 7.5 points has a descent of at most 2 points (CAPTURING item 92). A row
  mixing such a font with a larger one is lower: Calibri 2 beside Calibri 9 is 12 points, which
  `row_metrics` gave as 14; text in a font below 7.5 points sits closer to the cell's bottom
  (`vertical_metrics`). Rows of one font, and every font from 7.5 points, are unchanged.

## [0.13.0] - 2026-11-28

### Changed
- **`ExcelError` is no longer a `str` or an `Enum`.** It is a frozen pair: `text`, what the cell
  shows, and `error_type`, Excel's `ERROR.TYPE` number, since one text comes with more than one
  number: `#CALC!` is 14 or 15 and `#VALUE!` 3, 1 or 17 in xlio's capture `error_kinds`,
  [Mac](https://github.com/sheetmill/xlio/blob/00f5026d8171f38efea897f8ff4dba935a83985d/tests/captures/error_kinds.tsv)
  and
  [Windows](https://github.com/sheetmill/xlio/blob/00f5026d8171f38efea897f8ff4dba935a83985d/tests/captures/windows/error_kinds.tsv)
  (`ExcelError("#CALC!", 15)` beside `ExcelError.CALC`, which is 14). An error equals only an
  `ExcelError` with the same pair and no longer equals its text: `ExcelError.NA == "#N/A"` is now
  `False`, and `{ExcelError.NA, "#N/A"}` has two elements. `ExcelError("#N/A")` still gives
  `ExcelError.NA`, `str(error)` is still the text, and rendering is unchanged. Test for an error
  with `isinstance(value, ExcelError)`; convert another package's error value with
  `ExcelError(e.text, e.error_type)`.
- The enum's features are gone, each with its replacement: a constant by attribute
  (`ExcelError.NA` in place of `ExcelError["NA"]`); `ExcelError(text)` to check a text, which
  gives its usual pair, or an unlisted pair with `error_type` `None`, and raises `ValueError` for
  text that is no error code; `.text` in place of `.value` and `str(error)` as before. `.name`,
  iteration and `len(ExcelError)` have no replacement: there is no public list of the errors,
  though the API page lists the constants.
- `ExcelError.EXTERNAL` is removed: in xlio's capture `error_kinds`,
  [Mac](https://github.com/sheetmill/xlio/blob/00f5026d8171f38efea897f8ff4dba935a83985d/tests/captures/error_kinds.tsv)
  and
  [Windows](https://github.com/sheetmill/xlio/blob/00f5026d8171f38efea897f8ff4dba935a83985d/tests/captures/windows/error_kinds.tsv),
  a file cell holding `#EXTERNAL!` is refused and a CSV field holding it stays text.
  `ExcelError("#EXTERNAL!")` still renders, as an unlisted code with `error_type` `None`.
- **Upgrade xlrecalc to 0.14 with this release.** With xlrecalc 0.13.0, which recognizes an xlformat
  error by its being a `str` enum, `Workbook.set(ref, error)` with this release's `ExcelError`
  raises `TypeError: not a cell value`; formula results, `TEXT` included, are the same as with
  xlformat 0.12.0. xlrecalc 0.14 accepts both forms.

## [0.12.0] - 2026-11-27

### Changed
- **The default platform is Excel for Windows.** `platform=None` (every function that takes
  `platform`, and `NumberFormat`'s methods) now means `"windows"` (`DEFAULT_PLATFORM`), and
  `regional_settings=None` means `RegionalSettings.EN_US_WINDOWS`. Pass `platform="mac"` to keep
  Excel for Mac: with it every result is the same as before, apart from the rows added below.
- **Upgrade sheetpeek with this release.** sheetpeek 0.6.0 and earlier assume the Mac default and
  call `row_metrics` without a platform: with this release their Mac layouts take Windows' row
  heights, and a Helvetica cell raises `LookupError`.
- What a caller passing nothing now sees:
  - Excel mode (`column_width`): columns and text measured in whole pixels at 96 dpi, so `#` and
    fill counts can differ (`format_value(1234.5, "0.00*-", column_width=12)` is
    `'1234.50-------'`, on the Mac `'1234.50-----------'`), and a `*` fill that would pass 255
    characters stops at 255 instead of showing a `#` run. Without a width, and in character
    mode, the text is unchanged.
  - The measuring and column functions in points on Windows' pixel grid: `digit_width()` is 5.25
    (the Mac's 6.0), `text_width("Hello World")` 55.5 (55.0), `file_column_metrics().points`
    48.0 (53.0), `column_metrics(8.43).points` 48.0 (56.0); `autofit_width` takes the Windows
    bonus. `measured_fonts()` lists 25 families at 8 to 24 points, and `font_substitutes()` is
    empty, so text in Courier, Helvetica and MS Sans Serif raises `LookupError`.
  - Rows and placement: `row_metrics()` keeps a height of 15.0 but a wrapped line is 15 points
    (`line_height` 15.0, the Mac's 16.0). `row_metrics` and `vertical_metrics` cover every
    measured family and MS Sans Serif and Courier (below); Helvetica raises `LookupError`.
    `ink_metrics`, `rule_metrics` and `text_insets` cover Calibri, Aptos Narrow and Arial, and
    raise for other faces (on the Mac they cover more).
  - `builtin_format` gives the Windows short date for the 20 short-date ids: `builtin_format(14)`
    is `'m/d/yyyy'` (the Mac's `'m/d/yy'`), `builtin_format(22)` `'m/d/yyyy h:mm'`.
  - `text_function` is unchanged (`TEXT` gives the same text on both, CAPTURING item 72).

### Added
- `row_metrics` and `vertical_metrics` answer more faces (CAPTURING item 91). On Windows every
  measured family (Georgia and the 19 others that had none) and MS Sans Serif and Courier as the
  capture machine draws them, in four styles at every size from 1 to 72 points. Tahoma 11's height
  (`font_height`, the row it fits as the Normal font) is 14.25 points on Windows and 14 on the Mac,
  Book Antiqua 11's 16.5 and 15; a row holding Tahoma 11 beside Calibri 11, under a Tahoma 1-point
  Normal font, is 15 on the Mac (item 91's `font_height_more.layout.tsv`) and 15 on Windows by the
  row model, which no capture checks. On the Mac 15 more of the measured families at every size from
  1 to 72 points: Aptos, Arial Narrow, Book Antiqua, Bookman Old Style, Calibri Light, Cambria,
  Century Gothic, Courier, Garamond, Helvetica, Lucida Console, Rockwell, Tahoma, Trebuchet MS and
  Verdana. Arial Black, Candara, Comic Sans MS, Consolas, Haettenschweiler and Impact have no Mac
  rows yet: their heights follow no one rule, and they still raise `LookupError` there. A face's
  name matches ignoring case (`"tahoma"` is Tahoma), as Excel's does on both platforms.

### Fixed
- `VerticalMetrics.cap_height` and `.descender` (deprecated) forward to the Mac's `ink_metrics`,
  the platform their `vertical_metrics` measured, whatever the default.
- `autofit_width`'s documentation names the two captured Mac ranges where the rule disagrees with
  Excel and the function still answers by it: from 1 to 5 points Excel's widths are multiples of
  5 points (172 of 1,080 captured texts differ) and at 383, 397 and 409 points 3,170 of 76,464
  differ, mostly by 1 or 2 points.

## [0.11.0] - 2026-11-25

### Added
- `autofit_width(text, font=None, *, normal_font=None, platform=None)`: the column width in
  points Excel's autofit gives one line of text in a cell's font, on the Mac and on Windows:
  the advances (on the Mac a text holding a non-ASCII glyph summed unrounded, as autofit does),
  the cell font's padding, twice the italic overhang and a long-text bonus counted in widths of
  the Normal font's digit, `max(0, floor(W / D / 5) - 2)` points on the Mac and
  `max(0, floor(W / D / 4) - 2)` pixels on Windows (CAPTURING item 90: every pixel to 45 digit
  widths in 13 Normal fonts). A carriage return, line feed or tab raises `ValueError`; an empty
  text is 0.0. `autofit_width("0" * 20)` is 129.0 points, and 112.5 on Windows.
- On Windows `row_metrics` and `vertical_metrics` answer Calibri, Aptos Narrow, Arial, Times New
  Roman and Courier New in four styles at every size from 1 to 72 points, half sizes included
  (CAPTURING item 89: every ppem from 1 to 96 captured, a size taking its ppem's height). 0.10.0
  raised `LookupError` below 6 points, above 40 points (Calibri: above 72) and at every half size
  except Calibri's from 6.5 to 39.5.

## [0.10.0] - 2026-11-24

### Added
- Excel for Windows measures 25 families, the Mac's 27 but Courier and Helvetica (which the
  capture machine has no font for), in four styles: every glyph of the 218 (space, ASCII and the
  cp1252 characters) in whole pixels at every ppem from 11 to 32 at 96 dpi, sizes 8 to 24 and the
  half sizes between, captured from Excel for Windows' autofit widths (CAPTURING item 85, which
  gives the autofit rule the tests check). A style a family has no font file for is the one
  Windows synthesizes, measured as drawn. `measured_fonts(platform="windows")` lists them at 8
  to 24; 0.9.0 measured Calibri, Aptos Narrow and Arial at 9 to 24 and raised `LookupError` for
  the other families. A face's advances are decoded one ppem at a time on first use.
- `row_metrics(platform="windows")` answers Calibri at 6 to 40 points and the half sizes
  between and at 41 to 72, and Aptos Narrow, Arial, Times New Roman and Courier New at 6 to 40,
  in four styles (CAPTURING item 86); it raised `LookupError` outside 9 to 24 points and for
  Times New Roman and Courier New.
- `SECURITY.md`, linked from the README: what xlformat's code covers, how to report a security
  problem privately through GitHub's private vulnerability reporting, where a problem in another
  sheetmill package goes, and which releases receive fixes (the latest).

### Changed
- On Windows a character outside ASCII measures by its own advance instead of the widest digit,
  and 8 points and every half size from 8.5 to 23.5 are measured instead of scaled from the
  nearest size. Sizes outside 8 to 24 points change too: they scale from the nearest measured
  ppem instead of the nearest measured size (ten digits of Calibri 25 measure 120.0 points, 127.5
  in 0.9.0; of Arial 6, 30.0 points, 37.5 in 0.9.0). Every committed rendering is unchanged.
- On the Mac an italic face's overhang is one rule per face, `floor(a * S + b)` points, captured
  at every whole size from 6 to 192 (CAPTURING item 87); 0.9.0 took the overhang between its
  captured sizes from the nearest one, scaled, and could be a point off (Verdana and Arial
  italic at 54 points: 11 and 10, now 10 and 9 as Excel shows). 2,126 of the 10,098 pairs of an
  italic face and a whole size from 6 to 192 (54 faces, 187 sizes) change. Below 6 and above 192
  the rule replaces the scaling, unverified either way. Text insets and the fit of italic text
  change at those sizes.
- Fit and `#` decisions above 192 points are captured in Calibri and Arial (194 to 318 points,
  CAPTURING item 88): Excel rounds each glyph, as the package does, also where Calibri's autofit
  sums a run unrounded (from 286 points). No result changes.

### Fixed
- `row_metrics`, `vertical_metrics`, `rule_metrics` and `ink_metrics` measure MS Sans Serif as
  Times New Roman on the Mac, as the other functions taking `font=` did; they raised
  `LookupError`.

## [0.9.0] - 2026-11-24

### Added
- Excel mode on the Mac measures 27 families: Calibri, Arial, Aptos Narrow, Aptos, Arial Black,
  Arial Narrow, Book Antiqua, Bookman Old Style, Calibri Light, Cambria, Candara, Century
  Gothic, Comic Sans MS, Consolas, Courier, Courier New, Garamond, Georgia, Haettenschweiler,
  Helvetica, Impact, Lucida Console, Rockwell, Tahoma, Times New Roman, Trebuchet MS and
  Verdana, each in four styles at every size, captured to 192 points and by the same rule,
  unverified, above (Excel allows 409; above 192 autofit stops rounding each glyph at a size
  that depends on the face, Calibri from 286). Each face is its units per em
  and one advance per character (space, ASCII and the cp1252 characters), recovered from Excel
  for Mac's own autofit widths (CAPTURING item 82), about 1 KB a face; a glyph's advance is
  `u * size / em` rounded half up to whole points.
- `font_substitutes(*, platform=None)`: names the platform has no face for and the face Excel
  measures them in. On the Mac, MS Sans Serif measures as Times New Roman, in every function
  that takes `font=`.

### Changed
- On the Mac, results change for Calibri, Aptos Narrow and Arial wherever 0.8.0 had no captured
  table. Every row captured from Excel renders as before.
  - A size other than 9, 10, 11, 12, 14, 16, 18, 20 and 24 points is measured by the rule, where
    0.8.0 scaled the nearest measured table and rounded each advance half to even. Calibri's and
    Aptos Narrow's digit at 13 points is 7 (0.8.0: 6; the 13-point check captures), so ten
    digits measure 70 points instead of 60 and a workbook whose Normal font is either at 13
    points has 7-point column units. On generated texts the difference reaches 16 points at 8
    to 36 points (the alphabet in Arial 13) and 42 points at 72 to 192.
  - A half size is measured as the whole size it rounds to, half up (10.5 as 11).
  - A character outside ASCII measured as the digit; now each cp1252 character measures by its
    own advance (`25°C ± 0.5` in Calibri 11: 46 points, 0.8.0 49), and a character beyond
    cp1252 as the widest digit.
  - Every size is answered, as in 0.8.0, past Excel's 409 points too, now by the rule where
    0.8.0 scaled: a Calibri 409 Normal font gives a 1,761-point default column (0.8.0: 1,735).
    A size under half a point measures 0 and a negative size a negative width, as in 0.8.0,
    and the column functions take a 1-point digit there where 0.8.0 raised
    `ZeroDivisionError`.
- `measured_fonts()` lists every measured family; its sizes are those at which every glyph's
  width was captured (Calibri, Aptos Narrow and Arial 9 to 14, 16, 18, 20, 24; the others 10
  and 13). `row_metrics`, `vertical_metrics`, `ink_metrics` and `rule_metrics` keep their own
  coverage, stated in each docstring (on the Mac Calibri, Aptos Narrow, Arial,
  Times New Roman, Courier New and Georgia), and raise `LookupError` for the
  other families.
- `text_insets` on the Mac covers every family `measured_fonts()` lists, from 1 to 72 points,
  by the widest digit of the cell's face (captured for Times New Roman, Verdana, Georgia,
  Courier New and Verdana italic as well, CAPTURING item 83), where it raised `LookupError` for
  all but Calibri, Aptos Narrow and Arial. Right-aligned italic text ends its overhang at the
  screen size further in (`right` and `accounting_right` grow by it), captured for Verdana,
  Calibri, Aptos Narrow and Arial italic (CAPTURING items 83 and 84); an accounting line still
  runs to the clear space. This changes the right insets of Calibri, Aptos Narrow and Arial
  italic from 0.8.0's: Calibri 11 italic 2 points to 4, Calibri 72 italic 9 to 22.
- The italic overhang on the Mac is measured at every whole size from 6 to 30 and at 32 to 192
  in steps, for every family.
- The bundled per-size Mac glyph tables are gone; `capture/glyph_fit.py` writes only Excel for
  Windows' tables, and `tests/test_glyph_tables.py` checks the Mac's measure files against the
  rule.

## [0.8.0] - 2026-11-23

### Added
- `text_insets(font, *, normal_font=None, zoom=100, platform=None)` returning `TextInsets(left,
  right, accounting_left, accounting_right)`: where a cell's text starts and ends, by the cell's
  font, on the Mac and on Windows (96 dpi), for Calibri, Aptos Narrow and Arial, in sheet points
  from the cell's boundaries: the left gridline and `ceil(D / 4)` screen units on the left, `ceil(D
  / 4)` on the right, `D` the cell font's digit width at its screen size; the Normal font does not
  move it.
- `vertical_metrics`, `ink_metrics` and `rule_metrics` work with `platform="windows"` (96 dpi),
  where they raised `LookupError`, for Calibri, Aptos Narrow and Arial, from window captures of
  Excel for Windows; results in points, whole pixels at the zoom.
  - `vertical_metrics`: placement in whole pixels from the face's height and descent, the
    sizes and styles of the Windows row tables.
  - `ink_metrics`: the ink of "H" and "g" at 9, 10, 11, 12, 14, 16, 18, 20 and 24 points, and
    bold, italic and bold italic at 11, 12 and 20.
  - `rule_metrics`: any whole zoom from 10 to 400 (a size and zoom under one pixel an em
    raises `LookupError`): the lines by a rule of the font's tables at the rounded ppem, with
    Calibri's and Arial's double underlines, Arial's accounting underline and every line up
    to 11 pixels an em from captured tables. A line may reach past its row: Excel draws it
    into the row below.

### Changed
- `ColumnMetrics.left_inset` and `right_inset` follow the Normal font, from the cell's
  boundaries as before: the left gridline and `ceil(digit_width / 4)` screen units of clear space
  on the left, the clear space on the right, where they were 3 and 2 points for every font and
  platform. Calibri 11 keeps 3 and 2 points on the Mac; on Windows it gives 2.25 and 1.5 points
  (3 and 2 pixels), and other Normal fonts give their own (Calibri 24: 4 and 3 points on the
  Mac).

## [0.7.0] - 2026-11-22

### Added
- `RowMetrics.accounting_height`: what the accounting underlines of a row's fonts add to its
  height, the difference from the same row without them (0 without one), as the captured rows
  with and without an accounting underline give it.
- Excel for Windows (16.0.20527.20196, Microsoft 365, en-US, 96 dpi): `platform=` on every
  function whose result can differ by platform, and `regional_settings=` on those that format or
  resolve built-in formats, with the frozen `Platform` (presets `Platform.MAC` and
  `Platform.WINDOWS`), `RegionalSettings` (presets `RegionalSettings.EN_US_MAC` and
  `RegionalSettings.EN_US_WINDOWS`) and `DEFAULT_PLATFORM`. `None` means the Mac and its en-US
  settings, so a call without them returns what it did in 0.6.0.
  - `platform="windows"` works in `format_value`, `format_cell`, `text_function`, the matching
    `NumberFormat` methods, `text_width`, `glyph_widths`, `digit_width`, `overhang`,
    `measured_fonts`, `column_metrics`, `column_metrics_from_points`, `file_column_metrics`,
    `row_metrics` and `builtin_format`, for Calibri, Aptos Narrow and Arial in four styles, with
    glyph tables in pixels captured from Excel for Windows; results stay in points. Both widths
    and rows cover the sizes 9, 10, 11, 12, 14, 16, 18, 20 and 24 points; rows without
    accounting underlines.
  - On Windows a column without a width rounds up to a multiple of 8 pixels, a fill stops at 255
    characters where the Mac shows a `#` run, and `builtin_format` gives `m/d/yyyy` for the 20
    ids whose en-US string is the short date (14, 27 to 31, 36, 50 to 58, 71, 72, and 22 and 78
    before ` h:mm`), from the regional settings' short date; only en-US is supported.
  - `vertical_metrics`, `ink_metrics` and `rule_metrics` raise `LookupError` for Windows, and
    every function raises it for Windows at a resolution other than 96 dpi.
- `rule_metrics` covers Courier New at screen sizes from 6 to 144 and raises `LookupError` outside
  them, where it raised for every size. Its double underline hangs up from the single
  underline's position, its gap captured at every screen size (no rule gives it), and its single
  sits on the double's first line once the gap is wider than two thicknesses.
- `row_metrics` gives Courier New's accounting rows from 6 to 72 points, where it raised
  `LookupError`: an accounting underline adds the face's double underline gap and its line
  thickness to the row and to each wrapped line. The same law gives every other face's
  accounting rows, which are unchanged.

### Changed
- A column whose width comes to a half point (Calibri 9 at width 1.5 is 12.5 points) is rounded
  up, as Excel for Mac and Excel for Windows both do; it was rounded to even, one point narrow
  at about half such widths.
- A cell font whose column padding `2·ceil(MDW/4)+1` is larger than the Normal font's (a digit
  of 9 points or more in a column of a smaller Normal font, such as Calibri 18 or Arial 16 cells
  in a Calibri 11 workbook) now loses the difference from its cell's budget in Excel mode, as
  Excel shows it: one `#` or one character fewer at some widths.
- `rule_metrics` at a screen size that is not whole (a half size, or a zoom such as 150) gives
  the lines at the nearest whole screen size, a half rounding up, as Excel draws them in most
  rows captured; 0.6.0 fed the fraction to the font's formulas, so values at such sizes can
  differ by a screen point.
- `rule_metrics` for Times New Roman at screen sizes 37 to 40 gives a double underline three
  line thicknesses wide, hanging up from the single's position, with the single on its first
  line, as captured; 0.6.0 gave this only at 38 and 40. At screen sizes 74, 75, 76 and 82 it
  gives the lines as now captured.

### Fixed
- `VerticalMetrics` has slots again, as in 0.5.0: in 0.6.0 its instances had a `__dict__`, so
  `vars()` worked on them; now it raises `TypeError`. Its six fields, equality, hashing, `repr`
  and pickling are unchanged.

## [0.6.0] - 2026-11-21

### Added
- `ink_metrics(font)` returning `InkMetrics(cap_height, descender)`: the measured ink of a face's
  "H" and "g", which raises `LookupError` for a face or size not measured. Measured: the six faces
  at 9 to 24 points, and Calibri and Aptos Narrow at 13, 15, 17 and 22.
- `Font(..., underline=None)` takes a file's underline name (`"single"`, `"double"`,
  `"singleAccounting"`, `"doubleAccounting"`). `row_metrics` reads it: an accounting underline
  adds `3 · max(1, floor(size · underline thickness))` points to the row and to each wrapped line.
  Times New Roman adds 4 points from 36.5 to 40 (captured); Courier New's accounting rows raise
  `LookupError`.
- `row_metrics` covers every size from 1 to 72 points, half sizes included, and three more faces:
  Times New Roman, Courier New and Georgia. A face's height is `floor(a · ceil(size) + 1.5)` with
  a slope per face from 7.5 points, and the captured heights below that.
- `rule_metrics(font, *, zoom=100)` returning `RuleMetrics`: where Excel draws underlines,
  accounting underlines and a strikethrough, for Calibri, Aptos Narrow, Arial, Times New Roman and
  Georgia (Courier New raises). It depends on the screen size `size · zoom / 100` alone: the
  lines as captured at the screen sizes measured, and the font's own tables elsewhere.
  `RuleMetrics.double_top` and `.double_thickness` give a double underline's first line, which
  moves up a line at a time until the double clears the accounting underline, and its lines'
  thickness, which in Arial is thinner than a single underline's.

### Changed
- `vertical_metrics` returns placement only (baselines, font height, line height, line pitch, line
  inset), by rule for every face and size `row_metrics` supports: six faces from 1 to 72 points.
  The ink fields moved to `ink_metrics`. `cap_height` and `descender` are no longer fields of
  `VerticalMetrics`: constructing one takes six values, and `dataclasses.fields`, `asdict`,
  `repr` and equality show the six; `dataclasses.replace` no longer accepts `cap_height` or
  `descender`, and its result, like a `VerticalMetrics` constructed directly, does not know its
  font, so its deprecated properties raise `LookupError`. For a face or size that placement
  covers but `ink_metrics` has not measured (Calibri 30, Times New Roman 30), `vertical_metrics`
  now returns where it raised `LookupError`, and reading `cap_height` or `descender` on the
  result raises `LookupError`.
- `row_metrics` takes a row of several fonts as the largest `size + 1` plus the largest
  `height − size − 1`, the rule behind the earlier tables, which every captured row height follows;
  its results for the faces and sizes measured before are unchanged.

### Fixed
- Text under a format of one colored General section, such as `[Blue]General`, takes that color,
  as Excel shows it; `FormattedCell.color` was `None`.

### Deprecated
- `VerticalMetrics.cap_height` and `.descender` warn and forward to `ink_metrics`; they are removed
  in 1.0.

## [0.5.0] - 2026-11-19

### Added
- Arial is measured: glyph tables for regular, bold, italic and bold italic at 9, 10, 11, 12, 14,
  16, 18, 20 and 24 points, so Excel mode, `text_width`, `column_metrics` and
  `file_column_metrics` take an Arial Normal font or cell font, and `row_metrics` gives Arial
  row heights (Arial 10: 13 points; its default column is 53 points), and `vertical_metrics`
  where its text sits in the row.
- `vertical_metrics(font, *, normal_font=None)`: given the workbook's Normal font,
  `baseline_from_bottom` includes Excel's rule that bottom-aligned text sits at least the Normal
  font's distance up. `None`, the default, means the cell's own font.
- Documentation: text turned to an angle shows the width-less rendering (its `_x` padding, no fill,
  never `#`), captured at 15, 30, 45, 60, 75 and 90 degrees and at -45 and -90 from the rows Excel
  fits (`angled_formats.layout.tsv`).

### Changed
- `vertical_metrics(("Calibri", 9)).baseline_from_bottom` without `normal_font` is 2 points, was 3:
  Calibri 9's own placement, as in an Arial 10 workbook. A caller passing the workbook's Normal
  font sees no change: with `normal_font=("Calibri", 11)` it is 3, as before.
- `row_metrics` takes a row of several faces as the largest ascent plus the largest descent,
  rounded up, rather than the tallest face. Faces of one family give the same heights as before;
  a row mixing Arial with Calibri or Aptos Narrow can be a point taller than its tallest face
  (Arial 11 beside Calibri 10: 15 points, where each alone is 14).

### Fixed
- `General` in a column too narrow for it by glyph width now shows the `#` run, as Excel does,
  where it had shown a form that fit by character count alone. Calibri and Aptos Narrow never
  reach this case; in Arial, whose `E` and `+` are wider than a digit, `1234567.891` at 5 units
  (Arial 10) is `#####`, not `1E+06`.

## [0.4.1] - 2026-11-17

### Fixed
- `vertical_metrics` placed text one point too low. `baseline_from_top` is now the face's size
  plus 1 (Calibri 11: 12 points, was 11) and `baseline_from_bottom` one point less at every size
  (Calibri 11: 3 points, was 4). The other fields are unchanged. The screen capture had taken each
  row's top 2 pixels below the top of the gridline above it, which is where a row begins.
- The known deviation listed in 0.4.0 for a file column width of 10.7109 at a 24-point Normal
  font is gone: the file held 10.7109375, which the expected outputs recorded with six digits, and
  Excel converts it as ECMA-376's formula does, as the package always has. No rendering changes.
  Expected-output files now record such widths in full, and new suites check file widths on
  either side of a 1/256 step, columns without a width under other base widths, and fills past
  255 characters.
- Documentation: the column padding and the digit widths are stated for all nine measured sizes;
  the text edges are described as measured in Excel's print layout at Calibri 11 (not as
  provisional); Microsoft's page on regional date and time formats is cited at its current
  address.

## [0.4.0] - 2026-11-16

### Added
- `section_rgb(color, palette=None)`: the `RRGGBB` Excel draws a section color in under a
  workbook's own palette: `[ColorN]` takes the palette's entry N + 7, while the eight color names
  keep their standard colors (captured from Excel's screen).
- `builtin_format(number_format_id)` and `BUILTIN_FORMATS`: the format string Excel uses for
  each built-in id from 0 to 163, as Excel for Mac reports it in en-US. Id 14, which Excel writes
  for typed dates, is `m/d/yy` (a typed date shows `1/1/24`); openpyxl's table has `mm-dd-yy` there
  and differs at 44 and 47 too.
- Glyph tables for Calibri and Aptos Narrow at 18, 20 and 24 points in four styles, measured
  in Excel. Text at those sizes is measured exactly, and the sizes between scale from the
  nearest of them instead of from 16 points.
- `vertical_metrics(font=None)` and `VerticalMetrics`: where Excel draws a face's text in a
  cell (the baseline from the top and from the bottom, the line pitch, the cap height and the
  descender), for Calibri and Aptos Narrow at nine sizes from 9 to 24 points (captured from
  Excel's screen).
- `show_zeros=False` on `format_value`, `format_cell` and the `NumberFormat` methods, for a
  sheet that hides zeros (`showZeros="0"`): a number equal to 0 shows nothing under a format
  without a zero section, as Excel shows it (captured from Excel).
- `row_metrics(normal_font=None, *, cell_fonts=(), wrapped=())` and `RowMetrics`: the height
  Excel gives a row without a stored height, from its Normal font, its cells' fonts and its
  wrapped lines, for Calibri and Aptos Narrow at nine sizes from 9 to 24 points (captured from
  Excel).

### Changed
- A line feed and a tab in text measure as a space, and a carriage return as nothing (CR LF
  is one space), as Excel fits and fills them; they measured as a digit before. Fits, `#`
  counts and fill counts of texts holding them change (captured from Excel).
- A column's padding grows with the Normal font's digit width: 5 points up to a digit width
  of 8 (Calibri 16) and 7 from 9 to 12 (Calibri 18 to 24), `2 * ceil(MDW / 4) + 1`. Columns,
  budgets and General's reduction in workbooks with a Normal font of 18 points or more change;
  the earlier sizes are as before.
- One more known deviation, listed in `QUIRKS.md`: a file column width of 10.7109 at a 24-point
  Normal font (a digit width of 12) is 129 points in Excel, one more than the 128 that ECMA-376's
  formula, which the package follows, gives.
- The expected outputs are captured from Excel for Mac 16.115 under Microsoft 365 (Excel's
  standard font there is Aptos Narrow 12). Every suite matched its earlier capture from Excel
  16.114 under Office Home & Business 2021, so no rendering changed.

## [0.3.0] - 2026-11-03

### Added
- `text_function(value, format_string, *, date1904=False, quirks=None)` and
  `NumberFormat.text_function`, what Excel's `TEXT` function returns: a blank is 0, an error passes
  through, a refused format or a `#` run is `ExcelError.VALUE`, and the empty format gives the
  empty text for a number and `-` for a negative one.
- `column_metrics_from_points(points, normal_font=None)`, the column of a width in points. A merged
  cell formats as one column of the sum of its columns' points, with a single padding of 5, and a
  hidden column counts as 0 (suites `merged11`, `merged14`).
- The Buddhist-year code: `b` and `bb` show the year's last two digits and `bbb` and longer all
  four, in either case (`abc` with 12.5 shows `a43c`); after a `[$...]` tag they are the plain
  year. The era code `g`, empty in en-US. The calendar prefixes `b1` and `b2`, which print
  nothing. Other calendars are localization, which stays out of scope. Without a width the code
  shows the Buddhist year, as the sheet and `TEXT` do; Excel's clipboard alone gives the plain year,
  a known deviation for that medium, not modeled.

### Changed
- The formula engine is named `xlrecalc` throughout the documentation. xlformat keeps
  `ExcelError`; `xlrecalc` has its own `ErrorValue`, which compares equal to it.
- The empty string is ordinary text, as in Excel: `@" units"` with `""` shows ` units`,
  `"pos";"neg";"zero";"text"` shows `text` and `@*-` fills a column. It rendered nothing. A blank
  cell is `None`, which still does. Evidence: cells holding `=""` (suite `empty_text`).
- More formats raise `FormatError`, because Excel refuses to open them: `n` or `N` outside quotes
  (`0 n`), `E` without a sign and digits (`E`, `yyyy E+`), `b` or `g` with digit placeholders
  (`0b`, `g0`) or `@` (`@b`), a format ending in a lone code `B` (`0;B`), a `b1` or `b2` after
  other codes or with digit placeholders, and any other digit after `b` (`b3`). They rendered
  before. Evidence: one workbook per form, `capture/letters.py` (59 of the 73 refused forms
  captured there were new to the parser).
- A fraction's numerator shows a `#` run above 32767 with a fixed denominator, as in Excel (`?/10`
  with 3276.8, `?/10%` with 50), and from 2147483647 with a free one. Those values rendered the
  fraction. Evidence: suite `fraction_percent`.
- `text_width` and `glyph_widths` give whole points, and fit and fill decisions use them, as Excel
  does: ten `W` at Calibri 11 measure 100, not 101, and `*W0` holds as many as whole points allow.
  Autofit alone counts the tenth some wide glyphs carry. Evidence: suites `advance_tenths11`,
  `advance_tenths12`.

### Deprecated
- `font=` on `file_column_metrics` and `column_metrics`, which names the workbook's Normal font
  there and the cell's font in the format functions: pass `normal_font=`. A second positional
  argument to `column_metrics` keeps working and means the Normal font. `font=` warns with a
  `DeprecationWarning` and goes away in 1.0; passing both raises `ValueError`.

### Fixed
- A point and one to three zeros after any date or time code are fractions of a second, as in
  Excel: `[s].00` raised `FormatError`, and so did `[h].00`, `yyyy.00` and `s x.00` (suite
  `elapsed_decimals`). Beside an elapsed code `%`, `AM/PM` and `/` before a digit now raise it.
- A number through `@`, `[Red]General` or `General;General` shows nothing in a column too narrow
  for one `#`; only the plain `General` shows one `#`. A negative through such a format with less
  than one character beside its sign shows `0` or `#` by its magnitude, as captured.
- A huge value no longer raises under a fraction or elapsed format: `# ?/?` with 1e100 raised
  `decimal.InvalidOperation`, and `[h]` and `?/?%` with the largest double raised
  `OverflowError`. Their digits past 15 print as zeros, as in Excel.
- A clock section reached as the negative section shows a `#` run for a negative (`0;yy` with
  -0.5), as in Excel; it showed the magnitude's date.
- `General` in a date section reduces at a width like a General among literals.
- General keeps four mantissa decimals, not five, from an exponent magnitude of 99 (Excel shows
  `2.2251E-308` and `1.2346E+99`), and counts such an exponent as three digits when it reduces at
  a width. A negative with no room for a scientific form shows `-0` where that fits and a `#`
  run where it does not.
- A number below the smallest normal double is zero, as in Excel, which has no subnormal
  numbers (`1e-310` under General shows `0`).
- `ColumnMetrics.budget` is 0 for a column under 5 points instead of negative
  (`file_column_metrics(0)` gave -5). A column of no width has a `width` of 0, which
  `column_width` refuses with `ValueError`.

## [0.2.0] - 2026-10-28

### Added
- `file_column_metrics` converts a column width as a file stores it (`<col width>`, or the
  `<sheetFormatPr>` default for a column without one) into the column Excel for Mac lays out,
  and `column_metrics` does the same for a Column Width dialog number. Both return a
  `ColumnMetrics` with the width in dialog units (what `column_width` takes), the width in
  points, the budget of a number, the digit width, and the text edges (provisional values from
  Excel's print layout). A column openpyxl leaves without a width is 8 units in Excel for Mac,
  and one it writes as 8.43 is 7.67.
- `normal_font` on `format_value`, `format_cell` and `NumberFormat.format` / `format_cell`: the
  workbook's Normal font, which sets the column's units, when the cell's font (`font`) differs;
  it defaults to `font`. `Font(name, size, bold, italic)` names a font.
- Text measurement as Excel for Mac does it: `text_width`, `glyph_widths` (per character, for
  runs), `digit_width`, `overhang` (an italic face's slant) and `measured_fonts()`, all taking
  `font=` like the format functions.
- `ExcelError`, every error value current Excel documents (`#DIV/0!`, `#N/A`, ... `#SPILL!`,
  `#CALC!`, `#TIMEOUT!`), accepted as a value: the error's text under any format, centered, in
  the font's color, and a `#` run at a width too narrow for it. An unlisted text shaped like an
  error code is accepted too, so a newer Excel's error renders.
- Glyph tables for bold, italic and bold italic Calibri and for Aptos Narrow in all four styles,
  each at 9, 10, 11, 12, 14 and 16 points, measured in Excel for Mac. An italic cell's text area
  is a point or two smaller, as in Excel.

### Fixed
- Excel mode: a column too narrow for one `#` shows nothing for a number that does not fit
  (the General format still shows one `#`), and dialog widths below one unit have Excel's
  width in points.
- A `#` run is at most 255 characters, and a number or text that would exceed 255 characters,
  with its `*` fill or without a width, shows a `#` run, as in Excel.
- `FormattedCell.align` is `left` for a number under a format with only a text section, such
  as `@`, as Excel aligns it; it was `right`.
- With a width, a negative that `General` reduces to zero shows `0`, not `-0`, under any General
  other than the plain format (`[Red]General`, `@`, a General section among others).
- Excel mode: `General` at fractional column widths. When no shortened form fits by
  characters, Excel shows the shortest form if its glyphs fit (`1E+06` in a column of 4.67
  units); among literals, a nearly full column shows `0` for a small value and the `#` run
  otherwise; a leading minus costs its own glyph width (half a digit at Calibri 11 only).
  Checked against 52,084 new width rows at every whole-point column width.

### Changed
- Faster and smaller: the four-section accounting format compiles in 42.5 µs (61.9 in 0.1),
  Excel mode with a cell font renders in about 6 µs (10), and a compiled format retains about
  1.1 KiB (3). No rendering changed: every captured row renders byte for byte as before.
- Tested against 526,729 rows in 101 suites captured from Excel 16.114 for Mac (en-US), with
  the 2023 capture, plus Excel's alignment from its PDF export and what its repair does to
  formats it refuses: a refused format becomes `General` in its cell only. Every row passes; no
  known deviations.

### Known limits
- Excel mode bundles Calibri and Aptos Narrow; other sizes are scaled from the nearest
  measured size, and other fonts raise `LookupError`. Widths are those of Excel for Mac;
  Windows Excel is not measured.
- The 255-character limit is taken from Excel's scripting interface, and the text edges in
  `ColumnMetrics` from its print layout; neither is yet checked on screen.
- Where an error type shared with the other sheetmill packages lives is provisional.

## [0.1.0] - 2026-10-27

First release.

### Added
- `format_value(value, format_string)` returns the text Excel displays; `format_cell` returns
  a `FormattedCell` with the text, the width-less text, the section color, the default
  alignment, the `*` fill position and whether the value overflowed. `NumberFormat.parse`
  compiles a format once (cached) and exposes `format`, `format_cell`, `is_date`, `is_text`,
  `is_general` and the sections.
- Values: `int`, `float`, `Decimal`, `bool`, `str`, `None`, `date`, `datetime`, `time` and
  `timedelta`. The 1900 and 1904 date systems (`date1904=True`).
- Every section kind: numbers with grouping, scaling, percent and literals; `General`;
  scientific; fractions with free and fixed denominators; dates, times and elapsed time;
  text; up to four sections with conditions. Format strings Excel refuses to open from a file
  raise `FormatError`.
- Section colors by name and `Color1` to `Color56`; `DEFAULT_PALETTE` maps them to `RRGGBB`.
- Width in two modes. Character mode (`width`) counts characters for terminals and plain
  text. Excel mode (`column_width`, `font`) measures glyphs as Excel for Mac does, for `#`
  overflow, `*` fills and `General` digit reduction, with Calibri measured at 9, 10, 11, 12,
  14 and 16 points. A custom `measure` can replace the character count.
- Three switchable Excel quirks, all on by default: `leap_year_1900`,
  `fifteen_digit_precision` and `fraction_denominators`; `Quirks.STRICT` turns them off.
- Tested against 270,549 rows in 30 suites: 180,869 captured from Excel 16.114 for Mac
  (en-US), and the 89,680 rows of a 2023 capture, which Excel 16.114 reproduces exactly. Every
  row passes; no known deviations.

### Known limits
- Excel mode bundles Calibri only; other Calibri sizes are scaled from the nearest measured
  size, and other fonts raise `LookupError`.
- Expected outputs come from Excel for Mac. Month and day names are English; locale tags are parsed but
  not applied.
- Error values such as `#N/A`, conditional formatting and cell styles beyond the format string
  are not handled.

[Unreleased]: https://github.com/sheetmill/xlformat/compare/v0.19.0...HEAD
[0.19.0]: https://github.com/sheetmill/xlformat/releases/tag/v0.19.0
[0.18.0]: https://github.com/sheetmill/xlformat/releases/tag/v0.18.0
[0.17.1]: https://github.com/sheetmill/xlformat/releases/tag/v0.17.1
[0.17.0]: https://github.com/sheetmill/xlformat/releases/tag/v0.17.0
[0.16.0]: https://github.com/sheetmill/xlformat/releases/tag/v0.16.0
[0.15.0]: https://github.com/sheetmill/xlformat/releases/tag/v0.15.0
[0.14.0]: https://github.com/sheetmill/xlformat/releases/tag/v0.14.0
[0.13.0]: https://github.com/sheetmill/xlformat/releases/tag/v0.13.0
[0.12.0]: https://github.com/sheetmill/xlformat/releases/tag/v0.12.0
[0.11.0]: https://github.com/sheetmill/xlformat/releases/tag/v0.11.0
[0.10.0]: https://github.com/sheetmill/xlformat/releases/tag/v0.10.0
[0.9.0]: https://github.com/sheetmill/xlformat/releases/tag/v0.9.0
[0.8.0]: https://github.com/sheetmill/xlformat/releases/tag/v0.8.0
[0.7.0]: https://github.com/sheetmill/xlformat/releases/tag/v0.7.0
[0.6.0]: https://github.com/sheetmill/xlformat/releases/tag/v0.6.0
[0.5.0]: https://github.com/sheetmill/xlformat/releases/tag/v0.5.0
[0.4.1]: https://github.com/sheetmill/xlformat/releases/tag/v0.4.1
[0.4.0]: https://github.com/sheetmill/xlformat/releases/tag/v0.4.0
[0.3.0]: https://github.com/sheetmill/xlformat/releases/tag/v0.3.0
[0.2.0]: https://github.com/sheetmill/xlformat/releases/tag/v0.2.0
[0.1.0]: https://github.com/sheetmill/xlformat/releases/tag/v0.1.0
