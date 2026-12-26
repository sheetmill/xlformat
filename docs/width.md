# Width

Excel decides what a cell shows from the column width: a `*` fill repeats to the edge, a number
or date that does not fit becomes a run of `#`, and `General` drops digits before it overflows.
xlformat applies the same rules in one of two modes.

## No width

Without a width, the result is what copy and paste from Excel gives: `*` fills add nothing,
`_x` pads add one space, `General` uses up to eleven characters, and a value a section cannot
show is 255 `#`.

## Character mode: `width`

`width` is a number of characters. It suits terminals and fixed-width text.

```python
>>> from xlformat import format_value
>>> format_value(1234567.891, "General", width=7)
'1234568'
>>> format_value(12345678, "General", width=5)
'1E+07'
>>> format_value(1234.5, "0.00*-", width=12)
'1234.50-----'
>>> format_value(-1, "m/d/yy", width=8)
'########'
>>> format_value("Hello World", "@", width=3)
'Hello World'
```

Text never overflows; clipping or spilling it into the next cell is the caller's job. Text
through a section whose `*` fill follows it is the exception, as in Excel. Character mode is
its own contract, not an approximation of Excel: a `#` run is always `width` long, and a value
fits when its character count does.

## Excel mode: `column_width` and `font`

`column_width` is the number from Excel's Column Width dialog. The text is measured with the
glyph widths of `font`, as Excel measures it on the platform asked for (Excel for Windows by
default, Excel for Mac with `platform="mac"`), so the result matches the sheet character for
character, including the number of `#` and fill characters. The rules are the same on both; the
Mac measures in whole points and Windows in whole pixels. Most examples from here to
[Excel for Windows](#excel-for-windows) pass `platform="mac"`, whose whole points make the
arithmetic easy to follow; that section gives the Windows numbers.

```python
>>> format_value(1000, "#,##0.0", width=6)
'######'
>>> format_value(1000, "#,##0.0", column_width=6, platform="mac")
'1,000.0'
>>> format_value(1234.5, "0.00*-", column_width=12, platform="mac")
'1234.50-----------'
>>> format_value(1234.5, "0.00*-", column_width=12, font=("Calibri", 14), platform="mac")
'1234.50---------'
```

`font` is the cell's font: a name, a `(name, size)` pair or a `Font`; the default is
`("Calibri", 11)`, the Normal style openpyxl writes. On the Mac, 27 families
(`measured_fonts(platform="mac")`) are measured in regular, bold, italic and bold italic at any
size (captured to 192 points and, by autofit, at 383, 397 and 409; the sizes between by the same
rule, their fit and `#` decisions captured to 318), a half size as the whole size it rounds to,
half up (10.5 as 11), as Excel for Mac does. A few names Excel resolves to a measured face
measure as it (`font_substitutes()`); another font raises `LookupError`, and `fallback_font` gives
the face Excel draws for it (see *Fonts a platform lacks* below). An italic face's slant reaches
past its glyphs, so a cell in italic holds a point or two less than an upright one, as in Excel.

Excel sizes a column by the digit width of the workbook's Normal font and measures a cell's text
in the cell's own font. When the two differ, pass the Normal font as `normal_font`; it defaults
to `font`. A reader of a workbook passes the cell's font and the workbook's Normal font.

```python
>>> from xlformat import Font
>>> format_value(88888888, "0", column_width=8, font=("Calibri", 14), platform="mac")
'88888888'
>>> format_value(88888888, "0", column_width=8, font=("Calibri", 14), normal_font=Font("Calibri", 11), platform="mac")
'######'
```

The first column is 8 units of a 7-point digit (61 points), the second 8 units of a 6-point
digit (53 points), in which eight 7-point digits do not fit.

## Columns read from a file

A file stores a column's width as `<col width>`, which is not the dialog number, and a column
without a `<col>` entry takes its width from `<sheetFormatPr>`. `file_column_metrics` converts
either into the column Excel lays out; its `width` is what `column_width` takes.

```python
>>> from xlformat import file_column_metrics
>>> file_column_metrics(platform="mac")
ColumnMetrics(width=8.0, points=53.0, budget=48.0, left_inset=3.0, right_inset=2.0, digit_width=6.0, file_width=8.83203125)
>>> file_column_metrics(8.43, platform="mac").width
7.666666666666667
>>> format_value(12345678, "0", column_width=file_column_metrics(8.43, platform="mac").width, platform="mac")
'#########'
>>> format_value(12345678, "0", column_width=8.43, platform="mac")
'12345678'
```

The other way, `file_width` is the `<col width>` Excel stores for a column when it saves the
file: a program that sets a width the way the Column Width dialog does writes it, and Excel shows
the dialog number again (`CAPTURING.md` §2 item 103, captured on both platforms):

```python
>>> from xlformat import column_metrics
>>> column_metrics(10, ("Calibri", 11)).file_width
10.7109375
>>> column_metrics(10, ("Calibri", 11), platform="mac").file_width
10.83203125
>>> file_column_metrics(10.7109375, normal_font=("Calibri", 11)).width
10.0
```

A column openpyxl leaves without a width is 8 units in Excel for Mac (53 points at Calibri 11),
and one it writes as `8.43` is 7.67 units (51 points), narrower than the 8.43 of the dialog,
which is 56 points. `file_column_metrics` takes `base_col_width` and `default_col_width` from
`<sheetFormatPr>` and `normal_font`, the workbook's Normal font (`font` is its deprecated name
there). `column_metrics` gives the same record for a dialog width. `budget` is what a number
may take, 0 in a column under 5 points; a column of no width has a `width` of 0, which
`column_width` refuses with `ValueError`. `left_inset` is where left-aligned text in the Normal
font starts, from the cell's left boundary (its gridline and `ceil(digit_width / 4)` screen units
of clear space), and `right_inset` where right-aligned text ends, before the right boundary (the
clear space); a cell in another font has its own, from `text_insets`:

```python
>>> from xlformat import text_insets
>>> text_insets(("Calibri", 24), platform="mac").left
4.0
```

A merged cell formats as one column of the sum of its columns' points, with a single padding, and
a hidden column counts as 0. `column_metrics_from_points` makes that column:

```python
>>> from xlformat import column_metrics_from_points
>>> points = sum(file_column_metrics(w, platform="mac").points for w in (2, 2, 2))
>>> points
36.0
>>> merged = column_metrics_from_points(points, platform="mac")
>>> merged.width, merged.budget
(5.166666666666667, 31.0)
>>> format_value(12345, "0", column_width=merged.width, platform="mac")
'12345'
>>> format_value(12345678, "0", column_width=merged.width, platform="mac")
'######'
```

How Excel measures, as reproduced here:

- A column `w` units wide is `round(MDW · w + P)` points, MDW being the width of a digit in the
  Normal font: 5 points at 9 and 10, 6 at 11 and 12, 7 at 14, 8 at 16, 9 at 18, 10 at 20 and 12
  at 24, in Calibri and Aptos Narrow alike (Arial: 5, 6, 6, 7, 8, 9, 10, 11 and 13). `P` is the
  padding, `2 · ceil(MDW / 4) + 1`: 5 points for a digit width up to 8, 7 for 9 to 12, 9 for 13. The text gets `MDW · w`. Below one unit a column is
  `round(w · (MDW + P))` points.
- A `<col width>` of `w` is `trunc((256 · w + trunc(128 / MDW)) / 256 · MDW)` points, the formula
  of ECMA-376 with the digit width in points and `w` first truncated to 1/256.
- A text measures the sum of its glyphs' advances, each rounded half up to whole points from the
  face's units per em (`u · S / E`; on Windows whole pixels at the size's ppem), so a Calibri
  hyphen is 3 points at 11 and 4 at 12 while a digit is 6 at both.
- A number fits when its measure is at most the budget. Otherwise it becomes as many `#` as fit,
  none in a column too narrow for one (`General` still shows one) and at most 255.
- A `*` fill repeats as many times as fit in what is left. A number or text that would exceed 255
  characters with its fill shows a `#` run instead.
- `General` is the exception: Excel reduces it by characters against the width in units, one per
  character and a leading minus by its own width (half a digit at Calibri 11), not by glyph
  widths. When no shortened form fits, the shortest one shows if its glyphs fit.

## Rows

Two functions give the height of a row Excel fits. `autofit_height` takes the cells themselves,
their texts, fonts and wrapping, and is the one to call for a sheet. `row_metrics` takes only fonts
and counts of lines, for a caller that lays out text itself, and also gives the row's parts and the
descent a file stores. `row_font`, on both, is for a row that has a style of its own.

Excel fits a row without a stored height to what it holds when it opens a file. `row_metrics`
gives that height for the workbook's Normal font, the fonts of the row's other cells and the
cells with wrapped text, each as `(font, lines)` with `None` for the Normal font:

```python
>>> from xlformat import row_metrics
>>> row_metrics(platform="mac")
RowMetrics(height=15.0, font_height=15.0, line_height=16.0, accounting_height=0.0, file_descent=0.2)
>>> row_metrics(cell_fonts=[("Calibri", 14)], platform="mac").height
19.0
>>> row_metrics(wrapped=[(None, 3)], platform="mac").height
48.0
>>> row_metrics(("Calibri", 14), wrapped=[(("Calibri", 9), 2)], platform="mac").height
28.0
>>> row_metrics(("Times New Roman", 12.5), platform="mac").height  # a half size takes the next whole one
17.0
```

A row holds the largest ascent and the largest descent of its fonts, and bold or italic changes
nothing. Faces of one family split their heights alike, so such a row is as tall as its tallest
font; Arial's descent is smaller, so Arial 11 beside Calibri 10, both 14 points, makes 15. Each
wrapped line takes its font's height plus one point, so a single wrapped line makes a Calibri 11 row
16 points; when the Normal font or another cell's font in the row is larger, a smaller font's
wrapped text takes up to a few points more. `row_metrics` takes each wrapped cell's line count;
`wrap_lines` gives the lines and `autofit_height` the row from the cells' texts (below). On the Mac
every measured font has rows at every size from 1 to 72 points, half sizes included: 21 faces by one
rule each, and Arial Black, Candara, Comic Sans MS, Consolas, Haettenschweiler and Impact by a
height and an ascent captured at each half size; MS Sans Serif is Times New Roman's row. Below 7.5
points a face's descent is at most 2 points, so a small font beside a larger one adds little:
Calibri 2 beside Calibri 9 is 12 points. Any other face or size raises `LookupError`. A face's name
matches ignoring case, as in Excel. Several cells with wrapped text in one row are a combination not
yet captured: the row takes the tallest of them.

```python
>>> row_metrics(("Arial Black", 20), platform="mac").height
31.0
>>> row_metrics(("Calibri", 1), cell_fonts=[("Calibri", 9), ("Calibri", 2)], platform="mac").height
12.0
```

`file_descent` is the `x14ac:dyDescent` Excel stores on the row when it saves the file: the row's
largest part below the baseline, in twentieths of a pixel on Windows and of a point on the Mac,
where it counts the point below the text too. The Normal font alone gives the sheet's own value.
Excel for Mac stores none at all in a workbook whose cells use a font below 6 points, so a program
writing for the Mac checks its fonts' sizes before writing it.

```python
>>> row_metrics(("Aptos Narrow", 12), cell_fonts=[("Calibri", 24)], platform="mac").file_descent
0.35
>>> row_metrics(cell_fonts=[("Calibri", 24)]).file_descent, row_metrics().file_descent
(0.5, 0.25)
```

A row beside a thick border is a device unit taller for each mark Excel stores on it: `thickBot`
on the row above a thick, double or medium edge, and `thickTop` on the row below a thick or double
one. `thick_top` and `thick_bottom` take the marks; on opening a file Excel fits by them, not by
the borders.

```python
>>> row_metrics(thick_bottom=True).height
15.75
>>> row_metrics(platform="mac", thick_top=True, thick_bottom=True).height
17.0
```

A `thickBot` mark is also stored below the baseline: `file_descent` is 0.05 higher (a device unit
in twentieths); `thickTop` adds nothing there.

```python
>>> row_metrics(thick_bottom=True).file_descent, row_metrics(thick_top=True).file_descent
(0.3, 0.25)
```

A row with a style of its own (`<row s customFormat>`) counts the style's font where a row without
one counts the Normal font, since its cells without a record take it; `row_font` takes that font.
Such a row can be lower than the sheet's default row, and its marks add to its own fit. Column
widths, wrapping and a cell whose font is `None` stay in the Normal font. A whole row given an
8-point style with a medium bottom edge, under the Mac's Aptos Narrow 12, against a cell in the
same font:

```python
>>> from xlformat import RowCell, autofit_height
>>> cell = [RowCell("Hxg", ("Aptos Narrow", 8))]
>>> normal = ("Aptos Narrow", 12)
>>> autofit_height(cell, normal_font=normal, row_font=("Aptos Narrow", 8), platform="mac",
...                thick_bottom=True)
12.0
>>> autofit_height(cell, normal_font=normal, platform="mac", thick_bottom=True)
17.0
```

Text turned to an angle is not fitted to the column: Excel shows the width-less rendering, with its
`_x` padding, without fills and never as `#`, so a caller formats angled cells without a width.
The capture turns text 15, 30, 45, 60, 75 and 90 degrees and -45 and -90.

`vertical_metrics` gives where Excel draws a face's text within the row, in sheet points, as
the screen shows it:

```python
>>> from xlformat import ink_metrics, vertical_metrics
>>> m = vertical_metrics(("Calibri", 11), normal_font=("Calibri", 11), platform="mac")
>>> m.baseline_from_top, m.baseline_from_bottom
(12.0, 3.0)
>>> ink = ink_metrics(("Calibri", 11), platform="mac")  # measured: the ink of "H" above and "g" below
>>> ink.cap_height, ink.descender
(7.0, 2.0)
>>> vertical_metrics(("Calibri", 9), platform="mac").baseline_from_bottom  # its own: a Calibri 9 Normal font
2.0
>>> vertical_metrics(("Calibri", 9), normal_font=("Calibri", 11), platform="mac").baseline_from_bottom
3.0
>>> m.line_pitch, m.line_height
(15.0, 16.0)
```

Bottom-aligned text, Excel's default, has its baseline `baseline_from_bottom` above the row's
bottom; top-aligned text has it `baseline_from_top` below the row's top (a row runs from the top
of the gridline above it, which the row's own fill covers, to the top of the next); centered text
sits midway
between the two. Wrapped lines are `line_pitch` apart, the last placed as bottom-aligned text. Bold
and italic place as the regular face. The workbook's Normal font moves text in two ways.
Bottom-aligned text sits at least the Normal font's `baseline_from_bottom` up (Calibri 9 and Arial
9 to 11 have 2 points of their own and sit 3 up in a Calibri 11 workbook); pass the workbook's
Normal font as `normal_font` and `baseline_from_bottom` includes this. Wrapped text in a face with
a smaller `line_inset` than the row's other unwrapped fonts sits that difference higher, the extra
height `row_metrics` gives the row lying below the text; that one is the caller's to apply, since
it depends on every font in the row. The fields are the
distances Excel shows; the ascent and the descent are not split from the cell's insets.

`rule_metrics` gives where Excel draws a face's underlines and strikethrough, in sheet points from
the baseline, at a zoom (positions move in steps of a screen point). A double underline's first
line moves up until the double ends above the accounting underline, so in Calibri 11 it sits on
the baseline:

```python
>>> from xlformat import rule_metrics
>>> r = rule_metrics(("Calibri", 11), platform="mac")
>>> r.underline_top, r.underline_thickness, r.accounting_top, r.strikethrough_top
(1.0, 1.0, 3.0, 3.0)
>>> r.double_top, r.double_thickness, r.double_gap
(0.0, 1.0, 2.0)
>>> rule_metrics(("Calibri", 36), zoom=200, platform="mac").underline_thickness
2.0
```

### Fitting a row to its cells

`autofit_height` gives the height Excel fits a row without a stored height to when it opens a file:
each cell's text and font, wrapped text broken into lines by autofit's measure, text turned to 90
degrees by its width, superscripts and subscripts by their own parts (`CAPTURING.md` §2 item 105):

```python
>>> from xlformat import Font, RowCell, autofit_height
>>> autofit_height([RowCell("wrapped wrapped", wrap=True, column_width=8)], platform="mac")
32.0
>>> autofit_height([RowCell("wrapped wrapped", wrap=True, column_width=8.43)])
30.0
>>> autofit_height([RowCell("Rotated text here", ("Calibri", 9), rotation=90)], platform="mac")
70.0
>>> autofit_height([RowCell("HHH", Font("Calibri", 11, vert_align="superscript"))])
17.25
```

`wrap_lines` gives the lines themselves, as Excel wraps a text at a column width, each with its
`autofit_width`: the column Excel's AutoFit gives a wrapped cell is its widest line as wrapped at
the column's current width. `autofit_height` counts these lines. On the Mac a line is measured in
whole points a character, where `autofit_width` sums a text with a tab, a carriage return or a
character outside ASCII unrounded, so such a line can wrap though its `width` fits the column. When those lines would need a row
taller than Excel's 409.5-point maximum, AutoFit widens the column to the narrowest width at which
they fit under it; `autofit=True` gives the lines laid out so.

```python
>>> from xlformat import wrap_lines
>>> [line.text for line in wrap_lines("the quick brown fox jumps over the lazy dog", 10, platform="mac")]
['the quick', 'brown fox', 'jumps over', 'the lazy dog']
>>> max(line.width for line in wrap_lines("the quick brown fox jumps over the lazy dog", 10, platform="mac"))
60.0
>>> wrap_lines("first line\n\nthird", 10, platform="mac")[1]
WrappedLine(text='', width=0.0)
```

The caller decides which cells count, as Excel does: a cell merged across rows counts in no row,
one merged across columns counts its font but not its lines (pass `wrap=False`).

## Fitting a column to its cells

Excel sets a column's width in several ways, each with a function of its own:

| What happens in Excel | Call |
|---|---|
| AutoFit: a double-click on the column's edge, or AutoFit Column Width | `autofit_width` for each cell of the column, and take the widest |
| A number is typed into a cell too narrow for it | `typed_width`, which gives the new width, or `None` when the column stays |
| A pivot table fits the column of its row labels | `pivot_label_width` for each label, and take the widest |
| A double-click on a pivot value (Show Details) makes a sheet with a table | `show_details_widths`, for the table's columns at once |

For rows, `row_metrics` and `autofit_height` are under [Rows](#rows). Every result is in points:
`column_metrics_from_points(points, normal_font)` turns one into Column Width units and the width a
file stores. Pass the workbook's Normal font as `normal_font` and the cell's own as `font`. Left out,
`font` is Calibri 11 in `autofit_width`, and the Normal font in `typed_width` and
`pivot_label_width`; `show_details_widths` takes the Normal font alone.

`autofit_width` measures one cell:

```python
>>> from xlformat import autofit_width, column_metrics_from_points
>>> column = [autofit_width(text) for text in ("Region", "Northeastern territory")]
>>> column, round(column_metrics_from_points(max(column)).width, 2)
([37.5, 110.25], 20.29)
>>> autofit_width("0" * 20, platform="mac"), autofit_width("0" * 20, platform="windows")
(129.0, 112.5)
```

Four things about the cell change the answer:

| The cell | Pass |
|---|---|
| is formatted | the `autofit_text` of `format_cell`, not its `text` |
| has Wrap Text on and holds text | `wrap_at`, the column's current width in Column Width units |
| shows a filter button and holds text | `drop_down=True` |
| holds a number under plain `General` | `general_number=True`, and with Wrap Text on any `wrap_at` |

### Formatted cells

A formatted cell's `autofit_text` is the text to measure: autofit takes the blank a `?` leaves as
a `0` (an accounting zero's `"-"??` is three characters wide, not a dash and two spaces), and a `_x` pad as wide as `x`,
where the cell, its fill and its `#` decision take it as one space (`full_text`), and leaves fills
out (`CAPTURING.md` §2 item 108):

```python
>>> from xlformat import format_cell
>>> cell = format_cell(1234.5, "#,##0.00_);(#,##0.00)")
>>> cell.full_text, cell.autofit_text
('1,234.50 ', '1,234.50)')
>>> autofit_width(cell.autofit_text, platform="mac")
52.0
```

### Wrapped cells

By default the cell does not wrap, as in Excel, and the whole text is one line, its line breaks
among it. For a cell with Wrap Text on, pass `wrap_at`, its column's current width in Column Width
units: Excel fits the widest line the text has at that width, so the answer depends on it. Without
it a text with line breaks gives a column wide enough for all its lines end to end. Numbers and
dates never wrap: leave `wrap_at` out for them, except with `general_number`, where it says that
the cell wraps and the digits keep their own widths.

```python
>>> autofit_width("first line\nthe second line")
123.75
>>> autofit_width("first line\nthe second line", wrap_at=30)
77.25
>>> autofit_width("first line\nthe second line", wrap_at=12)
56.25
```

### Filter buttons

A cell that draws a drop-down button, an AutoFilter header, a table's header or a pivot table's
`Row Labels` and `Column Labels`, fits its text plus the button: `drop_down=True` adds 16 pixels on
Windows and 15 points on the Mac. A table's header is measured bold, as its style draws it. Excel
makes that room for a text only: leave `drop_down` out for a number or a date.

```python
>>> autofit_width("Row Labels"), autofit_width("Row Labels", drop_down=True)
(57.0, 69.0)
>>> autofit_width("Row Labels", platform="mac", drop_down=True)
72.0
```

### Numbers under General

A number shown under the plain `General` format takes more room than its text: Excel's autofit
counts each digit and the decimal point as the font's widest digit, and an exponent's minus as a
plus. Pass `general_number=True` for one; without it the column comes out narrower than Excel's.
Text, and a number under any other format (`0.00`, `General" kg"`), keeps its characters' widths.

```python
>>> autofit_width("33.33333333"), autofit_width("33.33333333", general_number=True)
(60.75, 63.0)
```

### What autofit measures

`autofit_width` is the column width Excel's autofit gives one line of text: its advances (on
the Mac a text holding a non-ASCII glyph summed unrounded), the padding, and a long-text bonus
of a point from 15 widths of the Normal font's digit and one more every 5 (on Windows a pixel
from 12 and one more every 4). On the Mac an ASCII text in the workbook's Normal font sums its
advances unrounded at large sizes (Calibri from 286 points, every other proportional face at 383
and above), where cell fonts round each glyph; below 6 points it measures every face as Times New
Roman in the cell's style (every captured text from 1 to 5.5 points matches; only autofit is
captured there, and the format functions measure the cell's own face).

## Measuring text yourself

The measure behind Excel mode is public, for layout that has to agree with it: spilling text
into the next column, wrapping, indents.

```python
>>> from xlformat import digit_width, glyph_widths, text_width
>>> text_width("1,000.0", platform="mac")
36.0
>>> text_width("Hello World", ("Calibri", 14), platform="mac")
66.0
>>> glyph_widths("W i", Font("Calibri", 11, italic=True), platform="mac")
(10.0, 2.0, 3.0)
>>> digit_width(("Aptos Narrow", 16), platform="mac")
8.0
```

`text_width` is the sum of the whole advances, the number every fit decision uses;
`glyph_widths` gives the whole advance of each character, for measuring runs of a text;
`digit_width` is the width of one column unit (and one indent level) for a Normal font;
`overhang` is how far an italic face reaches past its advances on each side; `measured_fonts`
lists the fonts measured, and `font_substitutes` the names measured as another face.

## Pivot tables

Excel fits a compact pivot table's first column to its labels with room on their left: the expand
button, and for each level down three spaces and half the button. `pivot_label_width` gives the
whole width, in a table with two row fields or more; `level` counts from 0, the outermost field.
With one row field a label takes no room, and `autofit_width` is its width.

```python
>>> from xlformat import pivot_label_width
>>> label = "Northeastern territory"
>>> autofit_width(label), [pivot_label_width(label, level=k) for k in range(3)]
(110.25, [120.0, 130.5, 140.25])
>>> pivot_label_width(label + " Total", level=1, subtotal=True)
144.0
```

A pivot style may draw outer labels bold: pass the bold font. The label of the outer of two column
fields takes the room of level 0. The button's size follows the workbook's Normal font, in every
measured face from 8 points. On the Mac two cases are not known and raise `LookupError`: a Normal
font under 8 points, and Candara or Consolas from 14 points at a size other than 14, 15, 16, 18, 20
and 24.

Show Details puts the records behind a pivot value on a new sheet, as a table. Excel widens only
the columns whose header needs it, or fits the whole table; `show_details_widths` says which and
gives each column's points. `None` is a column left at the default width, which is the new sheet's:
eight characters in Excel for Windows, ten in Excel for Mac.

```python
>>> from xlformat import show_details_widths
>>> default = file_column_metrics(None).points
>>> show_details_widths(["Region", "Units", "Customer"], default_points=default)
ShowDetailsWidths(fits_table=False, widths=(48.75, None, 61.5))
>>> show_details_widths(["Region", "Quarterly revenue by region"], default_points=default)
ShowDetailsWidths(fits_table=True, widths=(49.5, 151.5))
```

A long text, date or number makes Excel fit the table too. `values` takes each column's values with
their number formats on the new sheet, which keeps short dates, dates with a time and times, and
shows everything else as `General`:

```python
>>> short, long = [("East", "General")], [("Northeastern territory", "General")]
>>> show_details_widths(["Region", "Units"], default_points=default,
...                     values=[short, [(12, "General")]])
ShowDetailsWidths(fits_table=False, widths=(48.75, None))
>>> show_details_widths(["Region", "Units"], default_points=default,
...                     values=[long, [(123456789012, "General")]])
ShowDetailsWidths(fits_table=True, widths=(110.25, 63.0))
```

Mark the columns `bestFit` in the file when `fits_table` is true, as Excel does.

## Numbers typed into a cell

Excel widens a column nobody set the width of when a number typed into it does not fit.
`typed_width` gives the new width in points, or `None` when the column stays:

```python
>>> from xlformat import typed_width
>>> typed_width(123456789012, column_points=default)
63.0
>>> typed_width(1234567.891, column_points=default)  # shown as 1234568
>>> typed_width(1234567.891, "#,##0.00", column_points=default)
61.5
>>> typed_width(1234567.891, column_points=30)  # to 1234567.9
52.5
```

It covers the plain `General` format, every format without `General` in it, logical values and
errors. A format with `General` among other characters (`General" kg"`) shrinks its number, and so
widens a column only for an exponent form that does not fit; for a number between -10,000 and 10,000
under one that is not captured, and `typed_width` raises `LookupError` when the number does not
fit whole. It does too for a font without advances, as the other functions do. A caller can then
leave the column as it is, as Excel does whenever the number fits once shrunk, or take the
widest it could become:

```python
>>> cell = format_cell(1234, 'General" kg"')
>>> autofit_width(cell.autofit_text)
39.0
```

Excel's own answer can depend on the entry before: straight after a number shown with an exponent,
it sometimes widens a column where `typed_width` gives `None`.

## A note's box

When Excel adds a note it draws the note's box at a fixed size, 15 device units right of the cell
and 10 above it, in the sheet's columns and rows. `note_metrics` gives the box as the file stores
it: the anchor's columns, rows and offsets (counting from 0, as the file does) and the box in
points. Rows and columns are passed counting from 1, the sheet's stored widths and heights by
the same numbers.

```python
>>> from xlformat import note_metrics
>>> note_metrics(2, 2, platform="mac")
NoteMetrics(anchor=(2, 15, 0, 5, 4, 13, 4, 14), left=121.0, top=5.0, width=104.0, height=69.0)
>>> note_metrics(1, 1).anchor
(1, 15, 0, 2, 3, 31, 4, 1)
```

## A drawing's place

Excel places a picture it inserts at a cell by walking the sheet's columns and rows in device
units, pixels on Windows and points on the Mac: a column's width in whole units, a row's height
cut to whole units (a stored 33.4 points is 44 pixels on Windows, 12.75 points is 12 on the Mac),
a hidden column or row none. `SheetGrid` holds a sheet's walk, built once from the sheet's stored
sizes; `anchor` gives the picture's two-cell anchor and box in EMUs, the units of a drawing part.
Its corners count from 0, as the file does. A corner lies in the line its position falls in, cut
to whole device units, so a corner on a line's start, or less than a unit past it, is in the first
line starting there: a picture at D5 with column C hidden starts in column C. Its offset stays
exact, past a hidden line's zero size; Excel for Mac instead moves a picture starting so back to
the hidden line's start. A picture that would pass the sheet's last column or row is moved back
to end there.

```python
>>> from xlformat import SheetGrid
>>> grid = SheetGrid(row_heights={3: 33.4}, hidden_columns=[3], platform="windows")
>>> grid.column_left(4), grid.row_top(4)
(96.0, 63.0)
>>> grid.anchor(2, 2, 100, 50)
DrawingAnchor(from_=(1, 0, 1, 0), to=(4, 50800, 3, 25400), left=609600, top=190500, width=1270000, height=635000)
>>> grid.anchor(5, 4, 30, 30).from_
(2, 0, 4, 0)
>>> grid.anchor(5, 4, 30, 30, column_offset=0.25).from_
(2, 3175, 4, 0)
>>> mac = SheetGrid(hidden_columns=[3], platform="mac")
>>> box = mac.anchor(5, 4, 30, 30, column_offset=0.25)
>>> box.from_, box.left
((2, 0, 4, 0), 1346200)
```

## Text in shapes

Excel lays out text in a shape or text box by other measures than a cell's. `text_width(...,
layout="drawing")` gives a line's width, each glyph's advance unrounded at the size given (and
kerned with `kerning=`, the run's `kern` attribute in points); a wrapped box breaks its lines by
it. `vertical_metrics(..., layout="drawing")` gives the layout of the lines: the pitch between
them, the first baseline below the box's top inset edge, and in `line_height` what a line adds to
a box Excel fits to its text, 1.0097 times the pitch, as a fitted box is stored that much larger
than its text, in width as in height. Its screen fields are `None` for a drawing: at zoom 100
Excel places each line on the screen's grid by itself, so the gaps vary down a box.
`drawing_baselines` gives where the lines fall: the box's top inset edge goes to the nearest
device pixel, then each baseline to the grid, whole points on the Mac and pixels on Windows.
Positions are in the sheet's frame, where a row's top is the first pixel row of the gridline
above it: Excel draws the row's fill, and a shape anchored at the row's top, from there.

```python
>>> from xlformat import drawing_baselines, text_width, vertical_metrics
>>> text_width("Total", ("Calibri", 11), platform="mac", layout="drawing")
22.63916015625
>>> m = vertical_metrics(("Calibri", 11), platform="mac", layout="drawing")
>>> round(m.layout_line_pitch, 3), round(m.layout_baseline_from_top, 3), round(m.line_height, 3)
(13.429, 10.332, 13.559)
>>> m.line_pitch is None
True
>>> drawing_baselines(("Calibri", 11), 4, platform="mac")
(10.0, 24.0, 37.0, 51.0)
>>> drawing_baselines(("Calibri", 11), 4, platform="mac", top=30.4)  # the top goes to 30.5
(40.5, 54.5, 67.5, 81.5)
>>> drawing_baselines(("Calibri", 11), 4, platform="windows")
(10.5, 24.0, 37.5, 51.0)
```

The first baseline Excel draws at zoom 100 lies about 1.5% of the size lower than zoom 400 and
200 show it (`layout_baseline_from_top`); `drawing_baselines` uses the zoom-100 value, fitted per
face to the captures. Bold, italic and bold italic place as regular.

The pitch is made of three parts, which `vertical_metrics(..., layout="drawing")` also gives:
`layout_ascent` and `layout_descent`, the room above and below a baseline, and `layout_line_gap`,
the rest, which Excel lays out above each line. They are the face's own numbers, by the rule
Office's text follows on both platforms: the font file's typographic ascender and descender where
the file asks for them (Aptos, Aptos Narrow), else its Windows ascent and descent, and as the gap
what its `hhea` line height exceeds them by. Most faces have no gap; Arial has one, and Times New
Roman has one on Windows, whose file differs, but not on the Mac.

```python
>>> m = vertical_metrics(("Arial", 10), platform="mac", layout="drawing")
>>> round(m.layout_ascent, 3), round(m.layout_descent, 3), round(m.layout_line_gap, 3)
(9.053, 2.119, 0.327)
>>> round(m.layout_ascent + m.layout_descent + m.layout_line_gap, 3), round(m.layout_line_pitch, 3)
(11.499, 11.501)
>>> t = vertical_metrics(("Times New Roman", 10), platform="windows", layout="drawing")
>>> round(t.layout_line_gap, 3), vertical_metrics(("Times New Roman", 10), platform="mac", layout="drawing").layout_line_gap
(0.425, 0.0)
```

## Charts

A chart's value axis writes its labels under General as a cell nine characters wide writes
them, on both platforms, on a vertical axis and a horizontal one alike, whether the axis' format
is its own or linked to its source (as Insert > Chart writes it), its scale automatic or fixed
(`CAPTURING.md` §2 items 162 and 163: every label of 150 axes from 1E-09 to 1E+15 in column and
bar charts, both ways, and of 32 charts under every combination of those properties):

```python
>>> format_value(10_000_000_000, "General", width=9)
'1E+10'
>>> format_value(123456789.5, "General", width=9)
'123456790'
>>> format_value(-3.75e-5, "General", width=9), format_value(0.000025, "General", width=9)
('-3.75E-05', '0.000025')
```

A cell of the default width writes the first as `10000000000`.

## Fonts a platform lacks

Excel draws a font it has no face for in two layers, captured on both platforms (`CAPTURING.md`
§2 item 97). First by name: on the Mac Helv is drawn as Helvetica and Arial MT as Arial, in every
style, and every function here measures them so. Then by a rule for any other name, which
`fallback_font` applies: on the Mac by the style, whatever the font's family class (Times New
Roman in the regular style, Helvetica in bold); on Windows by the family class the file records,
`Font.family` (1 Roman: Times New Roman, 3 Modern: Courier New, 0, 2, 4 and 5: Arial). It raises
`LookupError` where Excel draws a face not measured here: italic on the Mac, and Geneva. On
Windows Helv is drawn as MS Sans Serif, measured in its regular style only (`CAPTURING.md` §2 item
98).

```python
>>> from xlformat import Font, fallback_font, font_substitutes
>>> font_substitutes(platform="mac")
{'Arial MT': 'Arial', 'Helv': 'Helvetica'}
>>> fallback_font(Font("MS Sans Serif", 10), platform="mac").name
'Times New Roman'
>>> fallback_font(Font("P-TIMES", 10, bold=True), platform="mac").name
'Helvetica'
>>> fallback_font(Font("CG Times", 10, family=1), platform="windows").name
'Times New Roman'
>>> fallback_font(Font("Carlito", 11, family=2), platform="windows").name
'Arial'
```

A file without a family class, or with one above 5, is taken as 0, a choice of this package.
`Font` carries no charset: a symbol or Shift-JIS charset draws a face not measured here on
Windows, where the rule gives Arial. A name the captures show drawn otherwise under one family
value is drawn so: CG Times without a family class as Times New Roman.

## Excel for Windows

Excel for Windows, the default (`platform="windows"` or `None`), is measured as Excel
16.0.20527.20196 (Microsoft 365, en-US, 96 dpi) shows it: the same rules in whole pixels, with glyph widths hinted for the screen, so a digit of
Calibri 11 is 7 pixels (5.25 points) and a column is a whole number of pixels. Results stay in points. A column without a
width is rounded up to a multiple of 8 pixels, and a fill stops at 255 characters where the Mac
shows a `#` run. Text is measured in 27 families (`measured_fonts(platform="windows")`: the Mac's
but Helvetica, and MS Sans Serif) in four styles, Courier and MS Sans Serif in their regular style
only, at every ppem to 32, sizes
to 24 and the half sizes between, and at 26, 28, 36, 48 and 72 points, the rest of Excel's font size list.
Another size over 24 is an estimate in most families (*Measured or estimated*, below). Under 8 points Excel measures every family alike, so a 7-point
Arial cell and a 7-point Verdana one show a text the same (`CAPTURING.md` §2 item 144). Row heights and text placement (`row_metrics`,
`vertical_metrics`) cover every measured family, and MS Sans Serif and Courier as the capture
machine draws them, at every size from 1 to 72 points, half sizes included. Excel stops a fitted
row at 409.5 points; `row_metrics` gives the model's height and leaves that limit to the caller.

**Measured or estimated.** Over 24 points a size Excel's list leaves out, such as 32 or 44 (but not 30, 40 and 60 in Arial and Times
New Roman, which are captured), takes the face's own proportions: Excel's width for most texts and within 1% for nearly all. A line of wrapped text
within a pixel of the column's width can then break elsewhere (6% of such rows captured, up to 19% in
the worst family), as none of 2,028 at an ordinary width did. `measured_fonts()` tells the two apart: it
lists the sizes that are not estimates, for `text_width`, `autofit_width`, `wrap_lines` and
`autofit_height` alike.

```python
>>> from xlformat import Font, measured_fonts
>>> def estimated(font):  # on Windows; a font whose family is not listed raises LookupError instead
...     return font.size > 24 and font.size not in measured_fonts(platform="windows")[font.name][font.style]
>>> [estimated(Font("Arial", size)) for size in (11, 28, 32)]
[False, False, True]
>>> estimated(Font("Calibri", 32))  # one of seven families the proportions give exactly
False
```

Resolve a name Excel reads as another face first, by `font_substitutes()`. On the Mac no size is an estimate.

```python
>>> from xlformat import digit_width
>>> digit_width(("Calibri", 11), platform="windows")
5.25
>>> file_column_metrics(normal_font=("Calibri", 11), platform="windows").points
48.0
>>> format_value(1234567.891, "#,##0.00", column_width=8)
'########'
>>> format_value(1234567.891, "#,##0.00", column_width=8, platform="mac")
'#########'
>>> row_metrics(("Calibri", 11), platform="windows").height
15.0
```

Text placement (`vertical_metrics`) is measured on Windows too, in whole pixels, in every face
`row_metrics` covers there; ink (`ink_metrics`) in Calibri, Aptos Narrow and Arial; underline
positions (`rule_metrics`) in those and Times New Roman, Arial Narrow, Tahoma, Verdana, Georgia and Courier New; and
insets (`text_insets`) in every family it measures widths in, Courier and MS Sans Serif at the
ppems their widths are measured, in all four styles (`CAPTURING.md` §2 items 99 to 102, 136 and
140):

```python
>>> from xlformat import rule_metrics, vertical_metrics
>>> vertical_metrics(("Calibri", 11), platform="windows").baseline_from_bottom
3.0
>>> rule_metrics(("Calibri", 11), platform="windows").underline_top
1.5
```

## Custom measures

`measure` replaces the character count with any callable from text to a width, and `width` is
then in the callable's units. It suits a proportional font measured some other way.

```python
>>> format_value(1234.5, "0.00*-", width=20, measure=lambda text: 2 * len(text))
'1234.50---'
```
