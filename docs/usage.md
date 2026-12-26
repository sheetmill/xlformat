# Usage

## Formatting a value

{func}`xlformat.format_value` takes a value and a format string and returns the text Excel
displays.

```python
>>> from xlformat import format_value
>>> format_value(-1234.5, "#,##0.00;(#,##0.00)")
'(1,234.50)'
>>> format_value(44927.75, "yyyy-mm-dd hh:mm")
'2023-01-01 18:00'
>>> format_value(0.125, "# ?/?")
' 1/8'
>>> format_value("abc", '0.00;-0.00;0;"["@"]"')
'[abc]'
>>> format_value(True, "General")
'TRUE'
```

Accepted values:

| value | treated as |
|---|---|
| `int`, `float`, `Decimal` | a number; floats are used exactly, as the double Excel stores |
| `bool` | `TRUE` or `FALSE`, through the text section if there is one |
| `str` | text, through the text section if there is one |
| `None` | an empty cell, shown as `''` |
| `date`, `datetime` | a date serial in the chosen date system |
| `time`, `timedelta` | a fraction of a day, for time and elapsed formats |

NaN and infinities raise `ValueError`; other types raise `TypeError`. An empty format string
means `General`.

## Dates and the 1904 system

Dates are serial numbers in Excel. Pass `date1904=True` for a workbook that uses the 1904 date
system, which shows the same serial as a date four years later and renders negative values
with a minus sign instead of `#`.

```python
>>> format_value(0, "yyyy-mm-dd", date1904=True)
'1904-01-01'
>>> format_value(-1, "m/d/yy")
'###############################################################################################################################################################################################################################################################'
```

The last line is 255 `#`, Excel's overflow without a width; with a width it fills the column
(see {doc}`width`).

## Built-in formats

A cell can name its format by a built-in id instead of a string: Excel writes id 14 for every date
typed as a short date. `builtin_format` gives the string Excel uses for an id, as Excel reports
it in en-US on the platform asked for (Excel for Windows by default):

```python
>>> from xlformat import builtin_format
>>> builtin_format(14)
'm/d/yyyy'
>>> format_value(45292, builtin_format(14))
'1/1/2024'
>>> builtin_format(47)
'mm:ss.0'
```

Ids 0 to 163 are built in (`BUILTIN_FORMATS` holds them all; many are `General`); 164 and above
are defined in the file and raise `ValueError`. What some ids show depends on the viewer's
regional settings ([below](#regional-settings)). In en-US, every id whose string is the short date (14,
27 to 31, 36, 50 to 58, 71 and 72, and 22 and 78 with ` h:mm`) is `m/d/yyyy` on Excel for Windows
and `m/d/yy` on Excel for Mac:

```python
>>> builtin_format(14, platform="mac")
'm/d/yy'
>>> builtin_format(78, platform="mac")
'm/d/yy h:mm'
```

`BuiltinFormat` names the ids Excel defines in every language (0 to 22 and 37 to 49). A member is
its id, so it passes wherever an id is taken, a file's `numFmtId` included:

```python
>>> from xlformat import BuiltinFormat
>>> BuiltinFormat.SHORT_DATE == 14
True
>>> builtin_format(BuiltinFormat.SHORT_DATE, platform="mac")
'm/d/yy'
>>> builtin_format(BuiltinFormat.ACCOUNTING_DECIMAL_2)
'_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)'
```

Which members follow the viewer's settings is under [Regional settings](#regional-settings).

## Regional settings

What a cell shows depends on the viewer's region: its separators, dates, names and currency.
`RegionalSettings` holds a region, `en-US` (the default), `de-DE`, `es-ES` or `es-MX`, and the fields that differ from
it; a field left out is the region's on the platform of the call:

```python
>>> from xlformat import RegionalSettings
>>> german = RegionalSettings("de-DE")
>>> format_value(-1234.5, "#,##0.00", regional_settings=german)
'-1.234,50'
>>> format_value(46086, "dddd, d. mmmm yyyy", regional_settings=german)
'Donnerstag, 5. März 2026'
>>> format_value(46086, "m/d/yyyy", regional_settings=RegionalSettings(short_date="yyyy-mm-dd"))
'3-5-2026'
```

**Pass the code where the file has one, and the id's code where it has none.** A file stores a
format's code in English letters and separators whatever the region, and Excel keeps what the code
says: a `$` stays a `$` in Germany, with German separators. A cell that names a built-in format by id
alone shows the region's own form, which `builtin_format` gives:

```python
>>> format_value(-1234.5, '"$"#,##0.00_);("$"#,##0.00)', regional_settings=german)
'($1.234,50)'
>>> builtin_format(7, regional_settings=german)
'#,##0.00 €;-#,##0.00 €'
>>> format_value(-1234.5, builtin_format(7, regional_settings=german), regional_settings=german)
'-1.234,50 €'
>>> builtin_format(14, regional_settings=german), builtin_format(15, regional_settings=german)
('dd.mm.yyyy', 'dd. mmm yy')
```

**`TEXT` reads its format in the viewer's language,** where cells store theirs in English: German
Excel takes `TT.MM.JJJJ`, `#.##0,00` and `Standard`, and `yyyy` is four letters to it.

```python
>>> from xlformat import text_function
>>> text_function(46086, "TT.MM.JJJJ", regional_settings=german)
'05.03.2026'
>>> text_function(46086, "yyyy", regional_settings=german)
'yyyy'
>>> text_function(46086, "TT.MM.JJJJ")
ExcelError.VALUE
```

**A language tag shows its own language under every setting:** `[$-407]mmmm` is German in en-US
too. The names are each platform's own (March is `Mrz` in Excel for Windows and `Mär` in Excel for
Mac). The viewer's own language's tag shows the tag's names too, which can differ from the region's:
in France `mmm` is `févr` and `[$-40C]mmm` `févr.`. A tag that also asks for another calendar or other digits shows the names alone: the year stays
Gregorian and the digits stay `0` to `9`.

```python
>>> format_value(46086, "[$-407]dddd, d. mmmm")
'Donnerstag, 5. März'
>>> format_value(46086, "[$-fr-FR]d mmmm")
'5 mars'
```

`resolve` gives the settings with every field filled in. Two objects are equal when they state the
same fields, so resolve them before comparing settings or keeping results by them:

```python
>>> RegionalSettings().short_date is None
True
>>> RegionalSettings().resolve("mac").short_date
'm/d/yy'
>>> RegionalSettings() == RegionalSettings.EN_US_MAC
False
>>> RegionalSettings().resolve("mac") == RegionalSettings.EN_US_MAC
True
```

**This computer's own settings** come from `RegionalSettings.from_system()`, with every field stated and
any of them overridden by keyword. Pass them with the `platform=` of the same computer:

```python
mine = RegionalSettings.from_system(currency="CHF")  # on a Mac
format_value(46086, builtin_format(14, platform="mac", regional_settings=mine),
             platform="mac", regional_settings=mine)
```

They are what that computer's Excel takes, not always what its settings say: Excel for Mac shows an
English Mac whose region is set to Germany as en-US, and so does `from_system()`. The region needs no
preset. Nothing else here reads the computer: the default is en-US on every machine.

It raises an error where the answer is not known, and the message says what to do:

- **On a Mac set up for Japan, Taiwan or Vietnam,** for Nepali, Tajik, Dzongkha, Asturian or Occitan,
  for Albanian in North Macedonia, or for Catalan in Andorra or France: Excel for Mac shows something
  else there than macOS states. Name a region that has a preset or state every field:
  `RegionalSettings("ja-JP", ...)`.
- **On a Mac set up for Thailand, Myanmar or Uzbekistan,** whose short and long times pad the hour
  differently: state the time, `from_system(time="hh:mm:ss")`, or `"h:mm:ss"` for Myanmar, so that the
  hour is padded as in the short time.
- **On a Mac whose language is Chinese in a region outside China, Hong Kong, Macau and Singapore,**
  such as the United States: Excel shows China's or Taiwan's forms there. Name a region or state every field.
- **On a Mac in a locale that is not captured,** Kurdish among them, and on both platforms
  under a calendar other than the Gregorian or Buddhist one: the same two ways.
- **In a country whose format letters are not captured:** state the fields the message names on
  Windows, or name a region that has a preset.
- **For a date or time pattern with a letter that has no Excel code:** state that field. A field you
  state is never read from the system.
- **On Linux,** where there is no Excel to match: name a region.

In ten locales of Windows, Mexico's and Ireland's among them, Excel shows the language's own half days
whatever the user's are. A stated `am_pm` changes nothing there:
`resolve("windows")` gives Excel's own, while the settings themselves keep what you stated.

```python
>>> stated = RegionalSettings("es-MX", am_pm=("x", "y"))
>>> stated.am_pm, stated.resolve("windows").am_pm, stated.resolve("mac").am_pm
(('x', 'y'), ('a. m.', 'p. m.'), ('x', 'y'))
```

Four fields change nothing here and are held for the packages that read them: `list_separator`,
`first_day_of_week`, `two_digit_year_max` (dates typed, pasted or read from a CSV file, never
`DATEVALUE`), and `general_name` outside `text_function`.

## Sheets that hide zeros

A sheet can hide zero values (Excel's "Show a zero in cells that have zero value" turned off,
`<sheetView showZeros="0">` in the file). Pass `show_zeros=False` for such a sheet: a number equal
to 0 then shows nothing, unless the format has a zero section of its own. A value that only
rounds to 0 is not hidden.

```python
>>> format_value(0, "0.00", show_zeros=False)
''
>>> format_value(0, '#,##0;(#,##0);"-"', show_zeros=False)
'-'
>>> format_value(0.004, "0.00", show_zeros=False)
'0.00'
```

Pass the value as stored: an exact zero, `-0.0` included, is a zero. Excel loads some file texts
as 0 that Python reads otherwise (a denormal such as `5e-324`), and calculates some formulas as 0
(`=0.1+0.2-0.3`); converting those is the reader's or the calculator's part.

## What Excel shows around the text

{func}`xlformat.format_cell` returns a {class}`xlformat.FormattedCell`: the text, the section
color, the default alignment, the position of a `*` fill, whether the value overflowed, and
`full_text`, the rendering without a width.

```python
>>> from xlformat import format_cell, DEFAULT_PALETTE
>>> cell = format_cell(-1234.5, "[Red]0.00;[Blue]-0.00")
>>> cell.text, cell.color, cell.align
('-1234.50', 'Blue', 'right')
>>> DEFAULT_PALETTE[cell.color]
'0000FF'
```

Alignment follows the value: numbers and dates right, text left, booleans centered. A number
under a format with only a text section, such as `@`, is left-aligned like text, as in Excel.

A workbook can replace Excel's palette (`<indexedColors>`, 64 entries). `section_rgb` gives the
color Excel draws with it: `[ColorN]` takes the palette's entry N + 7, while the eight names keep
their standard colors whatever the palette holds:

```python
>>> from xlformat import section_rgb
>>> palette = ["FF000000"] * 64
>>> palette[12] = "FF123456"
>>> section_rgb("Color5", palette), section_rgb("Red", palette), section_rgb("Color5")
('123456', 'FF0000', '0000FF')
```

Entries may be `RRGGBB` or `AARRGGBB`. For an index a shorter palette lacks, the default color is
used, a choice of this package: what Excel does with a short palette is not captured.

## Error values

A cell holding an error shows the error's text whatever its number format, centered and in the
font's color, and a column too narrow for it shows `#` as for a number. Pass the error as an
`ExcelError`:

```python
>>> from xlformat import ExcelError
>>> format_value(ExcelError.DIV0, "0.00")
'#DIV/0!'
>>> format_value(ExcelError("#N/A"), ";;;")
'#N/A'
>>> format_value(ExcelError.DIV0, "General", column_width=5)
'#####'
>>> cell = format_cell(ExcelError.DIV0, "[Red]0")
>>> cell.align, cell.color
('center', None)
```

An error is a pair: the text the cell shows and Excel's `ERROR.TYPE` number. The constants,
`ExcelError.NULL` to `ExcelError.TIMEOUT`, are each text's usual pair, and `ExcelError(text)` gives
it; `ExcelError(text, error_type)` makes any other, such as the `#CALC!` that `ERROR.TYPE` numbers
15 (xlio's capture `error_kinds`,
[Mac](https://github.com/sheetmill/xlio/blob/00f5026d8171f38efea897f8ff4dba935a83985d/tests/captures/error_kinds.tsv)
and
[Windows](https://github.com/sheetmill/xlio/blob/00f5026d8171f38efea897f8ff4dba935a83985d/tests/captures/windows/error_kinds.tsv)):

```python
>>> ExcelError("#CALC!") is ExcelError.CALC
True
>>> ExcelError.CALC.error_type
14
>>> ExcelError("#CALC!", 15)
ExcelError('#CALC!', 15)
>>> str(ExcelError.NA)
'#N/A'
>>> ExcelError.NA == "#N/A"
False
```

`ExcelError(text)` also accepts a text shaped like an error code that it does not list
(its `error_type` stays `None`), so a code from a newer Excel renders like the others; any other
text raises `ValueError`. A reader of a file passes `ExcelError(cell.value)` for a cell of type
`e`. An error is not a `str` and never equals its text: test for one with `isinstance(value,
ExcelError)`. Each pair is one object, equal only to itself. Another package's error value is
converted with `ExcelError(e.text, e.error_type)`.

## Excel's TEXT function

A formula engine evaluating `TEXT` calls `text_function`. It is the width-less text, with what
`TEXT` does differently: a blank (`None`) is 0, an error passes through, and a format Excel refuses
or a value the format cannot show gives `ExcelError.VALUE` instead of raising or showing `#`.

```python
>>> from xlformat import text_function
>>> text_function(1234.5, "*-0")
'1235'
>>> text_function(1234.5, "0_)")
'1235 '
>>> text_function(None, "0.00")
'0.00'
>>> text_function(-1, "m/d/yy") == ExcelError.VALUE
True
>>> text_function(1, "0.00e+00") == ExcelError.VALUE
True
>>> text_function(-5, "")
'-'
```

Text that reads as a number stays text: a caller evaluating `TEXT("12", "0.00")` converts it first.

## Precision as displayed

A workbook with Set precision as displayed on (`fullPrecision="0"`) stores each number, entered
or computed, as its cell shows it. A formula engine calls `displayed_number` with the result and
the cell's format; it returns a `float`. A number section rounds to its digits, half away from
zero from the 15-digit decimal, a percent and a trailing thousands comma scale back, and a
fraction gives the fraction shown:

```python
>>> from xlformat import displayed_number
>>> displayed_number(1.005, "0.00")
1.01
>>> displayed_number(0.125, "0%")
0.13
>>> displayed_number(1234567, "0,")
1235000.0
>>> displayed_number(0.3, "# ?/?")
0.2857142857142857
>>> displayed_number(-3.14159, "0.00;(0.00)")
-3.14
```

General, a date or time and a text format keep 15 significant digits:

```python
>>> displayed_number(1 / 3, "General")
0.333333333333333
>>> displayed_number(1 / 3, "[h]:mm")
0.333333333333333
```

The section is the one the value takes before rounding, and a value a lone condition refuses,
which the cell draws as General, still takes that section's rounding:

```python
>>> displayed_number(100.004, "[>100]0.00")
100.0
>>> format_value(1 / 3, "[>100]0.00")
'0.333333333'
>>> displayed_number(1 / 3, "[>100]0.00")
0.33
```

The values are those Excel stored, on both platforms, in xlrecalc's capture `precision`: the first
formats ([Mac](https://github.com/sheetmill/xlrecalc/blob/5255bcdbedafa1634eec41c534fb72464e977c92/tests/captures/precision.tsv),
[Windows](https://github.com/sheetmill/xlrecalc/blob/5255bcdbedafa1634eec41c534fb72464e977c92/tests/captures/windows/precision.tsv)) and four more
([Mac](https://github.com/sheetmill/xlrecalc/blob/2a6f70823fc0a4023deff2e1c17ede3c289c93f2/tests/captures/precision.tsv),
[Windows](https://github.com/sheetmill/xlrecalc/blob/2a6f70823fc0a4023deff2e1c17ede3c289c93f2/tests/captures/windows/precision.tsv)). Only an `int` or a `float` is rounded: any other value raises `TypeError`.

## Compiled formats

{meth}`xlformat.NumberFormat.parse` compiles a format once. It is cached, so calling it again
with the same string is cheap, and the compiled object can be reused across threads.

```python
>>> from xlformat import NumberFormat
>>> fmt = NumberFormat.parse("yyyy-mm-dd")
>>> fmt.is_date
True
>>> fmt.format(44927)
'2023-01-01'
```

## Invalid formats

{class}`xlformat.FormatError` is raised only for format strings Excel refuses to open from a
file, such as `0.00e+00` with a lower-case exponent or five sections. Strings that the Format
Cells dialog rejects but a file may contain, such as two `*` fills, render as Excel renders
them. A reader of files catches the error and renders the cell as `General`, which is what
Excel shows after it repairs the file: the repair resets each cell with a refused format to
`General` and keeps every other cell's format.

```python
>>> from xlformat import FormatError
>>> try:
...     format_value(1, "0;0;0;0;0")
... except FormatError:
...     print("refused")
refused
```
