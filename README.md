# xlformat

xlformat applies an Excel number format to a value and returns the text Excel displays. It is
pure Python with no runtime dependencies, and its output is tested against text captured from
Excel for Windows (16.0.20527.20196, Microsoft 365, en-US, 96 dpi), the default, and from Excel 16
for Mac, with `platform="mac"`.

```python
>>> from xlformat import format_value
>>> format_value(1234.5, "#,##0.00")
'1,234.50'
```

Documentation: <https://xlformat.readthedocs.io>.

## Installation

```bash
pip install xlformat
```

Python 3.11 or later.

## Usage

`format_value` returns the displayed text as a string.

```python
>>> format_value(-1234.5, "#,##0.00;(#,##0.00)")
'(1,234.50)'
>>> format_value(44927.75, "yyyy-mm-dd hh:mm")
'2023-01-01 18:00'
>>> format_value(0.125, "# ?/?")
' 1/8'
>>> import datetime
>>> format_value(datetime.date(2023, 1, 1), "dddd, mmmm d, yyyy")
'Sunday, January 1, 2023'
```

Values may be `int`, `float`, `Decimal`, `bool`, `str`, `None`, `date`, `datetime`, `time` or
`timedelta`. Pass `date1904=True` for workbooks that use the 1904 date system.

`format_cell` takes the same arguments and returns a `FormattedCell` with what Excel shows
around the text: the section color, the default alignment, the position of a `*` fill, whether
the value overflowed, and the text without any width applied.

```python
>>> from xlformat import format_cell
>>> cell = format_cell(-1234.5, "[Red]0.00;[Blue]-0.00")
>>> cell.text, cell.color, cell.align
('-1234.50', 'Blue', 'right')
```

`xlformat.DEFAULT_PALETTE` maps color names such as `Blue` or `Color12` to `RRGGBB`.

`NumberFormat.parse` compiles a format string once. Parsing is cached, and the compiled object
has `format` and `format_cell` methods and facts about the pattern such as `is_date`. An
invalid format string raises `FormatError`, but only when Excel itself would refuse to open a
file containing it. Callers reading files catch it and render the cell as `General`: Excel's
repair resets each cell with such a format to `General` and keeps every other cell's format.

A formula engine calls `text_function` for Excel's `TEXT` and `displayed_number` for the number
a workbook with Set precision as displayed stores: the number the cell shows.

```python
>>> from xlformat import displayed_number
>>> displayed_number(1.005, "0.00")
1.01
```

### Width

Without a width, the result is what copy and paste from Excel gives: `*` fills add nothing,
`_x` pads add one space, and a value that cannot be shown is 255 `#` characters. Two parameters
add a width, and they cannot be combined.

- **`width`** is a number of characters. It suits terminals and plain text. `*` fills repeat
  to the width, a number or date that does not fit becomes `width` `#` characters, `General`
  drops digits before it overflows, and text never overflows.
- **`column_width`** is the number from Excel's Column Width dialog, such as 8.43. The text is
  measured with the glyph widths of `font`, so the result matches the sheet character for
  character, including how many `#` and fill characters fit. `font` is a name or a
  `(name, size)` pair or a `Font`, and defaults to `("Calibri", 11)`, the font openpyxl writes.
  When the cell's font differs from the workbook's Normal font, `font` is the cell's and
  `normal_font` the Normal one, which sets the column's units. A width read from a file
  (`<col width>`, or none) is not the dialog number: `file_column_metrics` converts it.

```python
>>> format_value(1234567.891, "General", width=7)
'1234568'
>>> format_value(1000, "#,##0.0", width=6)
'######'
>>> format_value(1000, "#,##0.0", column_width=6.5)
'1,000.0'
>>> format_value(1234.5, "0.00*-", column_width=12, font=("Calibri", 14))
'1234.50---------'
```

The two modes differ on purpose. In Excel a comma or a point is narrower than a digit, so
`1,000.0` fits a column 6.5 wide, while in character mode it is seven characters. A `measure`
callable can replace the character count when neither mode fits, and `width` is then in its
units.

### Sheet layout

The same measurements answer how Excel lays out a sheet: `file_column_metrics` for a column's
width as a file stores it, `row_metrics` and `autofit_height` for the height Excel fits a row to,
`wrap_lines` for the lines a wrapped cell breaks into, `autofit_width` for the column AutoFit
gives a cell, `typed_width` for the one a typed number widens, `pivot_label_width` and
`show_details_widths` for those of a pivot table's labels and of the sheet Show Details makes,
`note_metrics` for where Excel puts a new note's box, and `SheetGrid` for where it anchors a
picture inserted at a cell. The [Width page](https://xlformat.readthedocs.io/en/stable/width.html)
shows each with examples.

### Quirks

Three Excel behaviors are reproduced by default and can be switched off with
`quirks=Quirks.STRICT` or by passing `Quirks` with individual fields set. [QUIRKS.md](https://github.com/sheetmill/xlformat/blob/main/QUIRKS.md) has the
evidence for each.

| quirk | Excel | strict |
|---|---|---|
| `leap_year_1900` | serial 60 under `mmmm d, yyyy` is `February 29, 1900` | `February 28, 1900` |
| `fifteen_digit_precision` | 0.1234512345123456 under sixteen decimals is `0.1234512345123460` | `0.1234512345123456` |
| `fraction_denominators` | 0.91 under `# ?/?` is `1` | ` 8/9`, the closest fraction |

## Scope and known differences

- **Excel mode measures 27 families on the Mac** (`measured_fonts(platform="mac")`: Calibri, Aptos
  Narrow, Arial, Times New Roman, Verdana, Tahoma, Courier New and 20 more) in four styles at any
  size, and on Windows (`measured_fonts()`, 96 dpi) the same families except Helvetica, in four
  styles (Courier in its regular style only), and MS Sans Serif in its regular style; some names
  Excel resolves to a measured face measure as it (`font_substitutes()`); any other font raises
  `LookupError`, and `fallback_font` gives the face Excel draws for it, by Excel's rule for a name
  it has no face for. The
  [Width page](https://xlformat.readthedocs.io/en/stable/width.html) gives the sizes captured on
  each platform and how text is measured.
- **Character mode is its own contract.** A `#` run is always `width` characters, and a value
  is judged by its character count, where Excel would fit or overflow some texts by glyph
  width.
- **Expected outputs come from Excel 16 for Mac and Excel for Windows** under Microsoft 365,
  with the en-US locale. Month and day names are English; locale tags such as `[$-409]` are
  parsed but not applied. The default platform is Excel for Windows, where text, columns and
  rows are measured in pixels; pass `platform="mac"` for Excel for Mac. Text placement
  (`vertical_metrics`) is measured on both, in the faces `row_metrics` covers (on Windows every
  measured family); on Windows ink (`ink_metrics`) in Calibri, Aptos Narrow and Arial, underline
  positions (`rule_metrics`) in those and Times New Roman, Arial Narrow, Tahoma, Verdana, Georgia and Courier New, and
  insets (`text_insets`) in every family it measures widths in (Courier and MS Sans Serif at the
  sizes their widths are measured, in all four styles).
- **Error values** are passed as `ExcelError` (`ExcelError("#N/A")`); a plain string such as
  `"#N/A"` is text. Their `ERROR.TYPE` numbers rest on xlio's capture `error_kinds`,
  [Mac](https://github.com/sheetmill/xlio/blob/00f5026d8171f38efea897f8ff4dba935a83985d/tests/captures/error_kinds.tsv)
  and
  [Windows](https://github.com/sheetmill/xlio/blob/00f5026d8171f38efea897f8ff4dba935a83985d/tests/captures/windows/error_kinds.tsv).
- **Conditional formatting** and cell styles beyond the format string are out of scope.

Every captured row passes but the five known deviations listed in
[QUIRKS.md](https://github.com/sheetmill/xlformat/blob/main/QUIRKS.md). Two are in rendering: a
Buddhist-year code shows the Buddhist year without a width, as the sheet does, where Excel's
clipboard gives the plain year; and an elapsed code after a date code (`d [s].00`) is not modeled.
Three are in wrapped text: a column of two characters or fewer, AutoFit of an upright Calibri 11
cell whose row would pass 409.5 points, and the Mac's rows within a few points of that maximum.
The rows of four are counted on every run; the elapsed code's are left out of the suite.

Seventeen color readings in the Excel captures are skipped because Excel's scripting interface
reports automatic black for them. [QUIRKS.md](https://github.com/sheetmill/xlformat/blob/main/QUIRKS.md)
describes them and says which have been checked on screen.

## Security

To report a security problem, see
[SECURITY.md](https://github.com/sheetmill/xlformat/blob/main/SECURITY.md).

## Related packages

xlformat is one of five packages from the [sheetmill](https://github.com/sheetmill/sheetmill)
project, with [sheetmosaic](https://github.com/sheetmill/sheetmosaic), which renders workbooks to
HTML, Markdown and terminal output, [xlrecalc](https://github.com/sheetmill/xlrecalc), which
evaluates formulas, [xlcraft](https://github.com/sheetmill/xlcraft), which edits xlsx files as Excel
makes the same edits, and [xlio](https://github.com/sheetmill/xlio), the xlsx and CSV reader the
other three share. xlformat has no dependencies; sheetmosaic, xlrecalc and xlcraft require it. The
`sheetmill` meta-package installs xlformat, sheetmosaic, xlrecalc and xlcraft, and xlio with them.
sheetmosaic was published as sheetpeek up to its 0.9 releases.

## Development

With uv, which installs the exact versions pinned in `uv.lock`:

```bash
uv sync --group docs
uv run pytest                 # unit tests and every captured Excel row
uv run pytest --tier=fast     # a per-format sample of the Excel captures
uv run ruff check . && uv run ruff format --check . && uv run mypy
uv run --group docs sphinx-build -n -W docs docs/_build/html
npx --yes pagefind@1.5.2 --site docs/_build/html   # search index for served copies
```

With pip 25.1 or later, which ignores `uv.lock` and installs the latest versions the
dependency groups allow:

```bash
python -m venv .venv && source .venv/bin/activate
pip install -e . --group dev --group docs
pytest && ruff check . && ruff format --check . && mypy
sphinx-build -n -W docs docs/_build/html
```

[CONTRIBUTING.md](https://github.com/sheetmill/xlformat/blob/main/CONTRIBUTING.md) lists the checks a change must pass and how commits are written.

The expected outputs under `tests/captures/` were captured from Excel for Mac by the scripts in
`capture/`, and those under `tests/captures/windows/` from Excel for Windows by capture jobs whose
manifests are committed beside them. On the Mac each suite is written as a workbook with
openpyxl, opened in Excel through AppleScript, and read back as displayed text at each column
width. Regenerating a Mac suite needs Excel for Mac, and a Windows suite runs its job again; both
are described in [CAPTURING.md](https://github.com/sheetmill/xlformat/blob/main/CAPTURING.md):

```bash
uv run python -m capture numeric_core
```

Most of the code is written with Claude Code, reviewed before each commit and tested against
output captured from Excel; see [CONTRIBUTING.md](https://github.com/sheetmill/xlformat/blob/main/CONTRIBUTING.md).

## License

MIT.
