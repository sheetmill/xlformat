# xlformat

xlformat applies an Excel number format to a value and returns the text Excel displays. It is
pure Python with no runtime dependencies, and its output is tested against text captured from
Excel for Windows, the default, and from Excel 16 for Mac, with `platform="mac"`.

```python
>>> from xlformat import format_value
>>> format_value(1234.5, "#,##0.00")
'1,234.50'
>>> format_value(1000, "#,##0.0", column_width=6.5)
'1,000.0'
>>> format_value(1000, "#,##0.0", column_width=6), format_value(1000, "#,##0.0", column_width=6, platform="mac")
('######', '1,000.0')
```

```bash
pip install xlformat
```

Python 3.11 or later. The source is at <https://github.com/sheetmill/xlformat>.

xlformat is one of five packages from the [sheetmill](https://github.com/sheetmill/sheetmill)
project, with [sheetmosaic](https://github.com/sheetmill/sheetmosaic), which renders workbooks
(published as sheetpeek up to its 0.9 releases), [xlrecalc](https://github.com/sheetmill/xlrecalc),
which evaluates formulas, [xlcraft](https://github.com/sheetmill/xlcraft), which edits xlsx files,
and [xlio](https://github.com/sheetmill/xlio), the xlsx and CSV reader the other three share.
xlformat has no dependencies; sheetmosaic, xlrecalc and xlcraft require it. The `sheetmill`
meta-package installs xlformat, sheetmosaic, xlrecalc and xlcraft, and xlio with them.

```{toctree}
:maxdepth: 2

usage
width
quirks
testing
api
changelog
```
