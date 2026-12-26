"""The width a column takes when a number is typed into it: both platforms.

    uv run python -m capture.job write typed_width JOB_ID OUT_DIR       # the Windows job
    uv run python -m capture.job read typed_width JOB_DIR RESULT_DIR
    uv run python -m capture.typed_width run       # drives Excel for Mac; types real keystrokes

One workbook per Normal font of :data:`NORMALS`, two sheets whose columns have no width of their
own: ``base8`` (the default column of eight characters) and ``base3`` (three characters, so that
short numbers outgrow it too). Each entry of :data:`ENTRIES` is typed with real keystrokes into row
1 of a column of its own, in a cell with no format, or with a number format or font given
beforehand; ``base8`` takes those marked for both. Excel widens the column where it does; the saved
copy's columns are read, with the number format and the value each cell then holds.

``typed_decimals`` (``run_decimals`` on the Mac) is the same with :data:`DECIMALS`, numbers with
decimals and small ones, typed and as formulas' results, under four Normal fonts and default columns
of seven widths. ``typed_repeats`` (``run_repeats``) types some of both again, first and last on the
sheet, typed and as formulas' results, in columns of three and eight characters. ``typed_formats``
(``run_formats``) types into cells with other formats, and logical values, errors and a text.
``typed_german`` (``run_german``) types :data:`GERMAN` into an Excel running in Germany's region,
which a Windows job names in ``region``:
https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md#regional-settings
Writes ``tests/captures/<suite>.layout.tsv`` and its ``windows/`` twin.
"""

from __future__ import annotations

import json
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from capture.border_rows import _sheets, write_layout
from capture.cases import CellFont
from capture.cli import checked
from capture.general_fit import _letter

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = ROOT / "capture" / "typed_width.applescript"
MAC = ROOT / "tests" / "captures"
WINDOWS = MAC / "windows"
NORMALS = (
    CellFont("Calibri", 11),
    CellFont("Aptos Narrow", 12),
    CellFont("Arial", 10),
    CellFont("Times New Roman", 11),
    CellFont("Verdana", 10),
    CellFont("Georgia", 11),
    CellFont("Cambria", 11),
    CellFont("Tahoma", 9),
    CellFont("Calibri", 14),
    CellFont("Courier New", 10),
    CellFont("Arial", 16),
    CellFont("Trebuchet MS", 11),
)
SHEETS = {"base8": 8, "base3": 3}
COLUMNS = "normal_font\tsheet\tcolumn\tcell_font\tpreset\ttyped\tvalue\tformat\twidth"


@dataclass(frozen=True)
class Entry:
    """A text typed, the cell's format and font beforehand, and whether ``base8`` takes it too."""

    text: str
    preset: str | None = None
    font: CellFont | None = None
    both: bool = False


def _both(*texts: str) -> tuple[Entry, ...]:
    return tuple(Entry(t, both=True) for t in texts)


ENTRIES: tuple[Entry, ...] = (
    # integers
    *(Entry(t) for t in ("1234", "12345", "123456", "-123", "-1234", "-12345", "11111")),
    *_both("12345678", "123456789", "1234567890", "12345678901", "123456789012"),
    *_both("1234567890123456", "-12345678", "-1234567890", "-12345678901", "-123456789012"),
    # decimals
    *(Entry(t) for t in ("1.5", "12.5", "12.25", "123.25", "1234.5678", "-1.5", "-12.25")),
    *(Entry(t) for t in ("0.125", "-0.125", "99.96", "999.96", "1234.04", "0.04")),
    *_both("123456.789", "1234567.891", "12345678.912", "123456789.12", "1234567890.5"),
    *_both("0.123456789012", "-1234567.891", "9999999.96", "12345678.04"),
    # exponents under General, from a small number or a formula; typed, they take 0.00E+00
    *_both("0.00000001234", "-0.00000001234", "=1.5*10^20", "=-1.5*10^-20", "=1.23456789*10^100"),
    *(Entry(t) for t in ("0.0001234", "=10^15", "=-10^20")),
    *_both("1.5E+20", "-1.5E-20", "1.5E+100"),
    # other formulas
    *_both("=10000000/3", "=123456789012*10"),
    *(Entry(t) for t in ("=1/3", "=1000/3", "=-1000/3")),
    # formats typing gives
    *_both("1,234,567.89", "$1,234,567.89", "12/25/2026", "12/25/2026 13:45"),
    *(Entry(t) for t in ("12345.67%", "1:45:30", "1/2/2026", "1,234")),
    # formats given beforehand
    *(Entry("1234567.891", p) for p in ("0.00", "#,##0", "General;General", 'General" kg"')),
    Entry("1234567891234", "0"),
    Entry("46000", 'dddd", "mmmm d'),
    # cell fonts
    *(Entry(t, font=CellFont("Arial", 16), both=True) for t in ("123456789", "1234567.891")),
    *(Entry(t, font=CellFont("Arial", 16)) for t in ("123456789012", "12345")),
    *(Entry(t, font=CellFont("Verdana", 8)) for t in ("123456789", "1234567.891", "123456789012")),
    *(Entry(t, font=CellFont("Calibri", 11, bold=True)) for t in ("123456789", "1234567.891")),
    Entry("1234567.891", "0.00", CellFont("Arial", 16)),
)


DECIMALS: tuple[Entry, ...] = tuple(
    Entry(t)
    for t in (
        # an integer part of three to eight digits
        *("123.25", "1234.5678", "12345.678", "12345.04", "12345.5", "99999.96", "99999.5"),
        *("123456.04", "123456.5", "123456.004", "999999.96", "1234567.891", "1234567.04"),
        *("12345678.5", "-12345.678", "-123456.789"),
        # the same typed and calculated
        *("=1234.5678", "=12345.678", "=1234567.891", "=0.125", "0.125"),
        *("3333333.3333333", "=10000000/3", "=100000/3", "333.3333333333", "=1000/3"),
        *("0.3333333333", "=1/3", "0.6666666667", "=2/3", "=2000000/3"),
        # small numbers
        *("0.5", "0.96", "0.01234", "0.001234", "0.0001234", "-0.0001234", "0.00012345678"),
        *("0.0000999", "0.00001234", "0.00000001234", "=1.234*10^-8", "0.000000012345678"),
        # exponents
        *("=1.5*10^-20", "=1.23456789*10^-20", "=1.2*10^11"),
    )
)

_AGAIN = ("=10000000/3", "=1/3", "0.0001234", "=-1.5*10^-20", "1234567.891")
REPEATS: tuple[Entry, ...] = tuple(
    Entry(t, both=True)
    for t in (
        *_AGAIN,
        *("3333333.3333333", "3333333.33333333", "=2000000000/3", "=20000000/3", "=8000000/3"),
        *("=1234567.891", "1234567.333", "=1234567+1/3", "=1000000/3", "=100000000/3"),
        *("0.3333333333", "=2/3", "=1/30", "=1/300", "=1/3000", "-0.3333333333", "=-1/3"),
        *("9999.5", "9999.96", "9999.4", "-1.5E-20", "=1.5*10^-20", "=1.234*10^-8"),
        *("0.00099996", "0.0009999", "-12345678.5", "12345678.4", "2345678.04"),
        *_AGAIN,
    )
)

_ACCOUNTING = '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)'
FORMATS: tuple[Entry, ...] = tuple(
    Entry(text, code, both=True)
    for code, texts in (
        (None, ("TRUE", "FALSE", "=1/0", "=NA()", "a text longer than its column", "0")),
        (None, ("1:45 PM", "12/25/2026 1:45 PM")),
        (_ACCOUNTING, ("1234567.891", "-1234567.891", "12.5", "0")),
        ('_($* #,##0.00_);_($* \\(#,##0.00\\);_($* "-"??_);_(@_)', ("1234567.891", "-12345.5")),
        ("#,##0.00_);[Red]\\(#,##0.00\\)", ("-1234567.891", "1234567.891")),
        ("# ?/?", ("12345.25", "0.5")),
        ("[h]:mm", ("123456.5",)),
        ('0.0" kg"', ("1234567.5", "12.5")),
        ('[>1000]0.0,"K";0', ("123456789012", "12")),
        ("yyyy-mm-dd hh:mm", ("46000.5",)),
        ("m/d/yyyy", ("-5", "46381")),
        ("0*-", ("123456789", "12")),
        ("0%", ("1234567%",)),
        (";;;", ("123456789",)),
        ("0.000000000", ("1.5",)),
        ("@", ("123456789012",)),
        ("[Red]General", ("123456789", "1234567.891", "123456789012")),
        ("General_)", ("123456789", "1234567.891", "12345")),
        ('General" kg"', ("12345", "123456789", "1234567.891", "123456789012")),
        ("General;-General", ("123456789", "-123456789", "-1234567.891", "123456789012")),
    )
    for text in texts
)


_GENERAL = ("12345678", "123456789012", "-1234567890", "1234567,891", "12345,678", "1234,5678")
GERMAN: tuple[Entry, ...] = tuple(
    Entry(text, code, both=True)
    for code, texts in (
        (None, (*_GENERAL, "-1234567,891", "0,0001234", "0,00000001234", "123456789,12", "12,25")),
        (None, ("=10000000/3", "=1/3", "=1,5*10^20", "=123456789012*10", "=12345,678")),
        # formats typing gives
        (None, ("1.234.567,89", "1.234.567,89 €", "25.12.2026", "25.12.2026 13:45", "12345,67%")),
        (None, ("13:45:30", "1.2.2026", "1.234", "25. Dez 2026", "1. Mrz 2026", "1. Mai 2026")),
        # formats given beforehand
        ("#,##0.00", ("1234567,891", "-1234567,891")),
        (_ACCOUNTING, ("1234567,891", "-1234567,891", "0")),
        ("dddd, mmmm d", ("46000", "46086")),
        ("d. mmm yyyy", ("46086", "46380")),
        ("[$-F800]", ("46086",)),
        ("[$-F400]", ("0,75",)),
        ("0.0E+00", ("1234567,891",)),
        ("# ?/?", ("12345,25",)),
        ("General_)", ("1234567,891", "12345", "123456789012")),
        ('General" kg"', ("1234567,891", "12345", "123456789012")),
        ("[Red]General", ("1234567,891", "123456789012")),
    )
    for text in texts
)


@dataclass(frozen=True)
class Typed:
    """A suite: its Normal fonts, its sheets' default columns in characters, its entries."""

    normals: tuple[CellFont, ...]
    sheets: dict[str, int]
    all_entries: tuple[Entry, ...]
    region: str | None = None  # the region Excel runs in; None is en-US

    def entries(self, sheet: str) -> list[Entry]:
        """The entries of one sheet, one a column."""
        return [e for e in self.all_entries if e.both or sheet != "base8"]


SUITES = {
    "typed_width": Typed(NORMALS, SHEETS, ENTRIES),
    "typed_decimals": Typed(
        (
            CellFont("Calibri", 11),
            CellFont("Courier New", 10),
            CellFont("Tahoma", 9),
            CellFont("Arial", 16),
        ),
        {f"base{n}": n for n in (2, 4, 5, 6, 7, 9, 10)},
        DECIMALS,
    ),
    "typed_repeats": Typed(
        (CellFont("Calibri", 11), CellFont("Courier New", 10), CellFont("Arial", 16)),
        SHEETS,
        REPEATS,
    ),
    "typed_formats": Typed(
        (CellFont("Calibri", 11), CellFont("Courier New", 10), CellFont("Arial", 16)),
        SHEETS,
        FORMATS,
    ),
    "typed_german": Typed(
        (CellFont("Calibri", 11), CellFont("Courier New", 10), CellFont("Arial", 16)),
        SHEETS,
        GERMAN,
        region="de-DE",
    ),
}


def file_name(suite: str, normal: CellFont) -> str:
    return f"{suite}_{normal.label.replace(' ', '_').lower()}.xlsx"


def copy_name(suite: str, normal: CellFont) -> str:
    return file_name(suite, normal).replace(".xlsx", ".saved.xlsx")


def build(suite: str, normal: CellFont, directory: Path | None = None) -> Path:
    """The workbook for one Normal font (into Excel's container by default)."""
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils.indexed_list import IndexedList

    wb = Workbook()
    scheme = "minor" if normal.name == "Calibri" else None
    base = Font(name=normal.name, sz=normal.size, family=2, scheme=scheme)
    wb._fonts = IndexedList([base])
    for style in wb._named_styles:
        if style.name == "Normal":
            style.font = base
    wb.remove(wb.active)
    for sheet, characters in SUITES[suite].sheets.items():
        ws = wb.create_sheet(sheet)
        ws.sheet_format.baseColWidth = characters
        for c, entry in enumerate(SUITES[suite].entries(sheet), start=1):
            if entry.preset is not None:
                ws.cell(1, c).number_format = entry.preset
            if (font := entry.font) is not None:
                ws.cell(1, c).font = Font(
                    name=font.name, sz=font.size, b=font.bold or None, family=2
                )
    if directory is None:
        from capture.build import WORKBOOK_DIR

        directory = WORKBOOK_DIR / suite
    directory.mkdir(parents=True, exist_ok=True)
    path = (directory / file_name(suite, normal)).resolve()
    wb.save(path)
    return path


def job_steps(suite: str, normal: CellFont) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job."""
    steps: list[dict[str, Any]] = [{"op": "open"}]
    steps += [
        {
            "op": "type_keys",
            "id": f"{sheet}_{c}",
            "range": f"{sheet}!{_letter(c)}1",
            "text": [entry.text, {"key": "enter"}],
        }
        for sheet in SUITES[suite].sheets
        for c, entry in enumerate(SUITES[suite].entries(sheet), start=1)
    ]
    steps.append({"op": "save_as", "name": copy_name(suite, normal), "format": "xlsx"})
    steps.append({"op": "close", "save": False})
    return steps


def rows(suite: str, normal: CellFont, copy: Path) -> list[str]:
    """Each entry: what its cell holds and its column's stored width (``-``: none)."""
    from openpyxl import load_workbook

    out = []
    sheets = _sheets(copy)
    wb = load_workbook(copy, data_only=True)
    for sheet in SUITES[suite].sheets:
        widths: dict[int, str] = {}
        for col in re.findall(r"<col [^>]*/>", sheets[sheet]):
            a = dict(re.findall(r'(\w+)="([^"]*)"', col))
            widths |= dict.fromkeys(range(int(a["min"]), int(a["max"]) + 1), a["width"])
        values = re.findall(r'<c r="([A-Z]+)1"[^>]*>.*?<v>([^<]*)</v>', sheets[sheet])
        held = dict(values)
        for c, e in enumerate(SUITES[suite].entries(sheet), start=1):
            out.append(
                "\t".join(
                    [
                        normal.label,
                        sheet,
                        str(c),
                        e.font.label if e.font else "-",
                        e.preset or "-",
                        e.text,
                        held.get(_letter(c), "-"),
                        wb[sheet].cell(1, c).number_format,
                        widths.get(c, "-"),
                    ]
                )
            )
    return out


def run(suite: str) -> Path:
    """Drive Excel for Mac over every Normal font; the layout file."""
    from capture.build import BUILD_DIR
    from capture.capture import check_region
    from capture.edition import edition_line, excel_build
    from capture.excel_watch import osascript_or_exit

    region = SUITES[suite].region
    check_region(suite, region)
    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    for normal in SUITES[suite].normals:
        path = build(suite, normal)
        copy = path.with_name(copy_name(suite, normal))
        copy.unlink(missing_ok=True)
        typed = [
            item
            for sheet in SUITES[suite].sheets
            for c, entry in enumerate(SUITES[suite].entries(sheet), start=1)
            for item in (sheet, f"{_letter(c)}1", entry.text)
        ]
        proc = osascript_or_exit(
            str(SCRIPT), str(path), str(copy), copy.name, *typed, seconds=900.0
        )
        if proc.returncode != 0:
            sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
        lines += rows(suite, normal, copy)
        print(f"{normal.label}: {proc.stdout.strip()} typed", flush=True)
    header = {
        "suite": f"{suite} (capture/typed_width.py)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        **({"region": region} if region else {}),
        "method": "each entry typed through System Events and ended with Return, AutoComplete off; "
        "saved as xlsx; columns read",
    }
    return write_layout(MAC / f"{suite}.layout.tsv", header, lines, COLUMNS)


def read_job(suite: str, result: Path, outcome: dict[str, Any]) -> Path:
    """The Windows layout file from a job's result (``capture/job.py read``)."""
    lines: list[str] = []
    for normal in SUITES[suite].normals:
        lines += rows(suite, normal, result / "artifacts" / copy_name(suite, normal))
    header = {
        "suite": f"{suite} (capture/typed_width.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": f"{suite}.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "type_keys (real keystrokes, ended with Enter); save_as xlsx; columns read",
    }
    return write_layout(WINDOWS / f"{suite}.layout.tsv", header, lines, COLUMNS)


def main(argv: list[str]) -> None:
    action = checked(
        argv, __doc__, ("run", "run_decimals", "run_repeats", "run_formats", "run_german")
    )[0]
    print(run(action.replace("run_", "typed_") if "_" in action else "typed_width"))


if __name__ == "__main__":
    main(sys.argv[1:])
