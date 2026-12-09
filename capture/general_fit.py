"""What AutoFit gives numbers with a decimal point: both platforms.

    uv run python -m capture.job write general_fit JOB_ID OUT_DIR       # the Windows job
    uv run python -m capture.job read general_fit JOB_DIR RESULT_DIR
    uv run python -m capture.general_fit run       # drives Excel for Mac

One workbook per Normal font of :data:`NORMALS`, one cell a column: the values of :data:`CASES`
under ``General``, under other number formats, and as text, in the Normal font, and some of them
in the cell fonts of :data:`CELL_FONTS`. Excel fits every column (AutoFit Column Width) and
saves a copy; the columns' widths are read, with each cell's text as Excel stored it. Writes
``tests/captures/general_fit.layout.tsv`` and ``tests/captures/windows/general_fit.layout.tsv``.
"""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path
from typing import Any

from capture.border_rows import _sheets, write_layout
from capture.cases import CellFont
from capture.cli import checked

ROOT = Path(__file__).resolve().parents[1]
MAC_OUT = ROOT / "tests" / "captures" / "general_fit.layout.tsv"
WINDOWS_OUT = ROOT / "tests" / "captures" / "windows" / "general_fit.layout.tsv"
NORMALS = (
    CellFont("Calibri", 11),
    CellFont("Aptos Narrow", 11),
    CellFont("Arial", 10),
    CellFont("Times New Roman", 11),
    CellFont("Verdana", 10),
    CellFont("Georgia", 11),
    CellFont("Cambria", 11),
    CellFont("Tahoma", 9),
    CellFont("Calibri", 14),
    CellFont("Courier New", 10),
)
GENERAL = (
    5,
    -5,
    100,
    -100,
    12345678901,
    0.5,
    1.5,
    -1.5,
    12.25,
    333.125,
    1234.5678,
    -0.001,
    0.1234567,
    1 / 3,
    -1 / 3,
    100 / 3,
    2000 / 3,
    -100 / 3,
    1e-7,
    1.5e-7,
    123456789012,
    1.2345678e25,
    -1.2345678e-25,
    -1.2345678e123,
    1111111.25,
    0.0625,
)
OTHER: tuple[tuple[float | str, str], ...] = (
    (1.5, "0.00"),
    (-1.5, "0.00"),
    (1 / 3, "0.000000000"),
    (1234567.5, "#,##0.00"),
    (0.125, "0.00%"),
    (123456.789, "0.00E+00"),
    (0.5, "h:mm:ss.0"),
    (1.5, "General;General"),
    (1.5, 'General" kg"'),
    (1 / 3, 'General" kg"'),
    (1.5, "#.##"),
    (1.5, "@"),
    (1 / 3, "@"),
    ("1.5", "General"),
    ("33.33333333", "General"),
    ("a.b.c", "General"),
)
CASES: tuple[tuple[float | str, str], ...] = (*((v, "General") for v in GENERAL), *OTHER)
CELL_FONTS = (CellFont("Arial", 16), CellFont("Calibri", 11, bold=True), CellFont("Verdana", 8))
IN_CELL_FONT = ((5, "General"), (1.5, "General"), (-100 / 3, "General"), (1.5, "0.00"))
COLUMNS = "normal_font\tcolumn\tcell_font\tvalue\tformat\twidth"


def cells() -> list[tuple[CellFont | None, float | str, str]]:
    """Each column's cell: its own font (``None``: the Normal font), value and format."""
    return [
        *((None, value, fmt) for value, fmt in CASES),
        *((font, value, fmt) for font in CELL_FONTS for value, fmt in IN_CELL_FONT),
    ]


def file_name(normal: CellFont) -> str:
    return f"general_fit_{normal.label.replace(' ', '_').lower()}.xlsx"


def copy_name(normal: CellFont) -> str:
    return file_name(normal).replace(".xlsx", ".saved.xlsx")


def _letter(column: int) -> str:
    out = ""
    while column:
        column, r = divmod(column - 1, 26)
        out = chr(65 + r) + out
    return out


def build(normal: CellFont, directory: Path | None = None) -> Path:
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
    ws = wb.active
    ws.title = "cells"
    for c, (font, value, fmt) in enumerate(cells(), start=1):
        cell = ws.cell(1, c, value)
        cell.number_format = fmt
        if font is not None:
            cell.font = Font(name=font.name, sz=font.size, b=font.bold or None, family=2)
    if directory is None:
        from capture.build import WORKBOOK_DIR

        directory = WORKBOOK_DIR / "general_fit"
    directory.mkdir(parents=True, exist_ok=True)
    path = (directory / file_name(normal)).resolve()
    wb.save(path)
    return path


def fitted() -> str:
    return f"A:{_letter(len(cells()))}"


def job_steps(normal: CellFont) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job."""
    return [
        {"op": "open"},
        {"op": "autofit", "columns": f"cells!{fitted()}"},
        {"op": "save_as", "name": copy_name(normal), "format": "xlsx"},
        {"op": "close", "save": False},
    ]


def rows(normal: CellFont, copy: Path) -> list[str]:
    """Each column's cell and its stored width (``-``: none, the sheet's default)."""
    xml = _sheets(copy)["cells"]
    widths: dict[int, str] = {}
    for first, last, width in re.findall(r'<col min="(\d+)" max="(\d+)" width="([\d.]+)"', xml):
        widths |= dict.fromkeys(range(int(first), int(last) + 1), width)
    return [
        "\t".join(
            [
                normal.label,
                str(c),
                font.label if font else "-",
                repr(value),
                fmt,
                widths.get(c, "-"),
            ]
        )
        for c, (font, value, fmt) in enumerate(cells(), start=1)
    ]


def run() -> Path:
    """Drive Excel for Mac over every Normal font; the layout file."""
    from capture.build import BUILD_DIR
    from capture.edition import edition_line, excel_build
    from capture.excel_watch import osascript_or_exit
    from capture.note_box import SCRIPT

    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    for normal in NORMALS:
        path = build(normal)
        copy = path.with_name(copy_name(normal))
        copy.unlink(missing_ok=True)
        fit = (
            f'autofit (entire column of range "{fitted()}" of worksheet "cells" of active workbook)'
        )
        proc = osascript_or_exit(str(SCRIPT), str(path), str(copy), copy.name, fit, seconds=600.0)
        if proc.returncode != 0:
            sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
        lines += rows(normal, copy)
        print(f"{normal.label}: saved", flush=True)
    header = {
        "suite": "general_fit (capture/general_fit.py)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        "method": "columns fitted through AppleScript's autofit; saved as xlsx; columns read",
    }
    return write_layout(MAC_OUT, header, lines, COLUMNS)


def read_job(result: Path, outcome: dict[str, Any]) -> Path:
    """The Windows layout file from a job's result (``capture/job.py read``)."""
    lines: list[str] = []
    for normal in NORMALS:
        lines += rows(normal, result / "artifacts" / copy_name(normal))
    header = {
        "suite": "general_fit (capture/general_fit.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": "general_fit.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "autofit; save_as xlsx; columns read",
    }
    return write_layout(WINDOWS_OUT, header, lines, COLUMNS)


def main(argv: list[str]) -> None:
    checked(argv, __doc__, ("run",))
    print(run())


if __name__ == "__main__":
    main(sys.argv[1:])
