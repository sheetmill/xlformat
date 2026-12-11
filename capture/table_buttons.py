"""Columns Excel fits under a table's (ListObject's) header buttons: both platforms.

    uv run python -m capture.job write table_buttons JOB_ID OUT_DIR       # the Windows job
    uv run python -m capture.job read table_buttons JOB_DIR RESULT_DIR
    uv run python -m capture.table_buttons run       # drives Excel for Mac

CAPTURING.md section 2 item 115 fitted AutoFilter headers and pivot tables' label cells; this
capture does the same for tables. One workbook per Normal font of :data:`NORMALS`, each sheet
holding the headers of :data:`HEADERS` in row 2 from column B over two rows of short data, so the
headers decide:

- ``table2`` and ``table9``: a table over them written in the file, in ``TableStyleMedium2``
  (Excel's default) and ``TableStyleMedium9`` (the style Show Details gives its table);
- ``filter``: an AutoFilter over them written in the file;
- ``plain``: neither, the control;
- ``made`` (Windows only): the plain range made a table by Excel (the job's ``add_table``,
  ``ListObjects.Add``) in ``TableStyleMedium9``.

Excel fits columns B to M of every sheet (AutoFit Column Width: the job's ``autofit``, the
Mac's ``autofit``) and saves a copy; each sheet's ``<col>`` elements are read. Writes
``tests/captures/table_buttons.layout.tsv`` (Mac) and
``tests/captures/windows/table_buttons.layout.tsv``.
"""

from __future__ import annotations

import json
import re
import sys
from pathlib import Path
from typing import Any

from capture.cases import CellFont
from capture.cli import checked

ROOT = Path(__file__).resolve().parents[1]
MAC_OUT = ROOT / "tests" / "captures" / "table_buttons.layout.tsv"
WINDOWS_OUT = ROOT / "tests" / "captures" / "windows" / "table_buttons.layout.tsv"
NORMALS = (
    CellFont("Calibri", 11),
    CellFont("Aptos Narrow", 11),
    CellFont("Arial", 10),
    CellFont("Calibri", 14),
)
HEADERS = (
    "Region",
    "Product",
    "Amount",
    "Units",
    "Date",
    "Num",
    "Q",
    "Sales",
    "Customer name",
    "Mmmmmmmmmmmm",
    "Amount in dollars",
    "x",
)
FIRST = 2  # column B
WRITTEN = {"table2": "TableStyleMedium2", "table9": "TableStyleMedium9"}
COLUMNS = "normal_font\tsheet\twhat\tvalue"


def _letter(column: int) -> str:
    out = ""
    while column:
        column, r = divmod(column - 1, 26)
        out = chr(65 + r) + out
    return out


def data_range() -> str:
    return f"{_letter(FIRST)}2:{_letter(FIRST + len(HEADERS) - 1)}4"


def fitted_columns() -> str:
    return f"{_letter(FIRST)}:{_letter(FIRST + len(HEADERS) - 1)}"


def sheet_names(platform: str) -> tuple[str, ...]:
    return ("table2", "table9", "filter", "plain", *(("made",) if platform == "windows" else ()))


def file_name(normal: CellFont, platform: str) -> str:
    return f"table_buttons_{platform}_{normal.label.replace(' ', '_').lower()}.xlsx"


def copy_name(normal: CellFont, platform: str) -> str:
    return file_name(normal, platform).replace(".xlsx", ".saved.xlsx")


def build(normal: CellFont, platform: str, directory: Path | None = None) -> Path:
    """The workbook for one Normal font and platform (into Excel's container by default)."""
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils.indexed_list import IndexedList
    from openpyxl.worksheet.table import Table, TableStyleInfo

    wb = Workbook()
    scheme = "minor" if normal.name == "Calibri" else None
    base = Font(name=normal.name, sz=normal.size, family=2, scheme=scheme)
    wb._fonts = IndexedList([base])
    for style in wb._named_styles:
        if style.name == "Normal":
            style.font = base
    first = True
    for name in sheet_names(platform):
        ws = wb.active if first else wb.create_sheet()
        first = False
        ws.title = name
        for k, header in enumerate(HEADERS):
            ws.cell(2, FIRST + k, header)
            for r in (3, 4):
                ws.cell(r, FIRST + k, str(r))
        if name in WRITTEN:
            table = Table(displayName=f"T_{name}", ref=data_range())
            table.tableStyleInfo = TableStyleInfo(name=WRITTEN[name], showRowStripes=True)
            ws.add_table(table)
        elif name == "filter":
            ws.auto_filter.ref = data_range()
    if directory is None:
        from capture.build import WORKBOOK_DIR

        directory = WORKBOOK_DIR / "table_buttons"
    directory.mkdir(parents=True, exist_ok=True)
    path = (directory / file_name(normal, platform)).resolve()
    wb.save(path)
    return path


def job_steps(normal: CellFont) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job."""
    steps: list[dict[str, Any]] = [
        {"op": "open"},
        {
            "op": "add_table",
            "range": f"made!{data_range()}",
            "has_headers": True,
            "name": "T_made",
            "style": "TableStyleMedium9",
        },
    ]
    steps += [
        {"op": "autofit", "columns": f"{name}!{fitted_columns()}"}
        for name in sheet_names("windows")
    ]
    steps.append({"op": "save_as", "name": copy_name(normal, "windows"), "format": "xlsx"})
    steps.append({"op": "close", "save": False})
    return steps


def statements() -> list[str]:
    """The Mac's AppleScript statements (``capture/note_box.applescript`` runs them)."""
    return [
        f'autofit (entire column of range "{fitted_columns()}" of worksheet "{name}" of '
        "active workbook)"
        for name in sheet_names("mac")
    ]


def rows(normal: CellFont, copy: Path) -> list[str]:
    """Each sheet's ``<col>`` elements and its table parts' style names."""
    from capture.border_rows import _sheets

    out = []
    for sheet, xml in _sheets(copy).items():
        out.append(
            "\t".join([normal.label, sheet, "cols", "".join(re.findall(r"<col [^>]*/>", xml))])
        )
        flt = re.search(r"<autoFilter[^>]*>", xml)
        if flt:
            out.append("\t".join([normal.label, sheet, "autofilter", flt[0]]))
        if "<tableParts" in xml:
            out.append("\t".join([normal.label, sheet, "table", "yes"]))
    return out


def write_layout(path: Path, header: dict[str, str], lines: list[str]) -> Path:
    head = [f"# {k}: {v}" for k, v in header.items()]
    path.write_text("\n".join([*head, COLUMNS, *lines]) + "\n", encoding="utf-8")
    return path


def run() -> Path:
    """Drive Excel for Mac over every Normal font; the layout file."""
    from capture.build import BUILD_DIR
    from capture.edition import edition_line, excel_build
    from capture.excel_watch import osascript_or_exit
    from capture.note_box import SCRIPT

    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    for normal in NORMALS:
        path = build(normal, "mac")
        copy = path.with_name(copy_name(normal, "mac"))
        copy.unlink(missing_ok=True)
        proc = osascript_or_exit(
            str(SCRIPT), str(path), str(copy), copy.name, *statements(), seconds=600.0
        )
        if proc.returncode != 0:
            sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
        lines += rows(normal, copy)
        print(f"{normal.label}: saved", flush=True)
    header = {
        "suite": "table_buttons (capture/table_buttons.py)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        "method": "tables and an AutoFilter written in the file, columns fitted through "
        "AppleScript; saved as xlsx; columns read",
    }
    return write_layout(MAC_OUT, header, lines)


def read_job(result: Path, outcome: dict[str, Any]) -> Path:
    """The Windows layout file from a job's result (``capture/job.py read``)."""
    lines: list[str] = []
    for normal in NORMALS:
        lines += rows(normal, result / "artifacts" / copy_name(normal, "windows"))
    header = {
        "suite": "table_buttons (capture/table_buttons.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": "table_buttons.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "tables and an AutoFilter written in the file, a table made with add_table; "
        "autofit; save_as xlsx; columns read",
    }
    return write_layout(WINDOWS_OUT, header, lines)


def main(argv: list[str]) -> None:
    checked(argv, __doc__, ("run",))
    print(run())


if __name__ == "__main__":
    main(sys.argv[1:])
