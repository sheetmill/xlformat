"""Autofit of long word texts under larger Normal fonts: both platforms.

    uv run python -m capture.job write autofit_normal JOB_ID OUT_DIR   # the Windows job
    uv run python -m capture.job read autofit_normal JOB_DIR RESULT_DIR
    uv run python -m capture.autofit_normal run    # drives Excel for Mac

One workbook per case of :data:`BOOKS`, a sheet ``fit`` with one text of :data:`TEXTS` a column
from B (row 2), in the Normal font or, for a case with a cell font, in that font. Excel fits the
columns (the job's ``autofit``; on the Mac AppleScript's ``autofit`` through
``capture/note_box.applescript``) and saves an xlsx copy whose ``<col>`` widths are read.
Writes ``tests/captures/autofit_normal.layout.tsv`` (Mac) and its ``windows/`` twin.
"""

from __future__ import annotations

import json
import re
import sys
import zipfile
from pathlib import Path
from typing import Any

from capture.cases import CellFont
from capture.cli import checked

ROOT = Path(__file__).resolve().parents[1]
MAC_OUT = ROOT / "tests" / "captures" / "autofit_normal.layout.tsv"
WINDOWS_OUT = ROOT / "tests" / "captures" / "windows" / "autofit_normal.layout.tsv"
# (Normal font, the texts' cell font or None for the Normal font)
BOOKS = (
    (CellFont("Calibri", 12), None),
    (CellFont("Calibri", 13), None),
    (CellFont("Calibri", 14), None),
    (CellFont("Calibri", 15), None),
    (CellFont("Calibri", 16), None),
    (CellFont("Aptos Narrow", 14), None),
    (CellFont("Calibri", 11), CellFont("Calibri", 14)),
)
TEXTS = (
    "Region",
    "Amount in dollars",
    "Mmmmmmmmmmmm",
    "a data value longer than its header",
    "the quick brown fox jumps over the lazy dog",
    "iiiiiiiiiiiiiiiiiiiiiiiiiiiiii",
    "WWWWWWWWWWWW",
    "0000000000000000000000000",
    "Sum of Amount",
    "Grand Total",
    "Northeastern territory",
    "abcdefghijklmnopqrstuvwxyz",
    "ABCDEFGHIJKLMNOPQRSTUVWXYZ",
    "Office furniture and supplies",
    "mmmmmmmmmmmmmmmmmmmm",
    "a b c d e f g h i j k l m n",
    "Hello World",
    "Excel autofit measures this text",
    "0123456789 0123456789 0123456789",
    "llllllllllllllllllllllllllllllllllll",
)
COLUMNS = "case\tcolumn\ttext\twidth"


def label(normal: CellFont, cell: CellFont | None) -> str:
    return normal.label + (f" / {cell.label}" if cell else "")


def file_name(normal: CellFont, cell: CellFont | None) -> str:
    return "autofit_normal_" + re.sub(r"\W+", "_", label(normal, cell).lower()) + ".xlsx"


def copy_name(normal: CellFont, cell: CellFont | None) -> str:
    return file_name(normal, cell).replace(".xlsx", ".saved.xlsx")


def _last() -> str:
    from capture.drop_down import _letter

    return _letter(1 + len(TEXTS))


def build(normal: CellFont, cell: CellFont | None, directory: Path) -> Path:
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
    ws.title = "fit"
    for k, text in enumerate(TEXTS):
        c = ws.cell(2, 2 + k, text)
        if cell is not None:
            c.font = Font(name=cell.name, sz=cell.size, family=2)
    directory.mkdir(parents=True, exist_ok=True)
    path = (directory / file_name(normal, cell)).resolve()
    wb.save(path)
    return path


def job_steps(normal: CellFont, cell: CellFont | None) -> list[dict[str, Any]]:
    return [
        {"op": "open"},
        {"op": "autofit", "columns": f"fit!B:{_last()}"},
        {"op": "save_as", "name": copy_name(normal, cell), "format": "xlsx"},
        {"op": "close", "save": False},
    ]


def rows(normal: CellFont, cell: CellFont | None, copy: Path) -> list[str]:
    with zipfile.ZipFile(copy) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
    widths = dict(re.findall(r'<col min="(\d+)" max="\d+" width="([\d.]+)"', xml))
    return [
        "\t".join([label(normal, cell), str(2 + k), text, widths.get(str(2 + k), "-")])
        for k, text in enumerate(TEXTS)
    ]


def write_layout(path: Path, header: dict[str, str], lines: list[str]) -> Path:
    head = [f"# {k}: {v}" for k, v in header.items()]
    path.write_text("\n".join([*head, COLUMNS, *lines]) + "\n", encoding="utf-8")
    return path


def run() -> Path:
    from capture.build import BUILD_DIR, WORKBOOK_DIR
    from capture.edition import edition_line, excel_build
    from capture.excel_watch import osascript_or_exit
    from capture.note_box import SCRIPT

    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    statement = (
        f'autofit (entire column of range "B:{_last()}" of worksheet "fit" of active workbook)'
    )
    for normal, cell in BOOKS:
        path = build(normal, cell, WORKBOOK_DIR / "autofit_normal")
        copy = path.with_name(copy_name(normal, cell))
        copy.unlink(missing_ok=True)
        proc = osascript_or_exit(str(SCRIPT), str(path), str(copy), copy.name, statement,
                                 seconds=600.0)  # fmt: skip
        if proc.returncode != 0:
            sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
        lines += rows(normal, cell, copy)
        print(f"{label(normal, cell)}: saved", flush=True)
    header = {
        "suite": "autofit_normal (capture/autofit_normal.py)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        "method": "autofit through AppleScript; saved as xlsx; columns read",
    }
    return write_layout(MAC_OUT, header, lines)


def read_job(result: Path, outcome: dict[str, Any]) -> Path:
    lines: list[str] = []
    for normal, cell in BOOKS:
        lines += rows(normal, cell, result / "artifacts" / copy_name(normal, cell))
    header = {
        "suite": "autofit_normal (capture/autofit_normal.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": "autofit_normal.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "autofit; save_as xlsx; columns read",
    }
    return write_layout(WINDOWS_OUT, header, lines)


def main(argv: list[str]) -> None:
    checked(argv, __doc__, ("run",))
    print(run())


if __name__ == "__main__":
    main(sys.argv[1:])
