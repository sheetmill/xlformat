"""The columns Show Details widens on the sheet it makes: Excel for Windows.

    uv run python -m capture.job write drill_widths JOB_ID OUT_DIR       # the Windows job
    uv run python -m capture.job read drill_widths JOB_DIR RESULT_DIR

Show Details (the object model's ``Range.ShowDetail``, the job's ``drill_down``) puts a pivot
value's records on a new sheet as a table and widens its columns to fit, never narrowing them.
One workbook per Normal font of :data:`NORMALS`: a source whose headers are :data:`HEADERS` over
two records of short values, one column (``Note``) holding a value longer than its header, and a
number column ``x``; the job builds a compact pivot table of it (``Region`` down, the sum of
``x``) and drills its grand total. The new sheet's ``<col>`` elements and its table's style are
read. Writes ``tests/captures/windows/drill_widths.layout.tsv``.
"""

from __future__ import annotations

import json
import re
import zipfile
from pathlib import Path
from typing import Any

from capture.cases import CellFont

ROOT = Path(__file__).resolve().parents[1]
WINDOWS_OUT = ROOT / "tests" / "captures" / "windows" / "drill_widths.layout.tsv"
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
    "Note",
    "x",
)
LONG = "a data value longer than its header"
RECORDS = ((3, "a"), (4, "b"))  # x, and the Region and every other text
SOURCE = "data"
COLUMNS = "normal_font\tsheet\twhat\tvalue"


def file_name(normal: CellFont) -> str:
    return f"drill_widths_{normal.label.replace(' ', '_').lower()}.xlsx"


def copy_name(normal: CellFont) -> str:
    return file_name(normal).replace(".xlsx", ".saved.xlsx")


def build(normal: CellFont, directory: Path) -> Path:
    """The workbook for one Normal font: the source sheet and an empty ``pivot`` sheet."""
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
    ws.title = SOURCE
    ws.append(list(HEADERS))
    for x, text in RECORDS:
        ws.append([x if h == "x" else LONG if h == "Note" else text for h in HEADERS])
    wb.create_sheet("pivot")
    directory.mkdir(parents=True, exist_ok=True)
    path = (directory / file_name(normal)).resolve()
    wb.save(path)
    return path


def _letter(column: int) -> str:
    out = ""
    while column:
        column, r = divmod(column - 1, 26)
        out = chr(65 + r) + out
    return out


def job_steps(normal: CellFont) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job: the pivot table, its grand total drilled."""
    last = _letter(len(HEADERS))
    grand_total = f"pivot!B{3 + 1 + len(RECORDS)}"  # under the header row and the items
    return [
        {"op": "open"},
        {
            "op": "pivot_table",
            "source": f"{SOURCE}!A1:{last}{1 + len(RECORDS)}",
            "destination": "pivot!A3",
            "name": "PT",
            "rows": ["Region"],
            "values": [{"field": "x", "function": "sum"}],
        },
        {"op": "drill_down", "id": "grand_total", "range": grand_total},
        {"op": "save_as", "name": copy_name(normal), "format": "xlsx"},
        {"op": "close", "save": False},
    ]


def rows(normal: CellFont, copy: Path) -> list[str]:
    """The drilled sheet's ``<col>`` elements, header cells and table style, by sheet."""
    from capture.border_rows import _sheets

    out = []
    with zipfile.ZipFile(copy) as z:
        tables = [z.read(n).decode("utf-8") for n in z.namelist() if n.startswith("xl/tables/")]
    for sheet, xml in _sheets(copy).items():
        if sheet in (SOURCE, "pivot"):
            continue
        cols = "".join(re.findall(r"<col [^>]*/>", xml))
        out.append("\t".join([normal.label, sheet, "cols", cols]))
        out.append(
            "\t".join(
                [
                    normal.label,
                    sheet,
                    "format",
                    (re.search(r"<sheetFormatPr[^>]*>", xml) or [""])[0],
                ]
            )
        )
    for table in tables:
        style = re.search(r'<tableStyleInfo [^>]*name="([^"]+)"', table)
        ref = re.search(r'\bref="([^"]+)"', table)
        out.append(
            "\t".join(
                [normal.label, "-", "table", f"{ref[1] if ref else ''} {style[1] if style else ''}"]
            )
        )
    return out


def write_layout(path: Path, header: dict[str, str], lines: list[str]) -> Path:
    head = [f"# {k}: {v}" for k, v in header.items()]
    path.write_text("\n".join([*head, COLUMNS, *lines]) + "\n", encoding="utf-8")
    return path


def read_job(result: Path, outcome: dict[str, Any]) -> Path:
    """The Windows layout file from a job's result (``capture/job.py read``)."""
    lines: list[str] = []
    for normal in NORMALS:
        lines += rows(normal, result / "artifacts" / copy_name(normal))
    header = {
        "suite": "drill_widths (capture/drill_widths.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": "drill_widths.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "pivot_table and drill_down (Range.ShowDetail) on its grand total; save_as "
        "xlsx; the new sheet's columns read",
    }
    return write_layout(WINDOWS_OUT, header, lines)
