"""The columns Show Details widens for their headers alone: Excel for Windows.

    uv run python -m capture.job write drill_headers JOB_ID OUT_DIR       # the Windows job
    uv run python -m capture.job read drill_headers JOB_DIR RESULT_DIR

Show Details fits every column of its table (``bestFit``, CAPTURING.md section 2 item 121) when a
value is wider than its column; otherwise it widens only the columns whose header with its filter
button is wider than the column. This capture keeps every value short, so Excel takes that second
pass, over headers of many widths (:data:`HEADERS`) under the Normal fonts of :data:`NORMALS`. As in
``capture/drill_widths.py``: the job builds a compact pivot table (``Region`` down, the sum of
``x``) and drills its grand total; the new sheet's ``<col>`` elements are read. Writes
``tests/captures/windows/drill_headers.layout.tsv``.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from capture import drill_widths
from capture.cases import CellFont

ROOT = Path(__file__).resolve().parents[1]
WINDOWS_OUT = ROOT / "tests" / "captures" / "windows" / "drill_headers.layout.tsv"
NORMALS = (
    CellFont("Calibri", 11),
    CellFont("Aptos Narrow", 11),
    CellFont("Arial", 10),
    CellFont("Calibri", 14),
    CellFont("Arial", 12),
    CellFont("Times New Roman", 11),
    CellFont("Verdana", 10),
    CellFont("Aptos Narrow", 16),
    CellFont("Tahoma", 9),
    CellFont("Georgia", 12),
)
HEADERS = (
    "Region",
    "Product",
    "Amount",
    "Customer",
    "Units sold",
    "Customer name",
    "Amount in dollars",
    "Mmmmmmmmmmmm",
    "iiiiiiiiiiiiiiiiiiiiiiii",
    "WWWWWWWWWW",
    "0000000000000",
    "Quarterly revenue by region",
    "Net amount after returns and discounts",
    "A header longer than most of the others here",
    "Ab",
    "Sales",
    "Num",
    "x",
)
RECORDS = ((3, "a"), (4, "b"))  # x, and the Region and every other text


def file_name(normal: CellFont) -> str:
    return f"drill_headers_{normal.label.replace(' ', '_').lower()}.xlsx"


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
    ws.title = drill_widths.SOURCE
    ws.append(list(HEADERS))
    for x, text in RECORDS:
        ws.append([x if h == "x" else text for h in HEADERS])
    wb.create_sheet("pivot")
    directory.mkdir(parents=True, exist_ok=True)
    path = (directory / file_name(normal)).resolve()
    wb.save(path)
    return path


def job_steps(normal: CellFont) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job: the pivot table, its grand total drilled."""
    last = drill_widths._letter(len(HEADERS))
    return [
        {"op": "open"},
        {
            "op": "pivot_table",
            "source": f"{drill_widths.SOURCE}!A1:{last}{1 + len(RECORDS)}",
            "destination": "pivot!A3",
            "name": "PT",
            "rows": ["Region"],
            "values": [{"field": "x", "function": "sum"}],
        },
        {"op": "drill_down", "id": "grand_total", "range": f"pivot!B{3 + 1 + len(RECORDS)}"},
        {"op": "save_as", "name": copy_name(normal), "format": "xlsx"},
        {"op": "close", "save": False},
    ]


def read_job(result: Path, outcome: dict[str, Any]) -> Path:
    """The Windows layout file from a job's result (``capture/job.py read``)."""
    lines: list[str] = []
    for normal in NORMALS:
        lines += drill_widths.rows(normal, result / "artifacts" / copy_name(normal))
    header = {
        "suite": "drill_headers (capture/drill_headers.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": "drill_headers.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "pivot_table and drill_down (Range.ShowDetail) on its grand total; save_as "
        "xlsx; the new sheet's columns read",
    }
    return drill_widths.write_layout(WINDOWS_OUT, header, lines)
