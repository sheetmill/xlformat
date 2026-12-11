"""The columns Show Details widens on its header pass: Excel for Windows.

    uv run python -m capture.job write drill_pass JOB_ID OUT_DIR       # the Windows job
    uv run python -m capture.job read drill_pass JOB_DIR RESULT_DIR

Show Details fits every column of its table (``bestFit``, CAPTURING.md section 2 item 121) when a
text, a header's included, is wider than its column by itself, or a date would show ``####``;
otherwise it widens only the columns whose header with its filter button is wider than the column.
Here each Normal font of ``capture/drill_headers.py`` gets headers that fit the default column by
themselves but not with the button (:data:`HEADERS`, chosen once by the measure with a point and a
half to spare on each side and written out), between ``Region`` (the pivot table's row field) and
``x`` (its value), over two records of short values. As in ``capture/drill_widths.py``: the job
builds the pivot table and drills its grand total; the new sheet's ``<col>`` elements are read.
Writes ``tests/captures/windows/drill_pass.layout.tsv``.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from capture import drill_widths
from capture.cases import CellFont
from capture.drill_headers import NORMALS

ROOT = Path(__file__).resolve().parents[1]
WINDOWS_OUT = ROOT / "tests" / "captures" / "windows" / "drill_pass.layout.tsv"
RECORDS = ((3, "a"), (4, "b"))  # x, and the Region and every other text
HEADERS: dict[str, tuple[str, ...]] = {
    "Calibri 11": (
        "Product",
        "Amount",
        "Quantity",
        "Discount",
        "Category",
        "Supplier",
        "Shipping",
        "Manager",
        "Revenue",
        "Margin",
        "Country",
        "Segment",
        "Channel",
        "Invoice",
        "iiiiiiiiiiii",
        "0000000",
        "Order ID",
        "Unit cost",
        "Priority",
        "Territory",
    ),
    "Aptos Narrow 11": (
        "Product",
        "Amount",
        "Quantity",
        "Discount",
        "Category",
        "Supplier",
        "Shipping",
        "Returned",
        "Manager",
        "Revenue",
        "Margin",
        "Country",
        "Segment",
        "Channel",
        "Invoice",
        "iiiiiiiiiiii",
        "0000000",
        "Order ID",
        "Unit cost",
        "Due date",
        "Priority",
        "Territory",
    ),
    "Arial 10": (
        "Product",
        "Amount",
        "Quantity",
        "Discount",
        "Category",
        "Supplier",
        "Shipping",
        "Returned",
        "Manager",
        "Revenue",
        "Country",
        "Segment",
        "Channel",
        "iiiiiiiiiiiiiii",
        "0000000",
        "Order ID",
        "Unit cost",
        "Net sales",
        "Total due",
        "Due date",
        "Territory",
        "Abcdefgh",
    ),
    "Calibri 14": (
        "Customer",
        "Quantity",
        "Discount",
        "Category",
        "Shipping",
        "Returned",
        "Employee",
        "Manager",
        "Revenue",
        "Segment",
        "0000000",
        "Order ID",
        "Unit cost",
        "Net sales",
        "Total due",
        "Due date",
        "Territory",
        "Abcdefgh",
        "Abcdefghi",
    ),
    "Arial 12": (
        "Customer",
        "Discount",
        "Category",
        "Supplier",
        "Shipping",
        "Returned",
        "Manager",
        "Revenue",
        "Segment",
        "Channel",
        "iiiiiiiiiiiiiii",
        "0000000",
        "Order ID",
        "Unit cost",
        "Net sales",
        "Total due",
        "Due date",
        "Territory",
        "Abcdefgh",
    ),
    "Times New Roman 11": (
        "Product",
        "Amount",
        "Quantity",
        "Discount",
        "Category",
        "Supplier",
        "Shipping",
        "Returned",
        "Manager",
        "Revenue",
        "Country",
        "Segment",
        "Channel",
        "Invoice",
        "iiiiiiiiiiiiiii",
        "0000000",
        "Order ID",
        "Unit cost",
        "Net sales",
        "Total due",
        "Due date",
        "Priority",
        "Territory",
    ),
    "Verdana 10": (
        "Product",
        "Customer",
        "Quantity",
        "Discount",
        "Category",
        "Supplier",
        "Shipping",
        "Returned",
        "Employee",
        "Manager",
        "Revenue",
        "Country",
        "Segment",
        "Channel",
        "0000000",
        "Order ID",
        "Unit cost",
        "Net sales",
        "Total due",
        "Due date",
        "Territory",
        "Abcdefgh",
    ),
    "Aptos Narrow 16": (
        "Customer",
        "Discount",
        "Category",
        "Shipping",
        "Returned",
        "Employee",
        "Revenue",
        "Segment",
        "WWWWW",
        "iiiiiiiiiiiiiii",
        "0000000",
        "Unit cost",
        "Net sales",
        "Total due",
        "Due date",
        "Abcdefgh",
        "Abcdefghi",
    ),
    "Tahoma 9": (
        "Product",
        "Amount",
        "Customer",
        "Quantity",
        "Discount",
        "Category",
        "Supplier",
        "Shipping",
        "Returned",
        "Employee",
        "Manager",
        "Revenue",
        "Country",
        "Segment",
        "Channel",
        "0000000",
        "Order ID",
        "Unit cost",
        "Net sales",
        "Total due",
        "Due date",
        "Territory",
        "Abcdefgh",
        "Abcdefghi",
    ),
    "Georgia 12": (
        "Customer",
        "Returned",
        "Employee",
        "WWWWW",
        "0000000",
        "Order ID",
        "Total due",
        "Ship mode",
        "Territory",
        "Abcdefgh",
        "Abcdefghi",
        "Abcdefghij",
    ),
}


def columns(normal: CellFont) -> tuple[str, ...]:
    """The source's headers for one Normal font, in order."""
    return ("Region", *HEADERS[normal.label], "x")


def file_name(normal: CellFont) -> str:
    return f"drill_pass_{normal.label.replace(' ', '_').lower()}.xlsx"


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
    ws.append(list(columns(normal)))
    for x, text in RECORDS:
        ws.append([x if h == "x" else text for h in columns(normal)])
    wb.create_sheet("pivot")
    directory.mkdir(parents=True, exist_ok=True)
    path = (directory / file_name(normal)).resolve()
    wb.save(path)
    return path


def job_steps(normal: CellFont) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job: the pivot table, its grand total drilled."""
    last = drill_widths._letter(len(columns(normal)))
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
        "suite": "drill_pass (capture/drill_pass.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": "drill_pass.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "pivot_table and drill_down (Range.ShowDetail) on its grand total; save_as "
        "xlsx; the new sheet's columns read",
    }
    return drill_widths.write_layout(WINDOWS_OUT, header, lines)
