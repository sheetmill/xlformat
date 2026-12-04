"""The height Excel for Windows fits a row to text turned to 90 and -90 degrees: a capture job.

    uv run python -m capture.job write turned_rows JOB_ID OUT_DIR
    uv run python -m capture.job read turned_rows JOB_DIR RESULT_DIR

One workbook per Normal font of :data:`NORMALS` (no ``customHeight``), a case a row in column A:
a text at 90 or -90 degrees in a cell font, the row fitted by Excel on opening; the job reads each
row's height. Writes ``tests/captures/windows/turned_rows.layout.tsv``: the Normal font, the row,
the cell's font, the rotation, the height in points and the text.
"""

from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from capture.cases import CellFont

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "tests" / "captures" / "windows" / "turned_rows.layout.tsv"
SHEET = "rows"
NORMALS = (CellFont("Calibri", 11), CellFont("Aptos Narrow", 11))
TEXTS = ("Rot", "Rotated text here", "Rotated text here, and more of it")
COLUMNS = "normal_font\trow\tfont\trotation\theight\ttext"


@dataclass(frozen=True, slots=True)
class Case:
    font: CellFont
    rotation: int
    text: str


def cases() -> list[Case]:
    found = [
        Case(CellFont("Calibri", size), angle, text)
        for size in range(5, 37)
        for angle in (90, -90)
        for text in TEXTS
    ]
    found += [
        Case(CellFont(face, size), 90, text)
        for face in ("Arial", "Times New Roman")
        for size in (8, 9, 11, 14, 20)
        for text in TEXTS
    ]
    return found


def file_name(normal: CellFont) -> str:
    return f"turned_rows_{normal.label.replace(' ', '_').lower()}.xlsx"


def build(normal: CellFont, directory: Path) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils.indexed_list import IndexedList

    wb = Workbook()
    scheme = "minor" if normal.name == "Calibri" else None
    base = Font(name=normal.name, sz=normal.size, family=2, scheme=scheme)
    wb._fonts = IndexedList([base])
    for style in wb._named_styles:
        if style.name == "Normal":
            style.font = base
    ws = wb.active
    ws.title = SHEET
    for r, case in enumerate(cases(), 1):
        cell = ws.cell(row=r, column=1, value=case.text)
        cell.data_type = "s"
        cell.font = Font(name=case.font.name, sz=case.font.size, family=2)
        stored = case.rotation if case.rotation >= 0 else 90 - case.rotation
        cell.alignment = Alignment(textRotation=stored)
    directory.mkdir(parents=True, exist_ok=True)
    path = (directory / file_name(normal)).resolve()
    wb.save(path)
    return path


def job_steps() -> list[dict[str, Any]]:
    n = len(cases())
    return [
        {"op": "open"},
        {"op": "read", "id": "heights", "range": f"{SHEET}!A1:A{n}", "props": ["row_height"]},
        {"op": "close", "save": False},
    ]


def read_job(outcome: dict[str, Any]) -> Path:
    """The layout file from a job's result (``capture/job.py read``)."""
    from capture.job import _results

    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    lines = []
    for normal in NORMALS:
        got = _results(by_file[file_name(normal)])["heights"]["row_height"]
        for r, (case, (height,)) in enumerate(zip(cases(), got, strict=True), 1):
            lines.append(
                f"{normal.label}\t{r}\t{case.font.label}\t{case.rotation}\t{float(height):g}"
                f"\t{case.text}"
            )
    header = {
        "suite": "turned_rows (capture/turned_rows.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": "turned_rows.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "rows fitted on opening; row_height read",
    }
    head = [f"# {k}: {v}" for k, v in header.items()]
    OUT.write_text("\n".join([*head, COLUMNS, *lines]) + "\n", encoding="utf-8")
    return OUT
