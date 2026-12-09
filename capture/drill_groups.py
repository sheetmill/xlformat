"""Which route Show Details takes across Normal fonts and sizes: Excel for Windows.

    uv run python -m capture.job write drill_groups JOB_ID OUT_DIR       # the Windows job
    uv run python -m capture.job read drill_groups JOB_DIR RESULT_DIR

``capture/drill_trigger.py`` found two behaviors among eight Normal fonts: under some, Show
Details fits the whole table (``bestFit``) as soon as a header's bold width passes a threshold
well over the default column; under others, as soon as any header would widen its column at
all. This capture maps them: six faces at eight sizes (:data:`NORMALS`), and per font the tables
of ``capture/drill_trigger.py`` (``R``, a header of interest, ``x``; short values) with the
headers of :func:`headers`: ``Ab``, and prefixes of its phrases whose bold width is nearest to
each of :data:`RATIOS` times the default column. Each new sheet is read as there.
Writes ``tests/captures/windows/drill_groups.layout.tsv``.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from capture import drill_trigger
from capture.cases import CellFont

ROOT = Path(__file__).resolve().parents[1]
WINDOWS_OUT = ROOT / "tests" / "captures" / "windows" / "drill_groups.layout.tsv"
FACES = ("Calibri", "Aptos Narrow", "Arial", "Verdana", "Tahoma", "Times New Roman")
SIZES = (8.0, 9.0, 10.0, 11.0, 12.0, 13.0, 14.0, 16.0)
NORMALS = tuple(CellFont(face, size) for face in FACES for size in SIZES)
RATIOS = (0.6, 0.8, 1.0, 1.1, 1.2, 1.25, 1.3, 1.35, 1.4, 1.45, 1.5, 1.6)


def headers(normal: CellFont) -> tuple[str, ...]:
    """``Ab``, then for each ratio the phrase prefix whose bold width (by xlformat's measure,
    chosen once) is nearest to it times the default column's points."""
    from xlformat import Font, file_column_metrics, text_width

    font = Font(normal.name, normal.size)
    bold = Font(normal.name, normal.size, bold=True)
    default = file_column_metrics(None, normal_font=font, platform="windows").points
    pool = {
        phrase[:n].rstrip() for phrase in drill_trigger.PHRASES for n in range(1, len(phrase) + 1)
    }
    widths = {text: text_width(text, bold, platform="windows") for text in sorted(pool)}
    out = [drill_trigger.SHORT]
    for ratio in RATIOS:
        text = min(widths, key=lambda t: (abs(widths[t] - ratio * default), t))
        if text not in out:
            out.append(text)
    return tuple(out)


def file_name(normal: CellFont) -> str:
    return f"drill_groups_{normal.label.replace(' ', '_').lower()}.xlsx"


def copy_name(normal: CellFont) -> str:
    return file_name(normal).replace(".xlsx", ".saved.xlsx")


def build(normal: CellFont, directory: Path) -> Path:
    """The workbook for one Normal font, as ``capture/drill_trigger.py`` builds its own."""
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
    ws.title = "data"
    for k, header in enumerate(headers(normal)):
        first = 1 + 4 * k
        for c, value in enumerate(("R", header, "x")):
            ws.cell(1, first + c, value)
        for r, (x, text) in enumerate(((3, "a"), (4, "b")), start=2):
            ws.cell(r, first, text)
            ws.cell(r, first + 1, text)
            ws.cell(r, first + 2, x)
    wb.create_sheet("pivot")
    directory.mkdir(parents=True, exist_ok=True)
    path = (directory / file_name(normal)).resolve()
    wb.save(path)
    return path


def job_steps(normal: CellFont) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job: the pivot tables, each grand total drilled."""
    count = len(headers(normal))
    steps: list[dict[str, Any]] = [{"op": "open"}]
    steps += [
        {
            "op": "pivot_table",
            "source": drill_trigger.source(k),
            "destination": f"pivot!A{3 + drill_trigger.STEP * k}",
            "name": f"PT{k + 1}",
            "rows": ["R"],
            "values": [{"field": "x", "function": "sum"}],
        }
        for k in range(count)
    ]
    steps += [
        {"op": "drill_down", "id": f"t{k + 1}", "range": f"pivot!{drill_trigger.grand_total(k)}"}
        for k in range(count)
    ]
    steps.append({"op": "save_as", "name": copy_name(normal), "format": "xlsx"})
    steps.append({"op": "close", "save": False})
    return steps


def read_job(result: Path, outcome: dict[str, Any]) -> Path:
    """The Windows layout file from a job's result (``capture/job.py read``)."""
    lines: list[str] = []
    for normal in NORMALS:
        lines += drill_trigger.rows(normal, result / "artifacts" / copy_name(normal))
    header = {
        "suite": "drill_groups (capture/drill_groups.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": "drill_groups.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "pivot_table, then drill_down (Range.ShowDetail) on each grand total; save_as "
        "xlsx; the new sheets read",
    }
    return drill_trigger.write_layout(WINDOWS_OUT, header, lines)
