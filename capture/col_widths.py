"""The ``<col width>`` Excel stores for a width set in Column Width dialog units, both platforms.

    uv run python -m capture.col_widths run            # drives Excel for Mac (macOS VM)
    uv run python -m capture.job write col_widths JOB_ID OUT_DIR    # the Windows job
    uv run python -m capture.job read col_widths JOB_DIR RESULT_DIR

One workbook per Normal font of :data:`NORMALS`, a sheet ``widths`` whose columns from B each
take one width of :data:`WIDTHS` the way a user sets it: on the Mac
``capture/col_widths.applescript`` sets each column's ``column width``; on Windows the job's
``set_size`` sets ``ColumnWidth``. Each
column's width is read back in units, the workbook saved as an xlsx copy, and the copy's
``<col>`` elements read: the stored ``width`` and ``customWidth`` of each column.

Writes ``tests/captures/col_widths.layout.tsv`` (Mac) and
``tests/captures/windows/col_widths.layout.tsv``: the Normal font, the column, the width set,
the width read back, the stored width (``repr`` of the attribute's float) and ``customWidth``.
"""

from __future__ import annotations

import json
import re
import sys
import zipfile
from pathlib import Path
from typing import Any

from capture.build import BUILD_DIR, WORKBOOK_DIR
from capture.cases import CellFont
from capture.cli import checked

ROOT = Path(__file__).resolve().parents[1]
DIRECTORY = WORKBOOK_DIR / "col_widths"
SCRIPT = Path(__file__).with_name("col_widths.applescript")
MAC_OUT = ROOT / "tests" / "captures" / "col_widths.layout.tsv"
WINDOWS_OUT = ROOT / "tests" / "captures" / "windows" / "col_widths.layout.tsv"
SHEET = "widths"
# Normal fonts whose digit width and column padding differ: Calibri 11 (7 pixels), Aptos Narrow
# 11 (Windows' default), Arial 10, Times New Roman 12, Calibri 14 and Arial 20 (wider digits and
# padding)
NORMALS = (
    CellFont("Calibri", 11),
    CellFont("Aptos Narrow", 11),
    CellFont("Arial", 10),
    CellFont("Times New Roman", 12),
    CellFont("Calibri", 14),
    CellFont("Arial", 20),
)
# dialog widths as a user types them: narrow columns (under one character and its padding),
# the defaults, whole and two-decimal widths, a width with more digits than the dialog shows,
# and the 255 maximum
WIDTHS = (
    0.08, 0.25, 0.5, 0.75, 0.92, 1.0, 1.29, 1.5, 2.0, 2.71, 3.33, 5.5, 7.123456, 8.0,
    8.43, 8.5, 9.14, 10.0, 10.71, 12.5, 13.0, 15.29, 20.0, 33.33, 50.0, 64.57, 100.0,
    100.7, 180.25, 255.0,
)  # fmt: skip
COLUMNS = "normal_font\tcolumn\tset_width\tread_width\tstored_width\tcustom_width"


def letter(k: int) -> str:
    """The column letter of the ``k``-th width (0 is column B)."""
    n = k + 2
    out = ""
    while n:
        n, r = divmod(n - 1, 26)
        out = chr(65 + r) + out
    return out


def file_name(normal: CellFont) -> str:
    return f"col_widths_{normal.label.replace(' ', '_').lower()}.xlsx"


def copy_name(normal: CellFont) -> str:
    return file_name(normal).replace(".xlsx", ".saved.xlsx")


def build(normal: CellFont, directory: Path | None = None) -> Path:
    """Write the workbook for one Normal font (into Excel's container by default); its path."""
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
    ws.title = SHEET
    ws["A1"] = "width"
    for k, w in enumerate(WIDTHS):
        cell = ws[f"{letter(k)}1"]
        cell.value = repr(w)
        cell.data_type = "s"
    directory = DIRECTORY if directory is None else directory
    directory.mkdir(parents=True, exist_ok=True)
    path = (directory / file_name(normal)).resolve()
    wb.save(path)
    return path


def job_steps(normal: CellFont) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job."""
    steps: list[dict[str, Any]] = [{"op": "open"}]
    for k, w in enumerate(WIDTHS):
        col = letter(k)
        steps.append({"op": "set_size", "columns": f"{SHEET}!{col}:{col}", "width": w})
    last = letter(len(WIDTHS) - 1)
    steps.append({"op": "read", "id": "widths", "range": f"{SHEET}!B1:{last}1",
                  "props": ["column_width"]})  # fmt: skip
    steps.append({"op": "save_as", "name": copy_name(normal), "format": "xlsx"})
    steps.append({"op": "close", "save": False})
    return steps


def stored(path: Path) -> dict[str, tuple[str, str]]:
    """Column letter -> (``width``, ``customWidth``) of the first sheet's ``<col>`` elements."""
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
    out: dict[str, tuple[str, str]] = {}
    for attrs in re.findall(r"<col ([^>]*)/>", xml):
        a = dict(re.findall(r'(\w+)="([^"]*)"', attrs))
        for n in range(int(a["min"]), int(a["max"]) + 1):
            if n >= 2:
                out[letter(n - 2)] = (a.get("width", ""), a.get("customWidth", ""))
    return out


def rows(normal: CellFont, read: list[str], copy: Path) -> list[str]:
    cols = stored(copy)
    out = []
    for k, w in enumerate(WIDTHS):
        width, custom = cols.get(letter(k), ("", ""))
        out.append(f"{normal.label}\t{letter(k)}\t{w!r}\t{read[k]}\t{width}\t{custom}")
    return out


def write_layout(path: Path, header: dict[str, str], lines: list[str]) -> Path:
    head = [f"# {k}: {v}" for k, v in header.items()]
    path.write_text("\n".join([*head, COLUMNS, *lines]) + "\n", encoding="utf-8")
    return path


def run() -> Path:
    """Drive Excel for Mac over every Normal font; the layout file."""
    from capture.edition import edition_line, excel_build
    from capture.excel_watch import osascript_or_exit

    lines: list[str] = []
    for normal in NORMALS:
        path = build(normal)
        copy = path.with_name(copy_name(normal))
        copy.unlink(missing_ok=True)
        widths = ",".join(repr(w) for w in WIDTHS)
        proc = osascript_or_exit(
            str(SCRIPT), str(path), path.name, str(copy), widths, copy.name, seconds=300.0
        )
        if proc.returncode != 0:
            sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
        read = proc.stdout.strip().split("\x1f")
        lines += rows(normal, read, copy)
        print(f"{normal.label}: {len(read)} columns", flush=True)
    edition = edition_line().removeprefix("# edition: ")
    header = {
        "suite": "col_widths (capture/col_widths.py)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition,
        "method": "AppleScript column width per column, read back, saved as xlsx; <col> read",
    }
    return write_layout(MAC_OUT, header, lines)


def read_job(result: Path, outcome: dict[str, Any]) -> Path:
    """The Windows layout file from a job's result (``capture/job.py read``)."""
    from capture.job import _results

    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    lines: list[str] = []
    for normal in NORMALS:
        grid = _results(by_file[file_name(normal)])["widths"]["column_width"]
        read = [repr(float(v)) for v in grid[0]]
        lines += rows(normal, read, result / "artifacts" / copy_name(normal))
    header = {
        "suite": "col_widths (capture/col_widths.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": "col_widths.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "set_size per column, column_width read back, save_as xlsx; <col> read",
    }
    return write_layout(WINDOWS_OUT, header, lines)


def main(argv: list[str]) -> None:
    args = checked(argv, __doc__, ("run",))
    if args[0] == "run":
        BUILD_DIR.mkdir(parents=True, exist_ok=True)
        print(run())


if __name__ == "__main__":
    main(sys.argv[1:])
