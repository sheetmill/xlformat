"""Columns Excel fits under AutoFilter buttons and in pivot tables' label cells: both platforms.

    uv run python -m capture.job write drop_down JOB_ID OUT_DIR       # the Windows job
    uv run python -m capture.job read drop_down JOB_DIR RESULT_DIR
    uv run python -m capture.drop_down run       # drives Excel for Mac: filters, pivot refreshes

One workbook per Normal font of :data:`NORMALS`:

- ``filter``: the headers of :data:`HEADERS` in row 2 from column B over short data (one column's
  data longer than its header), and the same in row 2 from column J. Excel turns AutoFilter on
  for the first range (Windows: the job's ``press_keys``, Ctrl+Shift+L with it selected; Mac:
  AppleScript's ``autofilter range``) and fits columns B to O (``autofit``); the second range,
  without buttons, is the control.
- ``data``, ``short`` and ``long``: a pivot table's source, and on Windows the job's
  ``pivot_table`` builds two compact tables at ``A3`` of ``short`` (short item names, so the label
  cells decide the widths) and ``long`` (long ones, the control), with autofit on update, Excel's
  default. The saved copies are the Mac's input (``capture/build/files/drop_down/``,
  ``capture/job_copies.py``; Excel's saved paths removed): Excel for Mac refreshes
  each table, which fits its columns again.

Each saved copy's ``<col>`` widths and the pivot tables' cells are read. Writes
``tests/captures/drop_down.layout.tsv`` (Mac) and ``tests/captures/windows/drop_down.layout.tsv``.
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
from capture.job_copies import copies_dir, job_copy

ROOT = Path(__file__).resolve().parents[1]
MAC_OUT = ROOT / "tests" / "captures" / "drop_down.layout.tsv"
WINDOWS_OUT = ROOT / "tests" / "captures" / "windows" / "drop_down.layout.tsv"
NORMALS = (
    CellFont("Calibri", 11),
    CellFont("Aptos Narrow", 11),
    CellFont("Arial", 10),
    CellFont("Calibri", 14),
)
HEADERS = ("Region", "Q", "Amount in dollars", "Mmmmmmmmmmmm", "x", "Sales")
LONG_DATA = "a data value longer than its header"  # under the last header
FILTERED, CONTROL = 2, 10  # first columns (B, J)
SOURCE = {
    "short": [("A", "p", 3), ("B", "q", 5), ("A", "q", 7), ("B", "p", 2)],
    "long": [
        ("Northeastern territory", "Industrial supplies", 3),
        ("Southwestern territory", "Office furniture", 5),
        ("Northeastern territory", "Office furniture", 7),
    ],
}
COLUMNS = "normal_font\tsheet\twhat\tvalue"


def file_name(normal: CellFont) -> str:
    return f"drop_down_{normal.label.replace(' ', '_').lower()}.xlsx"


def copy_name(normal: CellFont) -> str:
    return file_name(normal).replace(".xlsx", ".saved.xlsx")


def _letter(column: int) -> str:
    out = ""
    while column:
        column, r = divmod(column - 1, 26)
        out = chr(65 + r) + out
    return out


def build(normal: CellFont, directory: Path) -> Path:
    """The workbook for one Normal font."""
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
    ws.title = "filter"
    for first in (FILTERED, CONTROL):
        for k, header in enumerate(HEADERS):
            ws.cell(2, first + k, header)
            for r in (3, 4, 5):
                last = k == len(HEADERS) - 1
                ws.cell(r, first + k, LONG_DATA if last and r == 4 else str(r))
    for name, rows in SOURCE.items():
        src = wb.create_sheet(f"data_{name}")
        src.append(["Region", "Product", "Amount"])
        for row in rows:
            src.append(list(row))
        wb.create_sheet(name)
    directory.mkdir(parents=True, exist_ok=True)
    path = (directory / file_name(normal)).resolve()
    wb.save(path)
    return path


def _filtered_range() -> str:
    return f"{_letter(FILTERED)}2:{_letter(FILTERED + len(HEADERS) - 1)}5"


def _fitted_columns() -> str:
    return f"{_letter(FILTERED)}:{_letter(CONTROL + len(HEADERS) - 1)}"


def job_steps(normal: CellFont) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job."""
    steps: list[dict[str, Any]] = [
        {"op": "open"},
        {
            "op": "press_keys",
            "sheet": "filter",
            "select": f"filter!{_filtered_range()}",
            "keys": [{"chord": ["ctrl", "shift", "l"]}, {"wait": 1}],
        },
        {"op": "autofit", "columns": f"filter!{_fitted_columns()}"},
    ]
    for name, rows in SOURCE.items():
        steps.append(
            {
                "op": "pivot_table",
                "source": f"data_{name}!A1:C{len(rows) + 1}",
                "destination": f"{name}!A3",
                "name": f"pivot_{name}",
                "rows": ["Region"],
                "columns": ["Product"],
                "values": [{"field": "Amount", "function": "sum"}],
            }
        )
    steps.append({"op": "save_as", "name": copy_name(normal), "format": "xlsx"})
    steps.append({"op": "close", "save": False})
    return steps


def _sheets(copy: Path) -> dict[str, str]:
    from capture.border_rows import _sheets as sheets

    return sheets(copy)


def rows(normal: CellFont, copy: Path) -> list[str]:
    """The layout lines of one saved copy.

    Each sheet's ``<col>`` elements, the filter, and the pivot sheets' cells as stored (shared
    strings resolved).
    """
    with zipfile.ZipFile(copy) as z:
        names = z.namelist()
        sst = (
            z.read("xl/sharedStrings.xml").decode("utf-8")
            if "xl/sharedStrings.xml" in names
            else ""
        )
        shared = ["".join(re.findall(r"<t[^>]*>([^<]*)</t>", si))
                  for si in re.findall(r"<si>(.*?)</si>", sst, flags=re.S)]  # fmt: skip
    out = []
    for sheet, xml in _sheets(copy).items():
        if sheet.startswith("data_"):
            continue
        out.append(
            "\t".join([normal.label, sheet, "cols", "".join(re.findall(r"<col [^>]*/>", xml))])
        )
        flt = re.search(r"<autoFilter[^>]*>", xml)
        if flt:
            out.append("\t".join([normal.label, sheet, "autofilter", flt[0]]))
        if sheet in SOURCE:
            for ref, attrs, body in re.findall(r'<c r="([A-Z]+\d+)"([^>]*)>(.*?)</c>', xml):
                v = re.search(r"<v>([^<]*)</v>", body)
                text = v[1] if v else ""
                if 't="s"' in attrs and text:
                    text = shared[int(text)]
                style = re.search(r'\bs="(\d+)"', attrs)
                out.append(
                    "\t".join([normal.label, sheet, ref, f"{text}|s={style[1] if style else 0}"])
                )
    return out


def write_layout(path: Path, header: dict[str, str], lines: list[str]) -> Path:
    head = [f"# {k}: {v}" for k, v in header.items()]
    path.write_text("\n".join([*head, COLUMNS, *lines]) + "\n", encoding="utf-8")
    return path


def mac_input(normal: CellFont) -> Path:
    """The Mac's input: the Windows job's saved copy, Excel's saved paths removed."""
    return job_copy("drop_down", copy_name(normal))


def statements() -> list[str]:
    """The Mac's AppleScript statements (``capture/note_box.applescript`` runs them)."""
    out = [
        f'autofilter range (range "{_filtered_range()}" of worksheet "filter" of active workbook)',
        f'autofit (entire column of range "{_fitted_columns()}" of worksheet "filter" of '
        "active workbook)",
    ]
    out += [f'refresh table (pivot table "pivot_{name}" of worksheet "{name}" of active workbook)'
            for name in SOURCE]  # fmt: skip
    return out


def run() -> Path:
    """Drive Excel for Mac over the Windows job's saved copies; the layout file."""
    import shutil

    from capture.build import BUILD_DIR, WORKBOOK_DIR
    from capture.edition import edition_line, excel_build
    from capture.excel_watch import osascript_or_exit
    from capture.note_box import SCRIPT

    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    for normal in NORMALS:
        directory = WORKBOOK_DIR / "drop_down"
        directory.mkdir(parents=True, exist_ok=True)
        path = directory / file_name(normal)
        shutil.copyfile(mac_input(normal), path)
        copy = path.with_name(copy_name(normal))
        copy.unlink(missing_ok=True)
        proc = osascript_or_exit(
            str(SCRIPT), str(path), str(copy), copy.name, *statements(), seconds=600.0
        )
        if proc.returncode != 0:
            sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
        lines += rows(normal, copy)
        print(f"{normal.label}: saved", flush=True)
    header = {
        "suite": "drop_down (capture/drop_down.py)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        "method": "AutoFilter and autofit, and pivot tables refreshed, through AppleScript, on the "
        "Windows job's saved copies; saved as xlsx; columns read",
    }
    return write_layout(MAC_OUT, header, lines)


def strip_saved(source: Path, target: Path) -> None:
    """``source`` without Excel's saved path (``x15ac:absPath``), ``cp:lastModifiedBy`` and the
    user a pivot cache names as its refresher (``refreshedBy``, written ``xlformat``)."""
    with zipfile.ZipFile(source) as zin, zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "xl/workbook.xml":
                data = re.sub(rb"<mc:AlternateContent[^>]*>.*?</mc:AlternateContent>", b"", data,
                              flags=re.S) if b"absPath" in data else data  # fmt: skip
            if info.filename == "docProps/core.xml":
                data = re.sub(rb"<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>", b"", data)
            if info.filename.startswith("xl/pivotCache/pivotCacheDefinition"):
                data = re.sub(rb'refreshedBy="[^"]*"', b'refreshedBy="xlformat"', data)
            zout.writestr(info, data)


def read_job(result: Path, outcome: dict[str, Any]) -> Path:
    """The Windows layout file from a job's result, and the Mac's inputs from its copies."""
    lines: list[str] = []
    inputs = copies_dir("drop_down")
    inputs.mkdir(parents=True, exist_ok=True)
    for normal in NORMALS:
        copy = result / "artifacts" / copy_name(normal)
        lines += rows(normal, copy)
        strip_saved(copy, inputs / copy_name(normal))
    header = {
        "suite": "drop_down (capture/drop_down.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": "drop_down.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "press_keys (Ctrl+Shift+L), autofit and pivot_table; save_as xlsx; columns read",
    }
    return write_layout(WINDOWS_OUT, header, lines)


def main(argv: list[str]) -> None:
    checked(argv, __doc__, ("run",))
    print(run())


if __name__ == "__main__":
    main(sys.argv[1:])
