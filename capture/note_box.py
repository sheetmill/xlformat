"""Where Excel puts a note's box when it adds a note: both platforms.

    uv run python -m capture.note_box run          # drives Excel for Mac
    uv run python -m capture.job write note_box JOB_ID OUT_DIR       # the Windows job
    uv run python -m capture.job read note_box JOB_DIR RESULT_DIR
    uv run python -m capture.note_box more         # drives Excel for Mac: merged cells, defaults
    uv run python -m capture.job write note_box_more JOB_ID OUT_DIR  # its Windows job

One workbook per Normal font of :data:`NORMALS` and kind of :data:`KINDS`, a sheet ``notes``: Excel
sets the kind's column widths (dialog units) and row heights (points), hides its columns and rows,
adds a note at each of its cells (on the Mac AppleScript's ``add comment`` through
``capture/note_box.applescript``, on Windows the job's ``set_size``, ``hide`` and ``add_note``) and
saves an xlsx copy. The copy's VML drawing gives each note's ``x:Anchor`` (the left column and its
offset, the top row and its offset, the right column and its offset, the bottom row and its
offset; 0-based, offsets in pixels) and its shape's ``margin-left``, ``margin-top``, ``width``
and ``height``; its sheet gives the stored ``<col>`` and ``<row>`` sizes. Kinds: ``plain`` (cells
across the sheet and at its last rows and columns), ``sizes`` (columns and rows of many sizes
under the box), ``hidden`` (hidden columns and rows under it) and ``edges`` (tall last rows and
wide last columns). Writes ``tests/captures/note_box.layout.tsv`` (Mac) and
``tests/captures/windows/note_box.layout.tsv``. ``more`` (:data:`KINDS_MORE`) adds notes on merged
cells and sheets whose ``<sheetFormatPr>`` sets ``defaultColWidth`` or ``baseColWidth``, writing
``note_box_more.layout.tsv`` and its ``windows/`` twin.
"""

from __future__ import annotations

import json
import re
import sys
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from capture.cases import CellFont
from capture.cli import checked

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = Path(__file__).with_name("note_box.applescript")
MAC_OUT = ROOT / "tests" / "captures" / "note_box.layout.tsv"
WINDOWS_OUT = ROOT / "tests" / "captures" / "windows" / "note_box.layout.tsv"
MORE_MAC_OUT = ROOT / "tests" / "captures" / "note_box_more.layout.tsv"
MORE_WINDOWS_OUT = ROOT / "tests" / "captures" / "windows" / "note_box_more.layout.tsv"
SHEET = "notes"
NORMALS = (
    CellFont("Calibri", 11),
    CellFont("Aptos Narrow", 11),
    CellFont("Aptos Narrow", 12),
    CellFont("Arial", 10),
    CellFont("Calibri", 14),
    CellFont("Times New Roman", 12),
)
COLUMNS = "normal_font\tkind\tcell\tanchor\tmargin_left\tmargin_top\twidth\theight"


@dataclass(frozen=True, slots=True)
class Kind:
    """A sheet's sizes, hidden columns and rows, and the cells that get a note."""

    widths: tuple[tuple[str, float], ...] = ()  # (columns such as "B:B", dialog units)
    heights: tuple[tuple[str, float], ...] = ()  # (rows such as "2:2", points)
    hidden: tuple[str, ...] = ()  # columns ("C:C") and rows ("3:3")
    cells: tuple[str, ...] = ()
    merges: tuple[str, ...] = ()  # ranges merged before the notes are added
    sheet_format: tuple[tuple[str, float], ...] = ()  # <sheetFormatPr> attributes in the file


_EDGE_CELLS = (
    "A1048576", "A1048575", "A1048574", "A1048573", "A1048572", "A1048571", "B1048575",
    "XFD1", "XFC1", "XFB1", "XFA1", "XEZ1", "XFD5", "XFD1048576", "XFB1048574",
)  # fmt: skip
KINDS = {
    "plain": Kind(cells=("A1", "B2", "C3", "D5", "H10", "Z40", "B1", "A3", *_EDGE_CELLS)),
    "sizes": Kind(
        widths=(
            ("B:B", 0.5),
            ("C:C", 1.0),
            ("D:D", 3.0),
            ("E:E", 5.5),
            ("F:F", 12.7),
            ("G:G", 30.0),
            ("H:H", 2.0),
            ("I:I", 8.0),
        ),
        heights=(
            ("2:2", 3.0),
            ("3:3", 7.5),
            ("4:4", 12.75),
            ("5:5", 21.0),
            ("6:6", 33.0),
            ("7:7", 50.25),
            ("8:8", 9.0),
            ("9:9", 80.0),
        ),
        cells=("A1", "B2", "C3", "D4", "E5", "F6", "G7", "A9", "D2", "H8"),
    ),
    "hidden": Kind(
        hidden=("C:C", "E:F", "3:3", "6:7"),
        cells=("B2", "A5", "D5", "B8", "G2", "A4", "D1"),
    ),
    "edges": Kind(
        widths=(("XEZ:XFD", 20.0),),
        heights=(("1048570:1048576", 40.0),),
        cells=("A1048576", "A1048573", "XFD1", "XFB1", "XFD1048576", "XEY1048570"),
    ),
}


def file_name(normal: CellFont, kind: str) -> str:
    return f"note_box_{kind}_{normal.label.replace(' ', '_').lower()}.xlsx"


def copy_name(normal: CellFont, kind: str) -> str:
    return file_name(normal, kind).replace(".xlsx", ".saved.xlsx")


KINDS_MORE = {
    "merged": Kind(
        merges=("B2:D3", "A5:A8", "F1:G1"),
        cells=("B2", "A5", "F1", "H2"),
    ),
    "default_width": Kind(sheet_format=(("defaultColWidth", 15.0),), cells=("A1", "B2", "XFD1")),
    "base_width": Kind(sheet_format=(("baseColWidth", 12.0),), cells=("A1", "B2", "XFD1")),
}
ALL_KINDS = {**KINDS, **KINDS_MORE}


def build(normal: CellFont, kind: str, directory: Path | None = None) -> Path:
    """The workbook for one Normal font and kind (into Excel's container by default)."""
    if directory is None:
        from capture.build import WORKBOOK_DIR

        directory = WORKBOOK_DIR / "note_box"
    return base_workbook(normal, ALL_KINDS[kind].sheet_format, directory / file_name(normal, kind))


def base_workbook(
    normal: CellFont, sheet_format: tuple[tuple[str, float], ...], path: Path, sheet: str = SHEET
) -> Path:
    """A workbook with ``normal`` as its Normal font, one sheet with ``x`` in A1 and the
    ``<sheetFormatPr>`` attributes given, saved at ``path``."""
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
    ws.title = sheet
    ws["A1"] = "x"
    for key, value in sheet_format:
        setattr(ws.sheet_format, key, value)
    path.parent.mkdir(parents=True, exist_ok=True)
    path = path.resolve()
    wb.save(path)
    return path


def statements(kind: str) -> list[str]:
    """The Mac's AppleScript statements for a kind."""
    k = ALL_KINDS[kind]
    out = [f'set column width of range "{c}" of active sheet to {w!r}' for c, w in k.widths]
    out += [f'set row height of range "{r}" of active sheet to {h!r}' for r, h in k.heights]
    out += [f'set hidden of entire {"row" if r[0].isdigit() else "column"} of range "{r}" of '
            "active sheet to true" for r in k.hidden]  # fmt: skip
    out += [f'merge range "{m}" of active sheet' for m in k.merges]
    out += [f'add comment range "{c}" of active sheet comment text "note"' for c in k.cells]
    return out


def job_steps(normal: CellFont, kind: str) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job."""
    k = ALL_KINDS[kind]
    steps: list[dict[str, Any]] = [{"op": "open"}]
    steps += [{"op": "set_size", "columns": f"{SHEET}!{c}", "width": w} for c, w in k.widths]
    steps += [{"op": "set_size", "rows": f"{SHEET}!{r}", "height": h} for r, h in k.heights]
    for r in k.hidden:
        key = "rows" if r[0].isdigit() else "columns"
        steps.append({"op": "hide", key: f"{SHEET}!{r}", "hidden": True})
    steps += [{"op": "merge", "range": f"{SHEET}!{m}"} for m in k.merges]
    steps += [{"op": "add_note", "range": f"{SHEET}!{c}", "text": "note"} for c in k.cells]
    steps.append({"op": "save_as", "name": copy_name(normal, kind), "format": "xlsx"})
    steps.append({"op": "close", "save": False})
    return steps


def _cell(row: int, column: int) -> str:
    out, n = "", column + 1
    while n:
        n, r = divmod(n - 1, 26)
        out = chr(65 + r) + out
    return f"{out}{row + 1}"


def rows(normal: CellFont, kind: str, copy: Path) -> list[str]:
    """The layout lines of one saved copy: each note's box, then the sheet's stored sizes."""
    with zipfile.ZipFile(copy) as z:
        vml = "".join(
            z.read(n).decode("utf-8", "replace") for n in sorted(z.namelist()) if n.endswith(".vml")
        )
        sheet = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
    out = []
    for shape in re.findall(r"<v:shape .*?</v:shape>", vml, flags=re.S):
        style = dict(
            re.findall(
                r"([\w-]+):([^;\"]+)", re.search(r"style=(['\"])(.*?)\1", shape, flags=re.S)[2]
            )
        )
        anchor = " ".join(re.search(r"<x:Anchor>(.*?)</x:Anchor>", shape, flags=re.S)[1].split())
        row = int(re.search(r"<x:Row>(\d+)</x:Row>", shape)[1])
        column = int(re.search(r"<x:Column>(\d+)</x:Column>", shape)[1])
        fields = [style.get(k, "") for k in ("margin-left", "margin-top", "width", "height")]
        out.append("\t".join([normal.label, kind, _cell(row, column), anchor, *fields]))
    cols = "".join(re.findall(r"<col [^>]*/>", sheet))
    sized = " ".join(r for r in re.findall(r"<row [^>]*>", sheet) if "ht=" in r or "hidden" in r)
    fmt = re.search(r"<sheetFormatPr[^>]*>", sheet)
    out.append("\t".join([normal.label, kind, "sheet", fmt[0] if fmt else "", cols, sized, "", ""]))
    return out


def write_layout(path: Path, header: dict[str, str], lines: list[str]) -> Path:
    head = [f"# {k}: {v}" for k, v in header.items()]
    path.write_text("\n".join([*head, COLUMNS, *lines]) + "\n", encoding="utf-8")
    return path


def run(more: bool = False) -> Path:
    """Drive Excel for Mac over every Normal font and kind; the layout file."""
    kinds = KINDS_MORE if more else KINDS
    from capture.build import BUILD_DIR
    from capture.edition import edition_line, excel_build
    from capture.excel_watch import osascript_or_exit

    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    for normal in NORMALS:
        for kind in kinds:
            path = build(normal, kind)
            copy = path.with_name(copy_name(normal, kind))
            copy.unlink(missing_ok=True)
            proc = osascript_or_exit(
                str(SCRIPT), str(path), str(copy), copy.name, *statements(kind), seconds=600.0
            )
            if proc.returncode != 0:
                sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
            lines += rows(normal, kind, copy)
            print(f"{normal.label} {kind}: saved", flush=True)
    header = {
        "suite": f"note_box{'_more' if more else ''} (capture/note_box.py)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        "method": "sizes, hidden and notes set through AppleScript; saved as xlsx; VML read",
    }
    return write_layout(MORE_MAC_OUT if more else MAC_OUT, header, lines)


def read_job(result: Path, outcome: dict[str, Any], more: bool = False) -> Path:
    """The Windows layout file from a job's result (``capture/job.py read``)."""
    lines: list[str] = []
    name = "note_box_more" if more else "note_box"
    for normal in NORMALS:
        for kind in KINDS_MORE if more else KINDS:
            lines += rows(normal, kind, result / "artifacts" / copy_name(normal, kind))
    header = {
        "suite": f"{name} (capture/note_box.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": f"{name}.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "set_size, hide, merge and add_note; save_as xlsx; VML read"
        if more
        else "set_size, hide and add_note; save_as xlsx; VML read",
    }
    return write_layout(MORE_WINDOWS_OUT if more else WINDOWS_OUT, header, lines)


def main(argv: list[str]) -> None:
    args = checked(argv, __doc__, ("run", "more"))
    print(run(more=args[0] == "more"))


if __name__ == "__main__":
    main(sys.argv[1:])
