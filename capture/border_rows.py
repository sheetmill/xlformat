"""Rows Excel fits beside thick, medium and double borders, and the marks it stores: both platforms.

    uv run python -m capture.border_rows run      # drives Excel for Mac
    uv run python -m capture.job write border_rows JOB_ID OUT_DIR    # the Windows job
    uv run python -m capture.job read border_rows JOB_DIR RESULT_DIR

One workbook per Normal font of :data:`NORMALS`, three sheets of the same cases (:data:`CASES`), a
case a row from row 2, three rows apart so that the rows above and below a case show what it does
to them. A case is a border (:data:`STYLES`: thick, medium, double, and thin as a control) on an
edge (top or bottom) of the case's cell ``B<row>`` or of its whole row, over the cell's content
(:data:`CONTENTS`: a text in the Normal font, in Arial 16, or a wrapped text in the Normal font).

- ``set``: the contents only; Excel sets each border (on the Mac AppleScript's ``line style`` and
  ``weight`` of ``get border``, on Windows the job's ``format``).
- ``fit``: the same, then Excel fits every row (AutoFit Row Height: the Mac's ``autofit``, the
  job's ``autofit``).
- ``open``: the borders written in the file, each case twice: with the row marks
  (``thickTop``/``thickBot``) on the row and its neighbor that the border's edge touches, and
  without; no stored height, so Excel fits the rows on opening.

Excel saves an xlsx copy; its sheets' ``<row>`` elements give each row's ``ht``,
``customHeight``, ``thickTop`` and ``thickBot``. Writes ``tests/captures/border_rows.layout.tsv``
(Mac) and ``tests/captures/windows/border_rows.layout.tsv``.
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
MAC_OUT = ROOT / "tests" / "captures" / "border_rows.layout.tsv"
WINDOWS_OUT = ROOT / "tests" / "captures" / "windows" / "border_rows.layout.tsv"
NORMALS = (CellFont("Calibri", 11), CellFont("Aptos Narrow", 11), CellFont("Arial", 10))
SHEETS = ("set", "fit", "open")
# style: (openpyxl's side style, the Mac's line style and weight, the job's line_style and weight)
STYLES = {
    "thick": ("thick", ("continuous", "border weight thick"), (1, 4)),
    "medium": ("medium", ("continuous", "border weight medium"), (1, -4138)),
    "double": ("double", ("double", None), (-4119, None)),
    "thin": ("thin", ("continuous", "border weight thin"), (1, 2)),
}
EDGES = ("top", "bottom")
SCOPES = ("cell", "row")
CONTENTS = ("normal", "arial16", "wrap")
TEXT = "Hxg"
WRAP_TEXT = "Hxg Hxg Hxg Hxg Hxg Hxg Hxg Hxg"
STEP = 3  # rows from one case to the next
COLUMNS = "normal_font\tsheet\trow\tcase\tht\tcustom_height\tthick_top\tthick_bot"


@dataclass(frozen=True, slots=True)
class Case:
    """A border on an edge of a cell or a whole row, over a content; ``marks`` for ``open``."""

    style: str
    edge: str
    scope: str
    content: str
    marks: bool = False

    @property
    def label(self) -> str:
        mark = " marks" if self.marks else ""
        return f"{self.style} {self.edge} {self.scope} {self.content}{mark}"


CASES = tuple(
    Case(style, edge, scope, content)
    for style in STYLES
    for edge in EDGES
    for scope in SCOPES
    for content in CONTENTS
)


def cases(sheet: str) -> tuple[Case, ...]:
    """A sheet's cases in row order: ``open`` has each case with and without marks."""
    if sheet != "open":
        return CASES
    return tuple(Case(c.style, c.edge, c.scope, c.content, m) for c in CASES for m in (True, False))


def row_of(index: int) -> int:
    return 2 + STEP * index


def file_name(normal: CellFont) -> str:
    return f"border_rows_{normal.label.replace(' ', '_').lower()}.xlsx"


def copy_name(normal: CellFont) -> str:
    return file_name(normal).replace(".xlsx", ".saved.xlsx")


def build(normal: CellFont, directory: Path | None = None) -> Path:
    """The workbook for one Normal font (into Excel's container by default)."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, Side
    from openpyxl.utils.indexed_list import IndexedList

    wb = Workbook()
    scheme = "minor" if normal.name == "Calibri" else None
    base = Font(name=normal.name, sz=normal.size, family=2, scheme=scheme)
    wb._fonts = IndexedList([base])
    for style in wb._named_styles:
        if style.name == "Normal":
            style.font = base
    first = True
    for sheet in SHEETS:
        ws = wb.active if first else wb.create_sheet()
        first = False
        ws.title = sheet
        for k, case in enumerate(cases(sheet)):
            r = row_of(k)
            cell = ws.cell(r, 2, WRAP_TEXT if case.content == "wrap" else TEXT)
            if case.content == "arial16":
                cell.font = Font(name="Arial", sz=16, family=2)
            if case.content == "wrap":
                cell.alignment = Alignment(wrap_text=True)
            if sheet != "open":
                continue
            side = Side(style=STYLES[case.style][0])
            border = Border(top=side) if case.edge == "top" else Border(bottom=side)
            cells = [ws.cell(r, c) for c in range(1, 5)] if case.scope == "row" else [cell]
            for c in cells:
                c.border = border
            if case.marks:  # the edge's row and the neighbor it touches
                other = r - 1 if case.edge == "top" else r + 1
                mine, theirs = (
                    ("thickTop", "thickBot") if case.edge == "top" else ("thickBot", "thickTop")
                )
                setattr(ws.row_dimensions[r], mine, True)
                setattr(ws.row_dimensions[other], theirs, True)
    if directory is None:
        from capture.build import WORKBOOK_DIR

        directory = WORKBOOK_DIR / "border_rows"
    directory.mkdir(parents=True, exist_ok=True)
    path = (directory / file_name(normal)).resolve()
    wb.save(path)
    return path


def _target(sheet: str, case: Case, r: int) -> str:
    return f"{r}:{r}" if case.scope == "row" else f"B{r}"


def statements() -> list[str]:
    """The Mac's AppleScript statements (``capture/note_box.applescript`` runs them)."""
    out = []
    for sheet in ("set", "fit"):
        for k, case in enumerate(cases(sheet)):
            target = _target(sheet, case, row_of(k))
            where = f'range "{target}" of worksheet "{sheet}" of active workbook'
            border = f"(get border {where} which border edge {case.edge})"
            line, weight = STYLES[case.style][1]
            out.append(f"set line style of {border} to {line}")
            if weight is not None:
                out.append(f"set weight of {border} to {weight}")
    last = row_of(len(CASES)) + STEP
    out.append(f'autofit (entire row of range "1:{last}" of worksheet "fit" of active workbook)')
    return out


def job_steps(normal: CellFont) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job."""
    steps: list[dict[str, Any]] = [{"op": "open"}]
    for sheet in ("set", "fit"):
        for k, case in enumerate(cases(sheet)):
            line, weight = STYLES[case.style][2]
            edge: dict[str, Any] = {"line_style": line}
            if weight is not None:
                edge["weight"] = weight
            target = f"{sheet}!{_target(sheet, case, row_of(k))}"
            steps.append({"op": "format", "range": target, "borders": {case.edge: edge}})
    last = row_of(len(CASES)) + STEP
    steps.append({"op": "autofit", "rows": f"fit!1:{last}"})
    steps.append({"op": "save_as", "name": copy_name(normal), "format": "xlsx"})
    steps.append({"op": "close", "save": False})
    return steps


def _sheets(copy: Path) -> dict[str, str]:
    """Each sheet's XML by its name."""
    with zipfile.ZipFile(copy) as z:
        book = z.read("xl/workbook.xml").decode("utf-8")
        rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        targets = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="([^"]+)"', rels))
        targets |= {k: v for v, k in re.findall(r'Target="([^"]+)"[^>]*Id="(rId\d+)"', rels)}
        out = {}
        for name, rid in re.findall(r'<sheet [^>]*name="([^"]+)"[^>]*r:id="(rId\d+)"', book):
            target = targets[rid].lstrip("/")
            out[name] = z.read(target if target.startswith("xl/") else f"xl/{target}").decode()
    return out


def _attr(element: str, name: str) -> str:
    found = re.search(rf'\b{name}="([^"]*)"', element)
    return found[1] if found else "-"


def rows(normal: CellFont, copy: Path) -> list[str]:
    """The layout lines of one saved copy: every row of every sheet, then each sheet's format."""
    out = []
    for sheet, xml in _sheets(copy).items():
        elements = {int(m[1]): m[0] for m in re.finditer(r'<row [^>]*\br="(\d+)"[^>]*>', xml)}
        labels = {row_of(k): c.label for k, c in enumerate(cases(sheet))}
        last = row_of(len(cases(sheet))) + STEP
        for r in range(1, last + 1):
            e = elements.get(r, "")
            values = [_attr(e, a) for a in ("ht", "customHeight", "thickTop", "thickBot")]
            out.append("\t".join([normal.label, sheet, str(r), labels.get(r, "-"), *values]))
        fmt = re.search(r"<sheetFormatPr[^>]*>", xml)
        out.append(
            "\t".join([normal.label, sheet, "format", fmt[0] if fmt else "", "", "", "", ""])
        )
    return out


def write_layout(
    path: Path, header: dict[str, str], lines: list[str], columns: str = COLUMNS
) -> Path:
    head = [f"# {k}: {v}" for k, v in header.items()]
    path.write_text("\n".join([*head, columns, *lines]) + "\n", encoding="utf-8")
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
        path = build(normal)
        copy = path.with_name(copy_name(normal))
        copy.unlink(missing_ok=True)
        proc = osascript_or_exit(
            str(SCRIPT), str(path), str(copy), copy.name, *statements(), seconds=900.0
        )
        if proc.returncode != 0:
            sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
        lines += rows(normal, copy)
        print(f"{normal.label}: saved", flush=True)
    header = {
        "suite": "border_rows (capture/border_rows.py)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        "method": "borders set and rows fitted through AppleScript, or written in the file; "
        "saved as xlsx; rows read",
    }
    return write_layout(MAC_OUT, header, lines)


def read_job(result: Path, outcome: dict[str, Any]) -> Path:
    """The Windows layout file from a job's result (``capture/job.py read``)."""
    lines: list[str] = []
    for normal in NORMALS:
        lines += rows(normal, result / "artifacts" / copy_name(normal))
    header = {
        "suite": "border_rows (capture/border_rows.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": "border_rows.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "format (borders) and autofit, or borders written in the file; save_as xlsx; "
        "rows read",
    }
    return write_layout(WINDOWS_OUT, header, lines)


def main(argv: list[str]) -> None:
    checked(argv, __doc__, ("run",))
    print(run())


if __name__ == "__main__":
    main(sys.argv[1:])
