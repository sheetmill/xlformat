"""Rows marked by borders whose fonts fit lower than the Normal font's row: both platforms.

    uv run python -m capture.border_fonts run      # drives Excel for Mac
    uv run python -m capture.job write border_fonts JOB_ID OUT_DIR    # the Windows job
    uv run python -m capture.job read border_fonts JOB_DIR RESULT_DIR

``capture/border_rows.py``'s cases hold text in the Normal font or larger. Here the case's cell
``B<row>``, or its whole row (a row style in the file, its cell in the same font), is in a font of
:data:`FONTS`: smaller than the Normal font, the Normal font's size, or larger; under a border
of :data:`STYLES` on its bottom edge (thick, medium, double, thin, none) or a thick border on
both edges. One workbook per Normal font of :data:`NORMALS`, three sheets of the same cases, a
case a row from row 2, three rows apart:

- ``set``: the fonts only; Excel sets each border (as in ``border_rows``).
- ``fit``: the same, then Excel fits every row (AutoFit Row Height).
- ``open``: the borders written in the file with the marks Excel stores for them
  (``thickTop``/``thickBot``, CAPTURING.md section 2 item 114) and no stored height, so Excel fits
  the rows on opening.

Excel saves an xlsx copy; its rows are read as in ``border_rows``, with each row's
``x14ac:dyDescent``. Writes
``tests/captures/border_fonts.layout.tsv`` (Mac) and
``tests/captures/windows/border_fonts.layout.tsv``.
"""

from __future__ import annotations

import json
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from capture.border_rows import STYLES as SIDES
from capture.border_rows import _attr, _sheets, write_layout
from capture.cases import CellFont
from capture.cli import checked

ROOT = Path(__file__).resolve().parents[1]
MAC_OUT = ROOT / "tests" / "captures" / "border_fonts.layout.tsv"
WINDOWS_OUT = ROOT / "tests" / "captures" / "windows" / "border_fonts.layout.tsv"
NORMALS = (CellFont("Aptos Narrow", 12), CellFont("Calibri", 11))
FONTS = {
    "Aptos Narrow 12": (
        CellFont("Aptos Narrow", 8),
        CellFont("Aptos Narrow", 10),
        CellFont("Aptos Narrow", 11, bold=True),
        CellFont("Aptos Narrow", 12),
        CellFont("Aptos Narrow", 14),
    ),
    "Calibri 11": (
        CellFont("Calibri", 8),
        CellFont("Calibri", 9),
        CellFont("Calibri", 10),
        CellFont("Calibri", 11),
        CellFont("Calibri", 12),
    ),
}
# style: (the side's kind in border_rows.STYLES, or None for no border; the edges it is on)
STYLES: dict[str, tuple[str | None, tuple[str, ...]]] = {
    "none": (None, ()),
    "thin": ("thin", ("bottom",)),
    "medium": ("medium", ("bottom",)),
    "thick": ("thick", ("bottom",)),
    "double": ("double", ("bottom",)),
    "thick both": ("thick", ("top", "bottom")),
}
SCOPES = ("cell", "row")
SHEETS = ("set", "fit", "open")
TEXT = "Hxg"
STEP = 3  # rows from one case to the next
COLUMNS = "normal_font\tsheet\trow\tcase\tht\tcustom_height\tthick_top\tthick_bot\tdescent"


@dataclass(frozen=True, slots=True)
class Case:
    """A border style on the cell ``B<row>`` or on its whole row, in a font."""

    font: CellFont
    style: str
    scope: str

    @property
    def label(self) -> str:
        return f"{self.font.label} {self.style} {self.scope}"


def cases(normal: CellFont) -> tuple[Case, ...]:
    """A Normal font's cases in row order (the same on every sheet)."""
    return tuple(
        Case(font, style, scope)
        for font in FONTS[normal.label]
        for style in STYLES
        for scope in SCOPES
    )


def marks(style: str) -> dict[int, tuple[bool, bool]]:
    """The marks Excel stores for a style it sets, by row offset: ``(thickTop, thickBot)``.

    CAPTURING.md section 2 item 114: a thick or double edge marks both rows beside it, a medium
    edge only the row above it, a thin edge none.
    """
    side, edges = STYLES[style]
    out: dict[int, list[bool]] = {}
    for edge in edges:
        above, below = (-1, 0) if edge == "top" else (0, 1)
        if side in ("thick", "double", "medium"):
            out.setdefault(above, [False, False])[1] = True
        if side in ("thick", "double"):
            out.setdefault(below, [False, False])[0] = True
    return {k: (v[0], v[1]) for k, v in out.items()}


def row_of(index: int) -> int:
    return 2 + STEP * index


def file_name(normal: CellFont) -> str:
    return f"border_fonts_{normal.label.replace(' ', '_').lower()}.xlsx"


def copy_name(normal: CellFont) -> str:
    return file_name(normal).replace(".xlsx", ".saved.xlsx")


def _font(font: CellFont) -> Any:
    from openpyxl.styles import Font

    scheme = "minor" if font.name == "Calibri" else None
    return Font(name=font.name, sz=font.size, b=font.bold or None, family=2, scheme=scheme)


def build(normal: CellFont, directory: Path | None = None) -> Path:
    """The workbook for one Normal font (into Excel's container by default)."""
    from openpyxl import Workbook
    from openpyxl.styles import Border, Side
    from openpyxl.utils.indexed_list import IndexedList

    wb = Workbook()
    base = _font(normal)
    wb._fonts = IndexedList([base])
    for named in wb._named_styles:
        if named.name == "Normal":
            named.font = base
    first = True
    for sheet in SHEETS:
        ws = wb.active if first else wb.create_sheet()
        first = False
        ws.title = sheet
        for k, case in enumerate(cases(normal)):
            r = row_of(k)
            font = _font(case.font)
            cell = ws.cell(r, 2, TEXT)
            cell.font = font
            if case.scope == "row":
                ws.row_dimensions[r].font = font
            if sheet != "open":
                continue
            side_kind, edges = STYLES[case.style]
            if side_kind is not None:
                side = Side(style=SIDES[side_kind][0])
                border = Border(**dict.fromkeys(edges, side))
                cell.border = border
                if case.scope == "row":
                    ws.row_dimensions[r].border = border
            for offset, (top, bottom) in marks(case.style).items():
                dims = ws.row_dimensions[r + offset]
                dims.thickTop = dims.thickTop or top or None
                dims.thickBot = dims.thickBot or bottom or None
    if directory is None:
        from capture.build import WORKBOOK_DIR

        directory = WORKBOOK_DIR / "border_fonts"
    directory.mkdir(parents=True, exist_ok=True)
    path = (directory / file_name(normal)).resolve()
    wb.save(path)
    return path


def _target(case: Case, r: int) -> str:
    return f"{r}:{r}" if case.scope == "row" else f"B{r}"


def statements(normal: CellFont) -> list[str]:
    """The Mac's AppleScript statements (``capture/note_box.applescript`` runs them)."""
    out = []
    for sheet in ("set", "fit"):
        for k, case in enumerate(cases(normal)):
            side_kind, edges = STYLES[case.style]
            if side_kind is None:
                continue
            where = f'range "{_target(case, row_of(k))}" of worksheet "{sheet}" of active workbook'
            line, weight = SIDES[side_kind][1]
            for edge in edges:
                border = f"(get border {where} which border edge {edge})"
                out.append(f"set line style of {border} to {line}")
                if weight is not None:
                    out.append(f"set weight of {border} to {weight}")
    last = row_of(len(cases(normal))) + STEP
    out.append(f'autofit (entire row of range "1:{last}" of worksheet "fit" of active workbook)')
    return out


def job_steps(normal: CellFont) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job."""
    steps: list[dict[str, Any]] = [{"op": "open"}]
    for sheet in ("set", "fit"):
        for k, case in enumerate(cases(normal)):
            side_kind, edges = STYLES[case.style]
            if side_kind is None:
                continue
            line, weight = SIDES[side_kind][2]
            edge: dict[str, Any] = {"line_style": line}
            if weight is not None:
                edge["weight"] = weight
            target = f"{sheet}!{_target(case, row_of(k))}"
            steps.append({"op": "format", "range": target, "borders": dict.fromkeys(edges, edge)})
    last = row_of(len(cases(normal))) + STEP
    steps.append({"op": "autofit", "rows": f"fit!1:{last}"})
    steps.append({"op": "save_as", "name": copy_name(normal), "format": "xlsx"})
    steps.append({"op": "close", "save": False})
    return steps


def rows(normal: CellFont, copy: Path) -> list[str]:
    """The layout lines of one saved copy: every row of every sheet, then each sheet's format."""
    out = []
    labels = {row_of(k): c.label for k, c in enumerate(cases(normal))}
    last = row_of(len(cases(normal))) + STEP
    for sheet, xml in _sheets(copy).items():
        elements = {int(m[1]): m[0] for m in re.finditer(r'<row [^>]*\br="(\d+)"[^>]*>', xml)}
        for r in range(1, last + 1):
            e = elements.get(r, "")
            names = ("ht", "customHeight", "thickTop", "thickBot", "x14ac:dyDescent")
            values = [_attr(e, a) for a in names]
            out.append("\t".join([normal.label, sheet, str(r), labels.get(r, "-"), *values]))
        fmt = re.search(r"<sheetFormatPr[^>]*>", xml)
        out.append("\t".join([normal.label, sheet, "format", fmt[0] if fmt else "", *[""] * 5]))
    return out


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
            str(SCRIPT), str(path), str(copy), copy.name, *statements(normal), seconds=900.0
        )
        if proc.returncode != 0:
            sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
        lines += rows(normal, copy)
        print(f"{normal.label}: saved", flush=True)
    header = {
        "suite": "border_fonts (capture/border_fonts.py)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        "method": "borders set and rows fitted through AppleScript, or written in the file with "
        "their marks; saved as xlsx; rows read",
    }
    return write_layout(MAC_OUT, header, lines, COLUMNS)


def read_job(result: Path, outcome: dict[str, Any]) -> Path:
    """The Windows layout file from a job's result (``capture/job.py read``)."""
    lines: list[str] = []
    for normal in NORMALS:
        lines += rows(normal, result / "artifacts" / copy_name(normal))
    header = {
        "suite": "border_fonts (capture/border_fonts.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": "border_fonts.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "format (borders) and autofit, or borders written in the file with their "
        "marks; save_as xlsx; rows read",
    }
    return write_layout(WINDOWS_OUT, header, lines, COLUMNS)


def main(argv: list[str]) -> None:
    checked(argv, __doc__, ("run",))
    print(run())


if __name__ == "__main__":
    main(sys.argv[1:])
