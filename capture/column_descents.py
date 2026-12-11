"""The descents Excel stores on rows under columns with a style of their own: both platforms.

    uv run python -m capture.column_descents run      # drives Excel for Mac
    uv run python -m capture.job write column_descents JOB_ID OUT_DIR    # the Windows job
    uv run python -m capture.job read column_descents JOB_DIR RESULT_DIR

CAPTURING.md section 2 item 118 found a row without a style, holding a cell, under a column styled
in a 16 point font, storing that font's descent though its height ignores it. One workbook per
Normal font of :data:`NORMALS`, the file written without heights; each sheet of :func:`sheet_specs`
gives column B a style in one font (``far``: column Z instead, beyond the rows' cells; ``two``: B
and C in two fonts), and holds the rows of :data:`CASES` from row 2, three rows apart: no style or a
style of its own in the Normal face at 8 points, holding a text in column D, or a cell in column B
in the column's font or in the Normal font. Each sheet twice: ``*_open`` as opened, ``*_fit`` after
AutoFit Row Height on its rows.

Excel saves an xlsx copy; its rows' ``ht``, ``customHeight`` and ``x14ac:dyDescent`` and the
sheets' ``<col>`` elements are read. Writes ``tests/captures/column_descents.layout.tsv`` (Mac)
and ``tests/captures/windows/column_descents.layout.tsv``.
"""

from __future__ import annotations

import json
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from capture.border_rows import _attr, _sheets, write_layout
from capture.cases import CellFont
from capture.cli import checked

ROOT = Path(__file__).resolve().parents[1]
MAC_OUT = ROOT / "tests" / "captures" / "column_descents.layout.tsv"
WINDOWS_OUT = ROOT / "tests" / "captures" / "windows" / "column_descents.layout.tsv"
NORMALS = (CellFont("Calibri", 11), CellFont("Aptos Narrow", 12))
TEXT = "Hxg"
STEP = 3
ROW_STYLE = 8.0  # a styled row's font size, in the Normal font's face
COLUMNS = "normal_font\tsheet\trow\tcase\tht\tcustom_height\tdescent"


@dataclass(frozen=True, slots=True)
class Case:
    """A row: ``styled`` (its own style, the Normal face at 8 points) and where its cell is.

    ``cell``: ``"D"`` for a text in column D in the row's font; ``"B column"`` or ``"B normal"``
    for a text in column B in the styled column's font or in the Normal font.
    """

    styled: bool
    cell: str

    @property
    def label(self) -> str:
        return ("styled " if self.styled else "") + f"text in {self.cell}"


CASES = tuple(
    Case(styled, cell) for styled in (False, True) for cell in ("D", "B column", "B normal")
)


def sheet_specs(normal: CellFont) -> tuple[tuple[str, tuple[tuple[str, CellFont], ...]], ...]:
    """Each sheet's name stem and its styled columns: ``(letter, font)``."""
    face = normal.name
    specs: list[tuple[str, tuple[tuple[str, CellFont], ...]]] = [
        (f"b{size:g}", (("B", CellFont(face, size)),))
        for size in (8.0, 10.0, normal.size, 14.0, 16.0, 20.0)
    ]
    specs.append(("arial16", (("B", CellFont("Arial", 16)),)))
    specs.append(("far", (("Z", CellFont(face, 16)),)))
    specs.append(("two", (("B", CellFont(face, 16)), ("C", CellFont("Arial", 20)))))
    return tuple(specs)


def row_of(index: int) -> int:
    return 2 + STEP * index


LAST = row_of(len(CASES)) + STEP


def file_name(normal: CellFont) -> str:
    return f"column_descents_{normal.label.replace(' ', '_').lower()}.xlsx"


def copy_name(normal: CellFont) -> str:
    return file_name(normal).replace(".xlsx", ".saved.xlsx")


def _font(font: CellFont) -> Any:
    from openpyxl.styles import Font

    scheme = "minor" if font.name == "Calibri" else None
    return Font(name=font.name, sz=font.size, family=2, scheme=scheme)


def build(normal: CellFont, directory: Path | None = None) -> Path:
    """The workbook for one Normal font (into Excel's container by default)."""
    from openpyxl import Workbook
    from openpyxl.utils.indexed_list import IndexedList

    wb = Workbook()
    base = _font(normal)
    wb._fonts = IndexedList([base])
    for named in wb._named_styles:
        if named.name == "Normal":
            named.font = base
    style = _font(CellFont(normal.name, ROW_STYLE))
    first = True
    for stem, columns in sheet_specs(normal):
        for mode in ("open", "fit"):
            ws = wb.active if first else wb.create_sheet()
            first = False
            ws.title = f"{stem}_{mode}"
            for letter, font in columns:
                ws.column_dimensions[letter].font = _font(font)
            column_font = _font(columns[0][1])
            for k, case in enumerate(CASES):
                r = row_of(k)
                if case.styled:
                    ws.row_dimensions[r].font = style
                if case.cell == "D":
                    ws.cell(r, 4, TEXT).font = style if case.styled else base
                else:
                    ws.cell(r, 2, TEXT).font = column_font if case.cell == "B column" else base
    if directory is None:
        from capture.build import WORKBOOK_DIR

        directory = WORKBOOK_DIR / "column_descents"
    directory.mkdir(parents=True, exist_ok=True)
    path = (directory / file_name(normal)).resolve()
    wb.save(path)
    return path


def _fit_sheets(normal: CellFont) -> list[str]:
    return [f"{stem}_fit" for stem, _ in sheet_specs(normal)]


def statements(normal: CellFont) -> list[str]:
    """The Mac's AppleScript statements (``capture/note_box.applescript`` runs them)."""
    return [
        f'autofit (entire row of range "1:{LAST}" of worksheet "{name}" of active workbook)'
        for name in _fit_sheets(normal)
    ]


def job_steps(normal: CellFont) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job."""
    steps: list[dict[str, Any]] = [{"op": "open"}]
    steps += [{"op": "autofit", "rows": f"{name}!1:{LAST}"} for name in _fit_sheets(normal)]
    steps.append({"op": "save_as", "name": copy_name(normal), "format": "xlsx"})
    steps.append({"op": "close", "save": False})
    return steps


def rows(normal: CellFont, copy: Path) -> list[str]:
    """The layout lines of one saved copy: every row of every sheet, then its columns."""
    out = []
    labels = {row_of(k): c.label for k, c in enumerate(CASES)}
    for sheet, xml in _sheets(copy).items():
        elements = {int(m[1]): m[0] for m in re.finditer(r'<row [^>]*\br="(\d+)"[^>]*>', xml)}
        for r in range(1, LAST + 1):
            e = elements.get(r, "")
            values = [_attr(e, a) for a in ("ht", "customHeight", "x14ac:dyDescent")]
            out.append("\t".join([normal.label, sheet, str(r), labels.get(r, "-"), *values]))
        fmt = re.search(r"<sheetFormatPr[^>]*>", xml)
        cols = "".join(re.findall(r"<col [^>]*>", xml))
        out.append(
            "\t".join([normal.label, sheet, "format", (fmt[0] if fmt else "") + cols, "", "", ""])
        )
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
            str(SCRIPT), str(path), str(copy), copy.name, *statements(normal), seconds=600.0
        )
        if proc.returncode != 0:
            sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
        lines += rows(normal, copy)
        print(f"{normal.label}: saved", flush=True)
    header = {
        "suite": "column_descents (capture/column_descents.py)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        "method": "written without heights, opened (and rows fitted through AppleScript in the "
        "fit sheets); saved as xlsx; rows read",
    }
    return write_layout(MAC_OUT, header, lines, COLUMNS)


def read_job(result: Path, outcome: dict[str, Any]) -> Path:
    """The Windows layout file from a job's result (``capture/job.py read``)."""
    lines: list[str] = []
    for normal in NORMALS:
        lines += rows(normal, result / "artifacts" / copy_name(normal))
    header = {
        "suite": "column_descents (capture/column_descents.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": "column_descents.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "written without heights, opened (and autofit in the fit sheets); save_as "
        "xlsx; rows read",
    }
    return write_layout(WINDOWS_OUT, header, lines, COLUMNS)


def main(argv: list[str]) -> None:
    checked(argv, __doc__, ("run",))
    print(run())


if __name__ == "__main__":
    main(sys.argv[1:])
