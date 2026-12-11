"""Rows with a style of their own: wrapped cells in them, styled columns under them; both platforms.

    uv run python -m capture.row_styles run      # drives Excel for Mac
    uv run python -m capture.job write row_styles JOB_ID OUT_DIR    # the Windows job
    uv run python -m capture.job read row_styles JOB_DIR RESULT_DIR

CAPTURING.md section 2 item 117 (``capture/border_fonts.py``) found that a row with a style of its
own counts the style's font where an unstyled row counts the Normal font. This capture covers what
it left out. One workbook per Normal font of :data:`NORMALS`, the file written with no stored
heights, so Excel fits each row on opening; each content in two sheets, ``*_open`` (as opened) and
``*_fit`` (then AutoFit Row Height on every row). A case a row from row 2, three rows apart:

- ``wrap_*`` sheets (no column styles): a row style in a font of :data:`STYLE_SIZES` (of the Normal
  font's face) with a wrapped cell ``B<row>`` in the style's font or the Normal font, a long text
  or a short one, with or without a medium bottom edge on the row style (its row marked
  ``thickBot``); and styled rows without any cell.
- ``col16_*`` and ``col8_*`` sheets: column B with a style of its own in a font of
  :data:`COLUMN_SIZES`, and rows without a style or with one of :data:`STYLE_SIZES`, holding a
  text in ``D<row>`` only (in the row's font) or no cell.
  Column B holds no text, so its width (openpyxl writes 13 for a column with a style) moves no
  row; the column's style is written in the file, not set by Excel, which would add cells where
  styled rows cross it.

Excel saves an xlsx copy; its rows' ``ht``, ``customHeight``, ``thickTop``, ``thickBot`` and
``x14ac:dyDescent`` are read. Writes ``tests/captures/row_styles.layout.tsv`` (Mac) and
``tests/captures/windows/row_styles.layout.tsv``.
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
MAC_OUT = ROOT / "tests" / "captures" / "row_styles.layout.tsv"
WINDOWS_OUT = ROOT / "tests" / "captures" / "windows" / "row_styles.layout.tsv"
NORMALS = (CellFont("Aptos Narrow", 12), CellFont("Calibri", 11))
STYLE_SIZES = (8.0, 10.0, 14.0)
COLUMN_SIZES = (16.0, 8.0)
LONG = "Hxg Hxg Hxg Hxg Hxg Hxg Hxg Hxg Hxg Hxg"
SHORT = "Hxg"
STEP = 3  # rows from one case to the next
COLUMNS = "normal_font\tsheet\trow\tcase\tht\tcustom_height\tthick_top\tthick_bot\tdescent"


@dataclass(frozen=True, slots=True)
class Case:
    """A row: its style's font size (``None``: no style), and what it holds.

    ``cell``: ``"style"`` or ``"normal"`` for a wrapped cell ``B<row>`` in that font, ``"text"``
    for a text in ``D<row>`` in the row's font, ``None`` for no cell. ``text``: the wrapped
    cell's text. ``medium``: a medium bottom edge on the row's style and its cell, the row
    marked ``thickBot``.
    """

    style: float | None
    cell: str | None
    text: str = ""
    medium: bool = False

    @property
    def label(self) -> str:
        style = "no style" if self.style is None else f"style {self.style:g}"
        cell = {"style": "wrapped in style", "normal": "wrapped in Normal", "text": "text in D"}
        what = cell.get(self.cell or "", "no cell")
        words = "" if self.cell not in ("style", "normal") else (
            " long" if self.text == LONG else " short")  # fmt: skip
        return f"{style} {what}{words}" + (" medium" if self.medium else "")


WRAP_CASES = (
    *(
        Case(size, cell, text, medium)
        for size in STYLE_SIZES
        for cell in ("style", "normal")
        for text in (LONG, SHORT)
        for medium in (False, True)
    ),
    *(Case(size, None, "", medium) for size in STYLE_SIZES for medium in (False, True)),
)
COL_CASES = tuple(Case(size, cell) for size in (None, *STYLE_SIZES) for cell in ("text", None))


def sheets() -> tuple[tuple[str, float | None, tuple[Case, ...]], ...]:
    """Each sheet: its name, column B's style font size (``None``: none), its cases."""
    out: list[tuple[str, float | None, tuple[Case, ...]]] = []
    for mode in ("open", "fit"):
        out.append((f"wrap_{mode}", None, WRAP_CASES))
        out += [(f"col{size:g}_{mode}", size, COL_CASES) for size in COLUMN_SIZES]
    return tuple(out)


def row_of(index: int) -> int:
    return 2 + STEP * index


def last_row(cases: tuple[Case, ...]) -> int:
    return row_of(len(cases)) + STEP


def file_name(normal: CellFont) -> str:
    return f"row_styles_{normal.label.replace(' ', '_').lower()}.xlsx"


def copy_name(normal: CellFont) -> str:
    return file_name(normal).replace(".xlsx", ".saved.xlsx")


def _font(name: str, size: float) -> Any:
    from openpyxl.styles import Font

    scheme = "minor" if name == "Calibri" else None
    return Font(name=name, sz=size, family=2, scheme=scheme)


def build(normal: CellFont, directory: Path | None = None) -> Path:
    """The workbook for one Normal font (into Excel's container by default)."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Side
    from openpyxl.utils.indexed_list import IndexedList

    wb = Workbook()
    base = _font(normal.name, normal.size)
    wb._fonts = IndexedList([base])
    for named in wb._named_styles:
        if named.name == "Normal":
            named.font = base
    medium = Border(bottom=Side(style="medium"))
    first = True
    for title, column, cases in sheets():
        ws = wb.active if first else wb.create_sheet()
        first = False
        ws.title = title
        if column is not None:
            ws.column_dimensions["B"].font = _font(normal.name, column)
        for k, case in enumerate(cases):
            r = row_of(k)
            style = None if case.style is None else _font(normal.name, case.style)
            dims = ws.row_dimensions[r]
            if style is not None:
                dims.font = style
                if case.medium:
                    dims.border = medium
                    dims.thickBot = True
            if case.cell in ("style", "normal"):
                cell = ws.cell(r, 2, case.text)
                cell.font = style if case.cell == "style" else base
                cell.alignment = Alignment(wrap_text=True)
                if case.medium:
                    cell.border = medium
            elif case.cell == "text":
                cell = ws.cell(r, 4, SHORT)
                cell.font = style if style is not None else base
    if directory is None:
        from capture.build import WORKBOOK_DIR

        directory = WORKBOOK_DIR / "row_styles"
    directory.mkdir(parents=True, exist_ok=True)
    path = (directory / file_name(normal)).resolve()
    wb.save(path)
    return path


def statements() -> list[str]:
    """The Mac's AppleScript statements (``capture/note_box.applescript`` runs them)."""
    out = []
    for title, _, cases in sheets():
        if title.endswith("_fit"):
            where = f'range "1:{last_row(cases)}" of worksheet "{title}" of active workbook'
            out.append(f"autofit (entire row of {where})")
    return out


def job_steps(normal: CellFont) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job."""
    steps: list[dict[str, Any]] = [{"op": "open"}]
    for title, _, cases in sheets():
        if title.endswith("_fit"):
            steps.append({"op": "autofit", "rows": f"{title}!1:{last_row(cases)}"})
    steps.append({"op": "save_as", "name": copy_name(normal), "format": "xlsx"})
    steps.append({"op": "close", "save": False})
    return steps


def rows(normal: CellFont, copy: Path) -> list[str]:
    """The layout lines of one saved copy: every row of every sheet, then each sheet's format."""
    out = []
    by_title = {title: cases for title, _, cases in sheets()}
    names = ("ht", "customHeight", "thickTop", "thickBot", "x14ac:dyDescent")
    for sheet, xml in _sheets(copy).items():
        cases = by_title[sheet]
        labels = {row_of(k): c.label for k, c in enumerate(cases)}
        elements = {int(m[1]): m[0] for m in re.finditer(r'<row [^>]*\br="(\d+)"[^>]*>', xml)}
        for r in range(1, last_row(cases) + 1):
            e = elements.get(r, "")
            values = [_attr(e, a) for a in names]
            out.append("\t".join([normal.label, sheet, str(r), labels.get(r, "-"), *values]))
        fmt = re.search(r"<sheetFormatPr[^>]*>", xml)
        cols = "".join(re.findall(r"<col [^>]*>", xml))
        out.append(
            "\t".join([normal.label, sheet, "format", (fmt[0] if fmt else "") + cols, *[""] * 5])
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
            str(SCRIPT), str(path), str(copy), copy.name, *statements(), seconds=600.0
        )
        if proc.returncode != 0:
            sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
        lines += rows(normal, copy)
        print(f"{normal.label}: saved", flush=True)
    header = {
        "suite": "row_styles (capture/row_styles.py)",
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
        "suite": "row_styles (capture/row_styles.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": "row_styles.job.json",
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
