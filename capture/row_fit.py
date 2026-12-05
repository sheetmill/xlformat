"""Rows Excel fits, and the ``x14ac:dyDescent`` it stores for them, on both platforms.

    uv run python -m capture.row_fit run          # drives Excel for Mac
    uv run python -m capture.row_fit descent      # drives Excel for Mac: the second workbooks
    uv run python -m capture.row_fit faces        # drives Excel for Mac: a workbook per face
    uv run python -m capture.row_fit ranges       # drives Excel for Mac: sizes split by range
    uv run python -m capture.row_fit accounting   # drives Excel for Mac: underline styles
    uv run python -m capture.job write row_fit_accounting JOB_ID OUT_DIR  # the Windows job
    uv run python -m capture.job write row_fit_faces JOB_ID OUT_DIR  # the Windows job
    uv run python -m capture.job write row_fit JOB_ID OUT_DIR       # the Windows job
    uv run python -m capture.job read row_fit JOB_DIR RESULT_DIR

One workbook per Normal font of :data:`NORMALS`, with a ``baseColWidth`` of 10 and no stored
row height but where a row asks for one. Three sheets, a case a row from row 2, its cells
from column B:

- ``descent``: one cell of text in a cell font, over faces and sizes (:func:`descent_rows`),
  and rows of several fonts, an empty styled cell, a stored height and a wrapped cell.
- ``wrap_open``: wrapped texts in the Normal font in the default column, fitted on opening.
  The texts (:data:`WRAP_TEXTS`) put the first two words' line a few device units on either
  side of the column's points, with and without the space after it (by ``autofit_width``).
- ``wrap_set``: the same texts unwrapped; Excel turns wrap on (on the Mac
  ``capture/row_fit.applescript``'s ``wrap text``, on Windows the job's ``format``), which
  refits each row.

Excel opens the workbook, the wrap is set, and the workbook is saved as an xlsx copy; the copy's
``<row>`` elements give each row's ``ht``, ``customHeight`` and ``x14ac:dyDescent``. Writes
``tests/captures/row_fit.layout.tsv`` (Mac) and ``tests/captures/windows/row_fit.layout.tsv``.

``descent`` runs the workbooks of :data:`DESCENT_BOOKS` the same way: the full ``descent``
sheet under an Aptos Narrow 12 Normal font that is not the theme's, and the short one under
Calibri Normal fonts with and without the theme's minor-font scheme, writing
``tests/captures/row_fit_descent.layout.tsv``. ``ranges`` splits Calibri's and Arial's sizes
into the workbooks of :data:`RANGES`, writing ``tests/captures/row_fit_ranges.layout.tsv``: Excel
for Mac stores no ``x14ac:dyDescent`` at all in a workbook holding a font below 6 points (the
full ``descent`` sheets hold them). ``faces`` puts each face of :data:`FACES` in a workbook of
its own (an Aptos Narrow 11 Normal font without the theme's scheme): every size of
:data:`FACE_SIZES`, from 6 points, in the regular, bold and italic styles, writing
``tests/captures/row_fit_faces.layout.tsv`` (Mac) and ``windows/row_fit_faces.layout.tsv``.
``accounting`` puts Calibri, Arial, Times New Roman and Georgia from 6 to 72 points under each
underline style in one workbook, writing ``tests/captures/row_fit_accounting.layout.tsv`` (Mac)
and ``windows/row_fit_accounting.layout.tsv``.
"""

from __future__ import annotations

import json
import re
import sys
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from capture.build import BUILD_DIR, WORKBOOK_DIR
from capture.cases import CellFont
from capture.cli import checked

ROOT = Path(__file__).resolve().parents[1]
DIRECTORY = WORKBOOK_DIR / "row_fit"
SCRIPT = Path(__file__).with_name("row_fit.applescript")
MAC_OUT = ROOT / "tests" / "captures" / "row_fit.layout.tsv"
DESCENT_OUT = ROOT / "tests" / "captures" / "row_fit_descent.layout.tsv"
FACES_OUT = ROOT / "tests" / "captures" / "row_fit_faces.layout.tsv"
WINDOWS_FACES_OUT = ROOT / "tests" / "captures" / "windows" / "row_fit_faces.layout.tsv"
FACES_NORMAL = CellFont("Aptos Narrow", 11)
RANGES_OUT = ROOT / "tests" / "captures" / "row_fit_ranges.layout.tsv"
# (name, sizes): the sizes of SIZES that FEW_SIZES lacks, in four groups
RANGES = (
    ("small", tuple(k / 2 for k in range(2, 12))),
    ("halves", tuple(k + 0.5 for k in range(6, 20))),
    ("odd", tuple(range(7, 72, 2))),
    ("large", (96, 144, 200, 300, 409)),
)
WINDOWS_OUT = ROOT / "tests" / "captures" / "windows" / "row_fit.layout.tsv"
SHEETS = ("descent", "wrap_open", "wrap_set")
BASE_COL_WIDTH = 10
NORMALS = (
    CellFont("Calibri", 11),
    CellFont("Aptos Narrow", 11),
    CellFont("Aptos Narrow", 12),
    CellFont("Arial", 10),
)
# (Normal font, written with the theme's minor-font scheme, the full descent sheet)
DESCENT_BOOKS = (
    (CellFont("Aptos Narrow", 12), False, True),
    (CellFont("Calibri", 11), False, False),
    (CellFont("Calibri", 12), True, False),
)
FACES = (
    "Calibri", "Aptos Narrow", "Arial", "Times New Roman", "Courier New", "Georgia", "Verdana",
    "Tahoma", "Cambria", "Consolas",
)  # fmt: skip
SIZES = (
    *(k / 2 for k in range(2, 41)), *range(21, 49), 54, 60, 72, 96, 144, 200, 300, 409,
)  # fmt: skip
# a font below 6 points turns x14ac:dyDescent off in Excel for Mac's save (the ranges run)
FACE_SIZES = tuple(size for size in SIZES if size >= 6)
ACCOUNTING_FACES = ("Calibri", "Arial", "Times New Roman", "Georgia")
ACCOUNTING_SIZES = (6, 8, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72)
ACCOUNTING_STYLES = ("single", "double", "singleAccounting", "doubleAccounting")
ACCOUNTING_FILE = "row_fit_accounting.xlsx"
ACCOUNTING_OUT = ROOT / "tests" / "captures" / "row_fit_accounting.layout.tsv"
WINDOWS_ACCOUNTING_OUT = ROOT / "tests" / "captures" / "windows" / "row_fit_accounting.layout.tsv"
FEW_FACES = ("Calibri", "Aptos Narrow", "Arial", "Times New Roman")
FEW_SIZES = (*range(6, 37, 2), 48, 72)
COLUMNS = (
    "normal_font\tsheet\trow\tcells\twrap\tset_height\tcategory\tht\tcustom_height\tdy_descent"
)
# (Normal font, the platform whose autofit_width placed the text, category, text): ``edge±d``
# puts the first two words d device units past the column's points without the space after them
# and past them with it, the third word alone fitting and not with the second; ``end±d`` is two
# words ending the text, d units past; ``fits`` keeps the first two words with the space
WRAP_TEXTS: tuple[tuple[str, str, str, str], ...] = (
    ("Calibri 11", "mac", "end+1", "beyond open"),
    ("Calibri 11", "mac", "end+0", "people never"),
    ("Calibri 11", "mac", "fits", "right people people"),
    ("Calibri 11", "mac", "fits", "today today mother"),
    ("Calibri 11", "mac", "end+1", "who through"),
    ("Calibri 11", "mac", "end+0", "down course"),
    ("Calibri 11", "mac", "fits", "her sound mother"),
    ("Calibri 11", "mac", "edge-1", "must usually group"),
    ("Calibri 11", "mac", "edge+1", "light number special"),
    ("Calibri 11", "mac", "edge+1", "here through wraps"),
    ("Calibri 11", "mac", "edge+2", "at sometimes long"),
    ("Calibri 11", "mac", "edge-1", "river enough different"),
    ("Calibri 11", "mac", "edge+0", "went toward above"),
    ("Calibri 11", "mac", "edge+1", "some around picture"),
    ("Calibri 11", "mac", "edge+2", "some mother special"),
    ("Calibri 11", "mac", "edge+0", "usually more number"),
    ("Calibri 11", "mac", "edge+0", "course heard enough"),
    ("Calibri 11", "mac", "edge+2", "very different until"),
    ("Calibri 11", "mac", "edge-1", "other course through"),
    ("Calibri 11", "windows", "fits", "let course work"),
    ("Calibri 11", "windows", "fits", "or place around"),
    ("Calibri 11", "windows", "end+0", "space being"),
    ("Calibri 11", "windows", "end+0", "water stand"),
    ("Calibri 11", "windows", "fits", "now open number"),
    ("Calibri 11", "windows", "end+1", "left number"),
    ("Calibri 11", "windows", "end+1", "place father"),
    ("Calibri 11", "windows", "edge+2", "water white under"),
    ("Calibri 11", "windows", "edge+2", "need where seem"),
    ("Calibri 11", "windows", "edge+0", "white seem enough"),
    ("Calibri 11", "windows", "edge+1", "think family word"),
    ("Calibri 11", "windows", "edge-1", "order today before"),
    ("Calibri 11", "windows", "edge-1", "follow then sometimes"),
    ("Calibri 11", "windows", "edge-2", "that special beyond"),
    ("Calibri 11", "windows", "edge-2", "some three during"),
    ("Calibri 11", "windows", "edge+2", "great where found"),
    ("Calibri 11", "windows", "edge-1", "part people with"),
    ("Calibri 11", "windows", "edge+0", "group cover answer"),
    ("Calibri 11", "windows", "edge-2", "tell beyond when"),
    ("Calibri 11", "windows", "edge+1", "real beyond was"),
    ("Calibri 11", "windows", "edge+0", "play toward when"),
    ("Calibri 11", "windows", "edge+1", "first mother went"),
    ("Aptos Narrow 11", "mac", "fits", "here found without"),
    ("Aptos Narrow 11", "mac", "fits", "boy here something"),
    ("Aptos Narrow 11", "mac", "fits", "seem much number"),
    ("Aptos Narrow 11", "mac", "end+1", "around along"),
    ("Aptos Narrow 11", "mac", "end+1", "could several"),
    ("Aptos Narrow 11", "mac", "end+0", "long different"),
    ("Aptos Narrow 11", "mac", "end+0", "several along"),
    ("Aptos Narrow 11", "mac", "edge+0", "never should would"),
    ("Aptos Narrow 11", "mac", "edge-1", "work beyond space"),
    ("Aptos Narrow 11", "mac", "edge+1", "went different plant"),
    ("Aptos Narrow 11", "mac", "edge-1", "field together open"),
    ("Aptos Narrow 11", "mac", "edge+0", "man different much"),
    ("Aptos Narrow 11", "mac", "edge+2", "come usually world"),
    ("Aptos Narrow 11", "mac", "edge+0", "to something beyond"),
    ("Aptos Narrow 11", "mac", "edge+1", "such through good"),
    ("Aptos Narrow 11", "mac", "edge+1", "along should during"),
    ("Aptos Narrow 11", "mac", "edge-1", "really people before"),
    ("Aptos Narrow 11", "mac", "edge+2", "an something during"),
    ("Aptos Narrow 11", "mac", "edge+2", "of sometimes open"),
    ("Aptos Narrow 11", "windows", "fits", "up until change"),
    ("Aptos Narrow 11", "windows", "fits", "the without read"),
    ("Aptos Narrow 11", "windows", "end+1", "order would"),
    ("Aptos Narrow 11", "windows", "fits", "let down beyond"),
    ("Aptos Narrow 11", "windows", "end+1", "press where"),
    ("Aptos Narrow 11", "windows", "edge-2", "this usually world"),
    ("Aptos Narrow 11", "windows", "edge-1", "three follow whole"),
    ("Aptos Narrow 11", "windows", "edge+2", "began press space"),
    ("Aptos Narrow 11", "windows", "end+0", "world much"),
    ("Aptos Narrow 11", "windows", "end+0", "well usually"),
    ("Aptos Narrow 11", "windows", "edge+0", "had enough above"),
    ("Aptos Narrow 11", "windows", "edge+0", "been during without"),
    ("Aptos Narrow 11", "windows", "edge+0", "open before plant"),
    ("Aptos Narrow 11", "windows", "edge+1", "several able number"),
    ("Aptos Narrow 11", "windows", "edge+1", "about better below"),
    ("Aptos Narrow 11", "windows", "edge-2", "how course from"),
    ("Aptos Narrow 11", "windows", "edge-2", "night where space"),
    ("Aptos Narrow 11", "windows", "edge-1", "every follow come"),
    ("Aptos Narrow 11", "windows", "edge+1", "heard stand before"),
    ("Aptos Narrow 11", "windows", "edge+2", "came began beyond"),
    ("Aptos Narrow 11", "windows", "edge+2", "under father people"),
    ("Aptos Narrow 11", "windows", "edge-1", "order heard where"),
    ("Aptos Narrow 12", "mac", "fits", "its change should"),
    ("Aptos Narrow 12", "mac", "end+0", "found sound"),
    ("Aptos Narrow 12", "mac", "edge-1", "play beyond close"),
    ("Aptos Narrow 12", "mac", "fits", "family here through"),
    ("Aptos Narrow 12", "mac", "end+0", "toward until"),
    ("Aptos Narrow 12", "mac", "fits", "large would began"),
    ("Aptos Narrow 12", "mac", "edge+2", "above wraps together"),
    ("Aptos Narrow 12", "mac", "end+1", "found better"),
    ("Aptos Narrow 12", "mac", "end+1", "river beyond"),
    ("Aptos Narrow 12", "mac", "edge+2", "over without letter"),
    ("Aptos Narrow 12", "mac", "edge+1", "young father before"),
    ("Aptos Narrow 12", "mac", "edge+0", "many during round"),
    ("Aptos Narrow 12", "mac", "edge+0", "field mother usually"),
    ("Aptos Narrow 12", "mac", "edge-1", "course time something"),
    ("Aptos Narrow 12", "mac", "edge+2", "after change which"),
    ("Aptos Narrow 12", "mac", "edge+1", "little around group"),
    ("Aptos Narrow 12", "mac", "edge+0", "above never usually"),
    ("Aptos Narrow 12", "mac", "edge+1", "here answer name"),
    ("Aptos Narrow 12", "mac", "edge-1", "look several read"),
    ("Aptos Narrow 12", "windows", "fits", "two picture about"),
    ("Aptos Narrow 12", "windows", "fits", "at around mother"),
    ("Aptos Narrow 12", "windows", "fits", "did under something"),
    ("Aptos Narrow 12", "windows", "end+1", "during space"),
    ("Aptos Narrow 12", "windows", "end+1", "what answer"),
    ("Aptos Narrow 12", "windows", "end+0", "special keep"),
    ("Aptos Narrow 12", "windows", "end+0", "what picture"),
    ("Aptos Narrow 12", "windows", "edge+0", "this together without"),
    ("Aptos Narrow 12", "windows", "edge+1", "time through bring"),
    ("Aptos Narrow 12", "windows", "edge-1", "stand before whole"),
    ("Aptos Narrow 12", "windows", "edge+2", "even without each"),
    ("Aptos Narrow 12", "windows", "edge-1", "same before follow"),
    ("Aptos Narrow 12", "windows", "edge+0", "often toward change"),
    ("Aptos Narrow 12", "windows", "edge+0", "back mother show"),
    ("Aptos Narrow 12", "windows", "edge-2", "river several young"),
    ("Aptos Narrow 12", "windows", "edge-2", "where white several"),
    ("Aptos Narrow 12", "windows", "edge+2", "special point several"),
    ("Aptos Narrow 12", "windows", "edge+2", "even without made"),
    ("Aptos Narrow 12", "windows", "edge-1", "before some together"),
    ("Aptos Narrow 12", "windows", "edge+1", "little through other"),
    ("Aptos Narrow 12", "windows", "edge-2", "give number follow"),
    ("Aptos Narrow 12", "windows", "edge+1", "start without usually"),
    ("Arial 10", "mac", "fits", "two enough usually"),
    ("Arial 10", "mac", "end+0", "again sound"),
    ("Arial 10", "mac", "end+0", "good picture"),
    ("Arial 10", "mac", "fits", "until came through"),
    ("Arial 10", "mac", "fits", "name from sometimes"),
    ("Arial 10", "mac", "edge-2", "find enough keep"),
    ("Arial 10", "mac", "end+1", "round sound"),
    ("Arial 10", "mac", "edge-1", "how change come"),
    ("Arial 10", "mac", "edge-1", "have picture never"),
    ("Arial 10", "mac", "end+1", "should might"),
    ("Arial 10", "mac", "edge+1", "study course place"),
    ("Arial 10", "mac", "edge-1", "seem house about"),
    ("Arial 10", "mac", "edge-2", "too different read"),
    ("Arial 10", "mac", "edge+0", "horse young where"),
    ("Arial 10", "mac", "edge+2", "white around space"),
    ("Arial 10", "mac", "edge-2", "lines usually through"),
    ("Arial 10", "mac", "edge+0", "family above above"),
    ("Arial 10", "mac", "edge+0", "quick should wraps"),
    ("Arial 10", "mac", "edge+2", "early beyond other"),
    ("Arial 10", "mac", "edge+1", "than change come"),
    ("Arial 10", "mac", "edge+1", "plant without follow"),
    ("Arial 10", "mac", "edge+2", "was together than"),
    ("Arial 10", "windows", "end+0", "most mother"),
    ("Arial 10", "windows", "edge-3", "want course being"),
    ("Arial 10", "windows", "fits", "need stand without"),
    ("Arial 10", "windows", "fits", "from come change"),
    ("Arial 10", "windows", "end+1", "course close"),
    ("Arial 10", "windows", "fits", "even would change"),
    ("Arial 10", "windows", "end+0", "want change"),
    ("Arial 10", "windows", "edge+0", "when picture being"),
    ("Arial 10", "windows", "edge+2", "stand course follow"),
    ("Arial 10", "windows", "end+1", "several white"),
    ("Arial 10", "windows", "edge-3", "small sound young"),
    ("Arial 10", "windows", "edge-2", "able through great"),
    ("Arial 10", "windows", "edge+2", "other beyond great"),
    ("Arial 10", "windows", "edge+0", "learn answer place"),
    ("Arial 10", "windows", "edge+1", "was together down"),
    ("Arial 10", "windows", "edge+1", "they different score"),
    ("Arial 10", "windows", "edge-1", "field different open"),
    ("Arial 10", "windows", "edge-3", "been people mother"),
    ("Arial 10", "windows", "edge+1", "seem people follow"),
    ("Arial 10", "windows", "edge-1", "carry around about"),
    ("Arial 10", "windows", "edge+0", "until different sometimes"),
    ("Arial 10", "windows", "edge-1", "what usually every"),
    ("Arial 10", "windows", "edge+2", "white answer cover"),
    ("Arial 10", "windows", "edge-2", "make young different"),
    ("Arial 10", "windows", "edge-2", "start usually heard"),
    ("Aptos Narrow 12", "mac", "layout", "a long text that wraps over several lines"),
)


@dataclass(frozen=True, slots=True)
class Row:
    """One row of a sheet: its cells from column B, each a (font, text); ``None`` is Normal."""

    cells: tuple[tuple[CellFont | None, str], ...]
    wrap: bool = False
    height: float | None = None  # a stored height with customHeight
    category: str = ""
    underline: str | None = None  # every cell's underline style, as the file names it

    @property
    def label(self) -> str:
        found = "|".join(f"{'Normal' if f is None else f.label}:{t}" for f, t in self.cells)
        return found if self.underline is None else f"{found}|underline:{self.underline}"


def descent_rows(normal: CellFont, full: bool | None = None) -> list[Row]:
    """The ``descent`` sheet: faces over sizes, then rows of several fonts."""
    full = normal == NORMALS[0] if full is None else full
    faces, sizes = (FACES, SIZES) if full else (FEW_FACES, FEW_SIZES)
    rows = [Row(((CellFont(face, size), "Hg"),)) for face in faces for size in sizes]
    if full:
        rows += [
            Row(((CellFont(face, size, bold=True), "Hg"),))
            for face in ("Calibri", "Arial")
            for size in range(6, 49, 2)
        ]
    big, roman = CellFont("Calibri", 24), CellFont("Times New Roman", 24)
    rows += [
        Row(((None, "Hg"),)),
        Row(((big, ""),)),
        Row(((big, "Hg"),), height=10),
        Row(((big, "Hg"),), height=40),
        Row(((big, "Hg"), (roman, "Hg"))),
        Row(((roman, "Hg"), (big, "Hg"))),
        Row(((CellFont("Calibri", 8), "Hg"), (big, "Hg"))),
        Row(((CellFont("Calibri", 6), "Hg"),)),
        Row(((CellFont("Calibri", 20), "Hg Hg Hg Hg Hg Hg Hg Hg Hg Hg"),), wrap=True),
    ]
    return rows


def face_rows(face: str, sizes: tuple[float, ...] | None = None) -> list[Row]:
    """The ``descent`` sheet of a ``faces`` workbook: every size in three styles; with
    ``sizes``, a ``ranges`` workbook: those sizes in the regular style."""
    if sizes is not None:
        return [Row(((CellFont(face, size), "Hg"),)) for size in sizes]
    return [
        Row(((CellFont(face, size, bold=bold, italic=italic), "Hg"),))
        for bold, italic in ((False, False), (True, False), (False, True))
        for size in FACE_SIZES
    ]


def accounting_rows() -> list[Row]:
    """The ``accounting`` workbook's ``descent`` sheet: four faces under each underline style."""
    return [
        Row(((CellFont(face, size), "Hg"),), underline=style)
        for style in ACCOUNTING_STYLES
        for face in ACCOUNTING_FACES
        for size in ACCOUNTING_SIZES
    ]


def face_name(face: str, part: str = "") -> str:
    suffix = f"_{part}" if part else ""
    return f"row_fit_face_{face.replace(' ', '_').lower()}{suffix}.xlsx"


def wrap_rows(normal: CellFont) -> list[Row]:
    """The texts of ``wrap_open`` and ``wrap_set`` for one Normal font."""
    return [
        Row(((None, text),), wrap=True, category=f"{platform} {category}")
        for label, platform, category, text in WRAP_TEXTS
        if label == normal.label
    ]


def file_name(normal: CellFont) -> str:
    return f"row_fit_{normal.label.replace(' ', '_').lower()}.xlsx"


def copy_name(normal: CellFont) -> str:
    return file_name(normal).replace(".xlsx", ".saved.xlsx")


def descent_name(normal: CellFont, theme: bool) -> str:
    label = normal.label.replace(" ", "_").lower()
    return f"row_fit_descent_{label}{'_theme' if theme else ''}.xlsx"


def build(
    normal: CellFont,
    directory: Path | None = None,
    *,
    descent: tuple[bool, bool] | None = None,
    face: str | None = None,
    part: tuple[str, tuple[float, ...]] | None = None,
    accounting: bool = False,
) -> Path:
    """Write the workbook for one Normal font (into Excel's container by default); its path.

    ``descent`` is (theme scheme, full sheet) for a workbook of :data:`DESCENT_BOOKS`, ``face``
    a face of a ``faces`` workbook (with ``descent=(False, False)``): the ``descent`` sheet
    alone.
    """
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils.indexed_list import IndexedList

    wb = Workbook()
    theme = normal.name == "Calibri" if descent is None else descent[0]
    base = Font(name=normal.name, sz=normal.size, family=2, scheme="minor" if theme else None)
    wb._fonts = IndexedList([base])
    for style in wb._named_styles:
        if style.name == "Normal":
            style.font = base
    for k, name in enumerate(SHEETS if descent is None else SHEETS[:1]):
        ws = wb.active if k == 0 else wb.create_sheet()
        ws.title = name
        ws.sheet_format.baseColWidth = BASE_COL_WIDTH
        if accounting:
            rows = accounting_rows()
        elif face is not None:
            rows = face_rows(face, None if part is None else part[1])
        elif name == "descent":
            rows = descent_rows(normal, None if descent is None else descent[1])
        else:
            rows = wrap_rows(normal)
        for r, row in enumerate(rows, 2):
            for c, (font, text) in enumerate(row.cells, 2):
                cell = ws.cell(row=r, column=c)
                if text:
                    cell.value = text
                    cell.data_type = "s"
                if font is not None:
                    cell.font = Font(
                        name=font.name,
                        sz=font.size,
                        b=font.bold,
                        i=font.italic,
                        family=2,
                        u=row.underline,
                    )
                if row.wrap and name != "wrap_set":
                    cell.alignment = Alignment(wrap_text=True)
            if row.height is not None:
                ws.row_dimensions[r].height = row.height
    directory = DIRECTORY if directory is None else directory
    directory.mkdir(parents=True, exist_ok=True)
    if accounting:
        name = ACCOUNTING_FILE
    elif face is not None:
        name = face_name(face, "" if part is None else part[0])
    else:
        name = file_name(normal) if descent is None else descent_name(normal, descent[0])
    path = (directory / name).resolve()
    wb.save(path)
    return path


def wrap_range(normal: CellFont) -> str:
    return f"B2:B{len(wrap_rows(normal)) + 1}"


def job_steps(normal: CellFont) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job."""
    return [
        {"op": "open"},
        {"op": "format", "range": f"wrap_set!{wrap_range(normal)}", "align": {"wrap": True}},
        {"op": "save_as", "name": copy_name(normal), "format": "xlsx"},
        {"op": "close", "save": False},
    ]


def stored(path: Path) -> dict[str, dict[int, dict[str, str]]]:
    """Sheet name -> row number -> the ``<row>`` element's attributes, from a saved copy."""
    with zipfile.ZipFile(path) as z:
        book = z.read("xl/workbook.xml").decode("utf-8")
        rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        targets = {}
        for attrs in re.findall(r"<Relationship ([^>]*)/>", rels):
            a = dict(re.findall(r'(\w+)="([^"]*)"', attrs))
            targets[a["Id"]] = a["Target"].lstrip("/").removeprefix("xl/")
        out: dict[str, dict[int, dict[str, str]]] = {}
        for attrs in re.findall(r"<sheet ([^>]*)/>", book):
            name = re.search(r'name="([^"]*)"', attrs)
            rid = re.search(r'r:id="([^"]*)"', attrs)
            assert name is not None
            assert rid is not None
            xml = z.read(f"xl/{targets[rid[1]]}").decode("utf-8")
            rows = {}
            for row in re.findall(r"<row ([^>]*?)/?>", xml):
                a = dict(re.findall(r'([\w:]+)="([^"]*)"', row))
                rows[int(a["r"])] = a
            out[name[1]] = rows
    return out


def rows(
    normal: CellFont,
    copy: Path,
    *,
    descent: tuple[bool, bool] | None = None,
    face: str | None = None,
    part: tuple[str, tuple[float, ...]] | None = None,
    accounting: bool = False,
) -> list[str]:
    found = stored(copy)
    out = []
    label = normal.label if descent is None or not descent[0] else f"{normal.label} theme"
    for sheet in SHEETS if descent is None else SHEETS[:1]:
        if accounting:
            cases = accounting_rows()
        elif face is not None:
            cases = face_rows(face, None if part is None else part[1])
        elif sheet == "descent":
            cases = descent_rows(normal, None if descent is None else descent[1])
        else:
            cases = wrap_rows(normal)
        for r, row in enumerate(cases, 2):
            a = found.get(sheet, {}).get(r, {})
            set_height = "" if row.height is None else f"{row.height:g}"
            out.append(
                f"{label}\t{sheet}\t{r}\t{row.label}\t{int(row.wrap)}\t{set_height}"
                f"\t{row.category}\t{a.get('ht', '')}\t{a.get('customHeight', '')}"
                f"\t{a.get('x14ac:dyDescent', '')}"
            )
    return out


def write_layout(
    path: Path, header: dict[str, str], lines: list[str], columns: str = COLUMNS
) -> Path:
    head = [f"# {k}: {v}" for k, v in header.items()]
    path.write_text("\n".join([*head, columns, *lines]) + "\n", encoding="utf-8")
    return path


def sheet_formats(copy: Path) -> str:
    """Each sheet's ``<sheetFormatPr>`` element as saved, for the header."""
    with zipfile.ZipFile(copy) as z:
        names = sorted(n for n in z.namelist() if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n))
        return " ".join(
            re.search(r"<sheetFormatPr[^>]*>", z.read(n).decode("utf-8"))[0]  # type: ignore[index]
            for n in names
        )


def run() -> Path:
    """Drive Excel for Mac over every Normal font; the layout file."""
    from capture.edition import edition_line, excel_build
    from capture.excel_watch import osascript_or_exit

    lines: list[str] = []
    formats: list[str] = []
    for normal in NORMALS:
        path = build(normal)
        copy = path.with_name(copy_name(normal))
        copy.unlink(missing_ok=True)
        proc = osascript_or_exit(
            str(SCRIPT), str(path), path.name, str(copy), copy.name, wrap_range(normal),
            seconds=600.0,
        )  # fmt: skip
        if proc.returncode != 0:
            sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
        lines += rows(normal, copy)
        formats.append(f"{normal.label}: {sheet_formats(copy)}")
        print(f"{normal.label}: saved", flush=True)
    edition = edition_line().removeprefix("# edition: ")
    header = {
        "suite": "row_fit (capture/row_fit.py)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition,
        "method": "opened; wrap text set on wrap_set; saved as xlsx; <row> read",
        "sheet_formats": " / ".join(formats),
    }
    return write_layout(MAC_OUT, header, lines)


def run_descent() -> Path:
    """Drive Excel for Mac over :data:`DESCENT_BOOKS`; the layout file."""
    from capture.edition import edition_line, excel_build
    from capture.excel_watch import osascript_or_exit

    lines: list[str] = []
    formats: list[str] = []
    for normal, theme, full in DESCENT_BOOKS:
        path = build(normal, descent=(theme, full))
        copy = path.with_name(path.name.replace(".xlsx", ".saved.xlsx"))
        copy.unlink(missing_ok=True)
        proc = osascript_or_exit(
            str(SCRIPT), str(path), path.name, str(copy), copy.name, "-", seconds=600.0
        )
        if proc.returncode != 0:
            sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
        lines += rows(normal, copy, descent=(theme, full))
        formats.append(f"{path.name}: {sheet_formats(copy)}")
        print(f"{path.name}: saved", flush=True)
    edition = edition_line().removeprefix("# edition: ")
    header = {
        "suite": "row_fit_descent (capture/row_fit.py descent)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition,
        "method": "opened; saved as xlsx; <row> read",
        "sheet_formats": " / ".join(formats),
    }
    return write_layout(DESCENT_OUT, header, lines)


def faces_job_steps(face: str) -> list[dict[str, Any]]:
    """A ``faces`` workbook's steps in the Windows job."""
    return [
        {"op": "open"},
        {
            "op": "save_as",
            "name": face_name(face).replace(".xlsx", ".saved.xlsx"),
            "format": "xlsx",
        },
        {"op": "close", "save": False},
    ]


def run_faces() -> Path:
    """Drive Excel for Mac over a workbook per face; the layout file."""
    from capture.edition import edition_line, excel_build
    from capture.excel_watch import osascript_or_exit

    lines: list[str] = []
    for face in FACES:
        path = build(FACES_NORMAL, descent=(False, False), face=face)
        copy = path.with_name(path.name.replace(".xlsx", ".saved.xlsx"))
        copy.unlink(missing_ok=True)
        proc = osascript_or_exit(
            str(SCRIPT), str(path), path.name, str(copy), copy.name, "-", seconds=600.0
        )
        if proc.returncode != 0:
            sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
        lines += rows(FACES_NORMAL, copy, descent=(False, False), face=face)
        print(f"{face}: saved", flush=True)
    header = {
        "suite": "row_fit_faces (capture/row_fit.py faces)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        "method": "opened; saved as xlsx; <row> read",
    }
    return write_layout(FACES_OUT, header, lines)


def run_ranges() -> Path:
    """Drive Excel for Mac over Calibri's and Arial's sizes by range; the layout file."""
    from capture.edition import edition_line, excel_build
    from capture.excel_watch import osascript_or_exit

    lines: list[str] = []
    for face in ("Calibri", "Arial"):
        for part in RANGES:
            path = build(FACES_NORMAL, descent=(False, False), face=face, part=part)
            copy = path.with_name(path.name.replace(".xlsx", ".saved.xlsx"))
            copy.unlink(missing_ok=True)
            proc = osascript_or_exit(
                str(SCRIPT), str(path), path.name, str(copy), copy.name, "-", seconds=600.0
            )
            if proc.returncode != 0:
                sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
            found = rows(FACES_NORMAL, copy, descent=(False, False), face=face, part=part)
            lines += [f"{line}\t{part[0]}" for line in found]
            print(f"{path.name}: saved", flush=True)
    header = {
        "suite": "row_fit_ranges (capture/row_fit.py ranges)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        "method": "opened; saved as xlsx; <row> read",
    }
    return write_layout(RANGES_OUT, header, lines, f"{COLUMNS}\trange")


def accounting_job_steps() -> list[dict[str, Any]]:
    """The ``accounting`` workbook's steps in the Windows job."""
    copy = ACCOUNTING_FILE.replace(".xlsx", ".saved.xlsx")
    return [
        {"op": "open"},
        {"op": "save_as", "name": copy, "format": "xlsx"},
        {"op": "close", "save": False},
    ]


def run_accounting() -> Path:
    """Drive Excel for Mac over the ``accounting`` workbook; the layout file."""
    from capture.edition import edition_line, excel_build
    from capture.excel_watch import osascript_or_exit

    path = build(FACES_NORMAL, descent=(False, False), accounting=True)
    copy = path.with_name(path.name.replace(".xlsx", ".saved.xlsx"))
    copy.unlink(missing_ok=True)
    proc = osascript_or_exit(
        str(SCRIPT), str(path), path.name, str(copy), copy.name, "-", seconds=600.0
    )
    if proc.returncode != 0:
        sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
    lines = rows(FACES_NORMAL, copy, descent=(False, False), accounting=True)
    header = {
        "suite": "row_fit_accounting (capture/row_fit.py accounting)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        "method": "opened; saved as xlsx; <row> read",
    }
    return write_layout(ACCOUNTING_OUT, header, lines)


def read_accounting_job(result: Path, outcome: dict[str, Any]) -> Path:
    """The Windows ``accounting`` layout file from a job's result."""
    copy = result / "artifacts" / ACCOUNTING_FILE.replace(".xlsx", ".saved.xlsx")
    lines = rows(FACES_NORMAL, copy, descent=(False, False), accounting=True)
    header = {
        "suite": "row_fit_accounting (capture/row_fit.py accounting)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": "row_fit_accounting.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "opened; save_as xlsx; <row> read",
    }
    return write_layout(WINDOWS_ACCOUNTING_OUT, header, lines)


def read_faces_job(result: Path, outcome: dict[str, Any]) -> Path:
    """The Windows ``faces`` layout file from a job's result."""
    lines: list[str] = []
    for face in FACES:
        copy = result / "artifacts" / face_name(face).replace(".xlsx", ".saved.xlsx")
        lines += rows(FACES_NORMAL, copy, descent=(False, False), face=face)
    header = {
        "suite": "row_fit_faces (capture/row_fit.py faces)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": "row_fit_faces.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "opened; save_as xlsx; <row> read",
    }
    return write_layout(WINDOWS_FACES_OUT, header, lines)


def read_job(result: Path, outcome: dict[str, Any]) -> Path:
    """The Windows layout file from a job's result (``capture/job.py read``)."""
    lines: list[str] = []
    formats: list[str] = []
    for normal in NORMALS:
        copy = result / "artifacts" / copy_name(normal)
        lines += rows(normal, copy)
        formats.append(f"{normal.label}: {sheet_formats(copy)}")
    header = {
        "suite": "row_fit (capture/row_fit.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": "row_fit.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "opened; format wrap on wrap_set; save_as xlsx; <row> read",
        "sheet_formats": " / ".join(formats),
    }
    return write_layout(WINDOWS_OUT, header, lines)


def main(argv: list[str]) -> None:
    args = checked(argv, __doc__, ("run", "descent", "faces", "ranges", "accounting"))
    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    actions = {
        "run": run,
        "descent": run_descent,
        "faces": run_faces,
        "ranges": run_ranges,
        "accounting": run_accounting,
    }
    print(actions[args[0]]())


if __name__ == "__main__":
    main(sys.argv[1:])
