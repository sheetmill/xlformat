"""Window captures on Excel for Windows as capture jobs: text placement and rules.

    uv run python -m capture.job write GROUP JOB_ID OUT_DIR       # GROUP one of SCREEN_GROUPS
    uv run python -m capture.job read GROUP JOB_DIR RESULT_DIR

The Mac's screen suites (``capture/screen_vertical.py``, ``capture/screen_rules.py``) for the faces
with Windows tables (Calibri, Aptos Narrow, Arial): each workbook holds a case a row in column B
and column A in magenta and cyan in turn, so each row is a band of its own on screen. A job opens
the workbook, reads every row's height in points, and per zoom shows the sheet from a planned list
of first rows (``view``, with the active cell far to the right, off the picture) and captures
Excel's window (``capture_window``). The views are planned from each row's estimated height in
pixels so that every row is whole in at least one of them, and each view begins at the previous
view's last row, which the sheet tabs may cover. ``read`` measures the pictures with the Mac's
measuring code at the picture's device pixels a sheet point (``read_views``) and writes
``tests/captures/windows/<group>[_<kind>].layout.tsv`` under the job's result header; the pictures
stay with the result.

Groups:

- ``screen_pilot``: Calibri and Arial at 9, 11 and 20 points under no rule, each underline and a
  strikethrough at zoom 75, 100 and 200; Calibri and Arial 11 placed top, center and bottom in
  rows of the face's height, 13 and 14 pixels taller and twice as tall, fitted and wrapped, at
  zoom 100. The job asks for the format's audit of every capture.
- ``screen_vertical``: "Hxg" in the three faces at nine sizes, placed as in the pilot, with bold,
  italic and bold italic at 11, 12 and 20 points, in a Calibri 11 workbook; and the faces at 9, 11
  and 20 points fitted and placed in rows 13 pixels taller in workbooks of five other Normal fonts.
- ``screen_insets_more`` and ``screen_rules_more``: ``screen_insets`` and ``screen_rules`` for
  Times New Roman, Arial Narrow, Tahoma and Verdana; ``screen_insets_rest`` the insets for every
  other family Windows measures widths in but Courier and MS Sans Serif; ``screen_insets_last``
  the insets for those two.
- ``screen_rules_styles``: ``screen_rules_more``'s design in bold, italic and bold italic for
  the seven faces with Windows lines (``FAMILIES`` and ``MORE_FAMILIES``), a workbook a face; a
  case's tag starts with its style (``bold: Arial 11 double``).
- ``screen_rules_more_ends``: the faces of ``screen_rules_more`` as ``screen_rules_table_high``
  draws Aptos Narrow: under every rule at every ppem to 11 and every eighth from 200 to 384,
  each at two zooms (384 at one), the ppems ``screen_rules_more`` leaves out at either end.
- ``screen_vertical_more``: ``screen_vertical``'s placements for the nine other faces of the Mac's
  captures at five sizes to 36 points; ``screen_insets_italics`` the insets of six italic faces at
  four sizes; ``screen_rules_last`` ``screen_rules`` for Georgia and Courier New.
- ``screen_insets_drawn``: the insets of Courier and MS Sans Serif in the styles Windows draws for
  them, bold, italic and bold italic, at every size from 8 to 24 points in half points (every
  ppem from 11 to 32), their regular style at 8 and 8.5, and Helv at four sizes.
- ``screen_rules_rest``: Courier New under every rule at every ppem to 384, a cell a rule, and
  Georgia at the ppems ``screen_rules_more_ends`` draws its faces at.
- ``screen_insets_small``: the insets of seven faces from 5 to 8.5 points, two of them in bold and
  italic too.
- ``screen_rules``: the Mac's ``rules_double`` cases for the three faces (every size from 9 to 36
  and from 40 to 72 in steps of 4) at zoom 100 and 200.
- ``screen_rules_zoom``: Calibri and Arial at the nine sizes under each rule at zoom 75, 90, 100,
  110, 125 and 150, where the pixels a point are whole, a fraction, or neither.
- ``screen_rules_fresh``: the three faces at sizes from 37 to 57 points none of the groups above
  holds, under each underline and a strikethrough, at zoom 80, 120, 140 and 175.
- ``screen_wrapped``: bottom-aligned cells wrapped to two and three lines in faces whose descent
  is smaller than the Normal font's, and in two whose is not, in Calibri 20 and Arial 14
  workbooks, at zoom 100.
- ``screen_rules_table``: Calibri and Arial under each underline and a strikethrough at every
  ppem from 1 to 384, a workbook a zoom, the rules side by side in a row
  (``capture/screen_table.py``).
- ``screen_rules_table_arial``: the cells of ``screen_rules_table`` drawn in the default font,
  Arial from 29 points at zoom 150 and 200, again.
- ``screen_rules_table_high``: the ppems from 193 to 384 ``screen_rules_table`` left out, once
  each: both faces' double underlines, and Calibri's single, strikethrough and single
  accounting underlines; and Aptos Narrow under every rule at every ppem to 11 and every eighth
  from 200 to 384, each at two zooms (384 at one).
"""

from __future__ import annotations

import json
import math
import re
import sys
import tempfile
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Literal

from capture.cases import CellFont, font_underline
from capture.screen_insets import COLUMNS as INSET_COLUMNS
from capture.screen_insets import METHOD as INSET_METHOD
from capture.screen_insets import ZOOMS as INSET_ZOOMS
from capture.screen_insets import InsetBook, InsetRow, measure_insets
from capture.screen_insets import books as inset_books
from capture.screen_insets import build as build_insets
from capture.screen_rules import DOUBLE_RULES, DOUBLE_SIZES, measure_rules
from capture.screen_rules import Case as RuleCase
from capture.screen_rules import build as build_rules
from capture.screen_table import (
    APTOS,
    ARIAL_AGAIN,
    HIGH_RULES,
    MIN_MARKER_PX,
    TABLE_FACES,
    TableRow,
    aptos_books,
    column_chars,
    cover,
    every_books,
    high_books,
    measure_table,
    table_rows,
    unmeasured_table,
)
from capture.screen_table import build as build_table
from capture.screen_vertical import build as build_vertical
from capture.screen_vertical import measure_vertical
from capture.vertical_pdf import SIZES
from capture.vertical_pdf import Case as VerticalCase

FAMILIES = ("Calibri", "Aptos Narrow", "Arial")
# the next Windows families for insets and lines, by how often files use them
MORE_FAMILIES = ("Times New Roman", "Arial Narrow", "Tahoma", "Verdana")
# the two families Excel for Windows measures widths in that have no Mac face to give a digit
LAST_FAMILIES = ("Courier", "MS Sans Serif")
# every other family Excel for Windows measures widths in and the Mac's faces give a digit for
REST_FAMILIES = (
    "Aptos", "Arial Black", "Book Antiqua", "Bookman Old Style", "Calibri Light", "Cambria",
    "Candara", "Century Gothic", "Comic Sans MS", "Consolas", "Courier New", "Garamond",
    "Georgia", "Haettenschweiler", "Impact", "Lucida Console", "Rockwell", "Trebuchet MS",
)  # fmt: skip
# text placement: the other faces the Mac's screen captures hold
PLACED_FAMILIES = (
    "Times New Roman", "Courier New", "Georgia", "Arial Black", "Candara", "Comic Sans MS",
    "Consolas", "Haettenschweiler", "Impact",
)  # fmt: skip
PLACED_SIZES = (9, 11, 14, 20, 36)
ITALIC_FAMILIES = (*FAMILIES, "Times New Roman", "Verdana", "Georgia")
ITALIC_SIZES = (11, 20, 36, 72)
LINE_FAMILIES = ("Georgia", "Courier New")  # the Mac's last faces with lines
DEFAULT_NORMAL = CellFont("Calibri", 11)  # openpyxl's workbook default
RULES = ("none", *DOUBLE_RULES)
FAR_CELL = "AZ1"  # the active cell, right of every picture at zoom 200
VIEW_BUDGET_PX = 1000  # rows planned into one view; Excel shows about 1,100 pixels of cells
DPI = 96
SCREEN_GROUPS = (
    "screen_pilot",
    "screen_vertical",
    "screen_rules",
    "screen_rules_zoom",
    "screen_wrapped",
    "screen_rules_fresh",
    "screen_rules_table",
    "screen_rules_table_arial",
    "screen_rules_table_high",
    "screen_insets",
    "screen_insets_more",
    "screen_rules_more",
    "screen_insets_rest",
    "screen_insets_last",
    "screen_rules_more_ends",
    "screen_rules_styles",
    "screen_vertical_more",
    "screen_insets_italics",
    "screen_rules_last",
    "screen_rules_rest",
    "screen_insets_drawn",
    "screen_insets_small",
)
_PURPOSE = {
    "screen_pilot": "window pictures of text placement and of underlines and strikethrough",
    "screen_vertical": "window pictures of text placement",
    "screen_rules": "window pictures of underlines and strikethrough",
    "screen_rules_zoom": "window pictures of underlines and strikethrough at six zooms",
    "screen_wrapped": "window pictures of wrapped text under a larger Normal font",
    "screen_rules_fresh": "window pictures of underlines and strikethrough at new sizes and zooms",
    "screen_rules_table": "window pictures of underlines and strikethrough at every ppem",
    "screen_rules_table_arial": "window pictures of underlines and strikethrough in Arial again",
    "screen_rules_table_high": "window pictures of underlines and strikethrough at large ppems",
    "screen_insets": "window pictures of where a cell's text starts and ends",
    "screen_insets_more": "window pictures of where a cell's text starts and ends, four faces more",
    "screen_rules_more": "window pictures of underlines and strikethrough, four faces more",
    "screen_insets_rest": "window pictures of where a cell's text starts and ends, other faces",
    "screen_insets_last": "window pictures of where a cell's text starts and ends, two faces more",
    "screen_rules_styles": "window pictures of underlines and strikethrough in bold and italic",
    "screen_rules_more_ends": "window pictures of underlines and strikethrough, four faces at "
    "small and large ppems",
    "screen_vertical_more": "window pictures of text placement, nine faces more",
    "screen_insets_italics": "window pictures of where a cell's italic text starts and ends",
    "screen_rules_last": "window pictures of underlines and strikethrough, two faces more",
    "screen_rules_rest": "window pictures of underlines and strikethrough, Courier New at every "
    "ppem and Georgia at small and large ones",
    "screen_insets_drawn": "window pictures of where a cell's text starts and ends, two faces in "
    "bold and italic",
    "screen_insets_small": "window pictures of where a cell's text starts and ends, under 9 points",
}


@dataclass(frozen=True, slots=True)
class Book:
    """One workbook of a screen job."""

    stem: str
    kind: Literal["vertical", "rules", "table", "insets"]
    cases: (
        tuple[VerticalCase, ...]
        | tuple[RuleCase, ...]
        | tuple[TableRow, ...]
        | tuple[InsetRow, ...]
    )
    zooms: tuple[int, ...]
    normal: CellFont = DEFAULT_NORMAL
    # row 1 is every first view's first row, whose top pixel the column headings' border covers:
    # a filler there, except in the pilot, which ran before this was seen (its row 1 is unmeasured)
    lead_filler: bool = True

    @property
    def sheet(self) -> str:
        return "vertical" if self.kind == "vertical" else "Sheet"


# --- cases --------------------------------------------------------------------------------------


def _windows_hd(font: CellFont) -> tuple[int, int]:
    from xlformat._rows_windows import WINDOWS_ROWS

    style = {
        (False, False): "regular",
        (True, False): "bold",
        (False, True): "italic",
        (True, True): "bold italic",
    }[(font.bold, font.italic)]
    return WINDOWS_ROWS[font.name.lower()][style][int(font.size)]


def _placed(
    font: CellFont, extra: tuple[int, ...] = (0, 13, 14), double: bool = True
) -> list[VerticalCase]:
    """``font`` fitted, and placed top, center and bottom in rows of its height H plus ``extra``
    pixels (13 and 14: an odd and an even slack) and of 2H, as whole pixels in points."""
    h, _ = _windows_hd(font)
    out = [VerticalCase(f"natural {font.label}", font)]
    heights = [(f"H+{e}" if e else "H", h + e) for e in extra] + ([("2H", 2 * h)] if double else [])
    for vertical in ("top", "center", "bottom"):
        for label, px in heights:
            out.append(VerticalCase(f"{vertical} {label} {font.label}", font, vertical, px * 0.75))
    return out


def vertical_cases() -> list[VerticalCase]:
    out: list[VerticalCase] = []
    for family in FAMILIES:
        for size in SIZES:
            f = CellFont(family, size)
            out += _placed(f)
            out += [VerticalCase(f"wrapped {n} {f.label}", f, "bottom", None, n) for n in (2, 3)]
    for family in FAMILIES:
        for size in (11, 12, 20):
            for bold, italic in ((True, False), (False, True), (True, True)):
                out += _placed(CellFont(family, size, bold, italic), (13,), double=False)
    return out


def mix_cases() -> list[VerticalCase]:
    """The cases of a workbook of another Normal font: what the Normal font moves."""
    out: list[VerticalCase] = []
    for family in FAMILIES:
        for size in (9, 11, 20):
            out += _placed(CellFont(family, size), (13,), double=False)
    return out


def _rule_cases(
    faces: tuple[str, ...], sizes: tuple[float, ...], rules: tuple[str, ...]
) -> list[RuleCase]:
    found = [
        RuleCase("rule", f"{face} {s:g} {rule}", face, float(s), rule)
        for face in faces
        for s in sizes
        for rule in rules
    ]
    return found + [RuleCase("rule", f"filler {k} none") for k in range(20)]


STYLES = ("bold", "italic", "bold italic")


def _styled_cases(face: str) -> list[RuleCase]:
    """``face`` in each of ``STYLES`` at the ``rules_double`` sizes under each rule."""
    found = [
        RuleCase("rule", f"{style}: {face} {s:g} {rule}", face, float(s), rule, style=style)
        for style in STYLES
        for s in DOUBLE_SIZES
        for rule in DOUBLE_RULES
    ]
    return found + [RuleCase("rule", f"filler {k} none") for k in range(20)]


# screen_rules_fresh: sizes and zooms none of the other rules groups holds


def _drawn_cases() -> list[InsetRow]:
    """Courier, MS Sans Serif and Helv in the styles Windows draws for them."""
    sizes = [k / 2 for k in range(16, 49)]
    rows = [InsetRow(f"{face} {s:g}", face, s) for face in LAST_FAMILIES for s in (8.0, 8.5)]
    rows += [
        InsetRow(f"{face} {s:g} {style}", face, s, "italic" in style, "bold" in style)
        for face, found in (*((f, sizes) for f in LAST_FAMILIES), ("Helv", [8.0, 10.0, 12.0, 18.0]))
        for style in STYLES
        for s in found
    ]
    return rows + [InsetRow(f"filler {k}") for k in range(20)]


def _small_inset_cases() -> list[InsetRow]:
    """Faces under 9 points, and two of them in bold and italic."""
    sizes = [k / 2 for k in range(10, 18)]
    faces = ("Calibri", "Arial", "Times New Roman", "Verdana", "Courier New", *LAST_FAMILIES)
    rows = [InsetRow(f"{face} {s:g}", face, s) for face in faces for s in sizes]
    rows += [
        InsetRow(f"{face} {s:g} {style}", face, s, "italic" in style, "bold" in style)
        for face in ("Calibri", "Arial")
        for style in STYLES
        for s in sizes
    ]
    return rows + [InsetRow(f"filler {k}") for k in range(20)]


FRESH_SIZES = (37.0, 38.0, 39.0, 41.0, 43.0, 45.0, 49.0, 53.0, 57.0)
FRESH_ZOOMS = (80, 120, 140, 175)
# screen_wrapped: wrapped cells whose face's descent is smaller than the Normal font's (and two
# controls each whose is not), bottom-aligned
WRAPPED = (
    (
        CellFont("Calibri", 20),
        (
            CellFont("Calibri", 11),
            CellFont("Arial", 11),
            CellFont("Aptos Narrow", 14),
            CellFont("Arial", 18),
            CellFont("Calibri", 24),
        ),
    ),
    (
        CellFont("Arial", 14),
        (
            CellFont("Arial", 9),
            CellFont("Calibri", 9),
            CellFont("Calibri", 14),
            CellFont("Arial", 16),
        ),
    ),
)
MIX_NORMALS = (
    CellFont("Calibri", 9),
    CellFont("Calibri", 20),
    CellFont("Arial", 9),
    CellFont("Arial", 11),
    CellFont("Aptos Narrow", 11),
)


def books(group: str) -> list[Book]:
    """The workbooks of a screen group, in the job's order, a filler first where one is taken."""
    out = []
    for book in _books(group):
        if book.lead_filler:
            filler: VerticalCase | RuleCase | TableRow | InsetRow = (
                VerticalCase("filler top", DEFAULT_NORMAL)
                if book.kind == "vertical"
                else TableRow("filler top")
                if book.kind == "table"
                else InsetRow("filler top")
                if book.kind == "insets"
                else RuleCase("rule", "filler top none")
            )
            book = Book(
                book.stem,
                book.kind,
                (filler, *book.cases),
                book.zooms,
                book.normal,
                True,
            )
        out.append(book)
    return out


def _books(group: str) -> list[Book]:
    if group == "screen_pilot":
        pilot_vertical = [
            c
            for family in ("Calibri", "Arial")
            for c in [
                *_placed(CellFont(family, 11)),
                VerticalCase(f"wrapped 2 {family} 11", CellFont(family, 11), "bottom", None, 2),
            ]
        ]
        return [
            Book(
                "pilot_rules",
                "rules",
                tuple(_rule_cases(("Calibri", "Arial"), (9, 11, 20), RULES)),
                (75, 100, 200),
                lead_filler=False,
            ),
            Book("pilot_vertical", "vertical", tuple(pilot_vertical), (100,), lead_filler=False),
        ]
    if group == "screen_vertical":
        out = [Book("vertical_calibri_11", "vertical", tuple(vertical_cases()), (100,))]
        for normal in MIX_NORMALS:
            stem = "vertical_" + normal.label.replace(" ", "_").lower()
            out.append(Book(stem, "vertical", tuple(mix_cases()), (100,), normal))
        return out
    if group == "screen_vertical_more":
        return [
            Book(
                f"vertical_{family.replace(' ', '_').lower()}",
                "vertical",
                tuple(
                    c
                    for size in PLACED_SIZES
                    for f in (CellFont(family, size),)
                    for c in [
                        *_placed(f, (0, 13, 14), double=False),
                        *(
                            VerticalCase(f"wrapped {n} {f.label}", f, "bottom", None, n)
                            for n in (2, 3)
                        ),
                    ]
                ),
                (100,),
            )
            for family in PLACED_FAMILIES
        ]
    if group == "screen_insets_italics":
        rows = [
            InsetRow(f"{face} {size} italic", face, float(size), True)
            for face in ITALIC_FAMILIES
            for size in ITALIC_SIZES
        ]
        rows += [InsetRow(f"filler {k}") for k in range(20)]
        return [Book("insets_italics", "insets", tuple(rows), INSET_ZOOMS)]
    if group == "screen_insets_small":
        return [Book("insets_small", "insets", tuple(_small_inset_cases()), INSET_ZOOMS)]
    if group == "screen_insets_drawn":
        return [Book("insets_drawn", "insets", tuple(_drawn_cases()), INSET_ZOOMS)]
    if group == "screen_rules_last":
        cases = _rule_cases(LINE_FAMILIES, tuple(float(s) for s in DOUBLE_SIZES), DOUBLE_RULES)
        return [Book("rules_last", "rules", tuple(cases), (100, 200))]
    if group == "screen_rules":
        cases = _rule_cases(FAMILIES, tuple(float(s) for s in DOUBLE_SIZES), DOUBLE_RULES)
        return [Book("rules", "rules", tuple(cases), (100, 200))]
    if group == "screen_rules_zoom":
        cases = _rule_cases(("Calibri", "Arial"), tuple(float(s) for s in SIZES), DOUBLE_RULES)
        return [Book("rules_zoom", "rules", tuple(cases), (75, 90, 100, 110, 125, 150))]
    if group == "screen_rules_fresh":
        cases = _rule_cases(FAMILIES, FRESH_SIZES, DOUBLE_RULES)
        return [Book("rules_fresh", "rules", tuple(cases), FRESH_ZOOMS)]
    if group == "screen_insets":
        return [
            Book(b.stem, "insets", b.rows[1:], INSET_ZOOMS, b.normal)  # books() adds row 1's filler
            for b in inset_books()
        ]
    if group == "screen_insets_more":
        return [
            Book(b.stem, "insets", b.rows[1:], INSET_ZOOMS, b.normal)
            for b in inset_books(faces=MORE_FAMILIES, prefix="insets_more")
        ]
    if group == "screen_insets_rest":  # five faces a workbook, under 900 fonts each
        chunks = [REST_FAMILIES[k : k + 5] for k in range(0, len(REST_FAMILIES), 5)]
        return [
            Book(b.stem, "insets", b.rows[1:], INSET_ZOOMS, b.normal)
            for n, chunk in enumerate(chunks, 1)
            for b in inset_books(faces=chunk, prefix=f"insets_rest{n}")
        ]
    if group == "screen_insets_last":
        return [
            Book(b.stem, "insets", b.rows[1:], INSET_ZOOMS, b.normal)
            for b in inset_books(faces=LAST_FAMILIES, prefix="insets_last")
        ]
    if group == "screen_rules_more_ends":
        return [
            Book(
                f"table_more_z{zoom}_{part}",
                "table",
                tuple(table_rows(zoom, sizes, MORE_FAMILIES)),
                (zoom,),
            )
            for zoom, part, sizes in aptos_books(MORE_FAMILIES)
        ]
    if group == "screen_rules_rest":
        return [
            Book(
                f"table_{stem}_z{zoom}_{part}",
                "table",
                tuple(table_rows(zoom, sizes, (face,))),
                (zoom,),
            )
            for stem, face, found in (
                ("courier", "Courier New", every_books("Courier New")),
                ("georgia", "Georgia", aptos_books(("Georgia",))),
            )
            for zoom, part, sizes in found
        ]
    if group == "screen_rules_styles":
        return [
            Book(
                f"rules_styles_{face.replace(' ', '_').lower()}",
                "rules",
                tuple(_styled_cases(face)),
                (100, 200),
            )
            for face in (*FAMILIES, *MORE_FAMILIES)
        ]
    if group == "screen_rules_more":
        cases = _rule_cases(MORE_FAMILIES, tuple(float(s) for s in DOUBLE_SIZES), DOUBLE_RULES)
        return [Book("rules_more", "rules", tuple(cases), (100, 200))]
    if group == "screen_rules_table_high":
        high = [
            Book(
                f"table_high_z{zoom}_{part}",
                "table",
                tuple(table_rows(zoom, sizes, TABLE_FACES, HIGH_RULES)),
                (zoom,),
            )
            for zoom, part, sizes in high_books()
        ]
        aptos = [
            Book(
                f"table_aptos_z{zoom}_{part}",
                "table",
                tuple(table_rows(zoom, sizes, (APTOS,))),
                (zoom,),
            )
            for zoom, part, sizes in aptos_books()
        ]
        return high + aptos
    if group == "screen_rules_table_arial":
        return [
            Book(
                f"table_arial_z{zoom}_{part}",
                "table",
                tuple(table_rows(zoom, sizes, ("Arial",))),
                (zoom,),
            )
            for zoom, part, sizes in ARIAL_AGAIN
        ]
    if group == "screen_rules_table":
        return [
            Book(f"table_z{zoom}", "table", tuple(table_rows(zoom, sizes)), (zoom,))
            for zoom, sizes in cover().items()
        ]
    if group == "screen_wrapped":
        return [
            Book(
                f"wrapped_{normal.label.replace(' ', '_').lower()}",
                "vertical",
                tuple(
                    VerticalCase(f"wrapped {n} {f.label}", f, "bottom", None, n)
                    for f in fonts
                    for n in (2, 3)
                ),
                (100,),
                normal,
            )
            for normal, fonts in WRAPPED
        ]
    msg = f"not a screen group: {group}"
    raise KeyError(msg)


# --- views --------------------------------------------------------------------------------------


def _planned_mac_height(normal: object, fonts: list[object]) -> float:
    """A Mac row as item 57's model gave it when these jobs were planned: the fonts' largest
    ``ceil(size) + 1`` plus their largest height less that, accounting underlines added.

    The views planned from it are in committed manifests, so a later change to the model (item
    92's smaller descents below 7.5 points) must not move them.
    """
    from xlformat import Font
    from xlformat._measure import _accounting, _font_height, _row_face

    ascent = descent = 0.0
    for font in [normal, *fonts]:
        key, size = _row_face(font)  # type: ignore[arg-type]
        underline = font.underline if isinstance(font, Font) else None
        ascent = max(ascent, math.ceil(size) + 1.0)
        try:
            extra = _accounting(key, size, underline)
        except LookupError:
            # a face whose accounting rows are not modeled (the groups for more faces): a
            # generous allowance, since the reader finds each row's gridlines in the picture
            extra = float(math.ceil(0.3 * size) + 2) if underline else 0.0
        descent = max(descent, _font_height(key, size) - math.ceil(size) - 1.0 + extra)
    return ascent + descent


def estimated_points(book: Book) -> list[float]:
    """Each row's height in points as planned: a stated height, else the row model's (the Mac's
    for rules rows, a fifth more, since Windows' accounting rows are not modeled)."""
    from xlformat import Font, row_metrics

    normal = Font(book.normal.name, book.normal.size, book.normal.bold, book.normal.italic)
    out: list[float] = []
    for case in book.cases:
        if isinstance(case, VerticalCase):
            if case.height is not None:
                out.append(case.height)
                continue
            f = case.font
            font = Font(f.name, f.size, f.bold, f.italic)
            wrapped = [(font, case.lines)] if case.lines > 1 else []
            cells = [] if wrapped else [font]
            out.append(
                row_metrics(normal, cell_fonts=cells, wrapped=wrapped, platform="windows").height
            )
        elif isinstance(case, InsetRow):
            # Excel for Windows draws Helv as MS Sans Serif
            face = "MS Sans Serif" if case.face == "Helv" else case.face
            fonts = (
                [
                    Font(face, max(6, math.ceil(case.size)), underline=u)
                    for u in ("single", "single_accounting")
                ]
                if case.face
                else []
            )
            out.append(1.2 * _planned_mac_height(normal, fonts))
        elif isinstance(case, TableRow):
            # the row model holds accounting rows at whole sizes from 6 only: a row is planned
            # at the next whole size, and at 6 below it, a row no shorter
            fonts = [
                Font(
                    case.face,
                    max(6, math.ceil(case.size)),
                    underline=None if r == "strike" else font_underline(r),
                )
                for r in case.rules
            ]
            out.append(1.2 * _planned_mac_height(normal, fonts))
        else:
            underline = None if case.rule in ("none", "strike") else case.rule
            font = Font(case.face, case.size, underline=font_underline(underline))
            out.append(1.2 * _planned_mac_height(normal, [font]))
    return out


def plan_views(heights_px: list[float], budget: float = VIEW_BUDGET_PX) -> list[int]:
    """First rows of views showing every row whole in at least one: each view holds the rows
    that fit ``budget`` pixels, and the next begins at its last row."""
    tops: list[int] = []
    top, n = 1, len(heights_px)
    while True:
        tops.append(top)
        used, last = 0.0, top
        for row in range(top, n + 1):
            if row > top and used + heights_px[row - 1] > budget:
                break
            used += heights_px[row - 1]
            last = row
        if last >= n:
            return tops
        top = max(last, top + 1)


def views(book: Book, zoom: int) -> list[int]:
    scale = DPI / 72 * zoom / 100
    return plan_views([h * scale for h in estimated_points(book)])


# --- the job ------------------------------------------------------------------------------------


def _steps(book: Book) -> list[dict[str, Any]]:
    n = len(book.cases)
    steps: list[dict[str, Any]] = [
        {"op": "open"},
        {"op": "read", "id": "heights", "range": f"{book.sheet}!B1:B{n}", "props": ["row_height"]},
    ]
    if book.kind == "table":  # where each rule's column lies
        steps.append({"op": "read", "id": "columns", "range": f"{book.sheet}!A1:F1",
                      "props": ["left", "width"]})  # fmt: skip
    for zoom in book.zooms:
        for top in views(book, zoom):
            steps.append({
                "op": "view", "id": f"view_z{zoom}_r{top}", "sheet": book.sheet, "zoom": zoom,
                "select": FAR_CELL, "scroll_row": top, "scroll_column": 1,
            })  # fmt: skip
            steps.append({
                "op": "capture_window", "id": f"shot_z{zoom}_r{top}",
                "name": f"{book.stem}_z{zoom}_r{top:03d}.png",
            })  # fmt: skip
    steps.append({"op": "close", "save": False})
    return steps


def workbooks(group: str, files: Path) -> list[dict[str, Any]]:
    """Each workbook of the group built into ``files`` (fixed zip times) with its steps."""
    from capture.job import _fixed_copy

    out = []
    for book in books(group):
        name = f"{book.stem}.xlsx"
        with tempfile.TemporaryDirectory() as tmp:
            raw = Path(tmp) / name
            if book.kind == "vertical":
                build_vertical(book.normal, list(book.cases), raw)  # type: ignore[arg-type]
            elif book.kind == "insets":
                build_insets(InsetBook(book.stem, book.normal, book.cases), raw)  # type: ignore[arg-type]
            elif book.kind == "table":
                sizes = [c.size for c in book.cases if isinstance(c, TableRow) and c.rules]
                build_table(list(book.cases), column_chars(sizes), raw)  # type: ignore[arg-type]
            else:
                build_rules("rules_double", list(book.cases), raw)  # type: ignore[arg-type]
            _fixed_copy(raw, files / name)
        out.append({"file": name, "steps": _steps(book)})
    return out


def manifest(group: str, job_id: str, books_: list[dict[str, Any]], note: str) -> dict[str, Any]:
    from capture.job import manifest_for

    doc = manifest_for(group, job_id, books_, note)
    doc["purpose"] = doc["purpose"].replace(
        "displayed text, widths and autofit per suite", _PURPOSE[group]
    )
    doc["audit"] = group == "screen_pilot"
    return doc


# --- reading the result -------------------------------------------------------------------------


def _half_up(scale: float) -> Callable[[float], int]:
    """A row's height in whole device pixels at ``scale``, as Excel draws it: half up (the
    pilot: every band of every view begins where the rows above, so rounded, end)."""
    return lambda points: math.floor(points * scale + 0.5 + 1e-9)


def _first_row(visible_range: str) -> int:
    match = re.match(r"\$?[A-Z]+\$?(\d+)", visible_range)
    if match is None:
        msg = f"visible range {visible_range!r}"
        raise ValueError(msg)
    return int(match[1])


def measured_rows(book: Book, steps: dict[str, Any], artifacts: Path) -> list[str]:
    """The layout lines of one workbook from its step results (by id) and its pictures."""
    heights = [float(row[0]) for row in steps["heights"]["row_height"]]
    if len(heights) != len(book.cases):
        msg = f"{book.stem}: {len(heights)} heights for {len(book.cases)} cases"
        raise ValueError(msg)
    lines: list[str] = []
    for zoom in book.zooms:
        pictures: list[tuple[int, Path]] = []
        scale = 0.0
        for top in views(book, zoom):
            seen = steps[f"view_z{zoom}_r{top}"]
            shot = steps[f"shot_z{zoom}_r{top}"]
            if float(seen["zoom"]) != zoom:
                msg = f"{book.stem}: zoom {seen['zoom']} where {zoom} was asked"
                raise ValueError(msg)
            scale = float(shot["dpi"]) / 72 * zoom / 100
            pictures.append((_first_row(seen["visible_range"]), artifacts / shot["artifact"]))
        # Excel draws each row's height rounded half up to whole pixels, the rows stacked; every
        # view's first row is cut by the headings' border, so row 1 is never measured
        frame = {"row_px": _half_up(scale), "unmeasured_ok": frozenset({1})}
        if book.kind == "vertical":
            for m in measure_vertical(
                pictures,
                heights,
                f"{book.stem} zoom {zoom}",
                scale,
                list(book.cases),  # type: ignore[arg-type]
                **frame,  # type: ignore[arg-type]
            ):
                if m.case.tag.startswith("filler"):
                    continue
                band_px = m.band[1] - m.band[0] + 1
                h = " ".join(f"{a}-{b}" for a, b in m.h_lines)
                g = " ".join(str(b) for b in m.g_bottoms)
                stated = "" if m.case.height is None else f"{m.case.height:g}"
                lines.append(
                    f"{book.normal.label}\t{m.case.tag}\t{stated}\t{m.height:g}\t{band_px}"
                    f"\t{m.shift}\t{h}\t{g}"
                )
        elif book.kind == "insets":
            lines += measure_insets(
                pictures, heights, zoom, list(book.cases), book.normal,  # type: ignore[arg-type]
                match_scale=scale, pixels_per_point=scale, **frame,
            )  # fmt: skip
        elif book.kind == "table":
            columns = steps["columns"]
            if math.floor(float(columns["width"][0][0]) * scale + 0.5) < MIN_MARKER_PX:
                # column A too narrow for its marker to be found: every cell unmeasured
                lines += unmeasured_table(zoom, heights, scale, list(book.cases))  # type: ignore[arg-type]
                continue
            lines += measure_table(
                pictures, heights, zoom, scale, list(book.cases),  # type: ignore[arg-type]
                [float(v) for v in columns["left"][0]], [float(v) for v in columns["width"][0]],
                **frame,
            )  # fmt: skip
        else:
            rows = measure_rules(
                pictures, heights, zoom, "rules_double", match_scale=scale,
                pixels_per_point=scale, case_list=list(book.cases), **frame,  # type: ignore[arg-type]
            )  # fmt: skip
            lines += [line for line in rows if "\tfiller " not in line]
    return lines


COLUMNS = {
    "vertical": (
        "normal_font\ttag\tstated_height\trow_height\tband_px\tshift_px\th_cap_base_px\tg_bottom_px"
    ),
    "rules": "zoom\ttag\trow_height\tpixels_per_point\tbaseline_px\tmeasured",
    "table": "zoom\ttag\trow_height\tpixels_per_point\tbaseline_px\trow_baseline_px\tmeasured",
    "insets": INSET_COLUMNS,
}
METHOD = {
    "insets": INSET_METHOD,
    "vertical": (
        "window capture at zoom 100; device pixels from each row's top, computed from the view's "
        "first marker band (column A); H: cap top-baseline per line; g: descender bottom per line"
    ),
    "rules": (
        "window captures; device pixels from the row's top: the H stems' last ink row, each "
        "rule's first and last row"
    ),
    "table": (
        "window captures; a cell a rule, the rules side by side in a row; device pixels from the "
        "row's top: the cell's H stems' last ink row, the row's (its single underline's cell, "
        "else its strikethrough's), each line's first and last row"
    ),
}


def read(group: str, job: Path, result: Path, outcome: dict[str, Any], out_dir: Path) -> list[Path]:
    """The layout files of a screen group's result (checked by ``capture.job.read``)."""
    from capture.job import _results

    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    header = outcome["header"]
    lines: dict[str, list[str]] = {}
    for book in books(group):
        steps = _results(by_file[f"{book.stem}.xlsx"])
        lines.setdefault(book.kind, []).extend(measured_rows(book, steps, result / "artifacts"))
    written = []
    for kind, rows in lines.items():
        name = f"{group}.layout.tsv" if len(lines) == 1 else f"{group}_{kind}.layout.tsv"
        path = out_dir / name
        with path.open("w", encoding="utf-8", newline="\n") as f:
            f.write(f"# suite: {name.removesuffix('.layout.tsv')} (capture/screen_windows.py)\n")
            f.write("# platform: windows\n")
            f.write(f"# excel_build: {header['environment']['excel']['build']}\n")
            f.write(f"# job: {group}.job.json\n# job_id: {header['job_id']}\n")
            f.write(f"# job_header: {json.dumps(header, sort_keys=True, ensure_ascii=False)}\n")
            f.write(f"# method: {METHOD[kind]}\n")
            f.write(COLUMNS[kind] + "\n")
            f.write("\n".join(rows) + "\n")
        written.append(path)
    return written


if __name__ == "__main__":
    sys.exit(__doc__)
