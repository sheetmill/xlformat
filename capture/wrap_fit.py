"""Wrapped cells at set widths, and the column Excel's AutoFit gives each: both platforms.

    uv run python -m capture.wrap_fit run          # drives Excel for Mac
    uv run python -m capture.wrap_fit lines        # drives Excel for Mac: the second design
    uv run python -m capture.job write wrap_lines JOB_ID OUT_DIR     # its Windows job
    uv run python -m capture.wrap_fit held         # drives Excel for Mac: italic cases held out
    uv run python -m capture.wrap_fit capped       # drives Excel for Mac: rows past 409.5 points
    uv run python -m capture.job write wrap_held JOB_ID OUT_DIR      # and their Windows jobs
    uv run python -m capture.job write wrap_capped JOB_ID OUT_DIR
    uv run python -m capture.wrap_fit breaks       # drives Excel for Mac: tabs and line breaks
    uv run python -m capture.job write wrap_breaks JOB_ID OUT_DIR    # and its Windows job
    uv run python -m capture.job write wrap_fit JOB_ID OUT_DIR       # the Windows job
    uv run python -m capture.job read wrap_fit JOB_DIR RESULT_DIR

One workbook per Normal font of :data:`NORMALS`, a sheet ``fit`` holding case k (from 0) in row
k + 1 and column k + 2 alone, wrapped, so that each row's height and each column's AutoFit see
that cell only. Each column is set to the case's width in Column Width dialog units, each row's
height read (the lines Excel wraps the text into at that width), the columns autofitted, each
column's width read in units and points, and each row's height read again. On the Mac
``capture/wrap_fit.applescript`` does it, on Windows the job's ``set_size``, ``read``,
``autofit`` and ``read``.

The cases (:func:`cases`): texts of single and repeated spaces, trailing spaces, explicit line
breaks and an empty line, a word wider than the column, digits, a long text whose lines pass
the autofit bonus, in the Normal font and three cell fonts, at widths from narrow to wide.
Writes ``tests/captures/wrap_fit.layout.tsv`` (Mac) and
``tests/captures/windows/wrap_fit.layout.tsv``.

Excel does not refit a row when a column's width changes, so the rows of that design hold the
height fitted on opening. ``lines`` (:func:`line_cases`) writes the cells unwrapped, sets the
widths, then turns wrap on, which refits each row at its column's width: the lines at that width.
Its cases probe the narrowest column AutoFit wraps at (widths a pixel apart around the default
column), words wider than the column, repeated spaces and italic and larger cell fonts. Writes
``tests/captures/wrap_lines.layout.tsv`` and ``windows/wrap_lines.layout.tsv``.

``held`` (:func:`held_cases`) and ``capped`` (:func:`capped_cases`) are the same design over
italic cell fonts at many sizes, held out from the ``lines`` checks the italic break rule was
found on (CAPTURING.md section 2 item 110), and over long texts whose rows would pass Excel's
409.5-point maximum, writing ``wrap_held.layout.tsv`` and ``wrap_capped.layout.tsv`` (and their
``windows/`` twins). ``breaks`` (:func:`break_cases`) is the same design over tabs, carriage
returns and line breaks in four cell fonts, writing ``wrap_breaks.layout.tsv``. ``buttons``
(:func:`button_cases`) puts the cells in one row, an AutoFilter's headers, and ``numbers``
(:func:`number_cases`) holds numbers and dates under four formats, with wrap on:
``wrap_buttons.layout.tsv`` and ``wrap_numbers.layout.tsv``. ``bare_buttons``
(:func:`bare_button_cases`) is an AutoFilter's headers without wrap, numbers among them:
``wrap_bare_buttons.layout.tsv``. ``small`` (:func:`small_cases`) is the ``lines`` design over cell
fonts under 8 points: ``wrap_small.layout.tsv``. ``large`` (:func:`large_cases`), on Windows alone,
is that design over every measured family from 26 to 72 points, in workbooks of :data:`PART` cases,
most columns as wide as a line of the text or a pixel narrower: ``windows/wrap_large.layout.tsv``.
"""

from __future__ import annotations

import json
import math
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from capture.cases import CellFont
from capture.cli import checked

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = Path(__file__).with_name("wrap_fit.applescript")
MAC_OUT = ROOT / "tests" / "captures" / "wrap_fit.layout.tsv"
WINDOWS_OUT = ROOT / "tests" / "captures" / "windows" / "wrap_fit.layout.tsv"
DESIGNS = (
    "fit",
    "lines",
    "held",
    "capped",
    "breaks",
    "buttons",
    "numbers",
    "bare_buttons",
    "small",
)
LARGE = "large"  # Windows alone
# the designs whose cells the run wraps once the widths are set
WRAPPED = (*(d for d in DESIGNS if d not in ("fit", "bare_buttons")), LARGE)
SHEET = "fit"
NORMALS = (CellFont("Calibri", 11), CellFont("Aptos Narrow", 12))
COLUMNS = "normal_font\tcase\tfont\twidth\trow_height\tfit_width\tfit_points\tfit_row_height\ttext"
TEXTS = (
    "the quick brown fox jumps over the lazy dog",
    "alpha beta gamma delta epsilon zeta eta theta iota",
    "words  with  two  spaces  between",
    "one   three    four     five spaces",
    "trailing spaces here   ",
    "first line\nsecond line here\n\nfourth",
    "supercalifragilisticexpialidocious",
    "short supercalifragilisticexpialidocious end",
    "1234567890 1234567890 12345",
)
LONG = "the quick brown fox jumps over the lazy dog and keeps on running far away from here"
WIDTHS = (5.0, 8.0, 10.0, 12.0, 15.0, 20.0)
DENSE = tuple(k / 2 for k in range(12, 29))  # 6 to 14 in halves
CELL_FONTS = (
    CellFont("Calibri", 14),
    CellFont("Calibri", 11, italic=True),
    CellFont("Arial", 10),
)


@dataclass(frozen=True, slots=True)
class Case:
    text: str
    width: float
    font: CellFont | None = None  # None: the Normal font
    number: float | None = None  # a number, with its format in ``text``

    @property
    def label(self) -> str:
        return "Normal" if self.font is None else self.font.label


def cases() -> list[Case]:
    found = [Case(text, w) for text in TEXTS for w in WIDTHS]
    found += [Case(text, w) for text in TEXTS[:2] for w in DENSE]
    found += [Case(LONG, w) for w in (25.0, 30.0, 40.0, 50.0, 60.0)]
    found += [Case(text, w, font) for font in CELL_FONTS for text in TEXTS[:2] for w in (8, 12, 20)]
    found += [Case(TEXTS[5], 10.0, font) for font in CELL_FONTS]
    return found


WORDS = ("supercalifragilisticexpialidocious", "12345678901234567890123456789")
NEAR = tuple(round(7.0 + k / 6, 4) for k in range(13))  # 7 to 9, about a pixel apart


def line_cases() -> list[Case]:
    found = [Case(text, w) for text in (TEXTS[0], TEXTS[1], TEXTS[3]) for w in NEAR]
    found += [Case(text, w) for text in WORDS for w in (2.0, 3.0, 4.0, 5.0, 6.0, 8.0, 10.0, 12.0)]
    found += [Case(text, w) for text in TEXTS[2:6] for w in (6.0, 10.0, 15.0)]
    found += [
        Case(text, w, font)
        for font in (CellFont("Calibri", 11, italic=True), CellFont("Calibri", 14, italic=True),
                     CellFont("Calibri", 14))
        for text in (TEXTS[0], LONG)
        for w in (8.0, 10.0, 12.0, 15.0, 20.0)
    ]  # fmt: skip
    return found


HELD_FONTS = (
    *(CellFont("Calibri", size, italic=True) for size in (9, 12, 16, 20)),
    CellFont("Calibri", 11, bold=True, italic=True),
    CellFont("Aptos Narrow", 11, italic=True),
    CellFont("Aptos Narrow", 14, italic=True),
    CellFont("Arial", 11, italic=True),
    CellFont("Times New Roman", 12, italic=True),
    CellFont("Georgia", 11, italic=True),
)
HELD_TEXTS = (
    "pack my box with five dozen liquor jugs",
    "sphinx of black quartz judge my vow while waltzing zebras quickly hop over fences",
    "Italic wrapping in Excel: where does each line end?",
)
HELD_WIDTHS = (6.0, 7.0, 9.0, 11.0, 13.0, 16.0, 18.0, 25.0)
CAPPED_FONTS = (
    CellFont("Calibri", 11),
    CellFont("Calibri", 16),
    CellFont("Calibri", 20),
    CellFont("Calibri", 18, italic=True),
    CellFont("Arial", 14, bold=True),
    CellFont("Times New Roman", 16, italic=True),
    CellFont("Aptos Narrow", 24),
)
_BASE = (
    "the committee met on tuesday to review the budget and agreed that every department would "
    "report its spending by the end of the month so that the plan could be revised before the "
    "next meeting"
)
CAPPED_TEXTS = (_BASE, f"{_BASE} {_BASE}", f"{_BASE} {_BASE} {_BASE}")
CAPPED_WIDTHS = (4.0, 6.0, 8.0, 10.0, 14.0, 20.0, 30.0)


def held_cases() -> list[Case]:
    return [Case(t, w, f) for f in HELD_FONTS for t in HELD_TEXTS for w in HELD_WIDTHS]


def capped_cases() -> list[Case]:
    return [Case(t, w, f) for f in CAPPED_FONTS for t in CAPPED_TEXTS for w in CAPPED_WIDTHS]


BREAK_FONTS = (None, CellFont("Arial", 10), CellFont("Verdana", 10), CellFont("Consolas", 11))
BREAK_TEXTS = (
    "tab\tbetween\ttwo words",
    "one\t\ttwo tabs and a longer end",
    "\tleading tab",
    "ending tab\t",
    "carriage\rreturn in a text",
    "both\r\nbreaks of a file\r\nof windows",
    "short\nthe widest line of three\nmid one",
    "a tab\tbefore\na break\tand after",
)
BREAK_WIDTHS = (6.0, 9.0, 12.0, 16.0, 22.0, 40.0)


def break_cases() -> list[Case]:
    return [Case(t, w, f) for f in BREAK_FONTS for t in BREAK_TEXTS for w in BREAK_WIDTHS]


BUTTON_TEXTS = ("Row Labels", "Order date of the first item", "short\nthe widest line", "Total")
BUTTON_WIDTHS = (5.0, 7.0, 9.0, 10.0, 11.0, 12.0, 14.0, 18.0, 30.0)
BUTTON_FONTS = (None, CellFont("Arial", 14))
NUMBERS = (33.33333333, 1234567.891, 123456789012.0, 1.5e-20, 12.0)
NUMBER_FORMATS = ("General", "#,##0.00", '0.0" kg net weight"', "dddd, mmmm d, yyyy")


def button_cases() -> list[Case]:
    found = [Case(t, w, f) for f in BUTTON_FONTS for t in BUTTON_TEXTS for w in BUTTON_WIDTHS]
    return found + [Case("General", w, number=x) for x in NUMBERS for w in (4.0, 9.0, 20.0)]


def bare_button_cases() -> list[Case]:
    found = [Case(t, 12.0, f) for f in BUTTON_FONTS for t in BUTTON_TEXTS if "\n" not in t]
    numbers = (*NUMBERS, 45000.0)
    return found + [
        Case(code, w, font, x)
        for font in BUTTON_FONTS
        for code in NUMBER_FORMATS
        for x in (numbers if code != NUMBER_FORMATS[-1] else (45000.0,))
        for w in (4.0, 30.0)
    ]


def number_cases() -> list[Case]:
    return [
        Case(code, w, number=x)
        for code in NUMBER_FORMATS
        for x in (NUMBERS if code != NUMBER_FORMATS[-1] else (44927.0, 45000.0))
        for w in (4.0, 8.0, 12.0, 20.0, 40.0)
    ]


SMALL_FONTS = (
    *(CellFont("Calibri", s) for s in (5, 6, 7, 7.5)),
    CellFont("Arial", 6.5),
    CellFont("Verdana", 7.5),
    CellFont("Calibri", 7, True),
    CellFont("Arial", 6, False, True),
    CellFont("Times New Roman", 7.5, True, True),
)


def small_cases() -> list[Case]:
    """Fonts under 8 points, which Excel for Windows measures alike in every family."""
    texts = (
        *TEXTS[:2],
        TEXTS[5],
        "Soci\u00e9t\u00e9 G\u00e9n\u00e9rale de surveillance des march\u00e9s",
    )
    return [Case(t, w, f) for f in SMALL_FONTS for t in texts for w in (4.0, 6.0, 9.0, 13.0, 20.0)]


LARGE_SIZES = (26, 28, 36, 48, 72)  # Excel's font size list past 24 points
LARGE_FIRST_SIZES = (26, 28, 30, 36, 40, 48, 60, 72)  # the first four families': item 132's
LARGE_TEXTS = (
    "Quarterly sales report 2026",
    "Soci\u00e9t\u00e9 G\u00e9n\u00e9rale \u2013 r\u00e9sum\u00e9 of March",
    "Don\u2019t ship \u201cGr\u00f6\u00dfe\u201d yet\u2026 ask \u00c5sa",
)
LARGE_WORD = "Gesch\u00e4ftsf\u00fchrungsr\u00e4ume"
PART = 300  # cases a workbook


# each italic's overhang past ppem 32 as this design was captured, floor(a * ppem + b) (item 136;
# the package's own lines are fitted again with every new size)
LARGE_LEAN = {
    ("Aptos Narrow", "italic"): (0.202, 0.107),
    ("Aptos Narrow", "bold italic"): (0.202, 0.107),
    ("Calibri", "italic"): (0.1905, 0.1155),
    ("Calibri", "bold italic"): (0.1905, 0.1155),
    ("Arial", "italic"): (0.179, 0.2155),
    ("Arial", "bold italic"): (0.1815, 0.144),
    ("Times New Roman", "italic"): (0.1755, 0.2268),
    ("Times New Roman", "bold italic"): (0.1785, 0.216),
    ("Aptos", "italic"): (0.204, 0.014),
    ("Aptos", "bold italic"): (0.204, 0.014),
    ("Arial Black", "italic"): (0.222, 0.06),
    ("Arial Black", "bold italic"): (0.222, 0.06),
    ("Arial Narrow", "italic"): (0.1765, 0.4402),
    ("Arial Narrow", "bold italic"): (0.1765, 0.4402),
    ("Book Antiqua", "italic"): (0.1595, 0.8315),
    ("Book Antiqua", "bold italic"): (0.2, -0.2),
    ("Bookman Old Style", "italic"): (0.1875, -0.0312),
    ("Bookman Old Style", "bold italic"): (0.1865, 0.0737),
    ("Calibri Light", "italic"): (0.1975, -0.0425),
    ("Calibri Light", "bold italic"): (0.1975, -0.0425),
    ("Cambria", "italic"): (0.1875, 0.1562),
    ("Cambria", "bold italic"): (0.1875, 0.1562),
    ("Candara", "italic"): (0.1975, -0.0425),
    ("Candara", "bold italic"): (0.1975, -0.0425),
    ("Century Gothic", "italic"): (0.214, -0.171),
    ("Century Gothic", "bold italic"): (0.2075, 0.0387),
    ("Comic Sans MS", "italic"): (0.222, 0.172),
    ("Comic Sans MS", "bold italic"): (0.222, 0.172),
    ("Consolas", "italic"): (0.1815, 0.144),
    ("Consolas", "bold italic"): (0.1815, 0.144),
    ("Courier New", "italic"): (0.17, 0.185),
    ("Courier New", "bold italic"): (0.17, 0.185),
    ("Garamond", "italic"): (0.1765, 0.0278),
    ("Garamond", "bold italic"): (0.1765, 0.0278),
    ("Georgia", "italic"): (0.1815, 0.329),
    ("Georgia", "bold italic"): (0.1815, 0.3272),
    ("Haettenschweiler", "italic"): (0.1815, 0.3272),
    ("Haettenschweiler", "bold italic"): (0.1815, 0.3272),
    ("Impact", "italic"): (0.208, -0.012),
    ("Impact", "bold italic"): (0.208, -0.012),
    ("Lucida Console", "italic"): (0.158, 0.076),
    ("Lucida Console", "bold italic"): (0.158, 0.076),
    ("Rockwell", "italic"): (0.175, 0.2375),
    ("Rockwell", "bold italic"): (0.1905, -0.0243),
    ("Tahoma", "italic"): (0.2, 0.1),
    ("Tahoma", "bold italic"): (0.2, 0.1),
    ("Trebuchet MS", "italic"): (0.195, 0.21),
    ("Trebuchet MS", "bold italic"): (0.195, 0.21),
    ("Verdana", "italic"): (0.2, 0.1),
    ("Verdana", "bold italic"): (0.204, 0.014),
}  # fmt: skip


def rule_pixels(text: str, font: CellFont, normal_digit: int) -> int:
    """The pixels a line of ``text`` needs on Windows by the rules of items 88, 110, 132 and 136.

    The design's own arithmetic, so that its widths stay what was captured whatever the package
    comes to answer: the face's units at the ppem (a face the Mac lacks: the package's advances),
    the padding of its widest digit, one overhang and the long-text bonus.
    """
    from xlformat import _measure

    name, ppem = font.name, math.floor(font.size * 4 / 3 + 0.5)
    style = " ".join(s for s, on in (("bold", font.bold), ("italic", font.italic)) if on)
    style = style or "regular"
    if name in _measure._faces_mac.FACES:
        bolder = "bold" in style and name in _measure._WINDOWS_EMBOLDENED
        table = _measure._WINDOWS_LARGE_STYLE.get((name, style), style)
        em, units = _measure._mac_face(name, table)
        advances = {
            c: (math.floor(u * ppem * 64 / em + 0.5) + 32) // 64 + bolder for c, u in units.items()
        }
    else:
        advances = {c: int(a) for c, a in _measure._rule_advances(name, style, ppem).items()}
    slope, start = LARGE_LEAN.get((name, style), (0.0, 0.0))
    lean = math.floor(slope * ppem + start)
    total = sum(advances[c] for c in text)
    digit = max(advances[d] for d in "0123456789")
    bonus = max(0, (total + lean) // (4 * normal_digit) - 2)
    return total + 2 * -(-digit // 4) + 3 + lean + bonus


def large_fonts(normal: CellFont) -> list[CellFont]:
    """Every measured family and style; under the second Normal font the first four families."""
    from xlformat import _faces_windows

    first = ("Aptos Narrow", "Calibri", "Arial", "Times New Roman")
    return [
        CellFont(family, size, "bold" in style, "italic" in style)
        for family, styles in _faces_windows.FACES.items()
        if family in first or normal == NORMALS[0]
        for style in styles
        for size in (LARGE_FIRST_SIZES if family in first else LARGE_SIZES)
    ]


def large_cases(normal: CellFont) -> list[Case]:
    """Fonts past 24 points on Windows, most lines within a pixel of the column's width.

    Each text at a column as wide as its first words, one a pixel narrower and one of three fifths
    of the whole; a word at a column as wide as its first ten characters and a pixel narrower.
    """
    from xlformat import column_metrics_from_points, digit_width

    base = (normal.name, normal.size)
    digit = round(digit_width(base, platform="windows") * 4 / 3)
    found = []
    for font in large_fonts(normal):
        pixels: list[tuple[str, int]] = []
        for text in LARGE_TEXTS:
            whole = rule_pixels(text, font, digit)
            ends = [k for k, c in enumerate(text) if c == " "]
            starts = [rule_pixels(text[:k], font, digit) for k in ends]
            first = next(w for w in starts if w >= 0.4 * whole)
            pixels += [(text, first), (text, first - 1), (text, round(0.6 * whole))]
        first = rule_pixels(LARGE_WORD[:10], font, digit)
        pixels += [(LARGE_WORD, first), (LARGE_WORD, first - 1)]
        for text, px in pixels:
            width = column_metrics_from_points(px * 0.75, base, platform="windows").width
            found.append(Case(text, width, font))
    return found


def workbooks(design: str) -> list[tuple[CellFont, int, list[Case]]]:
    """A design's workbooks: the Normal font, the first case's number and the cases of each."""
    if design != LARGE:
        return [(normal, 0, design_cases(design)) for normal in NORMALS]
    return [
        (normal, k, found[k : k + PART])
        for normal in NORMALS
        for found in [large_cases(normal)]
        for k in range(0, len(found), PART)
    ]


def design_cases(design: str) -> list[Case]:
    """The cases of a design of :data:`DESIGNS`."""
    found = {
        "fit": cases,
        "lines": line_cases,
        "held": held_cases,
        "capped": capped_cases,
        "breaks": break_cases,
        "buttons": button_cases,
        "numbers": number_cases,
        "bare_buttons": bare_button_cases,
        "small": small_cases,
    }
    return found[design]()


def out_path(design: str, windows: bool) -> Path:
    folder = ROOT / "tests" / "captures" / ("windows" if windows else "")
    return folder / f"wrap_{design}.layout.tsv"


def letter(k: int) -> str:
    """The column letter of case ``k`` (0 is column B)."""
    n = k + 2
    out = ""
    while n:
        n, r = divmod(n - 1, 26)
        out = chr(65 + r) + out
    return out


def file_name(normal: CellFont, design: str = "fit", first: int = 0) -> str:
    part = f"_{first // PART + 1}" if design == LARGE else ""
    return f"wrap_{design}_{normal.label.replace(' ', '_').lower()}{part}.xlsx"


def build(
    normal: CellFont,
    directory: Path | None = None,
    *,
    design: str = "fit",
    found: list[Case] | None = None,
    first: int = 0,
) -> Path:
    """Write the workbook for one Normal font (into Excel's container by default); its path.

    ``found`` holds its cases, from number ``first``, where they are not all of the design's.
    """
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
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
    found = design_cases(design) if found is None else found
    for k, case in enumerate(found):
        # XML reads a stored carriage return as a line feed; the file format's escape keeps it
        stored = case.text.replace("\r", "_x000D_")
        row = 1 if design.endswith("buttons") else k + 1  # an AutoFilter's headers are one row
        if case.number is None:
            cell = ws.cell(row=row, column=k + 2, value=stored)
            cell.data_type = "s"
        else:
            cell = ws.cell(row=row, column=k + 2, value=case.number)
            cell.number_format = case.text
        if design == "fit":
            cell.alignment = Alignment(wrap_text=True)
        if case.font is not None:
            f = case.font
            cell.font = Font(name=f.name, sz=f.size, b=f.bold, i=f.italic, family=2)
    if design.endswith("buttons"):  # from column A, which holds no case
        ws.auto_filter.ref = f"A1:{letter(len(found) - 1)}3"
    if directory is None:  # capture.build needs openpyxl, which the tests do without
        from capture.build import WORKBOOK_DIR

        directory = WORKBOOK_DIR / "wrap_fit"
    directory.mkdir(parents=True, exist_ok=True)
    path = (directory / file_name(normal, design, first)).resolve()
    wb.save(path)
    return path


def job_steps(design: str = "fit", found: list[Case] | None = None) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job."""
    found = design_cases(design) if found is None else found
    lines = design in WRAPPED
    n, last = len(found), letter(len(found) - 1)
    steps: list[dict[str, Any]] = [{"op": "open"}]
    for k, case in enumerate(found):
        col = letter(k)
        steps.append({"op": "set_size", "columns": f"{SHEET}!{col}:{col}", "width": case.width})
    if lines:
        steps.append({"op": "format", "range": f"{SHEET}!B1:{last}{n}", "align": {"wrap": True}})
    steps += [
        {"op": "read", "id": "rows", "range": f"{SHEET}!A1:A{n}", "props": ["row_height"]},
        {"op": "autofit", "id": "autofit", "columns": f"{SHEET}!B:{last}"},
        {"op": "read", "id": "fit", "range": f"{SHEET}!B1:{last}1",
         "props": ["column_width", "width"]},
        {"op": "read", "id": "rows_after", "range": f"{SHEET}!A1:A{n}", "props": ["row_height"]},
        {"op": "close", "save": False},
    ]  # fmt: skip
    return steps


def _lines(
    normal: CellFont,
    heights: list[str],
    widths: list[str],
    points: list[str],
    after: list[str],
    found: list[Case],
    first: int = 0,
) -> list[str]:
    out = []
    for k, case in enumerate(found):
        shown = case.text if case.number is None else f"{case.number!r} {case.text}"
        text = shown.replace("\\", "\\\\").replace("\n", "\\n")
        text = text.replace("\t", "\\t").replace("\r", "\\r")
        out.append(
            f"{normal.label}\t{first + k}\t{case.label}\t{case.width!r}\t{heights[k]}\t{widths[k]}"
            f"\t{points[k]}\t{after[k]}\t{text}"
        )
    return out


def write_layout(path: Path, header: dict[str, str], lines: list[str]) -> Path:
    head = [f"# {k}: {v}" for k, v in header.items()]
    path.write_text("\n".join([*head, COLUMNS, *lines]) + "\n", encoding="utf-8")
    return path


def run(design: str = "fit") -> Path:
    """Drive Excel for Mac over every Normal font; the layout file."""
    from capture.edition import edition_line, excel_build
    from capture.excel_watch import osascript_or_exit

    wrap = design in WRAPPED
    found = design_cases(design)
    lines: list[str] = []
    widths = ",".join(repr(c.width) for c in found)
    for normal in NORMALS:
        path = build(normal, design=design)
        columns = f"B:{letter(len(found) - 1)}"
        cells = f"B1:{letter(len(found) - 1)}{len(found)}" if wrap else "-"
        proc = osascript_or_exit(
            str(SCRIPT), str(path), path.name, widths, columns, cells, seconds=900.0
        )
        if proc.returncode != 0:
            sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
        groups = [g.split("\x1f") for g in proc.stdout.strip().split("\x1e")]
        lines += _lines(normal, *groups, found=found)
        print(f"{normal.label}: {len(groups[0])} cases", flush=True)
    header = {
        "suite": f"wrap_{design} (capture/wrap_fit.py {'run' if design == 'fit' else design})",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        "method": "column width set per column; "
        + ("wrap text set on the cells; " if wrap else "")
        + "row heights read; columns autofitted; column widths and row heights read",
    }
    return write_layout(out_path(design, windows=False), header, lines)


def read_job(outcome: dict[str, Any], design: str = "fit") -> Path:
    """The Windows layout file from a job's result (``capture/job.py read``)."""
    from capture.job import _results

    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    lines: list[str] = []
    for normal, first, found in workbooks(design):
        got = _results(by_file[file_name(normal, design, first)])
        heights = [f"{float(r[0]):g}" for r in got["rows"]["row_height"]]
        after = [f"{float(r[0]):g}" for r in got["rows_after"]["row_height"]]
        widths = [f"{float(v):g}" for v in got["fit"]["column_width"][0]]
        points = [f"{float(v):g}" for v in got["fit"]["width"][0]]
        lines += _lines(normal, heights, widths, points, after, found, first)
    wrap = design in WRAPPED
    name = f"wrap_{design}"
    header = {
        "suite": f"{name} (capture/wrap_fit.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": f"{name}.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "set_size per column; "
        + ("format wrap on the cells; " if wrap else "")
        + "row_height read; autofit; column_width, width and row_height read",
    }
    return write_layout(out_path(design, windows=True), header, lines)


def main(argv: list[str]) -> None:
    args = checked(
        argv,
        __doc__,
        ("run", *DESIGNS[1:]),
    )
    from capture.build import BUILD_DIR

    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    print(run("fit" if args[0] == "run" else args[0]))


if __name__ == "__main__":
    main(sys.argv[1:])
