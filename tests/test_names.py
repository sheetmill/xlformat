"""A font name Excel draws as another face has that face's figures in every function.

The rows, lines and strikethroughs of Helv, Arial MT and MS Sans Serif (CAPTURING.md section 2
item 141), and accounting underlines in bold and italic on the Mac (item 143).
"""

from __future__ import annotations

import math
import re
from collections.abc import Callable
from pathlib import Path

import pytest

import xlformat
from capture import accounting_fit, rows_wide
from xlformat import Font, RowCell, row_metrics, rule_metrics
from xlformat._rows_windows import WINDOWS_ROWS

CAPTURES = Path(__file__).parent / "captures"
UNDERLINES = {
    "none": None,
    "singleAccounting": "single_accounting",
    "doubleAccounting": "double_accounting",
}


def _rows(name: str) -> list[list[str]]:
    lines = (CAPTURES / name).read_text(encoding="utf-8").splitlines()
    return [x.split("\t") for x in lines if x and not x.startswith("#")][1:]


def test_helv_rows_on_windows_are_ms_sans_serifs() -> None:
    table, problems = rows_wide.fit("rows_names")
    assert problems == []
    assert len(table) == 384  # every ppem from 1 to 96 in four styles
    for (family, style, size), hd in table.items():
        assert WINDOWS_ROWS["ms sans serif"][style][size] == hd
        font = Font(family, size, "bold" in style, "italic" in style)
        got = row_metrics(font, platform="windows")
        assert (got.font_height * 4 / 3, got.file_descent) == (hd[0], round(hd[1] / 20, 2))


def test_the_names_rows_on_the_mac() -> None:
    rows = _rows("font_height_names.layout.tsv")
    assert len(rows) == 3816
    misses = []
    for name, style, tag, height in rows:
        cells, wrapped = [], []
        for part in tag.split(" beside "):
            m = re.fullmatch(r"(.+) ([\d.]+) (\w+) (\d)", part)
            assert m is not None
            styled = m[1] == name
            font = Font(
                m[1],
                float(m[2]),
                styled and "bold" in style,
                styled and "italic" in style,
                UNDERLINES[m[3]],
            )
            if m[4] == "1":
                cells.append(font)
            else:
                wrapped.append((font, int(m[4])))
        got = row_metrics(("Calibri", 1), cell_fonts=cells, wrapped=wrapped, platform="mac")
        if got.height != float(height):
            misses.append((name, style, tag, height, got.height))
    assert misses == []


# the double underlines of 9 and 11 points join the stems, which moves the baseline read (as in
# rules_double); one strikethrough reads half a point thicker than at the sizes around it
LINES_UNREAD = {
    *((100, f"{face} 9 double") for face in ("Arial MT", "Arial", "Helv", "Helvetica")),
    *((100, f"{face} 9 double") for face in ("MS Sans Serif", "Times New Roman")),
    *((100, f"{face} 11 double") for face in ("Arial MT", "Arial")),
    *((100, f"{face} 11 double") for face in ("MS Sans Serif", "Times New Roman")),
    *((100, f"bold: {face} 9 double") for face in ("MS Sans Serif", "Helvetica")),
    *((200, f"{face} 36 doubleAccounting") for face in ("MS Sans Serif", "Times New Roman")),
    (100, "bold: MS Sans Serif 11 strike"),
}


def test_the_names_lines_on_the_mac() -> None:
    compared, misses = 0, set()
    for zoom, tag, _height, scale, base, measured in _rows("rules_names.layout.tsv"):
        m = re.fullmatch(r"(bold: )?(.+) (\d+) (\w+)", tag)
        assert m is not None
        if m[4] == "none" or not measured:
            continue
        lines = [tuple(map(int, x.split("-"))) for x in measured.split()]
        if lines[0][0] == 0 or (m[4].startswith("double") and len(lines) == 1):
            continue  # the next row's line above, or the second line past the row
        r = rule_metrics(Font(m[2], float(m[3]), bold=bool(m[1])), zoom=int(zoom), platform="mac")
        k = float(scale)
        tops = {
            "single": [(r.underline_top, r.underline_thickness)],
            "double": [
                (r.double_top, r.double_thickness),
                (r.double_top + r.double_gap, r.double_thickness),
            ],
            "singleAccounting": [(r.accounting_top, r.underline_thickness)],
            "doubleAccounting": [
                (r.accounting_top, r.double_thickness),
                (r.accounting_top + r.double_gap, r.double_thickness),
            ],
            "strike": [(-r.strikethrough_top, r.strikethrough_thickness)],
        }[m[4]]
        expected = [(int(base) + 1 + round(t * k), int(base) + round((t + w) * k)) for t, w in tops]
        compared += 1
        if lines != expected:
            misses.add((int(zoom), tag))
    assert misses == LINES_UNREAD
    assert compared == 389


def test_accounting_rows_in_bold_and_italic_on_the_mac() -> None:
    rows = _rows("accounting_styles.layout.tsv")
    assert len(rows) == 2412
    for tag, height in rows:
        m = re.fullmatch(r"(.+?) (\d+) (bold italic|bold|italic) (\w+)", tag)
        assert m is not None
        font = Font(m[1], float(m[2]), "bold" in m[3], "italic" in m[3], UNDERLINES[m[4]])
        got = row_metrics(("Calibri", 1), cell_fonts=[font], platform="mac").height
        assert got == float(height), tag
    assert accounting_fit.MODULE.read_text(encoding="utf-8") == accounting_fit.render()


CALLS: dict[str, Callable[[Font, str], object]] = {
    "text_width": lambda f, p: xlformat.text_width("Total 12", f, platform=p),
    "glyph_widths": lambda f, p: xlformat.glyph_widths("Total 12", f, platform=p),
    "autofit_width": lambda f, p: xlformat.autofit_width("Total\t12", f, platform=p),
    "digit_width": lambda f, p: xlformat.digit_width(f, platform=p),
    "overhang": lambda f, p: xlformat.overhang(f, platform=p),
    "column_metrics": lambda f, p: xlformat.column_metrics(9, f, platform=p),
    "row_metrics": lambda f, p: row_metrics(f, cell_fonts=[f], platform=p),
    "autofit_height": lambda f, p: xlformat.autofit_height(
        [RowCell("one\ttwo three", f, wrap=True, column_width=9)], platform=p
    ),
    "wrap_lines": lambda f, p: xlformat.wrap_lines("one\ttwo three", 9, f, platform=p),
    "vertical_metrics": lambda f, p: xlformat.vertical_metrics(f, normal_font=f, platform=p),
    "text_insets": lambda f, p: xlformat.text_insets(f, platform=p),
    "ink_metrics": lambda f, p: xlformat.ink_metrics(f, platform=p),
    "note_metrics": lambda f, p: xlformat.note_metrics(3, 3, normal_font=f, platform=p),
    "pivot_label_width": lambda f, p: xlformat.pivot_label_width("a", f, platform=p),
    "format_value": lambda f, p: xlformat.format_value(
        5, "* 0", column_width=9, font=f, platform=p
    ),
}
NAMED = [
    ("windows", "Helv", "MS Sans Serif", "regular"),
    ("windows", "courier", "Courier", "regular"),
    *(
        ("mac", name, face, style)
        for name, face in (("Helv", "Helvetica"), ("Arial MT", "Arial"), ("verdana", "Verdana"))
        for style in ("regular", "bold", "italic", "bold italic")
    ),
    ("mac", "MS Sans Serif", "Times New Roman", "regular"),
    ("mac", "MS Sans Serif", "Helvetica", "bold"),
]


@pytest.mark.parametrize("call", sorted(CALLS))
def test_every_function_knows_a_name_as_its_face(call: str) -> None:
    for platform, name, face, style in NAMED:
        results = []
        for family in (name, face):
            font = Font(family, 11, "bold" in style, "italic" in style)
            try:
                results.append(CALLS[call](font, platform))
            except LookupError as error:
                # what the face lacks, its name lacks, and the message names the face
                results.append((type(error) is LookupError, face in str(error)))
        assert results[0] == results[1], (platform, name, style)
        assert results[0] not in ((True, False), (False, True)), (platform, name, style)


def test_a_face_without_lines_says_which_face_it_is() -> None:
    with pytest.raises(LookupError, match="MS Sans Serif, which Excel draws for Helv"):
        rule_metrics("Helv", platform="windows")
    with pytest.raises(LookupError, match="Helvetica italic, which Excel draws for MS Sans Serif"):
        xlformat.text_width("x", Font("MS Sans Serif", 11, italic=True), platform="mac")


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_no_format_fails_in_a_very_small_font(platform: str) -> None:
    formats = [
        ("* 0", 5),
        ("0*-", 5),
        ("@*.", "Total"),
        ("*\r0", 5),
        ("General", 1234.5),
        ("0", 10**9),
    ]
    for family, styles in xlformat.measured_fonts(platform=platform).items():
        for style in styles:
            for size in (1, 1.5, 2, 3, 5, 11):
                font = Font(family, size, "bold" in style, "italic" in style)
                for code, value in formats:
                    for width in (0.3, 1, 8, 255):
                        for normal in (("Calibri", 11), None):
                            shown = xlformat.format_value(
                                value, code, column_width=width, font=font, normal_font=normal,
                                platform=platform,
                            )  # fmt: skip
                            assert len(shown) <= 255


def test_a_fill_without_a_width_is_no_fill() -> None:
    # tiny_cells and fill_breaks: a space at 1 point, a carriage return in Calibri at any size
    for platform in ("mac", "windows"):
        small = {"font": ("Calibri", 1), "normal_font": ("Calibri", 11), "platform": platform}
        assert xlformat.format_value(5, "* 0", column_width=8, **small) == "5"  # type: ignore[arg-type]
        assert xlformat.format_value("Total", "@*\r", column_width=2, platform=platform) == "Total"
    # what fits a cell under 6 points on the Mac is Times New Roman's; text_width is the face's own
    tiny = ("Verdana", 5)
    assert xlformat.text_width("0", tiny, platform="mac") == 3
    shown = [
        xlformat.format_value(
            "8888", "@*x", column_width=3, font=font, normal_font=("Calibri", 11), platform="mac"
        )
        for font in (tiny, ("Times New Roman", 5))
    ]
    assert shown[0] == shown[1]
    assert math.isfinite(xlformat.digit_width(("Arial Narrow", 1), platform="mac"))
