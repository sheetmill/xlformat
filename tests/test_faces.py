"""Excel for Mac's faces: the recovered advances and the width rule against the faces captures.

``capture/face_fit.py`` must give ``src/xlformat/_faces_mac.py`` from ``tests/captures/faces/``.
Every row of the check captures (``faces_c<size>_<family>``: each glyph ten times, texts mixing
ASCII and other glyphs, long texts) must be the rule's autofit width: the text's width
(:func:`xlformat.text_width`; for a text holding a non-ASCII glyph the unrounded sum, rounded
half up), the padding ``2 * ceil(d / 4) + 3`` (d the cell face's widest
digit), twice the italic overhang, and the autofit bonus ``max(0, floor(W / D / 5) - 2)`` (W the
text's width plus one overhang, D the Normal font's digit).
"""

from __future__ import annotations

import math
import shutil
from pathlib import Path

import pytest

import xlformat
from capture import face_fit, faces
from xlformat import _faces_mac, _measure

FACES_DIR = Path(__file__).parent / "captures" / "faces"
# Segoe UI's widths follow no per-face advance (capture/face_fit.py); it raises LookupError
# MS Sans Serif's check workbooks are Excel 16.114's (CAPTURING.md item 82): 16.115 measures its
# bold and italic as other faces (tests/test_substitutes.py, item 97)
CHECKS = [
    p
    for p in sorted(FACES_DIR.glob("faces_c*.measure.tsv*"))
    if "segoe_ui" not in p.name and "ms_sans_serif" not in p.name
]


@pytest.mark.skipif(
    shutil.which("ruff") is None,
    reason="ruff (development group) formats the regenerated module before comparing it",
)
def test_the_module_is_what_the_captures_give() -> None:
    face_fit.main(["--check"])


def autofit(text: str, font: xlformat.Font, normal: xlformat.Font) -> float:
    width = xlformat.text_width(text, font, platform="mac")
    if not text.isascii():  # autofit sums such a text unrounded
        # one glyph at a time in double precision, as Excel adds them: ten Haettenschweiler
        # 10 '‰' (5.05 points each) sum to 50.49999999999999, and Excel shows 50 plus the
        # padding; Python's sum() is compensated from 3.12 and gives 50.5
        f = _measure.resolve_font(font)
        e, units = _measure._mac_face(f.name, f._table_style)
        size = _measure._mac_size(f.size)
        total = 0.0
        for c in text:
            total += units[c] * size / e
        width = math.floor(total + 0.5)
    digit = xlformat.digit_width(font, platform="mac")
    over = xlformat.overhang(font, platform="mac")
    # the bonus counts the text and one overhang
    steps = (width + over) / xlformat.digit_width(normal, platform="mac") / 5
    return width + 2 * math.ceil(digit / 4) + 3 + 2 * over + max(0, math.floor(steps) - 2)


def _font(label: str) -> xlformat.Font:
    family, size, style = face_fit.parse_label(label)
    return xlformat.Font(family, size, "bold" in style, "italic" in style)


@pytest.mark.parametrize("path", CHECKS, ids=lambda p: p.name.split(".")[0])
def test_check_capture(path: Path) -> None:
    header, widths = faces.read_measure(path)
    normal = _font(header)
    misses = []
    for (label, text), points in widths.items():
        font = _font(label)
        if set(text) <= KNOWN_BLANK:
            continue
        if autofit(text, font, normal) != points:
            misses.append((label, text[:24], autofit(text, font, normal), points))
    assert not misses, misses[:10]


# Runs autofit does not resolve: a run of spaces, no-break spaces or soft hyphens.
KNOWN_BLANK = frozenset(" \xa0\xad")


def test_substitutes_measure_as_their_face() -> None:
    for name, face in xlformat.font_substitutes(platform="mac").items():
        text = "Total: 1,234.56 €"
        assert xlformat.text_width(text, (name, 13), platform="mac") == xlformat.text_width(
            text, (face, 13), platform="mac"
        )


def _substitutes() -> list[tuple[xlformat.Font, xlformat.Font]]:
    """Each Mac substitute whose rows are captured (MS Sans Serif) and its face, with and without
    an accounting underline; the other names' rows are not captured and raise."""
    pairs = []
    for name, face in _faces_mac.SUBSTITUTES.items():
        for size, underline in ((11, None), (14, "single_accounting"), (36, "double_accounting")):
            pairs.append((
                xlformat.Font(name, size, underline=underline),
                xlformat.Font(face, size, underline=underline),
            ))  # fmt: skip
    return pairs


def test_substitutes_have_their_faces_rows() -> None:
    for name, face in _substitutes():
        assert xlformat.row_metrics(name, platform="mac") == xlformat.row_metrics(
            face, platform="mac"
        )
        assert xlformat.row_metrics(
            face, cell_fonts=[name], platform="mac"
        ) == xlformat.row_metrics(face, cell_fonts=[face], platform="mac")
        assert xlformat.row_metrics(
            None, wrapped=[(name, 3)], platform="mac"
        ) == xlformat.row_metrics(None, wrapped=[(face, 3)], platform="mac")


def test_substitutes_have_their_faces_vertical_metrics() -> None:
    for name, face in _substitutes():
        assert xlformat.vertical_metrics(name, platform="mac") == xlformat.vertical_metrics(
            face, platform="mac"
        )
        assert xlformat.vertical_metrics(
            face, normal_font=name, platform="mac"
        ) == xlformat.vertical_metrics(face, normal_font=face, platform="mac")


def test_substitutes_have_their_faces_rules() -> None:
    for name, face in _substitutes():
        for zoom in (100, 150):
            assert xlformat.rule_metrics(name, zoom=zoom, platform="mac") == xlformat.rule_metrics(
                face, zoom=zoom, platform="mac"
            )


def test_substitutes_have_their_faces_ink() -> None:
    for name, face in _substitutes():
        plain = (xlformat.Font(name.name, 11), xlformat.Font(face.name, 11))
        assert xlformat.ink_metrics(plain[0], platform="mac") == xlformat.ink_metrics(
            plain[1], platform="mac"
        )


def test_every_size_is_answered_by_the_rule() -> None:
    # captured to 192 points and at 383, 397 and 409; the sizes between by the same rule
    for size in (192, 250, 409):
        expected = math.floor(1456 * size / 2048 + 0.5)  # Verdana bold's widest digit
        bold = xlformat.Font("Verdana", size, bold=True)
        assert xlformat.digit_width(bold, platform="mac") == expected
    assert xlformat.file_column_metrics(
        None, normal_font=xlformat.Font("Calibri", 409), platform="mac"
    ).points
    with pytest.raises(LookupError):
        xlformat.text_width("0", ("Geneva", 11), platform="mac")
    with pytest.raises(LookupError):
        xlformat.text_width("0", ("Segoe UI", 11), platform="mac")


def test_measured_fonts_lists_every_face_in_four_styles() -> None:
    fonts = xlformat.measured_fonts(platform="mac")
    assert list(fonts) == list(faces.FAMILIES)
    assert fonts["Calibri"]["bold_italic"] == (9, 10, 11, 12, 13, 14, 16, 18, 20, 24)
    assert fonts["Verdana"]["regular"] == (10, 13)
    # the Mac's families but Helvetica, which Excel for Windows' machine has no font for (the
    # probe); Courier as it draws it, in its regular style only (CAPTURING.md item 93), and MS
    # Sans Serif, the face it draws for that name and Helv, likewise (item 98)
    windows = xlformat.measured_fonts(platform="windows")
    assert set(windows) == set(faces.FAMILIES) - {"Helvetica"} | {"MS Sans Serif"}
    assert list(windows["Courier"]) == ["regular"]
    assert list(windows["MS Sans Serif"]) == ["regular"]


def test_fit_measures_every_glyph_whole() -> None:
    # autofit sums a text holding a non-ASCII glyph unrounded (the check captures); fit, # and
    # fill decisions round every glyph (numeric_core_width_arial10: '€ 99.00 ' needs 7 units)
    font = xlformat.Font("Arial", 10)
    whole = _measure._whole_advances("Arial", 10.0, "regular")
    assert xlformat.text_width("€ 99.00 ", font, platform="mac") == sum(
        whole[c] for c in "€ 99.00 "
    )
    assert xlformat.glyph_widths("é", font, platform="mac") == (whole["é"],)
