"""Excel for Windows' whole-pixel advances per ppem (CAPTURING.md section 2 item 85).

``capture/face_fit_windows.py`` must give ``src/xlformat/_faces_windows.py`` from
``tests/captures/windows/faces/``, and every captured autofit width must be the package's
measure of its text plus the autofit padding and bonus, through the public functions.
"""

from __future__ import annotations

import math
import shutil
from collections import Counter

import pytest

import xlformat
from capture import face_fit_windows, faces_windows, small_fit_windows
from xlformat import _measure

WINDOWS = xlformat.Platform.WINDOWS


@pytest.mark.skipif(
    shutil.which("ruff") is None,
    reason="ruff (development group) formats the regenerated module before comparing it",
)
def test_the_module_is_what_the_captures_give() -> None:
    face_fit_windows.main(["--check"])


def test_the_packed_tables_unpack_to_the_fitted_advances() -> None:
    # _faces_windows.bin holds one byte an advance; every table it gives through the package is
    # the fit's from the captures, glyph for glyph
    from xlformat import _faces_mac, _faces_windows
    from xlformat._measure import _windows_glyphs

    tables, _, _ = face_fit_windows.fit()
    checked = 0
    for family, styles in _faces_windows.FACES.items():
        for style in styles:
            for ppem in _faces_windows.PPEMS:
                want = {g: float(tables[(family, style, ppem)][g]) for g in _faces_mac.GLYPHS}
                assert _windows_glyphs(family, style, ppem) == want, (family, style, ppem)
                checked += 1
    assert checked == len(tables)


def _px(points: float) -> int:
    px = points * 96 / 72
    assert px == round(px)
    return round(px)


FITTED = [n for n in faces_windows.captured()[1] if face_fit_windows._fitted(n)]
SMALL = [n for n in faces_windows.captured()[1] if int(n.rsplit("_", 1)[1]) < 8]
LARGE = (  # item 132's
    *faces_windows.JOB_GROUPS[faces_windows.LARGE_GROUP],
    *faces_windows.JOB_GROUPS[faces_windows.LARGE_MORE_GROUP],
)
MENU = [n for n in faces_windows.captured()[1] if 24 < int(n.rsplit("_", 1)[1]) <= 72]


@pytest.mark.parametrize("name", FITTED)
def test_every_autofit_width_is_advances_padding_and_bonus(name: str) -> None:
    normal_label, by_label = face_fit_windows.read(
        faces_windows.FACES_DIR / f"{name}.measure.tsv.gz"
    )
    family, size, _ = face_fit_windows.parse_label(normal_label)
    normal = xlformat.Font(family, size)
    normal_digit = _px(xlformat.digit_width(normal, platform=WINDOWS))
    checked = 0
    fitted = 0
    for label, widths in by_label.items():
        family, size, style = face_fit_windows.parse_label(label)
        font = xlformat.Font(family, size, "bold" in style, "italic" in style)
        if family in face_fit_windows.REGULAR_ONLY and style != "regular":
            with pytest.raises(LookupError):  # synthesized from a face without a TrueType file
                xlformat.text_width("x", font, platform=WINDOWS)
            continue
        fitted += 1
        digit = _px(xlformat.digit_width(font, platform=WINDOWS))
        over = _px(xlformat.overhang(font, platform=WINDOWS))
        pad = 2 * math.ceil(digit / 4) + 3 + 2 * over
        for text, width in widths.items():
            px = _px(xlformat.text_width(text, font, platform=WINDOWS))
            assert width == px + pad + face_fit_windows.bonus(px, over, normal_digit), (label, text)
            autofit = xlformat.autofit_width(text, font, normal_font=normal, platform=WINDOWS)
            assert width == _px(autofit), (label, text)
            checked += 1
    assert checked == fitted * (len(faces_windows.faces.GLYPHS) + 1 + len(faces_windows.CHECKS))


# the faces whose every advance past 24 points is the rule's, in every style captured
EXACT = {
    "Arial Black", "Calibri", "Candara", "Consolas", "Garamond", "Lucida Console", "Tahoma",
    "Trebuchet MS",
}  # fmt: skip


def test_past_24_points_the_advances_are_the_units_at_the_ppem() -> None:
    # CAPTURING.md item 132: hinted advances miss the rule, and are counted
    tables, _ = face_fit_windows.large_widths()
    first = {
        (family, style, ppem): v
        for (family, style, ppem), v in tables.items()
        if faces_windows.suite_name(family, round(ppem * 3 / 4)) in LARGE
    }
    missed = Counter[str]()
    for (family, style, ppem), advances in first.items():
        rule = _measure._rule_advances(family, style, ppem)
        missed[family] += sum(rule[g] != a for g, a in advances.items())
    assert (sum(map(len, first.values())), missed.total()) == (89_816, 3_239)
    assert {f for f in EXACT if missed[f]} == set()


# five of Candara's daggers are no whole number of advances (item 171)
DAGGERS = {("Candara 48", "\u2020" * 5), ("Candara 72", "\u2020" * 5)}


def test_every_width_captured_to_72_points_is_ours() -> None:
    # items 132 and 171: each glyph, and each mixed text as Excel fits a column to it
    glyphs = texts = 0
    for name in MENU:
        normal_label, by_label = face_fit_windows.read(
            faces_windows.FACES_DIR / f"{name}.measure.tsv.gz"
        )
        family, size, _ = face_fit_windows.parse_label(normal_label)
        normal = xlformat.Font(family, size)
        for label, widths in by_label.items():
            family, size, style = face_fit_windows.parse_label(label)
            if family in face_fit_windows.REGULAR_ONLY and style != "regular":
                continue
            font = xlformat.Font(family, size, "bold" in style, "italic" in style)
            for text, pixels in widths.items():
                ours = _px(xlformat.autofit_width(text, font, normal_font=normal, platform=WINDOWS))
                if (label, text) in DAGGERS:
                    assert pixels - ours == 4
                    continue
                assert ours == pixels, (label, text)
                glyphs += text not in faces_windows.CHECKS
                texts += text in faces_windows.CHECKS
    assert (len(MENU), glyphs, texts) == (147, 122_200, 5_580)


def test_under_8_points_every_family_has_one_table() -> None:
    """Every autofit width of the 97 workbooks from 1 to 7.5 points (CAPTURING.md item 144).

    The generator asserts that every family gives the same width at every text.
    """
    assert len(SMALL) == 25 * 3 + 3 + 3 + 4 * 4
    assert small_fit_windows.MODULE.read_text(encoding="utf-8") == small_fit_windows.render()
    checked, misses = 0, set()
    for name in SMALL:
        normal_label, by_label = face_fit_windows.read(
            faces_windows.FACES_DIR / f"{name}.measure.tsv.gz"
        )
        family, size, _ = face_fit_windows.parse_label(normal_label)
        normal = xlformat.Font(family, size)
        for label, widths in by_label.items():
            family, size, style = face_fit_windows.parse_label(label)
            if family in face_fit_windows.REGULAR_ONLY and style != "regular":
                continue
            font = xlformat.Font(family, size, "bold" in style, "italic" in style)
            for text, width in widths.items():
                got = xlformat.autofit_width(text, font, normal_font=normal, platform=WINDOWS)
                checked += 1
                if _px(got) != width:
                    misses.add((size, style, text))
    assert checked == 158_468
    # at 1 to 3 points a bold text past ASCII joins characters without a width of their own
    assert all(size <= 3 and "bold" in style and not t.isascii() for size, style, t in misses)
    assert len(misses) == 110


def test_a_size_draws_at_its_ppem() -> None:
    # 8 and 8.5 points both draw at ppem 11, 9.5 and 10 at 13 (10.67 and 11.33, 12.67 and 13.33
    # rounded): each pair autofits alike in every glyph
    for a, b in ((8, 8.5), (9.5, 10), (23, 23.5)):
        for style in ("regular", "bold italic"):
            fa = xlformat.Font("Times New Roman", a, "bold" in style, "italic" in style)
            fb = xlformat.Font("Times New Roman", b, "bold" in style, "italic" in style)
            text = "".join(faces_windows.faces.GLYPHS)
            assert xlformat.glyph_widths(text, fa, platform=WINDOWS) == xlformat.glyph_widths(
                text, fb, platform=WINDOWS
            )
    # every whole size whose ppem was captured, and the others to 72 points, which a rule gives
    assert xlformat.measured_fonts(platform=WINDOWS)["Calibri"]["regular"] == tuple(range(5, 73))
