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
from capture import face_fit_windows, faces_windows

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
LARGE = [n for n in faces_windows.captured()[1] if int(n.rsplit("_", 1)[1]) > 24]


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
    # CAPTURING.md item 132: no table there, so the misses (hinted advances) are counted
    glyphs, checks = Counter[str](), Counter[str]()
    by_family = Counter[str]()
    for name in LARGE:
        normal_label, by_label = face_fit_windows.read(
            faces_windows.FACES_DIR / f"{name}.measure.tsv.gz"
        )
        family, size, _ = face_fit_windows.parse_label(normal_label)
        normal = xlformat.Font(family, size)
        widths = by_label[normal_label]
        zero = (widths["0" * 10] - widths["0" * 5]) // 5
        _, own, _ = face_fit_windows.advances(widths, zero, italic=False)
        digit = max(own[d] for d in "0123456789")
        for label, widths in by_label.items():
            family, size, style = face_fit_windows.parse_label(label)
            font = xlformat.Font(family, size, "bold" in style, "italic" in style)
            _, advances, _ = face_fit_windows.advances(widths, digit, "italic" in style)
            for glyph, advance in advances.items():
                ours = _px(xlformat.text_width(glyph, font, platform=WINDOWS))
                glyphs["all"] += 1
                glyphs["missed"] += ours != advance
                by_family[family] += ours != advance
            for text in faces_windows.CHECKS if "italic" not in style else ():
                ours = _px(xlformat.autofit_width(text, font, normal_font=normal, platform=WINDOWS))
                checks["all"] += 1
                checks["exact"] += ours == widths[text]
                checks["within 1%"] += abs(ours - widths[text]) <= widths[text] / 100
    assert glyphs == {"all": 89_816, "missed": 3_239}
    assert checks == {"all": 2_060, "exact": 1_717, "within 1%": 1_962}
    assert {f for f in EXACT if by_family[f]} == set()


def test_below_ppem_11_every_family_measures_alike() -> None:
    # CAPTURING.md item 93: at 5 to 7.5 points every family's autofit widths are the same, and five
    # copies of a glyph are not always five whole advances ('\u2020' five times: 17 pixels at 5
    # points), so the tables stop at ppem 11
    assert len(SMALL) == 25 * 3 + 3
    by_size: dict[str, set[tuple[tuple[str, int], ...]]] = {}
    for name in SMALL:
        _, by_label = face_fit_windows.read(faces_windows.FACES_DIR / f"{name}.measure.tsv.gz")
        for label, widths in by_label.items():
            family, size, style = face_fit_windows.parse_label(label)
            if family in face_fit_windows.REGULAR_ONLY:
                continue
            by_size.setdefault(f"{size:g} {style}", set()).add(tuple(sorted(widths.items())))
    assert len(by_size) == 6 * 4
    assert all(len(sets) == 1 for sets in by_size.values())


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
    # every whole size whose ppem was captured
    assert xlformat.measured_fonts(platform=WINDOWS)["Calibri"]["regular"] == tuple(range(8, 25))
