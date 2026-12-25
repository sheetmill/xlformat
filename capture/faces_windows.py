"""Autofit captures on Excel for Windows from which whole-pixel glyph advances per ppem are read.

    uv run python -m capture.faces_windows count [GROUP ...]
    uv run python -m capture.job write GROUP JOB_ID OUT_DIR
    uv run python -m capture.job read GROUP JOB_DIR RESULT_DIR

``GROUP`` one of :data:`JOB_GROUPS`. The probe (``faces_windows_probe``) is one workbook naming
every family of :data:`PROBED`, whose header lists those the machine lacks. Each measuring group
(:data:`GROUP_FACES`) holds one workbook per face and whole size of :data:`SIZES`
(``facesw_<face>_<size>``), its Normal font the face's regular style at that size. Its cell fonts
are the face's four styles at the size and at the half size above it (none above 24), so that the
workbooks reach every ppem from 11 to 32 at 96 dpi (``ppem = size * 96 / 72``, a half rounded up): 8
points is ppem 10.67, 8.5 is 11.33, 24 is 32. ``faces_windows_small`` adds every family at 5, 6 and
7 points with their half sizes (ppem 7 to 10), ``faces_windows_courier`` Courier from 5 to 24
points as Excel draws it on a machine without a Courier file, ``faces_windows_large`` the first
four families at :data:`LARGE_SIZES` (no half sizes), ``faces_windows_large_more`` the others at
:data:`LARGE_MORE_SIZES`, ``faces_windows_menu`` those others at 26 and 36, so that every family has
Excel's font size list to 72 points, ``faces_windows_menu_fixed`` Courier and MS Sans Serif at its
five sizes past 24, and ``faces_windows_ms_sans_serif`` MS Sans Serif from 8 to 24 points, the face
Excel draws for it and for Helv.
``faces_windows_tiny`` is four families at 1 to 4 points with their half sizes (ppem 1 to 6), and
``faces_windows_ms_sans_serif_small`` MS Sans Serif at 5 to 7. Per cell font, each in
its own column: every glyph of :data:`capture.faces.GLYPHS` five times (three times for
:data:`WIDE`), the space, the no-break space and the soft hyphen five times between two ``x``, ``0``
ten times and the mixed texts of :data:`CHECKS`. Every text stays under 16 widths of the Normal
font's widest digit (the widest reaches 15.7), where it gains at most the autofit bonus's first
pixel, from 12 widths (CAPTURING.md item 85); some long texts and ten-runs reach it, and
``capture/face_fit_windows.py`` fits it. A five-run's width less the padding is five whole advances;
the padding is twice the ``0`` five-run's width less the ten-run's, less the bonus where the ten-run
earns it.

``capture/face_fit_windows.py`` reads the measure files the job's ``read`` writes to
``tests/captures/windows/faces/``.
"""

from __future__ import annotations

import sys
from pathlib import Path

from capture import cases as xc
from capture import faces

ROOT = Path(__file__).resolve().parents[1]
FACES_DIR = ROOT / "tests" / "captures" / "windows" / "faces"
GROUP = "faces_windows"
PROBE_GROUP = "faces_windows_probe"
PROBE_SUITE = "facesw_probe"
# the measuring job groups and their families, in job order
FIRST = ("Aptos Narrow", "Calibri", "Arial", "Times New Roman")
# the other families of capture.faces, named by the probe so that its header lists the missing
PROBED = tuple(family for family in faces.FAMILIES if family not in FIRST)
MISSING = ("Courier", "Helvetica")  # the probe's fonts_missing: no font file on the machine
_MORE = tuple(family for family in PROBED if family not in MISSING)
SIZES = tuple(range(8, 25))
SMALL_SIZES = (5, 6, 7)  # with their half sizes, ppem 7 to 10
SMALL_GROUP = f"{GROUP}_small"
COURIER_GROUP = f"{GROUP}_courier"
MS_SANS_SERIF_GROUP = f"{GROUP}_ms_sans_serif"
TINY_SIZES = (1, 2, 3, 4)  # with their half sizes, ppem 1 to 6
TINY_GROUP = f"{GROUP}_tiny"
MS_SANS_SERIF_SMALL_GROUP = f"{GROUP}_ms_sans_serif_small"
# past 24 points: the sizes of Excel's font size list and some between and above them
LARGE_SIZES = (26, 28, 30, 36, 40, 48, 60, 72, 96, 200)
LARGE_GROUP = f"{GROUP}_large"
LARGE_MORE_SIZES = (28, 48, 72)
LARGE_MORE_GROUP = f"{GROUP}_large_more"
# Excel's font size list past 24 points, for every family
MENU_SIZES = (26, 28, 36, 48, 72)
MENU_GROUP = f"{GROUP}_menu"
MENU_FIXED_GROUP = f"{GROUP}_menu_fixed"
_MEASURED = (*FIRST, *_MORE)
GROUP_FACES: dict[str, tuple[str, ...]] = {
    GROUP: FIRST,
    **{f"{GROUP}_{k + 2}": _MORE[7 * k : 7 * k + 7] for k in range(3)},
    # every family below ppem 11, so that each has the same ppems
    SMALL_GROUP: _MEASURED,
    LARGE_GROUP: FIRST,
    LARGE_MORE_GROUP: _MORE,
    MENU_GROUP: _MORE,
    MENU_FIXED_GROUP: ("Courier", "MS Sans Serif"),
    # Courier as Excel for Windows draws it: the machine has no Courier file (MISSING)
    COURIER_GROUP: ("Courier",),
    # MS Sans Serif as Excel for Windows draws it, a face of its own (CAPTURING.md item 97); Helv
    # measures alike
    MS_SANS_SERIF_GROUP: ("MS Sans Serif",),
    # four families below 5 points and MS Sans Serif below 8, where every family measures alike
    TINY_GROUP: ("Calibri", "Arial", "Courier", "MS Sans Serif"),
    MS_SANS_SERIF_SMALL_GROUP: ("MS Sans Serif",),
}
GROUP_SIZES: dict[str, tuple[int, ...]] = {
    **dict.fromkeys(GROUP_FACES, SIZES),
    SMALL_GROUP: SMALL_SIZES,
    LARGE_GROUP: LARGE_SIZES,
    LARGE_MORE_GROUP: LARGE_MORE_SIZES,
    MENU_GROUP: tuple(s for s in MENU_SIZES if s not in LARGE_MORE_SIZES),
    MENU_FIXED_GROUP: MENU_SIZES,
    COURIER_GROUP: SMALL_SIZES + SIZES,
    TINY_GROUP: TINY_SIZES,
    MS_SANS_SERIF_SMALL_GROUP: SMALL_SIZES,
}
FACES = tuple(dict.fromkeys(f for families in GROUP_FACES.values() for f in families))
STYLES = faces.STYLES
WIDE = frozenset("WM@%\u00c6\u0152\u2026\u2030")  # W M @ % AE OE ellipsis per mille: three copies
BLANK = frozenset(" \u00a0\u00ad")  # the space, the no-break space, the soft hyphen
BRACKET = "x"
RUNS = {"wide": 3, "plain": 5, "blank": 5}
# the mixed texts of capture.faces but the two that reach 13 digit widths in Times New Roman bold
CHECKS = tuple(
    t
    for t in faces.MIXED
    if t not in ("\u00a9 2026 Soci\u00e9t\u00e9", "Z\u00fcrich\u2013Gen\u00e8ve")
)


def copies(glyph: str) -> int:
    """How many copies of a glyph its run holds."""
    return RUNS["wide"] if glyph in WIDE else RUNS["plain"]


def run_text(glyph: str) -> str:
    """The text whose autofit width gives the glyph's advance."""
    if glyph in BLANK:
        return BRACKET + glyph * RUNS["blank"] + BRACKET
    return glyph * copies(glyph)


def cell_sizes(size: int) -> tuple[float, ...]:
    """The cell font sizes of the workbook whose Normal font is ``size``."""
    return (float(size),) if size >= SIZES[-1] else (float(size), size + 0.5)


def suite_name(family: str, size: int) -> str:
    return f"facesw_{faces._key(family)}_{size}"


def suite(family: str, size: int) -> xc.Suite:
    texts = [run_text(g) for g in faces.GLYPHS] + ["0" * 10, *CHECKS]
    return faces._suite(
        suite_name(family, size),
        family,
        size,
        {f"{family}|{s:g}|{style}": texts for s in cell_sizes(size) for style in STYLES},
    )


def probe_suite() -> xc.Suite:
    """One workbook naming every family of :data:`PROBED` in four styles at 11 points.

    The job's header lists the faces the machine has no font file for (``fonts_missing``).
    """
    texts = {f"{family}|11|{style}": ["0" * 5, "0" * 10] for family in PROBED for style in STYLES}
    return faces._suite(PROBE_SUITE, "Calibri", 11, texts)


def _group_suites(group: str) -> tuple[str, ...]:
    return tuple(suite_name(f, s) for f in GROUP_FACES[group] for s in GROUP_SIZES[group])


SUITE_NAMES = tuple(n for g in GROUP_FACES for n in _group_suites(g))
JOB_GROUPS: dict[str, tuple[str, ...]] = {
    PROBE_GROUP: (PROBE_SUITE,),
    **{g: _group_suites(g) for g in GROUP_FACES},
}


def captured() -> tuple[tuple[str, ...], tuple[str, ...]]:
    """The families and suite names of the measuring groups whose job manifest is committed."""
    groups = [g for g in GROUP_FACES if (FACES_DIR.parent / f"{g}.job.json").exists()]
    families = tuple(dict.fromkeys(f for g in groups for f in GROUP_FACES[g]))
    return families, tuple(n for g in groups for n in _group_suites(g))


def register() -> dict[str, tuple[str, ...]]:
    """Add the groups' suites to :data:`capture.cases.SUITES`; each group's names, in job order."""
    for group, families in GROUP_FACES.items():
        for family in families:
            for size in GROUP_SIZES[group]:
                xc.SUITES[suite_name(family, size)] = lambda f=family, s=size: suite(f, s)
    xc.SUITES[PROBE_SUITE] = probe_suite
    return JOB_GROUPS


def main(argv: list[str]) -> None:
    if not argv or argv[0] != "count" or not set(argv[1:]) <= set(GROUP_FACES):
        sys.exit(__doc__)
    built = [
        suite(f, s) for g in argv[1:] or GROUP_FACES for f in GROUP_FACES[g] for s in GROUP_SIZES[g]
    ]
    columns = sum(len(s.cases) for s in built)
    fonts = max(len({c.font for c in s.cases}) for s in built)
    print(f"{len(built)} workbooks, {columns} columns, at most {fonts} cell fonts a workbook")


if __name__ == "__main__":
    main(sys.argv[1:])
