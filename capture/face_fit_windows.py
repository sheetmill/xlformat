"""Read whole-pixel advances per ppem from the Windows faces captures; write ``_faces_windows.py``.

Usage: ``uv run python -m capture.face_fit_windows [--check]`` (``--check`` re-derives the modules
and compares them with the committed ones). Past ppem 32 it writes ``_wide_windows.py``: where a
captured advance or overhang is not the rule's. Reads ``tests/captures/windows/faces/``
(``capture/faces_windows.py``).

Model (Excel for Windows at 96 dpi): a cell font of size S draws at ppem ``floor(S * 4 / 3 + 0.5)``
and every glyph advances a whole number of pixels. An autofit width is the text's advances W plus
the padding P of its cell font plus a bonus pixel when ``W + overhang`` reaches 12 widths D of the
Normal font's widest digit (one pixel at most: every text here stays under 16 widths, the widest
15.7). The padding of an upright face is
``2 * ceil(d / 4) + 3``, d its widest digit; an italic face's excess over that is twice its
overhang. P is twice the ``0`` five-run's width less the ten-run's, less nothing or the bonus,
whichever makes every run whole; a run of n copies of a glyph is then n advances and a blank
between two ``x`` is ``(W - P - 2 x) / 5``. Every run must give a whole advance, every cell font of
one ppem the same advances, and every mixed check text the sum of its advances plus P and the
bonus.
"""

from __future__ import annotations

import ast
import gzip
import json
import sys
from collections import defaultdict
from pathlib import Path

from capture import faces
from capture import faces_windows as fw

ROOT = Path(__file__).resolve().parents[1]
MODULE = ROOT / "src" / "xlformat" / "_faces_windows.py"
GLYPHS = faces.GLYPHS
DIGITS = "0123456789"


def ppem(size: float) -> int:
    """The ppem of a size at 96 dpi, a half rounded up."""
    return int(size * 4 / 3 + 0.5)


def parse_label(label: str) -> tuple[str, float, str]:
    """``Times New Roman 8.5 bold italic`` -> (family, size, style)."""
    words = label.split(" ")
    k = max(i for i, w in enumerate(words) if w.replace(".", "", 1).isdigit())
    return " ".join(words[:k]), float(words[k]), " ".join(words[k + 1 :]) or "regular"


def read(path: Path) -> tuple[str, dict[str, dict[str, int]]]:
    """A measure file's Normal font and its autofit pixels per cell font label and text."""
    with gzip.open(path, "rt", encoding="utf-8") as f:
        lines = f.read().split("\n")
    normal = lines[0].split("font: ", 1)[1].split(";", 1)[0]
    out: dict[str, dict[str, int]] = defaultdict(dict)
    for line in lines[3:]:
        if not line:
            continue
        fields = line.split("\t")
        px = float(fields[4]) * 4 / 3
        if abs(px - round(px)) > 1e-6:
            msg = f"{path.name}: {fields[4]} points is not a whole pixel"
            raise ValueError(msg)
        text = ast.literal_eval(fields[1])
        assert isinstance(text, str)
        out[fields[5]][text] = round(px)
    return normal, out


def rule_padding(digit: int) -> int:
    return 2 * -(-digit // 4) + 3


def bonus(text_px: float, over: float, normal_digit: int) -> int:
    """The autofit bonus in pixels: one from 12 Normal digit widths (texts under 16 only)."""
    return 1 if text_px + over >= 12 * normal_digit else 0


def _text_px(width: int, pad: int, over: float, normal_digit: int) -> int:
    """A text's advances from its autofit width: the width less the padding and the bonus."""
    w = width - pad
    return w - 1 if w - 1 + over >= 12 * normal_digit else w


def advances(
    widths: dict[str, int], normal_digit: int, italic: bool
) -> tuple[int, dict[str, int], list[str]]:
    """The padding and each glyph's advance from one cell font's widths; the misfits."""
    best: tuple[int, int, dict[str, int], list[str]] | None = None
    base = 2 * widths["0" * 5] - widths["0" * 10]
    for pad in (base, base + 1):
        digit = (widths["0" * 5] - pad) // 5
        over = (pad - rule_padding(digit)) / 2 if italic else 0.0
        adv: dict[str, int] = {}
        misfits: list[str] = []
        for g in [*(g for g in GLYPHS if g not in fw.BLANK), *sorted(fw.BLANK)]:
            w = _text_px(widths[fw.run_text(g)], pad, over, normal_digit)
            if g in fw.BLANK:
                w -= 2 * adv[fw.BRACKET]
                n = fw.RUNS["blank"]
            else:
                n = fw.copies(g)
            if w % n:
                misfits.append(f"{g!r}: {w}/{n}")
            adv[g] = w // n if w >= 0 else 0
        ten = _text_px(widths["0" * 10], pad, over, normal_digit)
        if ten != 10 * adv["0"]:
            misfits.append(f"'0' * 10: {ten} px, not ten digits")
        if best is None or len(misfits) < len(best[3]):
            best = (len(misfits), pad, adv, misfits)
    assert best is not None
    return best[1], best[2], best[3]


Key = tuple[str, str, int]  # family, style, ppem
# Below ppem 11 (sizes under 8 points) Excel for Windows gives every family the same widths: one
# table for all, which capture/small_fit_windows.py writes (CAPTURING.md item 144).
# Courier, which the machine draws from a face it has no TrueType
# file for, is kept in its regular style: its bold and italic are synthesized, with paddings the
# rule does not give.
SMALL = 8
# MS Sans Serif likewise: its bold advances are not whole pixels (a five-run of 39) and its
# italics take paddings the rule does not give (CAPTURING.md item 98)
REGULAR_ONLY = frozenset({"Courier", "MS Sans Serif"})


def _fitted(name: str) -> bool:
    return SMALL <= int(name.rsplit("_", 1)[1]) <= fw.SIZES[-1]  # larger: a rule (item 132)


def fit() -> tuple[dict[Key, dict[str, int]], dict[Key, int], list[str]]:
    """Advances and overhangs per (family, style, ppem), and every disagreement found."""
    tables: dict[Key, dict[str, int]] = {}
    overhang: dict[Key, int] = {}
    problems: list[str] = []
    for name in filter(_fitted, fw.captured()[1]):
        normal, by_label = read(fw.FACES_DIR / f"{name}.measure.tsv.gz")
        normal_widths = by_label[normal]  # the Normal font is also a cell font: its digit
        # the Normal font's widest digit (its ten-runs stay under 12 of its own digit widths)
        zero = (normal_widths["0" * 10] - normal_widths["0" * 5]) // 5
        _, normal_adv, _ = advances(normal_widths, zero, False)
        normal_digit = max(normal_adv[d] for d in DIGITS)
        for label, widths in by_label.items():
            family, size, style = parse_label(label)
            if family in REGULAR_ONLY and style != "regular":
                continue
            key = (family, style, ppem(size))
            pad, adv, misfits = advances(widths, normal_digit, "italic" in style)
            problems += [f"{label}: {m}" for m in misfits]
            excess = pad - rule_padding(max(adv[d] for d in DIGITS))
            if excess % 2 or excess < 0 or ("italic" not in style and excess):
                problems.append(f"{label}: padding {pad}, the rule's plus {excess}")
            for text in fw.CHECKS:
                px = sum(adv[c] for c in text)
                want = px + pad + bonus(px, excess / 2, normal_digit)
                if widths[text] != want:
                    problems.append(f"{label}: {text!r} {widths[text]} px, advances give {want}")
            if key in tables:
                differ = [g for g in GLYPHS if tables[key][g] != adv[g]]
                if differ or overhang[key] != excess // 2:
                    problems.append(f"{label}: ppem {key[2]} differs from another size: {differ}")
                continue
            tables[key] = adv
            overhang[key] = excess // 2
    return tables, overhang, problems


def large_overhangs() -> dict[tuple[str, str], dict[int, int]]:
    """Each italic face's overhang in pixels past ppem 32, per ppem.

    From the autofit widths of the suites past 24 points, as :func:`fit` reads them, and from the
    window pictures of right-aligned italic text (``screen_insets_italics.layout.tsv``: how much
    further in than the accounting line a text's line ends). Where both hold a ppem they agree.
    """
    found: dict[tuple[str, str], dict[int, int]] = defaultdict(dict)
    for name in fw.captured()[1]:
        if int(name.rsplit("_", 1)[1]) <= fw.SIZES[-1]:
            continue
        normal, by_label = read(fw.FACES_DIR / f"{name}.measure.tsv.gz")
        widths = by_label[normal]
        zero = (widths["0" * 10] - widths["0" * 5]) // 5
        _, own, _ = advances(widths, zero, False)
        digit = max(own[d] for d in DIGITS)
        for label, widths in by_label.items():
            family, size, style = parse_label(label)
            if "italic" in style and family not in REGULAR_ONLY:
                pad, adv, _ = advances(widths, digit, True)
                excess = pad - rule_padding(max(adv[d] for d in DIGITS))
                found[family, style][ppem(size)] = excess // 2
    layout = fw.FACES_DIR.parent / "screen_insets_italics.layout.tsv"
    for line in layout.read_text(encoding="utf-8").splitlines():
        if line.startswith(("#", "normal_font")):
            continue
        fields = line.split("\t")
        family, size, _ = parse_label(fields[2])
        screen = int(size * 4 / 3 * int(fields[1]) / 100 + 0.5)
        right, accounting = ([int(v) for v in fields[k].split()] for k in (6, 7))
        over = (right[1] - right[3]) - (accounting[1] - accounting[3])
        if screen > 32 and found[family, "italic"].setdefault(screen, over) != over:
            msg = f"{fields[2]}: {over} pixels on screen, {found[family, 'italic'][screen]} fitted"
            raise ValueError(msg)
    return dict(found)


def large_widths() -> tuple[dict[Key, dict[str, float]], dict[Key, float]]:
    """Each face's captured advances and, in italic, its overhang past ppem 32, per ppem."""
    tables: dict[Key, dict[str, float]] = {}
    overhangs: dict[Key, float] = {}
    for name in fw.captured()[1]:
        if int(name.rsplit("_", 1)[1]) <= fw.SIZES[-1]:
            continue
        normal, by_label = read(fw.FACES_DIR / f"{name}.measure.tsv.gz")
        widths = by_label[normal]
        zero = (widths["0" * 10] - widths["0" * 5]) // 5
        _, own, _ = advances(widths, zero, False)
        normal_digit = max(own[d] for d in DIGITS)
        for label, widths in by_label.items():
            family, size, style = parse_label(label)
            if size <= fw.SIZES[-1]:
                continue  # the Normal font
            key = (family, style, ppem(size))
            pad, adv, _ = advances(widths, normal_digit, "italic" in style)
            tables[key] = {c: float(a) for c, a in adv.items()}
            if "italic" in style:
                overhangs[key] = float((pad - rule_padding(max(adv[d] for d in DIGITS))) // 2)
    return tables, overhangs


def overhang_line(points: dict[int, int]) -> tuple[float, float]:
    """``(a, b)`` of the line whose ``floor(a * ppem + b)`` holds the most of ``points``.

    The slopes tried are the 2,000ths from 0.15 to 0.24; among equals the one with the widest
    play in ``b``, which is taken at its middle.
    """
    best = (0, 0.0, 0.0, 0.0)
    for k in range(300, 481):
        a = k / 2000
        starts = [round(v - a * p, 9) for p, v in points.items()]
        for start in starts:
            held = [s for s in starts if s <= start < s + 1]
            play = round(min(held) + 1 - start, 9)
            if (len(held), play) > best[:2]:
                best = (len(held), play, a, round(start + play / 2, 4))
    return best[2], best[3]


def _numbers(values: list[str], indent: str) -> list[str]:
    lines, line = [], ""
    for v in values:
        if len(line) + len(v) + 1 > 84:
            lines.append(line)
            line = ""
        line += ("" if not line else " ") + v
    lines.append(line)
    last = len(lines) - 1
    return [f'{indent}"{x}{" " if k < last else ""}"' for k, x in enumerate(lines)]


DATA = MODULE.with_suffix(".bin")


def render(tables: dict[Key, dict[str, int]], overhang: dict[Key, int]) -> tuple[str, bytes]:
    """The module's text and the packed advances it indexes.

    The advances are one byte each (every one is under 256 pixels), per family, style and ppem of
    ``PPEMS`` in the order of ``GLYPHS``; a style with the same advances as an earlier one of its
    family is that style's name in the index instead.
    """
    ppems = sorted({k[2] for k in tables})
    blob = bytearray()
    out = [
        '"""Whole-pixel advances of the faces Excel for Windows measures, per ppem (generated).',
        "",
        "Written by ``capture/face_fit_windows.py`` from ``tests/captures/windows/faces/``; do not",
        "edit by hand. At 96 dpi a size S draws at ppem ``floor(S * 4 / 3 + 0.5)``. The advances",
        "are in ``_faces_windows.bin``, one byte a glyph: ``FACES`` holds per family and style the",
        "offset of its table, ``PPEMS`` tables of ``len(GLYPHS)`` bytes (the glyphs of",
        "``_faces_mac``) one after another, or the name of a style with the same advances.",
        "``OVERHANG`` holds each italic face's overhang in pixels at ``PPEMS``, and",
        "``OVERHANG_LINE`` the line it follows past them.",
        '"""',
        "",
        "from __future__ import annotations",
        "",
        f"PPEMS = ({', '.join(map(str, ppems))},)",
        f'DATA = "{DATA.name}"',
        "",
        "FACES: dict[str, dict[str, int | str]] = {",
    ]
    for family in fw.captured()[0]:
        out.append(f"    {family!r}: {{")
        seen: dict[tuple[int, ...], str] = {}
        for style in fw.STYLES:
            if family in REGULAR_ONLY and style != "regular":
                continue
            flat = tuple(tables[(family, style, p)][g] for p in ppems for g in GLYPHS)
            if flat in seen:
                out.append(f"        {style!r}: {seen[flat]!r},")
                continue
            seen[flat] = style
            out.append(f"        {style!r}: {len(blob)},")
            blob += bytes(flat)
        out.append("    },")
    out += ["}", "", "OVERHANG: dict[tuple[str, str], str] = {"]
    for family in fw.captured()[0]:
        for style in fw.STYLES:
            if "italic" in style and family not in REGULAR_ONLY:
                values = [str(overhang[(family, style, p)]) for p in ppems]
                out += [f"    ({family!r}, {style!r}): (", *_numbers(values, " " * 8), "    ),"]
    out += [
        "}",
        "",
        "# past the last of PPEMS: (a, b), the overhang floor(a * ppem + b)",
        "OVERHANG_LINE: dict[tuple[str, str], tuple[float, float]] = {",
    ]
    for (family, style), large in large_overhangs().items():
        points = {p: overhang[(family, style, p)] for p in ppems} | large
        out.append(f"    ({family!r}, {style!r}): {overhang_line(points)},")
    out += ["}", ""]
    return "\n".join(out), bytes(blob)


WIDE_MODULE = MODULE.with_name("_wide_windows.py")
WIDEST = 96  # ppem: 72 points, the last of Excel's font size list


def render_wide() -> str:
    """The text of ``_wide_windows.py``: past ppem 32, what the captures hold that no rule gives."""
    from xlformat import _measure

    tables, overhangs = large_widths()
    keys = [
        k for k in tables
        if k[2] <= WIDEST and not (k[0] in REGULAR_ONLY and k[1] != "regular")
    ]  # fmt: skip
    ppems: dict[str, set[int]] = defaultdict(set)
    moved: dict[tuple[str, str], dict[int, dict[int, str]]] = {}
    leaning: dict[tuple[str, str], dict[int, int]] = {}
    for family, style, p in sorted(keys):
        ppems[family].add(p)
        rule = _measure._rule_advances(family, style, p)
        off: dict[int, str] = defaultdict(str)
        for glyph, advance in tables[family, style, p].items():
            if advance != rule[glyph]:
                off[round(advance - rule[glyph])] += glyph
        if off:
            moved.setdefault((family, style), {})[p] = dict(sorted(off.items()))
        found = overhangs.get((family, style, p))
        if found is not None and found != _measure._rule_overhang(family, style, p):
            leaning.setdefault((family, style), {})[p] = round(found)
    captured = {family: tuple(sorted(found)) for family, found in ppems.items()}
    return "\n".join(
        [
            '"""Widths in Excel for Windows past ppem 32 that no rule gives (generated).',
            "",
            "Written by ``capture/face_fit_windows.py`` from ``tests/captures/windows/faces/``; do",
            "not edit by hand. ``PPEMS`` holds the ppems to 96 (72 points) at which every glyph of",
            "a family is captured, ``ADVANCES`` per face and ppem the glyphs so many pixels off",
            "``_measure._rule_advances``, and ``OVERHANGS`` the italic overhangs off its line.",
            '"""',
            "",
            "# ruff: noqa: E501",
            "",
            "from __future__ import annotations",
            "",
            f"PPEMS: dict[str, tuple[int, ...]] = {captured!r}",
            "",
            f"ADVANCES: dict[tuple[str, str], dict[int, dict[int, str]]] = {moved!a}",
            "",
            f"OVERHANGS: dict[tuple[str, str], dict[int, int]] = {leaning!r}",
            "",
        ]
    )


def _formatted(path: Path, text: str) -> str:
    """A module's text as ``ruff format`` leaves it."""
    import subprocess

    scratch = path.with_suffix(".new.py")
    scratch.write_text(text, encoding="utf-8")
    subprocess.run(["ruff", "format", "-q", str(scratch)], check=True)
    formatted = scratch.read_text(encoding="utf-8")
    scratch.unlink()
    return formatted


def main(argv: list[str]) -> None:
    tables, overhang, problems = fit()
    for line in problems:
        print(line)
    if problems and "--force" not in argv:
        sys.exit(f"{len(problems)} disagreements; nothing written")
    text, blob = render(tables, overhang)
    formatted, wide = _formatted(MODULE, text), _formatted(WIDE_MODULE, render_wide())
    if "--check" in argv:
        if not MODULE.exists() or MODULE.read_text() != formatted:
            sys.exit(f"{MODULE.name} differs from what the captures give")
        if not DATA.exists() or DATA.read_bytes() != blob:
            sys.exit(f"{DATA.name} differs from what the captures give")
        if WIDE_MODULE.read_text(encoding="utf-8") != wide:
            sys.exit(f"{WIDE_MODULE.name} differs from what the captures give")
        print(f"{MODULE.name}, {DATA.name} and {WIDE_MODULE.name} match the captures")
        return
    MODULE.write_text(formatted)
    WIDE_MODULE.write_text(wide, encoding="utf-8")
    DATA.write_bytes(blob)
    print(f"wrote {MODULE} ({json.dumps(len(formatted))} bytes) and {DATA} ({len(blob)} bytes)")


if __name__ == "__main__":
    main(sys.argv[1:])
