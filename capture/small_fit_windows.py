"""Excel for Windows' glyph advances under 8 points, the same in every family.

    uv run python -m capture.small_fit_windows write    # src/xlformat/_small_windows.py
    uv run python -m capture.small_fit_windows check    # fail if that module differs

Reads the ``facesw_<family>_<size>`` autofit captures of 1 to 7 points and their half sizes (ppem 1
to 10; CAPTURING.md section 2 item 144). Every family must give the same width at every text. A
run's width less the padding is whole advances; what a style's runs add to the regular style's is
its overhang, counted twice for an ASCII text and once for any other.
"""

from __future__ import annotations

import sys
from collections import defaultdict
from pathlib import Path

from capture import face_fit_windows as ff
from capture import faces_windows as fw
from capture.cli import checked
from capture.faces import GLYPHS

MODULE = Path(__file__).resolve().parents[1] / "src" / "xlformat" / "_small_windows.py"
Widths = dict[str, int]


def captured() -> dict[tuple[float, str], dict[str, Widths]]:
    """(size, style) -> family -> text -> autofit pixels, for the sizes under 8 points."""
    out: dict[tuple[float, str], dict[str, Widths]] = defaultdict(dict)
    for name in fw.captured()[1]:
        if int(name.rsplit("_", 1)[1]) >= ff.SMALL:
            continue
        _, by_label = ff.read(fw.FACES_DIR / f"{name}.measure.tsv.gz")
        for label, widths in by_label.items():
            family, size, style = ff.parse_label(label)
            if size < ff.SMALL:
                out[size, style][family] = widths
    return out


def fit() -> tuple[list[dict[str, int]], list[int]]:
    """The regular advances and the italic overhang at each ppem from 1 to 10."""
    advances: dict[int, dict[str, int]] = {}
    overhang: dict[int, int] = {}
    data = captured()
    for (size, style), families in sorted(data.items()):
        first, *others = families.values()
        assert all(widths == first for widths in others), (size, style)
        if style != "regular":
            continue
        ppem = ff.ppem(size)
        digit = next(
            d for d in range(1, 12) if (first["8" * 5] - ff.rule_padding(d)) in (5 * d, 5 * d + 1)
        )
        own: dict[str, int] = {}
        for g in sorted(GLYPHS, key=lambda c: c in fw.BLANK):
            px = first[fw.run_text(g)] - ff.rule_padding(digit)
            n = fw.RUNS["blank"] if g in fw.BLANK else fw.copies(g)
            if g in fw.BLANK:
                px -= 2 * own[fw.BRACKET]
            own[g] = px // n  # a run past 12 Normal digits holds the bonus's pixel besides
            assert px % n in (0, 1), (size, g, px)
        assert advances.setdefault(ppem, own) == own, size
        slanted = next(iter(data[size, "italic"].values()))
        assert (slanted["1" * 5] - first["1" * 5]) % 2 == 0
        over = (slanted["1" * 5] - first["1" * 5]) // 2
        assert overhang.setdefault(ppem, over) == over, size
    ppems = range(1, 11)
    return [advances[p] for p in ppems], [overhang[p] for p in ppems]


def render() -> str:
    advances, overhang = fit()
    lines = [
        '"""Glyph advances of Excel for Windows under 8 points, alike in every family (generated).',
        "",
        "Written by ``capture/small_fit_windows.py`` from ``tests/captures/windows/faces/``; do",
        "not edit by hand (CAPTURING.md section 2 item 144).",
        '"""',
        "",
        "# one row a ppem from 1 to 10: each glyph's advance in pixels as a base-16 digit, in the",
        "# order of _faces_mac.GLYPHS",
        "ADVANCES = (",
    ]
    for p, own in enumerate(advances, 1):
        text = "".join(f"{own[g]:x}" for g in GLYPHS)
        lines.append(f"    # ppem {p}")
        parts = [f'"{text[k : k + 88]}"' for k in range(0, len(text), 88)]
        lines += [f"    {part}" for part in parts[:-1]] + [f"    {parts[-1]},"]
    lines += [
        ")",
        "# an italic font's overhang in pixels by ppem from 1; bold adds one",
        f"OVERHANG = {tuple(overhang)}",
        "",
    ]
    return "\n".join(lines)


def main(argv: list[str]) -> None:
    text = render()
    if argv[0] == "write":
        MODULE.write_text(text, encoding="utf-8")
    elif MODULE.read_text(encoding="utf-8") != text:
        sys.exit(f"{MODULE} differs from the captures: run write")


if __name__ == "__main__":
    main(checked(sys.argv[1:], __doc__, ("write", "check")))
