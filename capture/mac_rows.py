"""Read each split face's height and ascent per size on the Mac; write ``_rows_mac.py``.

    uv run python -m capture.mac_rows           # write src/xlformat/_rows_mac.py
    uv run python -m capture.mac_rows --check   # exit 1 if the module differs from the captures

Reads ``tests/captures/font_height_split.layout.tsv.gz`` and ``font_height_split2.layout.tsv.gz``
(``capture/font_heights.py split`` and ``split2``; CAPTURING.md section 2 item 92). A row is the
largest ascent of its fonts plus their largest descent (item 57). The references are Calibri
and Arial up to 72 points as the package models them; Calibri above 72 points (beside the
largest sizes) is unknown, its height and ascent both, and solved with the faces. A face's
height F at S points is the row of the face alone; its ascent is narrowed to the values that
some reference value reconciles with every row, until nothing changes. Where several ascents
remain, the smallest is kept if every other leaves a descent of at most 2 points, which no row
beside a reference (whose descent is at least 2) can tell apart; anything else is reported and
nothing is written.
"""

from __future__ import annotations

import gzip
import re
import sys
from collections import defaultdict
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
CAPTURES = ROOT / "tests" / "captures"
FILES = ("font_height_split.layout.tsv.gz", "font_height_split2.layout.tsv.gz")
MODULE = ROOT / "src" / "xlformat" / "_rows_mac.py"
SPLIT_FACES = ("Arial Black", "Candara", "Comic Sans MS", "Consolas", "Haettenschweiler", "Impact")
LARGEST = 72  # the largest size the package models a reference at
_PAIR = re.compile(r"(.+?) ([\d.]+) beside (Calibri|Arial) ([\d.]+)")
_ALONE = re.compile(r"(.+?) ([\d.]+)")

Pair = tuple[float, float]  # (height, ascent)


def _reference(name: str, size: float) -> set[Pair]:
    """A reference font's (height, ascent): one pair to 72 points, Calibri unknown above."""
    from xlformat._measure import _ascent, _font_height

    if size <= LARGEST:
        key = name.lower()
        return {(_font_height(key, size), _ascent(key, size))}
    return {(float(h), float(a)) for h in range(int(size) + 10, int(1.4 * size) + 3)
            for a in range(int(size) - 5, int(size) + 15)}  # fmt: skip


def fit() -> tuple[dict[str, dict[float, Pair]], list[str]]:
    """Per face and size: (height, ascent); and every size that does not resolve."""
    alone: dict[tuple[str, float], float] = {}
    rows: list[tuple[tuple[str, float], tuple[str, float], float]] = []
    for name in FILES:
        with gzip.open(CAPTURES / name, "rt", encoding="utf-8") as f:
            lines = [ln.rstrip("\n").split("\t") for ln in f if not ln.startswith("#")][1:]
        for face, tag, height in lines:
            if face not in SPLIT_FACES:
                continue
            pair = _PAIR.fullmatch(tag)
            if pair:
                rows.append(((face, float(pair[2])), (pair[3], float(pair[4])), float(height)))
                continue
            own = _ALONE.fullmatch(tag)
            if own is None:
                raise ValueError(f"unknown tag {tag!r}")
            alone[(face, float(own[2]))] = float(height)
    ascents = {k: set(range(int(f) + 1)) for k, f in alone.items()}
    references = {ref: _reference(*ref) for ref in {r for _, r, _ in rows}}
    changed = True
    while changed:
        changed = False
        for key, ref, h in rows:
            f = alone[key]
            fits = {
                (a, pair)
                for a in ascents[key]
                for pair in references[ref]
                if max(a, pair[1]) + max(f - a, pair[0] - pair[1]) == h
            }
            kept_a, kept_r = {a for a, _ in fits}, {p for _, p in fits}
            if kept_a != ascents[key] or kept_r != references[ref]:
                ascents[key], references[ref] = kept_a, kept_r
                changed = True
    table: dict[str, dict[float, Pair]] = defaultdict(dict)
    problems = []
    for (face, size), f in sorted(alone.items()):
        left = sorted(ascents[(face, size)])
        if not left or any(f - a > 2 for a in left[1:]):
            problems.append(f"{face} {size:g}: height {f:g}, ascents {left}")
            continue
        table[face][size] = (f, float(left[0]))
    return dict(table), problems


def render(table: dict[str, dict[float, tuple[float, float]]]) -> str:
    """The module's text."""
    out = [
        '"""Excel for Mac\'s height and ascent of the split faces, per size (generated).',
        "",
        "Written by ``capture/mac_rows.py`` from ``tests/captures/font_height_split*.layout.tsv``",
        "(CAPTURING.md section 2 item 92); do not edit by hand. ``SPLIT`` holds per family (lower",
        "case), for every size from 1 to 72 points in half steps, the face's height (the row Excel",
        "fits to it alone) and its ascent, in points; its descent is the difference.",
        '"""',
        "",
        "from __future__ import annotations",
        "",
        "SPLIT: dict[str, dict[float, tuple[float, float]]] = {",
    ]
    for face, sizes in table.items():  # one entry a line, as ruff formats it
        out.append(f'    "{face.lower()}": {{')
        out.extend(f"        {s:g}: ({h:g}, {a:g})," for s, (h, a) in sorted(sizes.items()))
        out.append("    },")
    out.append("}")
    return "\n".join(out) + "\n"


def main(argv: list[str]) -> None:
    """Fit, then write or check the module."""
    table, problems = fit()
    if problems:
        print("\n".join(problems))
        sys.exit(f"{len(problems)} sizes do not resolve to one ascent: nothing written")
    text = render(table)
    if argv == ["--check"]:
        if MODULE.read_text(encoding="utf-8") != text:
            sys.exit(f"{MODULE} differs from what the captures give")
        print(f"{MODULE.name} is what the captures give")
        return
    MODULE.write_text(text, encoding="utf-8")
    print(f"wrote {MODULE}: {sum(len(s) for s in table.values())} sizes of {len(table)} faces")


if __name__ == "__main__":
    main(sys.argv[1:])
