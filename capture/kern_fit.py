"""Excel's kerning in text boxes, per face and style, from the pairs captured on the Mac.

    uv run python -m capture.kern_fit write    # src/xlformat/_kern_mac.py
    uv run python -m capture.kern_fit check    # fail if that module differs

Reads ``tests/captures/shape_kern.layout.tsv.gz``, ``shape_kern_more.layout.tsv.gz`` and
``shape_kern_chart.layout.tsv.gz`` (CAPTURING.md section 2 items 146, 158 and 161; on Windows
those of ``tests/captures/windows/``, items 150, 158 and 161): each pair's fitted box with
``kern="1200"`` and without, at 100 points. The difference over the size and item 145's
stored-size factor, times the face's units per em, is the pair's kern in those units; it must lie
within 0.25 of a whole number, which is kept. Pairs that kern by nothing are left out. Every face
and style must have every pair of ``ALL_PAIR_CHARS`` but two spaces, and each longer text's kern
must be the sum of its pairs'.
"""

from __future__ import annotations

import gzip
import sys
from pathlib import Path

from capture.cli import checked
from capture.shape_fit import (
    ALL_PAIR_CHARS,
    PAIR_FACES,
    PAIR_SIZE,
    PAIR_STYLES,
    PAIRS_CHART_FACES,
    PAIRS_CHART_OUT,
    PAIRS_MORE,
    PAIRS_MORE_OUT,
    PAIRS_OUT,
    WINDOWS_PAIRS_CHART_OUT,
    WINDOWS_PAIRS_MORE_OUT,
    WINDOWS_PAIRS_OUT,
)

MODULE = Path(__file__).resolve().parents[1] / "src" / "xlformat" / "_kern_mac.py"
MODULES = {"mac": MODULE, "windows": MODULE.with_name("_kern_windows.py")}
FIRST = tuple((face, style) for face in PAIR_FACES for style in PAIR_STYLES)
COMBOS = (*FIRST, *PAIRS_MORE, *PAIRS_CHART_FACES)
"""Every face and style kerned, in the order of the modules."""
CAPTURED = {
    "mac": (PAIRS_OUT, PAIRS_MORE_OUT, PAIRS_CHART_OUT),
    "windows": (WINDOWS_PAIRS_OUT, WINDOWS_PAIRS_MORE_OUT, WINDOWS_PAIRS_CHART_OUT),
}
STORED = 1.0097  # a fitted box's stored size over its text's (item 145)
TOLERANCE = 0.25  # of a unit


def kerns(platform: str = "mac") -> dict[tuple[str, str], dict[str, int]]:
    """(face, style) -> pair -> kern in the face's units per em, the pairs that kern."""
    from xlformat._measure import _mac_face

    width: dict[tuple[str, str, str], dict[str, float]] = {}
    for path in CAPTURED[platform]:
        with gzip.open(path, "rt", encoding="utf-8") as f:
            lines = [line.rstrip("\n").split("\t") for line in f if not line.startswith("#")]
        columns = lines[0]
        for row in (dict(zip(columns, line, strict=True)) for line in lines[1:]):
            forms = width.setdefault((row["face"], row["style"], row["text"]), {})
            if row["kern"] in forms:
                sys.exit(f"{row['face']} {row['style']} {row['text']!r}: captured twice")
            forms[row["kern"]] = float(row["width"])
    pairs = {a + b for a in ALL_PAIR_CHARS for b in ALL_PAIR_CHARS if a + b != "  "}
    out: dict[tuple[str, str], dict[str, int]] = {}
    for face, style in COMBOS:
        e, _ = _mac_face(face, style)
        mine = {text: forms for (f, s, text), forms in width.items() if (f, s) == (face, style)}
        if missing := pairs - mine.keys():
            sys.exit(f"{face} {style}: {len(missing)} pairs not captured")

        def units(text: str, e: int = e, mine: dict[str, dict[str, float]] = mine) -> float:
            return (mine[text]["12"] - mine[text]["-"]) / STORED / PAIR_SIZE * e

        table: dict[str, int] = {}
        for text in sorted(pairs):
            whole = round(units(text))
            if abs(units(text) - whole) > TOLERANCE:
                sys.exit(f"{face} {style} {text!r}: {units(text):.3f} units, not whole")
            if whole:
                table[text] = whole
        for sentence in sorted(mine.keys() - pairs):
            summed = sum(table.get(sentence[i : i + 2], 0) for i in range(len(sentence) - 1))
            if abs(units(sentence) - summed) > 1.0:
                sys.exit(f"{face} {style}: {sentence!r} does not add up")
        out[(face, style)] = table
    return out


def render(platform: str = "mac") -> str:
    mac = platform == "mac"
    folder, items = ("", "146, 158 and 161") if mac else ("windows/", "150, 158 and 161")
    title = "" if platform == "mac" else " on Windows"
    lines = [
        f'"""Excel\'s kerning in text boxes{title} per face and style (generated).',
        "",
        f"Written by ``capture/kern_fit.py`` from ``tests/captures/{folder}"
        "shape_kern.layout.tsv.gz``,",
        "``shape_kern_more.layout.tsv.gz`` and ``shape_kern_chart.layout.tsv.gz`` (CAPTURING.md",
        f"section 2 items {items}); do not edit by hand. ``KERNS`` holds, per family and style,",
        "each kerned pair of letters, digits and punctuation (the space among them) as the pair, a",
        "colon and its kern in the face's units per em (those of ``_faces_mac.FACES``), separated",
        "by tabs. ``CHARACTERS`` are the characters whose every pair was captured.",
        '"""',
        "",
        "from __future__ import annotations",
        "",
        f"CHARACTERS = {_literal(ALL_PAIR_CHARS)}",
        "",
        "KERNS: dict[tuple[str, str], str] = {",
    ]
    for (face, style), table in kerns(platform).items():
        cells = [f"{pair}:{units}" for pair, units in sorted(table.items())]
        if not cells:  # a face that kerns no pair
            lines.append(f'    ("{face}", "{style}"): "",')
            continue
        lines.append(f'    ("{face}", "{style}"): (')
        lines.extend(
            f"        {_literal(chr(9).join(cells[start : start + 8]) + chr(9))}"
            for start in range(0, len(cells), 8)
        )
        lines.append("    ),")
    lines.append("}")
    return "\n".join(lines) + "\n"


def _literal(text: str) -> str:
    """A double-quoted literal of ``text`` with its quotes, backslashes and tabs escaped, as
    ``ruff format`` keeps it."""
    escaped = (
        text.replace("\\", "\\\\").replace("\t", "\\t").replace('"', "\\x22").replace("'", "\\x27")
    )
    return f'"{escaped}"'


def main(argv: list[str]) -> None:
    for platform, module in MODULES.items():
        text = render(platform)
        if argv[0] == "write":
            module.write_text(text, encoding="utf-8")
        elif module.read_text(encoding="utf-8") != text:
            sys.exit(f"{module} differs from the captures: run write")


if __name__ == "__main__":
    main(checked(sys.argv[1:], __doc__, ("write", "check")))
