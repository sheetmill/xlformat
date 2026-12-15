"""Excel's kerning in text boxes, per face and style, from the pairs captured on the Mac.

    uv run python -m capture.kern_fit write    # src/xlformat/_kern_mac.py
    uv run python -m capture.kern_fit check    # fail if that module differs

Reads ``tests/captures/shape_kern.layout.tsv.gz`` and ``shape_kern_more.layout.tsv.gz``
(CAPTURING.md section 2 items 146 and 158; on Windows those of ``tests/captures/windows/``, items
150 and 158): each pair's fitted box with ``kern="1200"`` and without, at 100 points. The
difference over the size and item 145's stored-size factor, times the face's units per em, is
the pair's kern in those units; it must lie within 0.25 of a whole number, which is kept. Pairs
that kern by nothing are left out.
"""

from __future__ import annotations

import gzip
import sys
from pathlib import Path

from capture.cli import checked
from capture.shape_fit import (
    CHECKS,
    PAIR_CHARS,
    PAIR_FACES,
    PAIR_SIZE,
    PAIR_STYLES,
    PAIRS_MORE,
    PAIRS_MORE_OUT,
    PAIRS_OUT,
    WINDOWS_PAIRS_MORE_OUT,
    WINDOWS_PAIRS_OUT,
)

MODULE = Path(__file__).resolve().parents[1] / "src" / "xlformat" / "_kern_mac.py"
MODULES = {"mac": MODULE, "windows": MODULE.with_name("_kern_windows.py")}
FIRST = tuple((face, style) for face in PAIR_FACES for style in PAIR_STYLES)
CAPTURED = {
    "mac": ((PAIRS_OUT, FIRST), (PAIRS_MORE_OUT, PAIRS_MORE)),
    "windows": ((WINDOWS_PAIRS_OUT, FIRST), (WINDOWS_PAIRS_MORE_OUT, PAIRS_MORE)),
}
STORED = 1.0097  # a fitted box's stored size over its text's (item 145)
TOLERANCE = 0.25  # of a unit


def kerns(platform: str = "mac") -> dict[tuple[str, str], dict[str, int]]:
    """(face, style) -> pair -> kern in the face's units per em, the pairs that kern."""
    from xlformat._measure import _mac_face

    width: dict[tuple[str, str, str], float] = {}
    for path, _ in CAPTURED[platform]:
        with gzip.open(path, "rt", encoding="utf-8") as f:
            lines = [line.rstrip("\n").split("\t") for line in f if not line.startswith("#")]
        columns = lines[0]
        width |= {
            (r["face"], r["style"], r["case"]): float(r["width"])
            for r in (dict(zip(columns, line, strict=True)) for line in lines[1:])
        }
    texts = [a + b for a in PAIR_CHARS for b in PAIR_CHARS if a + b != "  "]
    out: dict[tuple[str, str], dict[str, int]] = {}
    for _, combos in CAPTURED[platform]:
        for face, style in combos:
            e, _ = _mac_face(face, style)
            table: dict[str, int] = {}
            for k, text in enumerate(texts):
                d = width[(face, style, f"kern12-{k}")] - width[(face, style, f"kernnone-{k}")]
                units = d / STORED / PAIR_SIZE * e
                whole = round(units)
                if abs(units - whole) > TOLERANCE:
                    sys.exit(f"{face} {style} {text!r}: {units:.3f} units, not whole")
                if whole:
                    table[text] = whole
            for j, sentence in enumerate(CHECKS):
                k = len(texts) + j
                d = width[(face, style, f"kern12-{k}")] - width[(face, style, f"kernnone-{k}")]
                summed = sum(table.get(sentence[i : i + 2], 0) for i in range(len(sentence) - 1))
                if abs(d / STORED / PAIR_SIZE * e - summed) > 1.0:
                    sys.exit(f"{face} {style}: check text {j} does not add up")
            out[(face, style)] = table
    return out


def render(platform: str = "mac") -> str:
    folder, items = ("", "146 and 158") if platform == "mac" else ("windows/", "150 and 158")
    title = "" if platform == "mac" else " on Windows"
    lines = [
        f'"""Excel\'s kerning in text boxes{title} per face and style (generated).',
        "",
        f"Written by ``capture/kern_fit.py`` from ``tests/captures/{folder}"
        "shape_kern.layout.tsv.gz``",
        f"and ``shape_kern_more.layout.tsv.gz`` (CAPTURING.md section 2 items {items}); do not",
        "edit by hand. ``KERNS`` holds, per family and style, each kerned pair of letters and",
        "punctuation (the space among them) as the pair, a colon and its kern in the face's units",
        "per em (those of ``_faces_mac.FACES``), separated by tabs. ``CHARACTERS`` are the",
        "characters whose every pair was captured.",
        '"""',
        "",
        "from __future__ import annotations",
        "",
        f"CHARACTERS = {_literal(PAIR_CHARS)}",
        "",
        "KERNS: dict[tuple[str, str], str] = {",
    ]
    for (face, style), table in kerns(platform).items():
        cells = [f"{pair}:{units}" for pair, units in sorted(table.items())]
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
