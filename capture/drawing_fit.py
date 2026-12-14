"""Where Excel for Mac puts the lines of a text box, per face, from its captures.

    uv run python -m capture.drawing_fit write    # src/xlformat/_drawing_mac.py
    uv run python -m capture.drawing_fit check    # fail if that module differs

Per face of the Mac's tables: the line height over the size, the median of its one-line boxes
fitted to their text (``shape_fit.layout.tsv`` and ``shape_fit_rest.layout.tsv``; CAPTURING.md
section 2 items 145 and 148), which is the drawn pitch at zoom 400 and 200 (item 147); and the
first baseline below the box's top over the size, the median of the window pictures at zoom 400
and 200 (``shape_lines.layout.tsv``, items 147 and 148). Each is kept to four decimals.
"""

from __future__ import annotations

import statistics
import sys
from collections import defaultdict
from pathlib import Path

from capture.cli import checked

ROOT = Path(__file__).resolve().parents[1]
MODULE = ROOT / "src" / "xlformat" / "_drawing_mac.py"
CAPTURES = ROOT / "tests" / "captures"


def _rows(name: str) -> list[dict[str, str]]:
    with (CAPTURES / name).open(encoding="utf-8") as f:
        lines = [line.rstrip("\n").split("\t") for line in f if not line.startswith("#")]
    return [dict(zip(lines[0], line, strict=True)) for line in lines[1:]]


def faces() -> dict[str, tuple[float, float]]:
    """Face -> (line height over the size, first baseline over the size)."""
    pitch: dict[str, list[float]] = defaultdict(list)
    first: dict[str, list[float]] = defaultdict(list)
    for name in ("shape_fit.layout.tsv", "shape_fit_rest.layout.tsv"):
        for r in _rows(name):
            if r["form"] == "fit" and r["case"].startswith("lines1-") and r["style"] == "regular":
                pitch[r["face"]].append(float(r["height"]) / float(r["size"]))
    for r in _rows("shape_lines.layout.tsv"):
        if r["zoom"] in ("400", "200") and r["style"] == "regular":
            first[r["face"]].append(float(r["first_baseline"]) / float(r["size"]))
    return {
        face: (round(statistics.median(pitch[face]), 4), round(statistics.median(first[face]), 4))
        for face in sorted(pitch)
    }


def render() -> str:
    lines = [
        '"""Where Excel for Mac puts the lines of a text box, per face (generated).',
        "",
        "Written by ``capture/drawing_fit.py`` from the text boxes of CAPTURING.md section 2 items",
        "145, 147 and 148; do not edit by hand. ``LINES`` holds per family the line height and the",
        "first baseline below the box's top, each over the size.",
        '"""',
        "",
        "from __future__ import annotations",
        "",
        "LINES: dict[str, tuple[float, float]] = {",
    ]
    lines += [f'    "{face}": ({pitch}, {first}),' for face, (pitch, first) in faces().items()]
    lines.append("}")
    return "\n".join(lines) + "\n"


def main(argv: list[str]) -> None:
    text = render()
    if argv[0] == "write":
        MODULE.write_text(text, encoding="utf-8")
    elif MODULE.read_text(encoding="utf-8") != text:
        sys.exit(f"{MODULE} differs from the captures: run write")


if __name__ == "__main__":
    main(checked(sys.argv[1:], __doc__, ("write", "check")))
