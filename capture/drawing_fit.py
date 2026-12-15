"""Where Excel puts the lines of a text box, per face, from its captures.

    uv run python -m capture.drawing_fit write    # src/xlformat/_drawing_mac.py and _windows
    uv run python -m capture.drawing_fit check    # fail if that module differs

Per face of the Mac's tables: the line height over the size, the median of its one-line boxes
fitted to their text (``shape_fit.layout.tsv`` and ``shape_fit_rest.layout.tsv``; CAPTURING.md
section 2 items 145 and 148), which is the drawn pitch at zoom 400 and 200 (item 147); and the
first baseline below the box's top over the size, the median of the window pictures at zoom 400
and 200 (``shape_lines.layout.tsv``, items 147 and 148). Each is kept to four decimals.

For Windows (``_drawing_windows.py``) the same from Windows' captures (``windows/shape_fitted``,
``shape_fit_rest``, ``shape_lines`` and ``shape_lines_rest``; items 149 to 151), and the screen
at zoom 100 as captured at every whole and half point from 1 to 72 points
(``windows/shape_lines_sizes``, item 153): a size places by itself, not by its ppem (item 152).
"""

from __future__ import annotations

import statistics
import sys
from collections import defaultdict
from pathlib import Path

from capture.cli import checked

ROOT = Path(__file__).resolve().parents[1]
MODULE = ROOT / "src" / "xlformat" / "_drawing_mac.py"
WINDOWS_MODULE = MODULE.with_name("_drawing_windows.py")
CAPTURES = ROOT / "tests" / "captures"


def _rows(name: str) -> list[dict[str, str]]:
    with (CAPTURES / name).open(encoding="utf-8") as f:
        lines = [line.rstrip("\n").split("\t") for line in f if not line.startswith("#")]
    return [dict(zip(lines[0], line, strict=True)) for line in lines[1:]]


def faces(platform: str = "mac") -> dict[str, tuple[float, float]]:
    """Face -> (line height over the size, first baseline over the size)."""
    pitch: dict[str, list[float]] = defaultdict(list)
    first: dict[str, list[float]] = defaultdict(list)
    fits = ("shape_fit.layout.tsv", "shape_fit_rest.layout.tsv")
    lines = ("shape_lines.layout.tsv",)
    if platform == "windows":
        fits = ("windows/shape_fitted.layout.tsv", "windows/shape_fit_rest.layout.tsv")
        lines = ("windows/shape_lines.layout.tsv", "windows/shape_lines_rest.layout.tsv")
    for name in fits:
        for r in _rows(name):
            if r["form"] == "fit" and r["case"].startswith("lines1-") and r["style"] == "regular":
                pitch[r["face"]].append(float(r["height"]) / float(r["size"]))
    for r in (row for name in lines for row in _rows(name)):
        # two lines a box; item 154's ten-line boxes are evidence for the pitch, not this table
        if r["zoom"] in ("400", "200") and r["style"] == "regular" and "-lines" not in r["case"]:
            first[r["face"]].append(float(r["first_baseline"]) / float(r["size"]))
    return {
        face: (round(statistics.median(pitch[face]), 4), round(statistics.median(first[face]), 4))
        for face in sorted(pitch)
        if face in first
    }


def screen() -> dict[str, list[str]]:
    """Face -> per size of ``TABLE_SIZES``, ``first,pitch`` in pixels at zoom 100, or ``-``."""
    from capture.shape_lines import TABLE_SIZES

    found: dict[str, dict[float, str]] = defaultdict(dict)
    for r in _rows("windows/shape_lines_sizes.layout.tsv"):
        first, second = (int(b) for b in r["baselines_px"].split(","))
        found[r["face"]][float(r["size"])] = f"{first - int(r['top_px'])},{second - first}"
    return {
        face: [row.get(size, "-") for size in TABLE_SIZES] for face, row in sorted(found.items())
    }


def render_windows() -> str:
    from capture.shape_lines import TABLE_SIZES

    lines = [
        '"""Where Excel for Windows puts the lines of a text box, per face (generated).',
        "",
        "Written by ``capture/drawing_fit.py`` from the text boxes of CAPTURING.md section 2 items",
        "149 to 153; do not edit by hand. ``LINES`` holds per family the line height and the first",
        "baseline below the box's top, each over the size, as the file lays them out. ``SCREEN``",
        "holds per family, for each size of ``SIZES``, the first baseline below the box's top and",
        "the pitch in pixels at 96 dpi and zoom 100 (``first,pitch``), or ``-`` where not",
        "measured, separated by spaces.",
        '"""',
        "",
        "from __future__ import annotations",
        "",
        f"SIZES = ({TABLE_SIZES[0]:g}, {TABLE_SIZES[-1]:g}, 0.5)  # first, last, step",
        "",
        "LINES: dict[str, tuple[float, float]] = {",
    ]
    lines += [f'    "{f}": ({p}, {a}),' for f, (p, a) in faces("windows").items()]
    lines += ["}", "", "SCREEN: dict[str, str] = {"]
    for face, row in screen().items():
        lines.append(f'    "{face}": (')
        lines.extend(f'        "{" ".join(row[i : i + 12])} "' for i in range(0, len(row), 12))
        lines.append("    ),")
    lines.append("}")
    return "\n".join(lines) + "\n"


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
    for module, text in ((MODULE, render()), (WINDOWS_MODULE, render_windows())):
        if argv[0] == "write":
            module.write_text(text, encoding="utf-8")
        elif module.read_text(encoding="utf-8") != text:
            sys.exit(f"{module} differs from the captures: run write")


if __name__ == "__main__":
    main(checked(sys.argv[1:], __doc__, ("write", "check")))
