"""Where Excel puts the lines of a text box, per face, from its captures.

    uv run python -m capture.drawing_fit write    # src/xlformat/_drawing_mac.py and _windows
    uv run python -m capture.drawing_fit check    # fail if that module differs

Per face of the Mac's tables, three values over the size, the pitch kept to five decimals (ten
lines add its rounding nine times) and the others to four:

- the line pitch: the median line height of the face's one-line boxes fitted to their text
  (``shape_fit.layout.tsv`` and ``shape_fit_rest.layout.tsv``; CAPTURING.md section 2 items 145
  and 148) over 1.0097, the factor by which a fitted box is stored larger than its text, in
  height as in width (item 154: ten lines at zoom 200 lie that pitch apart);
- the first baseline below the box's top as zoom 400 and 200 show it, the median of the window
  pictures (``shape_lines.layout.tsv``, items 147 and 148);
- the first baseline from which Excel places the lines at zoom 100: of the values to four
  decimals, the one placing the most captured zoom-100 baselines by the rule of items 156 and
  159 (the box's top snapped to the nearest device pixel, a half down, then each baseline on
  the grid line nearest the first baseline plus the line's pitches, a half up, the grid a whole
  point on the Mac and a pixel on Windows, from the row's top as item 159 places it), the middle
  of the longest run of such values. A face Excel draws alike on both platforms (the same pitch,
  item 150) takes one value for both when that value places each platform's rows as well as the
  platform's own best value does; Helvetica on Windows is drawn as Arial (items 150 and 151) and
  fitted with it.

For Windows (``_drawing_windows.py``) the same from Windows' captures (``windows/shape_fitted``,
``shape_fit_rest``, ``shape_lines`` and ``shape_lines_rest``; items 149 to 151), and the zoom-100
rows of ``windows/shape_lines``, ``shape_lines_rest``, ``shape_lines_ppem``,
``shape_lines_sizes``, ``shape_lines_multi`` and ``shape_lines_offsets`` (items 149 and 151 to
154 and 156).
"""

from __future__ import annotations

import math
import re
import statistics
import sys
from bisect import bisect_right
from collections import defaultdict
from pathlib import Path

from capture.cli import checked

ROOT = Path(__file__).resolve().parents[1]
MODULE = ROOT / "src" / "xlformat" / "_drawing_mac.py"
WINDOWS_MODULE = MODULE.with_name("_drawing_windows.py")
CAPTURES = ROOT / "tests" / "captures"
STORED = 1.0097  # a fitted box's stored size over its text's (items 145 and 154)

# device pixels a point at zoom 100 (the Mac's captures at display scale 2) and the line grid
PIXELS = {"mac": 2.0, "windows": 4 / 3}
GRID = {"mac": 1.0, "windows": 0.75}

SCREEN_FILES = {
    "mac": ("shape_lines.layout.tsv",),
    "windows": tuple(
        f"windows/shape_lines{part}.layout.tsv"
        for part in ("", "_rest", "_ppem", "_sizes", "_multi", "_offsets")
    ),
}
DRAWN_AS = {("windows", "Helvetica"): "Arial"}  # items 150 and 151


def _rows(name: str) -> list[dict[str, str]]:
    with (CAPTURES / name).open(encoding="utf-8") as f:
        lines = [line.rstrip("\n").split("\t") for line in f if not line.startswith("#")]
    return [dict(zip(lines[0], line, strict=True)) for line in lines[1:]]


def offset(case: str) -> float:
    """A case's text box top below its row's top, in points (item 156's ``-off`` cases)."""
    found = re.search(r"-off([0-9.]+)$", case)
    return float(found.group(1)) if found else 0.0


def layout(platform: str = "mac") -> dict[str, tuple[float, float]]:
    """Face -> (line pitch over the size, first baseline at zoom 400 and 200 over the size)."""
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
        face: (
            round(statistics.median(pitch[face]) / STORED, 5),
            round(statistics.median(first[face]), 4),
        )
        for face in sorted(pitch)
        if face in first
    }


def screen_rows(platform: str) -> list[tuple[str, float, float, list[int]]]:
    """(face, size, box offset, baselines in pixels below the row's top) at zoom 100, upright."""
    out = []
    for name in SCREEN_FILES[platform]:
        for r in _rows(name):
            if r["zoom"] == "100" and r["style"] == "regular":
                top = int(r["top_px"])
                baselines = [int(b) - top for b in r["baselines_px"].split(",")]
                out.append((r["face"], float(r["size"]), offset(r["case"]), baselines))
    return out


def _hits(
    platform: str, pitch: float, size: float, box_offset: float, baselines: list[int]
) -> list[tuple[float, float]]:
    """For each baseline, the first-baseline coefficients that place it: ``[low, high)``."""
    px, grid = PIXELS[platform], GRID[platform]
    top = math.ceil(box_offset * px - 0.5)  # the nearest pixel, a half down
    out = []
    for k, b in enumerate(baselines):
        # these views have the row at the window's top, where the reference rectangle is drawn a
        # grid step lower against the text than under a sheet gridline (item 159): from the
        # row's top, each baseline lies one grid step further down
        steps = (b - top) / (grid * px) + 1
        if steps != int(steps):
            continue  # off the line grid: no coefficient places it
        # floor((a * size + k * pitch * size) / grid + 0.5) == steps
        low = (grid * (steps - 0.5) - k * pitch * size) / size
        out.append((low, low + grid / size))
    return out


def _placed(ranges: list[tuple[float, float]], value: float) -> int:
    return sum(low <= value < high for low, high in ranges)


def _best(ranges: list[tuple[float, float]]) -> float:
    """The four-decimal value placing the most baselines; the middle of the longest tie."""
    lows = sorted(low for low, _ in ranges)
    highs = sorted(high for _, high in ranges)
    first, last = math.ceil(lows[0] * 10_000), math.floor(highs[-1] * 10_000)
    cover = [
        bisect_right(lows, k / 10_000) - bisect_right(highs, k / 10_000)
        for k in range(first, last + 1)
    ]
    most = max(cover)
    run = longest = (0, 0)  # (start, length) in steps from first
    for k, placed in enumerate(cover):
        run = (run[0] if run[1] and placed == most else k, run[1] + 1 if placed == most else 0)
        longest = max(longest, run, key=lambda r: r[1])
    return (first + longest[0] + (longest[1] - 1) // 2) / 10_000


def screen() -> dict[str, dict[str, float]]:
    """Platform -> face -> first baseline at zoom 100 over the size, fitted by item 156's rule.

    A face drawn alike on both platforms takes one value when it places every platform's rows as
    well as that platform's own best value does; otherwise each platform keeps its own.
    """
    tables = {platform: layout(platform) for platform in PIXELS}
    groups: dict[tuple[str, float], list[tuple[str, str]]] = defaultdict(list)
    for platform, table in tables.items():
        for face, (pitch, _) in table.items():
            drawn = DRAWN_AS.get((platform, face), face)
            same = [key for key in groups if key[0] == drawn and abs(key[1] - pitch) < 0.001]
            groups[same[0] if same else (drawn, pitch)].append((platform, face))
    rows = {platform: screen_rows(platform) for platform in PIXELS}
    out: dict[str, dict[str, float]] = {platform: {} for platform in PIXELS}
    for members in groups.values():
        ranges = {
            member: [
                hit
                for row_face, size, box_offset, baselines in rows[member[0]]
                if row_face == member[1]
                for hit in _hits(
                    member[0], tables[member[0]][member[1]][0], size, box_offset, baselines
                )
            ]
            for member in members
        }
        own = {member: _best(found) for member, found in ranges.items()}
        shared = _best([hit for found in ranges.values() for hit in found])
        for platform, face in ranges:
            alike = all(_placed(r, shared) == _placed(r, own[m]) for m, r in ranges.items())
            out[platform][face] = shared if alike else own[(platform, face)]
    return out


def faces(platform: str = "mac") -> dict[str, tuple[float, float, float]]:
    """Face -> (line pitch, first baseline at zoom 400 and 200, at zoom 100), over the size."""
    first_100 = screen()[platform]
    return {face: (p, a, first_100[face]) for face, (p, a) in layout(platform).items()}


def render(platform: str = "mac") -> str:
    name, items = (
        ("Mac", "145, 147, 148, 154 and 156")
        if platform == "mac"
        else (
            "Windows",
            "149 to 154 and 156",
        )
    )
    lines = [
        f'"""Where Excel for {name} puts the lines of a text box, per face (generated).',
        "",
        "Written by ``capture/drawing_fit.py`` from the text boxes of CAPTURING.md section 2",
        f"items {items}; do not edit by hand.",
        "``LINES`` holds per family, each over the size: the line pitch (a fitted box's line",
        "height over 1.0097), the first baseline below the box's top as zoom 400 and 200 show",
        "it, and the first baseline from which Excel places the lines at zoom 100",
        "(``drawing_baselines``).",
        '"""',
        "",
        "from __future__ import annotations",
        "",
        "LINES: dict[str, tuple[float, float, float]] = {",
    ]
    lines += [f'    "{f}": ({p}, {a}, {s}),' for f, (p, a, s) in faces(platform).items()]
    lines.append("}")
    return "\n".join(lines) + "\n"


def main(argv: list[str]) -> None:
    for module, platform in ((MODULE, "mac"), (WINDOWS_MODULE, "windows")):
        text = render(platform)
        if argv[0] == "write":
            module.write_text(text, encoding="utf-8")
        elif module.read_text(encoding="utf-8") != text:
            sys.exit(f"{module} differs from the captures: run write")


if __name__ == "__main__":
    main(checked(sys.argv[1:], __doc__, ("write", "check")))
