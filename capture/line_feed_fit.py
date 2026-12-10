"""Write ``src/xlformat/_line_feeds_windows.py``: what Excel for Windows measures line breaks as.

    uv run python -m capture.line_feed_fit write
    uv run python -m capture.line_feed_fit check    # fail when the module is not what they give

Each text of the ``line_feed_faces`` suites is three ``m`` with a line feed in a cell of a face in a
Calibri 11 workbook, autofitted: the line feed's width is the one that gives the column, long-text
bonus included (CAPTURING.md section 2 item 129). It is whole pixels, one for each ppem from 11 to
32; that of the face's box for a character it lacks, by its size. ``carriage_return_faces`` gives a
carriage return's width alike, written where it is not the line feed's. Drives nothing.
"""

from __future__ import annotations

import ast
import sys
from pathlib import Path

from capture.cases import CARRIAGE_RETURN_STYLES, LINE_FEED_STYLES
from capture.cli import checked

ROOT = Path(__file__).resolve().parents[1]
CAPTURES = ROOT / "tests" / "captures" / "windows"
OUT = ROOT / "src" / "xlformat" / "_line_feeds_windows.py"
HEAD = '''"""The pixels Excel for Windows gives a text's line breaks and tabs, for each ppem.

Written by ``capture/line_feed_fit.py`` from the ``line_feed_faces`` and ``carriage_return_faces``
captures (CAPTURING.md section 2 item 129); do not edit.
"""

from __future__ import annotations

# a line feed or a tab, by family and style, in the order of _faces_windows.PPEMS
LINE_FEEDS: dict[tuple[str, str], str] = {
'''


def widths(styles: dict[str, tuple[bool, bool]], text: str) -> dict[tuple[str, str], list[int]]:
    """Each face's line break at each measured ppem, solved from the suites' cells of ``text``."""
    from xlformat import Font
    from xlformat._faces_windows import PPEMS
    from xlformat._measure import (
        autofit_advances,
        autofit_bonus,
        autofit_width,
        digit_width,
        font_overhang,
    )
    from xlformat._platform import Platform

    normal = Font("Calibri", 11)
    platform = Platform.WINDOWS
    bonus_digit = round(digit_width(normal, platform=platform) * platform.scale)
    out: dict[tuple[str, str], dict[int, int]] = {}
    for suite, (bold, italic) in styles.items():
        lines = (CAPTURES / f"{suite}.measure.tsv").read_text(encoding="utf-8").splitlines()
        for line in [x for x in lines if not x.startswith("#")][1:]:
            _, value, _, _, points, label = line.split("\t")
            if ast.literal_eval(value) != text:
                continue
            face, size = label.replace(" bold", "").replace(" italic", "").rsplit(" ", 1)
            font = Font(face, float(size), bold=bold, italic=italic)
            got = round(float(points) * platform.scale)
            reach = autofit_advances("mmm", font, normal, platform)
            plain = round(autofit_width("mmm", font, normal_font=normal, platform=platform) / 0.75)
            base = plain - autofit_bonus(reach, bonus_digit, platform)
            fits = [w for w in range(80) if base + w + autofit_bonus(
                reach + w, bonus_digit, platform) == got]  # fmt: skip
            assert len(fits) == 1, (label, fits)
            assert font_overhang(font, platform) >= 0
            style = " ".join(w for w, on in (("bold", bold), ("italic", italic)) if on)
            ppem = int(float(size) * 4 / 3 + 0.5)
            out.setdefault((face, style or "regular"), {})[ppem] = fits[0]
    for key, found in out.items():
        assert tuple(sorted(found)) == tuple(PPEMS), key
    return {key: [found[p] for p in PPEMS] for key, found in sorted(out.items())}


def rows(found: dict[tuple[str, str], list[int]]) -> str:
    """A table's lines."""
    out = []
    for (face, style), row in found.items():
        key, value = f'    ("{face}", "{style}"): ', f'"{" ".join(map(str, row))}"'
        line = f"{key}{value},\n"
        out.append(line if len(line) <= 101 else f"{key}(\n        {value}\n    ),\n")
    return "".join(out)


def text() -> str:
    """The module's source."""
    feeds = widths(LINE_FEED_STYLES, "mm\nm")
    returns = widths(CARRIAGE_RETURN_STYLES, "mm\rm")
    other = {key: row for key, row in returns.items() if row != feeds[key]}
    return (
        f"{HEAD}{rows(feeds)}}}\n"
        "# a carriage return where it is not the line feed's\n"
        f"CARRIAGE_RETURNS: dict[tuple[str, str], str] = {{\n{rows(other)}}}\n"
    )


def main(argv: list[str]) -> None:
    action = checked(argv, __doc__, ("write", "check"))[0]
    if action == "write":
        OUT.write_text(text(), encoding="utf-8")
        print(OUT)
    elif OUT.read_text(encoding="utf-8") != text():
        sys.exit(f"{OUT.name} is not what the captures give")


if __name__ == "__main__":
    main(sys.argv[1:])
