"""What Excel's autofit measures line breaks as, in every measured face (CAPTURING.md item 129)."""

from __future__ import annotations

import ast
from pathlib import Path

import pytest
from capture.cases import CARRIAGE_RETURN_STYLES, LINE_FEED_STYLES

from capture import line_feed_fit
from xlformat import Font, text_width
from xlformat._measure import autofit_unbroken, resolve_font
from xlformat._platform import Platform

CAPTURES = Path(__file__).parent / "captures"
SUITES = {
    **{name: (Font("Calibri", 11), style) for name, style in LINE_FEED_STYLES.items()},
    **{name: (Font("Calibri", 11), style) for name, style in CARRIAGE_RETURN_STYLES.items()},
    "line_breaks": (Font("Calibri", 11), (False, False)),
    "line_breaks_aptos_narrow": (Font("Aptos Narrow", 12), (False, False)),
}


@pytest.mark.parametrize(("platform", "count"), [("mac", 4792), ("windows", 4836)])
def test_every_autofit_width_is_excels(platform: str, count: int) -> None:
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    p = Platform.MAC if platform == "mac" else Platform.WINDOWS
    seen = 0
    for suite, (normal, (bold, italic)) in SUITES.items():
        lines = (folder / f"{suite}.measure.tsv").read_text(encoding="utf-8").splitlines()
        rows = [x.split("\t") for x in lines if not x.startswith("#")][1:]
        for _, value, _, _, points, *label in rows:
            font = normal
            if label and label[0]:
                face, size = (
                    label[0].replace(" bold", "").replace(" italic", "").rsplit(" ", 1)
                )  # fmt: skip
                if platform == "mac" and face == "MS Sans Serif":
                    continue  # a name the Mac has no face for
                font = resolve_font(Font(face, float(size), bold, italic), p)
            text = ast.literal_eval(value)
            assert autofit_unbroken(text, font, normal, p) == float(points), (suite, label, text)
            seen += 1
    assert seen == count


def test_the_windows_table_is_what_the_captures_give() -> None:
    assert line_feed_fit.OUT.read_text(encoding="utf-8") == line_feed_fit.text()


def test_text_width_of_a_break() -> None:
    def breaks(face: str, platform: str) -> list[float]:
        return [text_width(c, (face, 12), platform=platform) for c in (" ", "\n", "\t", "\r")]

    assert breaks("Calibri", "mac") == [3.0, 3.0, 3.0, 0.0]
    assert breaks("Calibri", "windows") == [3.0, 6.0, 6.0, 0.0]
    assert breaks("Verdana", "mac") == [4.0, 4.0, 4.0, 4.0]
    assert breaks("Verdana", "windows") == [4.5, 12.0, 12.0, 12.0]
