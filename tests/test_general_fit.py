"""What AutoFit gives numbers: ``general_fit`` (CAPTURING.md item 124).

Under the plain ``General`` format AutoFit counts every digit and the decimal point as wide as
the cell font's widest digit, and an exponent's minus as a plus; a leading minus and the ``E``
keep their advances. Under any other format, ``General;General`` and ``General" kg"`` included,
and in text, every character keeps its own advance, which is ``autofit_width`` of the text.
"""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

from xlformat import (
    Font,
    autofit_width,
    column_metrics_from_points,
    file_column_metrics,
    format_value,
    text_width,
)

CAPTURES = Path(__file__).parent / "captures"


def as_general(text: str, font: Font, platform: str) -> str:
    """The text whose ``autofit_width`` is a General number's: widest digits for its digits and
    point, a plus for its exponent's minus."""
    widest = max("0123456789", key=lambda c: text_width(c, font, platform=platform))
    digits = "".join(widest if c.isdigit() or c == "." else c for c in text)
    return digits.replace("E-", "E+")


def _font(label: str) -> Font:
    bold = label.endswith(" bold")
    face, size = label.removesuffix(" bold").rsplit(" ", 1)
    return Font(face, float(size), bold=bold)


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_every_column_is_excels(platform: str) -> None:
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    lines = (folder / "general_fit.layout.tsv").read_text(encoding="utf-8").splitlines()
    general = other = 0
    for line in [x for x in lines if not x.startswith("#")][1:]:
        normal_label, _, font_label, literal, fmt, width = line.split("\t")
        normal = _font(normal_label)
        font = normal if font_label == "-" else _font(font_label)
        value = ast.literal_eval(literal)
        text = format_value(value, fmt)
        plain = fmt == "General" and not isinstance(value, str)
        points = autofit_width(
            as_general(text, font, platform) if plain else text,
            font, normal_font=normal, platform=platform,
        )  # fmt: skip
        found = column_metrics_from_points(points, normal_font=normal, platform=platform)
        default = file_column_metrics(None, normal_font=normal, platform=platform)
        stored = default.file_width if width == "-" else float(width)
        assert found.file_width == stored, (platform, line)
        general += plain
        other += not plain
    assert (general, other) == (350, 190)
