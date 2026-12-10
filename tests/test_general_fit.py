"""What AutoFit gives numbers: ``general_fit`` (CAPTURING.md item 124).

Under the plain ``General`` format AutoFit counts every digit and the decimal point as wide as
the cell font's widest digit, and an exponent's minus as a plus; a leading minus and the ``E``
keep their advances. Under any other format, ``General;General`` and ``General" kg"`` included,
and in text, every character keeps its own advance. ``autofit_width`` takes the first as
``general_number=True``.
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
)

CAPTURES = Path(__file__).parent / "captures"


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
            text,
            font, normal_font=normal, platform=platform, general_number=plain,
        )  # fmt: skip
        found = column_metrics_from_points(points, normal_font=normal, platform=platform)
        default = file_column_metrics(None, normal_font=normal, platform=platform)
        stored = default.file_width if width == "-" else float(width)
        assert found.file_width == stored, (platform, line)
        general += plain
        other += not plain
    assert (general, other) == (350, 190)
