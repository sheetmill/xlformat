"""What Excel measures a face it may lack as (CAPTURING.md section 2 item 97).

Every cell font of the substitution and fallback captures, on both platforms, either measures
exactly as captured or raises ``LookupError`` where the tables give no face; and
``src/xlformat/_substitutes.py`` is what ``capture/substitutes.py fit`` writes from them.
"""

from __future__ import annotations

import pytest

import xlformat
from capture import substitutes
from xlformat import _substitutes

GROUPS = ("substitutes", "fallback", "substitutes_windows", "fallback_windows")


def _files(group: str) -> list:
    folder = substitutes.WINDOWS_DIR if group.endswith("_windows") else substitutes.MAC_DIR
    return [next(folder.glob(f"{name}.measure.tsv*")) for name in substitutes._suite_names(group)]


@pytest.mark.parametrize("group", GROUPS)
def test_every_captured_font_measures_as_captured_or_raises(group: str) -> None:
    platform = "windows" if group.endswith("_windows") else "mac"
    measured = raised = 0
    misses = []
    for path in _files(group):
        normal, widths = substitutes.read_widths(path)
        name, size = normal.rsplit(" ", 1)
        normal_font = xlformat.Font(name, float(size))
        for (label, text), points in widths.items():
            if not text.strip():
                continue  # autofit gives a run of spaces no glyph width
            face, size_, bold, italic = substitutes._parse_label(label)
            font = xlformat.Font(face, size_, bold, italic)
            try:
                got = xlformat.autofit_width(text, font, normal_font=normal_font, platform=platform)
            except LookupError:
                raised += 1
                continue
            measured += 1
            if got != points:
                misses.append((path.name, label, text, points, got))
    assert not misses, misses[:5]
    assert measured > 0 if platform == "mac" else measured == 0
    assert raised > 0


def test_the_table_module_is_what_the_captures_give() -> None:
    path = substitutes.TABLE_PATH
    assert path.read_text(encoding="utf-8") == substitutes.render_table()


def test_font_substitutes() -> None:
    mac = xlformat.font_substitutes(platform="mac")
    assert mac == {
        "Arial MT": "Arial",
        "Helv": "Helvetica",
        **dict.fromkeys(_substitutes.MAC_ABSENT, "Times New Roman"),
    }
    assert "MS Sans Serif" in _substitutes.MAC_ABSENT
    assert xlformat.font_substitutes(platform="windows") == {}


def test_absent_names_measure_by_style_on_the_mac() -> None:
    text = "Total: 1,234.56"
    for name in _substitutes.MAC_ABSENT:
        for bold, face in ((False, "Times New Roman"), (True, "Helvetica")):
            got = xlformat.text_width(text, xlformat.Font(name, 13, bold), platform="mac")
            assert got == xlformat.text_width(text, xlformat.Font(face, 13, bold), platform="mac")
        with pytest.raises(LookupError):
            xlformat.text_width(text, xlformat.Font(name, 13, italic=True), platform="mac")
