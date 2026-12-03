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
    assert measured > 0
    assert raised > 0


def test_the_table_module_is_what_the_captures_give() -> None:
    path = substitutes.TABLE_PATH
    assert path.read_text(encoding="utf-8") == substitutes.render_table()


def test_font_substitutes() -> None:
    assert xlformat.font_substitutes(platform="mac") == {"Arial MT": "Arial", "Helv": "Helvetica"}
    # MS Sans Serif and the other names the Mac lacks are drawn by the rule (fallback_font)
    assert "MS Sans Serif" not in _substitutes.MAC
    assert xlformat.font_substitutes(platform="windows") == {
        k: v for k, v in _substitutes.WINDOWS.items() if k != v
    }


# what the rule cannot see: Font carries no charset (a symbol or Shift-JIS charset draws a face
# not measured here), and CG Times with no family class draws as Times New Roman on Windows
EXCEPTIONS = ("charset 2]", "charset 128]", "CG Times 11 [family 0]", "CG Times 11 bold [family 0]")


@pytest.mark.parametrize("group", GROUPS)
def test_fallback_font_draws_every_captured_font(group: str) -> None:
    platform = "windows" if group.endswith("_windows") else "mac"
    drawn = raised = 0
    misses = []
    for path in _files(group):
        normal, widths = substitutes.read_widths(path)
        name, size = normal.rsplit(" ", 1)
        try:
            normal_font = xlformat.fallback_font((name, float(size)), platform=platform)
        except LookupError:
            continue  # a Normal font Excel draws as a face not measured here
        for (label, text), points in widths.items():
            if not text.strip() or label.endswith(EXCEPTIONS):
                continue
            face, size_, bold, italic = substitutes._parse_label(label)
            family = substitutes._family(label) if "[family" in label else 2
            font = xlformat.Font(face, size_, bold, italic, family=family)
            try:
                drawn_font = xlformat.fallback_font(font, platform=platform)
            except LookupError:
                raised += 1
                continue
            drawn += 1
            got = xlformat.autofit_width(
                text, drawn_font, normal_font=normal_font, platform=platform
            )
            if got != points:
                misses.append((path.name, label, text, points, got))
    assert not misses, misses[:5]
    assert drawn > 0


def test_fallback_font_raises_where_excel_draws_an_unmeasured_face() -> None:
    for font in (xlformat.Font("Foo", 11, italic=True), xlformat.Font("Geneva", 11)):
        with pytest.raises(LookupError):
            xlformat.fallback_font(font, platform="mac")
    with pytest.raises(ValueError, match="family"):
        xlformat.Font("Foo", 11, family=15)


def test_fallback_font_by_platform() -> None:
    mac = [xlformat.fallback_font(("Foo", 11), platform="mac")]
    bold = xlformat.Font("MS Sans Serif", 10, bold=True)
    mac.append(xlformat.fallback_font(bold, platform="mac"))
    assert [f.name for f in mac] == ["Times New Roman", "Helvetica"]
    win = {
        family: xlformat.fallback_font(
            xlformat.Font("Foo", 11, family=family), platform="windows"
        ).name
        for family in (None, 0, 1, 2, 3, 4, 5, 9)
    }
    assert win == {
        None: "Arial",
        0: "Arial",
        1: "Times New Roman",
        2: "Arial",
        3: "Courier New",
        4: "Arial",
        5: "Arial",
        9: "Arial",
    }
    calibri = xlformat.Font("Calibri", 11, True, family=2)
    assert xlformat.fallback_font(calibri, platform="windows") == calibri
