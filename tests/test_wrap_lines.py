"""``wrap_lines`` against ``wrap_lines``, ``wrap_held``, ``wrap_capped`` and
``wrap_breaks`` (CAPTURING.md items 109, 110 and 131).

Each case is one wrapped cell alone in its row and column, its column set to a width, then wrap
turned on so that Excel refits the row at that width (the lines), then the column autofitted.
Every row is ``autofit_height`` of the cell, which counts ``wrap_lines``, and every AutoFit width
the widest line of ``wrap_lines(..., autofit=True)``, but the known deviations of QUIRKS.md,
counted here by group:

- ``narrow``: a column of two characters or fewer;
- ``capped``: AutoFit of an upright Calibri 11 cell whose row would pass 409.5 points (Windows,
  under the Aptos Narrow 12 Normal font: Excel 1 or 2 pixels wider; the Mac: 1 to 4 points
  narrower);
- ``breaks``: on the Mac, AutoFit of a text with a tab or a carriage return, a few points off;
- ``tall``: the Mac's rows within a few points of 409.5 (the row model 1 to 4 points over).
"""

from __future__ import annotations

from collections.abc import Iterator
from pathlib import Path

import pytest
from capture.face_fit_windows import large_widths, parse_label
from capture.wrap_fit import design_cases

from xlformat import (
    Font,
    RowCell,
    _autofit_rows,
    _measure,
    autofit_height,
    autofit_width,
    format_cell,
    wrap_lines,
)

CAPTURES = Path(__file__).parent / "captures"


@pytest.mark.parametrize("text", ["one two three four", "one\ttwo three\rfour five"])
@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_a_name_in_another_case_or_an_alias_wraps_as_its_face(platform: str, text: str) -> None:
    alias, face = ("Arial MT", "Arial") if platform == "mac" else ("Helv", "MS Sans Serif")
    for name, same in (("calibri", "Calibri"), ("COURIER NEW", "Courier New"), (alias, face)):
        found, expected = (
            wrap_lines(text, 9, (n, 12), normal_font=(n, 11), platform=platform)
            for n in (name, same)
        )
        assert found == expected
        if name == alias:
            continue  # its rows are not measured by the alias
        heights = {
            autofit_height(
                [RowCell(text, (n, 12), wrap=True, column_width=9)],
                normal_font=(n, 11),
                platform=platform,
            )
            for n in (name, same)
        }
        assert len(heights) == 1


def _rows(design: str, platform: str) -> list[dict[str, str]]:
    name = f"wrap_{design}.layout.tsv"
    path = CAPTURES / name if platform == "mac" else CAPTURES / "windows" / name
    lines = [
        x for x in path.read_text(encoding="utf-8").splitlines() if x and not x.startswith("#")
    ]
    header = lines[0].split("\t")
    return [dict(zip(header, x.split("\t"), strict=True)) for x in lines[1:]]


def _group(design: str, platform: str, what: str, width: float, font: str) -> str:
    if width <= 2.0:
        return "narrow"
    if design == "capped" and what == "autofit" and font == "Calibri 11":
        return "capped"
    if design == "capped" and what == "rows" and platform == "mac":
        return "tall"
    if design == "breaks" and what == "autofit" and platform == "mac":
        return "breaks"
    return "unexplained"


def misses(design: str, platform: str) -> tuple[int, dict[str, int]]:
    """(checks matched, misses counted by group)."""
    matched, groups = 0, dict.fromkeys(("narrow", "capped", "breaks", "tall", "unexplained"), 0)
    cases = design_cases(design)
    for row in _rows(design, platform):
        name, size = row["normal_font"].rsplit(" ", 1)
        normal = Font(name, float(size))
        case = cases[int(row["case"])]
        font = (
            None
            if case.font is None
            else Font(case.font.name, case.font.size, case.font.bold, case.font.italic)
        )
        cell = RowCell(case.text, font, wrap=True, column_width=case.width)
        height = autofit_height([cell], normal_font=normal, platform=platform)
        lines = wrap_lines(
            case.text, case.width, font, normal_font=normal, platform=platform, autofit=True
        )
        fit = max(line.width for line in lines)
        for what, ok in (("rows", height == float(row["row_height"])),
                         ("autofit", fit == float(row["fit_points"]))):  # fmt: skip
            if ok:
                matched += 1
            else:
                groups[_group(design, platform, what, case.width, case.label)] += 1
    return matched, {k: v for k, v in groups.items() if v}


# (checks matched, misses by group)
EXPECTED = {
    # known deviation: A column of two characters or fewer
    ("lines", "mac"): (387, {"narrow": 1}),
    ("lines", "windows"): (388, {}),
    ("held", "mac"): (960, {}),
    ("held", "windows"): (960, {}),
    # known deviation: AutoFit of a wrapped text holding a tab or a carriage return on the Mac
    ("breaks", "mac"): (751, {"breaks": 17}),
    ("breaks", "windows"): (768, {}),
    # known deviation: AutoFit of a wrapped, accented text in italic under 8 points on Windows
    ("small", "windows"): (719, {"unexplained": 1}),
    # known deviation: AutoFit of a cell whose row would pass 409.5 points
    # known deviation: The Mac's rows within a few points of the maximum
    ("capped", "mac"): (558, {"capped": 22, "tall": 8}),
    # known deviation: AutoFit of a cell whose row would pass 409.5 points
    ("capped", "windows"): (577, {"capped": 11}),
}


@pytest.mark.parametrize(("design", "platform"), sorted(EXPECTED))
def test_wrap_lines_are_excels(design: str, platform: str) -> None:
    assert misses(design, platform) == EXPECTED[design, platform]


def _large() -> Iterator[tuple[Font, Font, dict[str, str], bool]]:
    """Each row of ``wrap_large``: its Normal font, its font, and whether both widths match."""
    for row in _rows("large", "windows"):
        (name, size, _), (family, points, style) = map(
            parse_label, (row["normal_font"], row["font"])
        )
        normal, font = Font(name, size), Font(family, points, "bold" in style, "italic" in style)
        width = float(row["width"])
        cell = RowCell(row["text"], font, wrap=True, column_width=width)
        try:
            height = autofit_height([cell], normal_font=normal, platform="windows")
            lines = wrap_lines(row["text"], width, font, normal_font=normal, autofit=True)
        except LookupError:
            continue
        fit = max(line.width for line in lines)
        yield (
            normal,
            font,
            row,
            (height, fit) == (float(row["row_height"]), float(row["fit_points"])),
        )


def test_wrap_lines_past_24_points_on_windows() -> None:
    """``wrap_large`` (item 170): every case of the seven families that answer."""
    found = list(_large())
    assert all(ok for *_, ok in found)
    assert {font.name for _, font, *_ in found} == _autofit_rows._WIDE_FAMILIES
    assert len(found) == 2508
    for size, known in ((72.5, "Calibri"), (24.5, "Arial")):
        with pytest.raises(LookupError, match="its lines are captured to ppem"):
            wrap_lines("one two", 20, (known, size))


def test_every_family_past_24_points_wraps_by_the_same_rule(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """With the advances and overhangs captured past 24 points every case at their ppems matches."""
    tables, overhangs = large_widths()
    advances, overhang = _measure._advances, _measure._windows_overhang
    ppem = _measure._windows_ppem
    monkeypatch.setattr(
        _measure, "_advances",
        lambda name, size, style="regular": tables.get((name, style, ppem(size)))
        or advances(name, size, style),
    )  # fmt: skip
    monkeypatch.setattr(
        _measure, "_windows_overhang",
        lambda name, style, p: overhangs.get((name, style, p), overhang(name, style, p)),
    )  # fmt: skip
    monkeypatch.setattr(_autofit_rows, "_measured_widths", lambda font, platform: None)
    caches = [
        f for module in (_measure, _autofit_rows) for f in vars(module).values()
        if hasattr(f, "cache_clear")
    ]  # fmt: skip
    for f in caches:
        f.cache_clear()
    _measure._RESOLVED.clear()
    try:
        matched = [
            ok for _, font, _, ok in _large()
            if (font.name, font._table_style, ppem(font.size)) in tables
        ]  # fmt: skip
    finally:
        for f in caches:
            f.cache_clear()
        _measure._RESOLVED.clear()
    assert all(matched)
    assert len(matched) == 5588


@pytest.mark.parametrize("platform", ["mac", "windows"])
@pytest.mark.parametrize(
    ("design", "checks"), [("buttons", 174), ("numbers", 170), ("bare_buttons", 164)]
)
def test_buttons_numbers_and_wrap(design: str, checks: int, platform: str) -> None:
    # CAPTURING.md item 133: a text's widest line and the button; a number or a date on one line,
    # without the button, General's digits widened only where the cell does not wrap
    cases = design_cases(design)
    rows = _rows(design, platform)
    assert len(rows) == checks
    for row in rows:
        name, size = row["normal_font"].rsplit(" ", 1)
        normal = Font(name, float(size))
        case = cases[int(row["case"])]
        font = normal if case.font is None else Font(case.font.name, case.font.size)
        wrap_at = None if design == "bare_buttons" else case.width
        if case.number is None:
            got = autofit_width(
                case.text, font, normal_font=normal, platform=platform, drop_down=True,
                wrap_at=wrap_at,
            )  # fmt: skip
        else:
            general = case.text == "General"
            got = autofit_width(
                format_cell(case.number, case.text, platform=platform).autofit_text,
                font,
                normal_font=normal,
                platform=platform,
                drop_down=general,  # ignored for a General number
                general_number=general,
                wrap_at=wrap_at if general else None,
            )
        assert got == float(row["fit_points"]), (row["normal_font"], case)
