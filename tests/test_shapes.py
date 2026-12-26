"""Text in shapes against CAPTURING.md section 2 items 145 to 159, both platforms: widths and
kerning (``layout="drawing"``, ``kerning``), the line tables and ``vertical_metrics``' layout
values, and where ``drawing_baselines`` places the lines at zoom 100."""

from __future__ import annotations

import gzip
import math
from pathlib import Path

import pytest

import xlformat
from capture import drawing_fit, kern_fit, shape_fit

CAPTURES = Path(__file__).parent / "captures"
STORED = 1.0097  # a fitted box's stored size over its text's (item 145)
RELATIVE = 0.0008  # item 145's rows lie between 1.0092 and 1.0105 times the text


def _rows(path: Path) -> list[dict[str, str]]:
    opener = gzip.open if path.suffix == ".gz" else open
    with opener(path, "rt", encoding="utf-8") as f:
        lines = [line.rstrip("\n").split("\t") for line in f if not line.startswith("#")]
    return [dict(zip(lines[0], line, strict=True)) for line in lines[1:]]


def _font(row: dict[str, str]) -> xlformat.Font:
    style = row["style"]
    return xlformat.Font(
        row["face"], float(row["size"]), bold="bold" in style, italic="italic" in style
    )


FITTED = [
    ("mac", r)
    for r in _rows(CAPTURES / "shape_fit.layout.tsv")
    if r["form"] == "fit" and r["group"] in ("width", "kern")
] + [
    ("windows", r)
    for r in _rows(CAPTURES / "windows" / "shape_fitted.layout.tsv")
    if r["group"] in ("width", "kern") and r["face"] != "MS Sans Serif"
]


@pytest.mark.parametrize(
    ("platform", "row"), FITTED, ids=lambda x: x if isinstance(x, str) else x["case"]
)
def test_a_fitted_box_is_its_texts_drawing_width(platform: str, row: dict[str, str]) -> None:
    kerning = None if row["kern"] == "-" else float(row["kern"])
    width = xlformat.text_width(
        row["text"], _font(row), platform=platform, layout="drawing", kerning=kerning
    )
    assert float(row["width"]) / (width * STORED) == pytest.approx(1, abs=RELATIVE)


def test_a_wrapped_box_breaks_at_the_drawing_width() -> None:
    for row in _rows(CAPTURES / "shape_fit.layout.tsv"):
        if row["form"] != "fit" or row["group"] != "break":
            continue
        font, wrap = _font(row), float(row["wrap_width"])
        lines = round(float(row["height"]) / _one_line(row))
        width = xlformat.text_width(row["text"], font, platform="mac", layout="drawing")
        assert (lines == 1) == (width <= wrap), row["case"]
        if row["case"].startswith("break-next"):
            # the line's words fit or not by a tenth of a point; the space before the next word
            # takes no room, so the words that fit stay on the first of two lines
            assert float(row["height"]) == pytest.approx(2 * _one_line(row), abs=0.01)


def _one_line(row: dict[str, str]) -> float:
    plain = row["case"].replace("break-next", "break").replace("-0.1", "+0.1")
    for other in _rows(CAPTURES / "shape_fit.layout.tsv"):
        if other["form"] == "fit" and other["case"] == plain:
            return float(other["height"])
    raise AssertionError(plain)


@pytest.mark.parametrize("platform", ["mac", "windows"])
@pytest.mark.parametrize("index", [0, 1, 2])
def test_every_kerned_pair_is_the_capture(platform: str, index: int) -> None:
    rows = _rows(kern_fit.CAPTURED[platform][index])
    width = {(r["face"], r["style"], r["text"], r["kern"]): float(r["width"]) for r in rows}
    for face, style, text, kern in width:
        if kern != "12" or len(text) != 2:  # the longer texts add up in kern_fit, to a unit
            continue
        font = xlformat.Font(face, shape_fit.PAIR_SIZE, "bold" in style, "italic" in style)
        kerned = width[(face, style, text, "12")] - width[(face, style, text, "-")]
        ours = xlformat.text_width(
            text, font, platform=platform, layout="drawing", kerning=12
        ) - xlformat.text_width(text, font, platform=platform, layout="drawing")
        assert ours * STORED == pytest.approx(kerned, abs=0.01), (face, style, text)


def test_glyph_widths_add_up_to_the_width() -> None:
    font = xlformat.Font("Arial", 14)
    text = "AVATAR WAVY, To."
    each = xlformat.glyph_widths(text, font, platform="mac", layout="drawing", kerning=12)
    whole = xlformat.text_width(text, font, platform="mac", layout="drawing", kerning=12)
    assert sum(each) == pytest.approx(whole)


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_numbers_kern_from_the_size(platform: str) -> None:
    def kerned(text: str, face: str, size: float) -> float:
        font = xlformat.Font(face, size)
        plain = xlformat.text_width(text, font, platform=platform, layout="drawing")
        return plain - xlformat.text_width(
            text, font, platform=platform, layout="drawing", kerning=12
        )

    assert kerned("1,111", "Arial", 12) == pytest.approx(2 * 152 * 12 / 2048)  # 11 twice
    assert kerned("7,500", "Tahoma", 16) == pytest.approx(150 * 16 / 2048)
    assert kerned("-1", "Aptos Narrow", 12) == pytest.approx(138 * 12 / 2048)
    assert kerned("1,111", "Arial", 11) == 0.0
    assert kerned("AVATAR 1,234.56", "Georgia", 14) == 0.0  # Georgia kerns no pair


def test_kerning_applies_from_its_size() -> None:
    small = xlformat.Font("Arial", 11)
    plain = xlformat.text_width("AV", small, platform="mac", layout="drawing")
    assert xlformat.text_width("AV", small, platform="mac", layout="drawing", kerning=12) == plain


def test_kerning_in_a_face_not_measured_raises_only_where_it_applies() -> None:
    small, large = (xlformat.Font("Georgia", size, italic=True) for size in (11, 14))
    xlformat.text_width("AV", small, platform="mac", layout="drawing", kerning=12)
    with pytest.raises(LookupError, match="kerning is measured in"):
        xlformat.text_width("AV", large, platform="mac", layout="drawing", kerning=12)


def test_the_keywords_are_checked() -> None:
    with pytest.raises(ValueError, match="layout"):
        xlformat.text_width("A", layout="shape")
    with pytest.raises(ValueError, match="kerning"):
        xlformat.text_width("A", kerning=12)
    with pytest.raises(ValueError, match="line break"):
        xlformat.text_width("A\nB", platform="mac", layout="drawing")
    with pytest.raises(LookupError, match="MS Sans Serif"):
        xlformat.text_width("A", ("MS Sans Serif", 10), platform="windows", layout="drawing")


def test_the_kerning_tables_are_the_captures() -> None:
    for platform, module in kern_fit.MODULES.items():
        assert module.read_text(encoding="utf-8") == kern_fit.render(platform)


def test_the_line_tables_are_the_captures() -> None:
    assert drawing_fit.MODULE.read_text(encoding="utf-8") == drawing_fit.render("mac")
    assert drawing_fit.WINDOWS_MODULE.read_text(encoding="utf-8") == drawing_fit.render("windows")


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_a_fitted_line_is_the_layout_pitch_stored_larger(platform: str) -> None:
    names = ("shape_fit.layout.tsv", "shape_fit_rest.layout.tsv", "shape_fit_italic.layout.tsv")
    if platform == "windows":
        names = (
            "windows/shape_fitted.layout.tsv",
            "windows/shape_fit_rest.layout.tsv",
            "windows/shape_fit_italic.layout.tsv",
        )
    rows = 0
    for name in names:
        for r in _rows(CAPTURES / name):
            if r.get("form", "fit") != "fit" or not r["case"].startswith("lines1-"):
                continue
            if r["face"] in ("MS Sans Serif", "Helvetica"):
                continue
            m = xlformat.vertical_metrics(_font(r), platform=platform, layout="drawing")
            assert m.layout_line_pitch is not None
            height = float(r["height"])
            assert m.layout_line_pitch * STORED == pytest.approx(height, rel=0.001), r["case"]
            assert m.line_height == pytest.approx(height, rel=0.001), r["case"]
            rows += 1
    assert rows > 500  # every style: bold, italic and bold italic place as regular (item 157)


def test_ten_lines_lie_the_layout_pitch_apart_at_zoom_200() -> None:
    # item 154: the mean of nine gaps less the layout pitch, the median over the boxes
    for folder, median in ((CAPTURES, 0.034), (CAPTURES / "windows", -0.001)):
        names = ["shape_lines.layout.tsv"]
        if folder != CAPTURES:
            names = ["shape_lines_multi.layout.tsv", "shape_lines_italic.layout.tsv"]
        gaps = []
        for r in (row for name in names for row in _rows(folder / name)):
            if r["case"].endswith("-lines10") and r["zoom"] == "200":
                platform = "mac" if folder == CAPTURES else "windows"
                m = xlformat.vertical_metrics(_font(r), platform=platform, layout="drawing")
                assert m.layout_line_pitch is not None
                gaps.append(float(r["pitch"]) - m.layout_line_pitch)
        assert sorted(gaps)[len(gaps) // 2] == pytest.approx(median, abs=0.02)


LINES = _rows(CAPTURES / "shape_lines.layout.tsv")


def test_the_layout_first_baseline_is_the_pictures_at_high_zoom() -> None:
    for platform, rows in (
        ("mac", LINES),
        ("windows", _rows(CAPTURES / "windows" / "shape_lines.layout.tsv")),
        ("windows", _rows(CAPTURES / "windows" / "shape_lines_rest.layout.tsv")),
    ):
        for r in rows:
            if r["zoom"] == "100" or "-lines" in r["case"]:
                continue
            if platform == "windows" and (r["face"] == "Helvetica" or float(r["size"]) * 2 % 1):
                continue
            m = xlformat.vertical_metrics(_font(r), platform=platform, layout="drawing")
            # a picture at zoom 400 or 200 resolves an eighth or a quarter of a point
            tolerance = 0.03 * float(r["size"]) + 0.25
            assert m.layout_baseline_from_top == pytest.approx(
                float(r["first_baseline"]), abs=tolerance
            ), r["case"]


def test_a_drawing_gives_no_screen_placement() -> None:
    for platform in ("mac", "windows"):
        m = xlformat.vertical_metrics(("Calibri", 11), platform=platform, layout="drawing")
        assert (m.baseline_from_top, m.baseline_from_bottom, m.line_pitch) == (None, None, None)
        assert m.line_inset == 0
    cell = xlformat.vertical_metrics(platform="mac")
    assert cell.layout_line_pitch is None
    assert cell.layout_baseline_from_top is None


def _screen_rows() -> list[tuple[str, str, dict[str, str]]]:
    """(platform, item, row) for every row captured at zoom 100, in bold as well as regular."""
    out = []
    seen = set()
    for r in LINES:
        if r["zoom"] != "100":
            continue
        # item 156 repeats item 154's boxes in three faces at offset 0, later in the file
        later = (r["case"], r["zoom"]) in seen or "-off" in r["case"]
        seen.add((r["case"], r["zoom"]))
        item = "156" if later else "154" if "-lines10" in r["case"] else "147-148"
        item = "157" if "italic" in r["style"] else item
        out.append(("mac", item, r))
    for part, item in (
        ("", "149"),
        ("_rest", "151"),
        ("_ppem", "152"),
        ("_sizes", "153"),
        ("_multi", "154"),
        ("_offsets", "156"),
        ("_italic", "157"),
    ):
        out.extend(
            ("windows", item, r)
            for r in _rows(CAPTURES / "windows" / f"shape_lines{part}.layout.tsv")
            if r["zoom"] == "100" and r["face"] != "Helvetica"  # Windows draws it as Arial
        )
    return out


# baselines the rule places, of those captured, per platform and item (CAPTURING.md section 2)
PLACED = {
    ("mac", "147-148"): (334, 340),
    ("mac", "154"): (230, 230),
    ("mac", "156"): (710, 710),
    ("windows", "149"): (188, 192),
    ("windows", "151"): (142, 144),
    ("windows", "152"): (4773, 4898),
    ("windows", "153"): (7129, 7290),
    ("windows", "154"): (228, 230),
    ("windows", "156"): (712, 720),
    ("mac", "157"): (628, 630),
    ("windows", "157"): (636, 640),
}
# known deviation: Placement: lines in text boxes at zoom 100
# the baselines it misses, per platform and face, each a pixel or a point off;
# Comic Sans MS on Windows lies a pixel either way of the rule with no pattern by size
MISSED = {
    ("mac", "Arial Narrow"): 1,
    ("mac", "Comic Sans MS"): 6,
    ("mac", "Consolas"): 1,
    ("windows", "Aptos"): 2,
    ("windows", "Aptos Narrow"): 9,
    ("windows", "Arial"): 2,
    ("windows", "Arial Narrow"): 5,
    ("windows", "Book Antiqua"): 3,
    ("windows", "Calibri"): 22,
    ("windows", "Century Gothic"): 14,
    ("windows", "Comic Sans MS"): 229,
    ("windows", "Courier"): 1,
    ("windows", "Courier New"): 3,
    ("windows", "Garamond"): 3,
    ("windows", "Georgia"): 4,
    ("windows", "Haettenschweiler"): 2,
    ("windows", "Impact"): 1,
    ("windows", "Lucida Console"): 1,
    ("windows", "Rockwell"): 1,
    ("windows", "Times New Roman"): 2,
    ("windows", "Trebuchet MS"): 1,
    ("windows", "Verdana"): 1,
}


def test_drawing_baselines_places_the_captured_lines() -> None:
    placed: dict[tuple[str, str], list[int]] = {key: [0, 0] for key in PLACED}
    missed: dict[tuple[str, str], int] = {}
    for platform, item, r in _screen_rows():
        pixel = 0.5 if platform == "mac" else 0.75
        top = int(r["top_px"])
        # the row at the window's top: its reference rectangle lies a grid step low (item 159)
        step = 1.0 if platform == "mac" else 0.75
        got = [(int(b) - top) * pixel + step for b in r["baselines_px"].split(",")]
        # the box lies its offset below its row's top; the row's top is on the grid
        offset = drawing_fit.offset(r["case"])
        ours = xlformat.drawing_baselines(_font(r), len(got), platform=platform, top=offset)
        hits = sum(a == b for a, b in zip(ours, got, strict=True))
        placed[(platform, item)][0] += hits
        placed[(platform, item)][1] += len(got)
        if hits < len(got):
            key = (platform, r["face"])
            missed[key] = missed.get(key, 0) + len(got) - hits
    assert {key: tuple(v) for key, v in placed.items()} == PLACED
    assert dict(sorted(missed.items())) == MISSED


def test_item_156_at_its_rules_rate_or_better() -> None:
    # the rule as item 156 states it placed 664 of 710 baselines on the Mac, 696 of 720 on Windows
    mac, windows = PLACED[("mac", "156")], PLACED[("windows", "156")]
    assert (mac[1], windows[1]) == (710, 720)
    assert mac[0] >= 664
    assert windows[0] >= 696


def test_a_box_moves_its_lines_by_whole_pixels() -> None:
    font = xlformat.Font("Calibri", 11)
    for platform, pixel in (("mac", 0.5), ("windows", 0.75)):
        base = xlformat.drawing_baselines(font, 3, platform=platform)
        # the top goes to the nearest pixel, a half down (toward the sheet's top)
        for top in (pixel / 2, pixel / 2 + 0.01, pixel * 1.5, pixel * 1.5 + 0.01, 100.5):
            pixels = math.ceil(top / pixel - 0.5 - 1e-9)
            moved = xlformat.drawing_baselines(font, 3, platform=platform, top=top)
            assert moved == tuple(b + pixels * pixel for b in base), (platform, top)


def test_drawing_lines_raise_where_not_captured() -> None:
    at_200 = xlformat.vertical_metrics(platform="mac", layout="drawing", zoom=200)
    assert at_200 == xlformat.vertical_metrics(platform="mac", layout="drawing")
    with pytest.raises(LookupError, match="zoom"):
        xlformat.vertical_metrics(platform="mac", zoom=50)
    with pytest.raises(LookupError, match="zoom"):
        xlformat.drawing_baselines(None, 2, platform="mac", zoom=200)
    with pytest.raises(LookupError, match="MS Sans Serif"):
        xlformat.drawing_baselines(("MS Sans Serif", 10), 2, platform="windows")
    with pytest.raises(ValueError, match="at least one line"):
        xlformat.drawing_baselines(None, 0)


def test_every_style_places_as_regular() -> None:
    for platform in ("mac", "windows"):
        regular = xlformat.Font("Arial", 11)
        lines = xlformat.drawing_baselines(regular, 3, platform=platform)
        layout = xlformat.vertical_metrics(regular, platform=platform, layout="drawing")
        for bold, italic in ((True, False), (False, True), (True, True)):
            styled = xlformat.Font("Arial", 11, bold=bold, italic=italic)
            assert xlformat.drawing_baselines(styled, 3, platform=platform) == lines
            assert xlformat.vertical_metrics(styled, platform=platform, layout="drawing") == layout


def test_a_shape_at_a_rows_top_is_drawn_from_its_gridline() -> None:
    # item 159: each case's row below a spacer, viewed second, so a sheet gridline lies above it
    for platform, name in (
        ("mac", "shape_frame.layout.tsv"),
        ("windows", "windows/shape_lines_frame.layout.tsv"),
    ):
        pixel = 0.5 if platform == "mac" else 0.75
        placed = total = 0
        for r in _rows(CAPTURES / name):
            grid_first = int(r["grid_px"].split(",")[0])
            # the row's fill and a rectangle at the row's top start on the gridline's first row
            assert int(r["fill_px"]) == int(r["rect_px"]) == grid_first, r["case"]
            if r["zoom"] != "100" or r["variant"] != "-":
                continue
            got = [(int(b) - grid_first) * pixel for b in r["baselines_px"].split(",")]
            font = (r["face"], float(r["size"]))
            ours = xlformat.drawing_baselines(font, len(got), platform=platform)
            placed += sum(a == b for a, b in zip(ours, got, strict=True))
            total += len(got)
        assert (placed, total) == FRAME_PLACED[platform]


FRAME_PLACED = {"mac": (90, 90), "windows": (89, 90)}


def test_the_narrow_no_break_space_in_a_drawing() -> None:
    """Where a chart's plot starts beside its axis' labels on the Mac (CAPTURING.md item 177)."""

    def width(text: str, font: tuple[str, float] = ("Calibri", 10), platform: str = "mac") -> float:
        return xlformat.text_width(text, font, platform=platform, layout="drawing")

    lines = (CAPTURES / "chart_axis.layout.tsv").read_text(encoding="utf-8").splitlines()
    rows = [line.split("\t") for line in lines if not line.startswith("#")]
    assert rows[0][:3] == ["region", "label_am", "inside_left"]
    starts = {region: float(left) for region, _, left, *_ in rows[1:]}
    labels = {"en-US": "12:00 AM", "es-MX": "12:00 a. m.", "es-ES": "12:00 a.\u202fm."}
    assert list(starts) == list(labels)
    beside = starts["en-US"] - width(labels["en-US"])
    for region, label in labels.items():
        assert beside + width(label) == pytest.approx(starts[region], abs=0.005), region
    # assumed from cells: the other faces, and Windows
    for platform in ("mac", "windows"):
        assert width("\u202f", ("Arial", 11), platform) == pytest.approx(2.2)
    assert width("\u202f", platform="windows") == width("\xa0", platform="windows")
    text = "AV\u202fAV"
    each = xlformat.glyph_widths(text, ("Arial", 12), platform="mac", layout="drawing", kerning=12)
    assert each[2] == pytest.approx(2.4)
    assert each[:2] == each[3:]
