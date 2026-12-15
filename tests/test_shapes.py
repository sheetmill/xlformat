"""Text in shapes: ``layout="drawing"`` and ``kerning`` against CAPTURING.md section 2 items 145
and 146 (text boxes Excel for Mac fitted to their text)."""

from __future__ import annotations

import gzip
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
def test_every_kerned_pair_is_the_capture(platform: str) -> None:
    texts = [a + b for a in shape_fit.PAIR_CHARS for b in shape_fit.PAIR_CHARS if a + b != "  "]
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    rows = _rows(folder / "shape_kern.layout.tsv.gz")
    width = {(r["face"], r["style"], r["case"]): float(r["width"]) for r in rows}
    for face in shape_fit.PAIR_FACES:
        for style in shape_fit.PAIR_STYLES:
            font = xlformat.Font(face, shape_fit.PAIR_SIZE, bold=style == "bold")
            for k, text in enumerate(texts):
                kerned = width[(face, style, f"kern12-{k}")] - width[(face, style, f"kernnone-{k}")]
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


def test_kerning_applies_from_its_size() -> None:
    small = xlformat.Font("Arial", 11)
    plain = xlformat.text_width("AV", small, platform="mac", layout="drawing")
    assert xlformat.text_width("AV", small, platform="mac", layout="drawing", kerning=12) == plain


def test_kerning_in_a_face_not_measured_raises_only_where_it_applies() -> None:
    xlformat.text_width(
        "AV", xlformat.Font("Georgia", 11), platform="mac", layout="drawing", kerning=12
    )
    with pytest.raises(LookupError, match="kerning is measured in"):
        xlformat.text_width(
            "AV", xlformat.Font("Georgia", 14), platform="mac", layout="drawing", kerning=12
        )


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
    assert drawing_fit.MODULE.read_text(encoding="utf-8") == drawing_fit.render()
    assert drawing_fit.WINDOWS_MODULE.read_text(encoding="utf-8") == drawing_fit.render_windows()


def _fitted_lines() -> dict[str, float]:
    out = {}
    for name in ("shape_fit.layout.tsv", "shape_fit_rest.layout.tsv"):
        for r in _rows(CAPTURES / name):
            if r["form"] == "fit" and r["case"].startswith("lines1-"):
                out[r["case"].removeprefix("lines1-")] = float(r["height"])
    return out


LINES = _rows(CAPTURES / "shape_lines.layout.tsv")


def test_the_layout_values_are_the_fitted_and_pictured_lines() -> None:
    fitted = _fitted_lines()
    for r in LINES:
        if r["zoom"] == "100" or r["case"] not in fitted:
            continue
        m = xlformat.vertical_metrics(_font(r), platform="mac", layout="drawing")
        assert m.layout_line_pitch == pytest.approx(fitted[r["case"]], abs=0.01 * float(r["size"]))
        # a picture at zoom 400 or 200 resolves an eighth or a quarter of a point
        tolerance = 0.03 * float(r["size"]) + 0.25
        assert m.layout_baseline_from_top == pytest.approx(
            float(r["first_baseline"]), abs=tolerance
        )


def test_zoom_100_follows_the_rule_in_the_rows_the_docstring_counts() -> None:
    pitches = firsts = rows = 0
    for r in LINES:
        if r["zoom"] != "100" or "-lines" in r["case"]:  # two lines a box (items 147, 148)
            continue
        m = xlformat.vertical_metrics(_font(r), platform="mac", layout="drawing")
        first, second = (int(b) for b in r["baselines_px"].split(","))
        top = int(r["top_px"])
        rows += 1
        pitches += m.line_pitch == (second - first) / 2  # the display's 2 pixels a point
        firsts += m.baseline_from_top == (first - top) / 2
    assert (rows, pitches, firsts) == (170, 132, 130)  # the rest are known deviations


def test_drawing_lines_raise_where_not_captured() -> None:
    with pytest.raises(LookupError, match="zoom"):
        xlformat.vertical_metrics(platform="mac", layout="drawing", zoom=200)
    with pytest.raises(LookupError, match="zoom"):
        xlformat.vertical_metrics(platform="mac", zoom=50)
    with pytest.raises(LookupError, match="italic"):
        xlformat.vertical_metrics(
            xlformat.Font("Arial", 11, italic=True), platform="mac", layout="drawing"
        )
    with pytest.raises(LookupError, match="whole and half point"):
        xlformat.vertical_metrics(("Calibri", 11.25), platform="windows", layout="drawing")
    cell = xlformat.vertical_metrics(platform="mac")
    assert cell.layout_line_pitch is None
    assert cell.layout_baseline_from_top is None


def test_windows_draws_each_captured_size_as_the_table_says() -> None:
    from capture.shape_lines import TABLE_SIZES, ppem_faces

    measured = set()
    for r in _rows(CAPTURES / "windows" / "shape_lines_sizes.layout.tsv"):
        m = xlformat.vertical_metrics(_font(r), platform="windows", layout="drawing")
        first, second = (int(b) for b in r["baselines_px"].split(","))
        assert m.baseline_from_top == (first - int(r["top_px"])) * 0.75, r["case"]
        assert m.line_pitch == (second - first) * 0.75, r["case"]
        measured.add((r["face"], float(r["size"])))
    for face in ppem_faces():
        for size in TABLE_SIZES:
            if (face, size) not in measured:  # too small to measure: raises, never a neighbor
                with pytest.raises(LookupError, match="too small"):
                    xlformat.vertical_metrics((face, size), platform="windows", layout="drawing")


def test_windows_layout_values_are_its_pictures_at_high_zoom() -> None:
    for name in ("shape_lines.layout.tsv", "shape_lines_rest.layout.tsv"):
        for r in _rows(CAPTURES / "windows" / name):
            if r["zoom"] == "100" or r["face"] == "Helvetica" or float(r["size"]) * 2 % 1:
                continue
            m = xlformat.vertical_metrics(_font(r), platform="windows", layout="drawing")
            tolerance = 0.03 * float(r["size"]) + 0.25
            assert m.layout_baseline_from_top == pytest.approx(
                float(r["first_baseline"]), abs=tolerance
            ), r["case"]
