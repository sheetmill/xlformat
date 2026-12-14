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
    r
    for r in _rows(CAPTURES / "shape_fit.layout.tsv")
    if r["form"] == "fit" and r["group"] in ("width", "kern")
]


@pytest.mark.parametrize("row", FITTED, ids=lambda r: r["case"])
def test_a_fitted_box_is_its_texts_drawing_width(row: dict[str, str]) -> None:
    kerning = None if row["kern"] == "-" else float(row["kern"])
    width = xlformat.text_width(
        row["text"], _font(row), platform="mac", layout="drawing", kerning=kerning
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


def test_every_kerned_pair_is_the_capture() -> None:
    texts = [a + b for a in shape_fit.PAIR_CHARS for b in shape_fit.PAIR_CHARS if a + b != "  "]
    rows = _rows(CAPTURES / "shape_kern.layout.tsv.gz")
    width = {(r["face"], r["style"], r["case"]): float(r["width"]) for r in rows}
    for face in shape_fit.PAIR_FACES:
        for style in shape_fit.PAIR_STYLES:
            font = xlformat.Font(face, shape_fit.PAIR_SIZE, bold=style == "bold")
            for k, text in enumerate(texts):
                kerned = width[(face, style, f"kern12-{k}")] - width[(face, style, f"kernnone-{k}")]
                ours = xlformat.text_width(
                    text, font, platform="mac", layout="drawing", kerning=12
                ) - xlformat.text_width(text, font, platform="mac", layout="drawing")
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
    with pytest.raises(LookupError, match="Windows"):
        xlformat.text_width("A", platform="windows", layout="drawing")


def test_the_kerning_table_is_the_captures() -> None:
    assert kern_fit.MODULE.read_text(encoding="utf-8") == kern_fit.render()


def test_the_line_table_is_the_captures() -> None:
    assert drawing_fit.MODULE.read_text(encoding="utf-8") == drawing_fit.render()
