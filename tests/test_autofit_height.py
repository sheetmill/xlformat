"""``autofit_height`` against the row captures sheetmosaic's row fit rests on (CAPTURING.md item
105).

The files under ``tests/captures/sheetpeek/`` are sheetmosaic's public captures, made when it was
named sheetpeek, copied byte for byte from the commits ``sources.json`` names (checked here by
SHA-256): Excel's fitted height of rows of wrapped text at many widths (``wrap_band``,
``wrap_steps``, ``wrap_rows``), of text at 90 and -90 degrees, superscripts, subscripts, accounting
underlines and other faces (``row_height_fitted``), and of cell fonts under other Normal fonts
(``row_height_more``), on both platforms where captured. ``tests/captures/sheetmosaic/`` holds a
later one the same way: lines with a character outside ASCII (``wrap_past_ascii``, item 165).
"""

from __future__ import annotations

import hashlib
import json
from collections.abc import Iterator
from pathlib import Path

import pytest

from xlformat import (
    Font,
    RowCell,
    autofit_height,
    column_metrics_from_points,
    fallback_font,
    file_column_metrics,
)

ROOT = Path(__file__).parent / "captures" / "sheetpeek"
PAST_ASCII = ROOT.parent / "sheetmosaic"
KINDS = ("plain", "superscript", "subscript", "both", "singleAccounting")
WRAPS = ("wrap", "distributed", "justify", "arial wrap", "word wrap", "word distributed")


def _rows(name: str, root: Path = ROOT) -> list[dict[str, str]]:
    lines = [x for x in (root / name).read_text(encoding="utf-8").splitlines() if x]
    data = [x.split("\t") for x in lines if not x.startswith("#")]
    return [dict(zip(data[0], row, strict=True)) for row in data[1:]]


def _font(label: str, **kwargs: object) -> Font:
    name, size = label.rsplit(" ", 1)
    return Font(name, float(size), **kwargs)  # type: ignore[arg-type]


Case = tuple[str, list[RowCell], Font, float]  # (label, cells, Normal font, Excel's height)


def _fitted(platform: str) -> Iterator[Case]:
    name = "row_height_fitted.tsv" if platform == "mac" else "windows/row_height_fitted.tsv"
    normal = Font("Calibri", 11)
    for row in _rows(name):
        label, size, text = row["name"], float(row["size"]), row["text"]
        kind, _, _ = label.rpartition(" ")
        rotation = int(row["rotation"])
        if rotation:
            cells = [RowCell(text, Font("Calibri", size), rotation=rotation)]
        elif kind in KINDS:
            script = {"superscript": "superscript", "subscript": "subscript", "both": "superscript"}
            font = Font(
                "Calibri",
                size,
                underline="single_accounting" if kind == "singleAccounting" else None,
                vert_align=script.get(kind),
            )
            cells = [RowCell(text, font)]
            if kind == "both":
                cells.append(RowCell(text, Font("Calibri", size, vert_align="subscript")))
        else:  # another face
            cells = [RowCell(text, Font(kind, size))]
        yield f"{row['group']}: {label}", cells, normal, float(row["height"])


def _wrapped(platform: str, suite: str) -> Iterator[Case]:
    name = f"{suite}.tsv" if platform == "mac" else f"windows/{suite}.tsv"
    for row in _rows(name):
        if row["variant"] not in WRAPS:
            continue  # indented cells: RowCell has no indent
        normal = _font(row.get("normal", "Calibri 11"))
        width = column_metrics_from_points(float(row["width"]), normal, platform=platform).width
        cell = RowCell(row["text"], _font(row["font"]), wrap=True, column_width=width)
        yield f"{suite}: {row['name']}", [cell], normal, float(row["height"])


def _wrap_rows(platform: str) -> Iterator[Case]:
    name = "wrap_rows.tsv" if platform == "mac" else "windows/wrap_rows.tsv"
    normal = Font("Calibri", 11)
    width = file_column_metrics(None, normal_font=normal, platform=platform).width
    for row in _rows(name):
        text = row["text"].replace("\\n", "\n")
        cell = RowCell(text, _font(row["font"]), wrap=True, column_width=width)
        yield f"wrap_rows: {row['name']}", [cell], normal, float(row["height"])


def _more() -> Iterator[Case]:
    for row in _rows("row_height_more.tsv"):
        if row["wrapped"] != "no":
            continue  # the wrapped rows' texts are not recorded
        cells = [RowCell("x", _font(row["font"]))]
        yield (
            f"row_height_more: {row['normal']} {row['label']}",
            cells,
            _font(row["normal"]),
            (float(row["height"])),
        )


def cases(platform: str) -> Iterator[Case]:
    yield from _fitted(platform)
    yield from _wrapped(platform, "wrap_band")
    yield from _wrapped(platform, "wrap_steps")
    yield from _wrap_rows(platform)
    if platform == "mac":
        yield from _more()


def results(platform: str) -> tuple[int, list[tuple[str, float, float | str]]]:
    """(rows matched, the misses: label, Excel's height, the function's or its error)."""
    matched, misses = 0, []
    for label, cells, normal, height in cases(platform):
        try:
            got: float | str = autofit_height(cells, normal_font=normal, platform=platform)
        except LookupError as error:
            got = f"LookupError: {error}"
        if got == height:
            matched += 1
        else:
            misses.append((label, height, got))
    return matched, misses


@pytest.mark.parametrize("root", [ROOT, PAST_ASCII], ids=lambda root: root.name)
def test_each_copy_is_the_renderers_file(root: Path) -> None:
    doc = json.loads((root / "sources.json").read_text(encoding="utf-8"))
    for name, entry in doc["files"].items():
        assert hashlib.sha256((root / name).read_bytes()).hexdigest() == entry["sha256"], name


# rows autofit_height raises for: Excel's fit at angles other than 0, 90 and -90 degrees is not
# captured to the point (sheetmosaic fits these within 2 points)
RAISED = {
    "mac": {
        f"turned: {angle} {kind} 20" for angle in (88, 89) for kind in ("short", "medium", "long")
    },
    "windows": set(),
}
MATCHED = {"mac": 2018, "windows": 1443}


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_every_captured_row_is_autofit_height(platform: str) -> None:
    matched, misses = results(platform)
    assert {label for label, _, got in misses if str(got).startswith("LookupError")} == RAISED[
        platform
    ]
    assert [m for m in misses if not str(m[2]).startswith("LookupError")] == []
    assert matched == MATCHED[platform]


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_a_line_past_ascii_counts_whole_points(platform: str) -> None:
    """``wrap_past_ascii`` (item 165): on the Mac a row's lines are measured in whole points for
    every character, whether they sum to more than autofit's unrounded advances or to less.
    Neither platform had Carlito: Excel measures it as ``fallback_font`` says."""
    name = "wrap_past_ascii.tsv" if platform == "mac" else "windows/wrap_past_ascii.tsv"
    count = past = 0
    for row in _rows(name, PAST_ASCII):
        normal, font = (
            fallback_font(f, platform=platform) if f.name == "Carlito" else f
            for f in (_font(row["normal"]), _font(row["font"]))
        )
        width = column_metrics_from_points(float(row["width"]), normal, platform=platform).width
        cell = RowCell(row["text"], font, wrap=True, column_width=width)
        got = autofit_height([cell], normal_font=normal, platform=platform)
        assert got == float(row["height"]), row["name"]
        count += 1
        past += not row["text"].isascii()
    assert (count, past) == (642, 470)


def test_windows_turned_rows_are_autofit_height() -> None:
    """``turned_rows`` (item 106): text at 90 and -90 degrees under two Normal fonts on Windows;
    every row to ppem 32 matches, those under 8 points too, and the others raise."""
    path = Path(__file__).parent / "captures" / "windows" / "turned_rows.layout.tsv"
    lines = [
        x for x in path.read_text(encoding="utf-8").splitlines() if x and not x.startswith("#")
    ]
    matched = raised = 0
    for normal, _row, font, rotation, height, text in (x.split("\t") for x in lines[1:]):
        cell = RowCell(text, _font(font), rotation=int(rotation))
        try:
            got = autofit_height([cell], normal_font=_font(normal), platform="windows")
        except LookupError:
            raised += 1
            continue
        assert got == float(height), (normal, font, rotation, text)
        matched += 1
    assert (matched, raised) == (300, 144)


def row_fit_rows(platform: str) -> list[dict[str, str]]:
    """The rows of ``row_fit.layout.tsv`` (item 107) for a platform, each a dict by column."""
    name = "row_fit.layout.tsv" if platform == "mac" else "windows/row_fit.layout.tsv"
    path = Path(__file__).parent / "captures" / name
    lines = [
        x for x in path.read_text(encoding="utf-8").splitlines() if x and not x.startswith("#")
    ]
    header = lines[0].split("\t")
    return [dict(zip(header, x.split("\t"), strict=True)) for x in lines[1:]]


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_row_fit_wrapped_texts_are_autofit_height(platform: str) -> None:
    """``row_fit`` (item 107): texts whose first two words' line falls a few device units on
    either side of the default column's points, wrapped in the file and fitted on opening
    (``wrap_open``) or wrapped by Excel after opening (``wrap_set``); a word joins a line when
    the line up to it fits, the space after it not counted. A row without ``ht`` is the
    Normal font's height."""
    count = 0
    for row in row_fit_rows(platform):
        if not row["sheet"].startswith("wrap_"):
            continue
        normal = _font(row["normal_font"])
        width = file_column_metrics(
            None, base_col_width=10, normal_font=normal, platform=platform
        ).width
        text = row["cells"].removeprefix("Normal:")
        got = autofit_height(
            [RowCell(text, wrap=True, column_width=width)], normal_font=normal, platform=platform
        )
        want = float(row["ht"]) if row["ht"] else autofit_height([], normal_font=normal,
                                                                 platform=platform)  # fmt: skip
        assert got == want, (row["normal_font"], row["sheet"], row["category"], text)
        count += 1
    assert count == ROW_FIT_WRAPPED[platform]


ROW_FIT_WRAPPED = {"mac": 342, "windows": 342}
