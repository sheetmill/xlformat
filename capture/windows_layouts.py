"""The Mac's remaining layout captures on Excel for Windows, as capture jobs.

    uv run python -m capture.job write GROUP JOB_ID OUT_DIR       # GROUP one of GROUPS
    uv run python -m capture.job read GROUP JOB_DIR RESULT_DIR

- ``angled_formats``: ``capture/angled_formats.py``'s workbook, its rows read.
- ``underline_height``: the rows of ``capture/font_heights.py underlines`` and ``accounting``, a
  workbook a face.
- ``alignment_pdf``: ``capture/alignment.py``'s workbook, exported as PDF and read the same way.
- ``chart_general``: ``capture/chart_general.py``'s charts, exported as PDF and read the same way.
- ``chart_factors``: ``capture/chart_factors.py``'s charts, the same way.
- ``chart_level``: ``capture/chart_level.py``'s charts, the same way.
- ``palette``: ``capture/screen_palette.py``'s two workbooks, the window pictured.
- ``picture_dialog``: ``capture/picture_anchor.py``'s pictures of :data:`DIALOG`, inserted through
  the Insert dialog with key presses.
- ``refused_formats``: each format of ``capture/repair.py``'s ``REFUSED`` in a workbook of its own,
  beside :data:`SHOWN`, formats the Format Cells dialog refuses and Excel for Mac shows: whether
  the file opens, and what the cells show. Nothing answers a dialog; a file that would ask for a
  repair is refused.
- ``refused_codes``: the same for :data:`CODES`, codes ``TEXT`` refuses and some it takes.

Each writes ``tests/captures/windows/<group>.layout.tsv``, in the Mac file's columns where it has
one.
"""

from __future__ import annotations

import csv
import io
import json
import tempfile
from pathlib import Path
from typing import Any

from openpyxl.styles.numbers import BUILTIN_FORMATS_REVERSE

from capture import (
    alignment,
    angled_formats,
    chart_factors,
    chart_general,
    chart_level,
    font_heights,
    picture_anchor,
    repair,
    screen_palette,
)
from capture.screen_vertical import read_png, rows_in_view

GROUPS = {
    "angled_formats": "rows fitted to angled text",
    "underline_height": "rows fitted to underlined text",
    "alignment_pdf": "where values sit in a cell, in a PDF export",
    "chart_general": "what a chart's value axis writes under General, in a PDF export",
    "chart_factors": "which chart properties change the axis' General, in a PDF export",
    "chart_level": "whether a chart's category labels stay level, in a PDF export",
    "palette": "window pictures of section colors under a workbook palette",
    "picture_dialog": "where Excel anchors a picture its Insert dialog inserts",
    "refused_formats": "number formats Excel refuses in a file",
    "refused_codes": "number formats TEXT refuses, in a file",
}
# dialog-refused formats Excel for Mac opens and shows (CAPTURING.md section 2 item 9)
SHOWN = ("*-0*-", "e+", "0.0.0", "0%E+0", "0 x", "x0", "[>1]", "[Red]", "[Color 3]0", "0.000")
# what TEXT refuses in en-US (item 167), then what it takes
CODES = (
    ".mm", "/mm", "%mm", "mm%", "TT.MM.JJJJ", "TT/MM/JJJJ", "/AM/PM", "x/m", ".:mm", ":0", ":0.0",
    "0aaa", "aaa", "AAAA", "aAa", ":.mm", ":/mm", "s mm", "T.J.K", "0.#0", ".AM/PM", "%AM/PM",
    "JJJJ-MM-TT",
)  # fmt: skip
PDF = "alignment.pdf"
KINDS = ("custom", "default")  # the palette workbooks
TOPS = (1, 18, 35, 52)  # each palette view's first row, the previous view's last whole ones again


def _underline_books() -> list[tuple[str, str, list[tuple[str, str, float, str, int]]]]:
    """(file name, face, rows): the underlines capture's faces, then the accounting one's."""
    out = []
    for stem, faces, rows in (
        ("underlines", font_heights.FACES, font_heights.underline_rows()),
        ("accounting", font_heights.ACCOUNTING_FACES, font_heights.accounting_rows()),
    ):
        for face in faces:
            name = f"fh_{stem}_{face.replace(' ', '_').lower()}.xlsx"
            out.append((name, face, [r for r in rows if r[1] == face]))
    return out


def _refused_books(group: str) -> list[tuple[str, str]]:
    formats = (*repair.REFUSED, *SHOWN) if group == "refused_formats" else CODES
    return [(f"refused_{k:02d}.xlsx", f) for k, f in enumerate(formats)]


def _rows_steps(n: int) -> list[dict[str, Any]]:
    return [
        {"op": "open"},
        {"op": "read", "id": "heights", "range": f"A1:A{n}", "props": ["row_height"]},
        {"op": "close", "save": False},
    ]


def workbooks(group: str, files: Path) -> list[dict[str, Any]]:
    """Each workbook of the group built into ``files`` with its steps.

    The Mac's builders empty openpyxl's table of built-in formats; it is restored after, so that
    another builder in the same process writes the bytes it writes alone.
    """
    saved = dict(BUILTIN_FORMATS_REVERSE)
    try:
        return _workbooks(group, files)
    finally:
        BUILTIN_FORMATS_REVERSE.clear()
        BUILTIN_FORMATS_REVERSE.update(saved)


def _workbooks(group: str, files: Path) -> list[dict[str, Any]]:
    from capture.job import _fixed_copy

    out: list[dict[str, Any]] = []
    with tempfile.TemporaryDirectory() as tmp:
        folder = Path(tmp)
        if group == "angled_formats":
            _fixed_copy(angled_formats.build(folder / "a.xlsx"), files / "angled_formats.xlsx")
            steps = _rows_steps(len(angled_formats.rows()))
            out.append({"file": "angled_formats.xlsx", "steps": _on(steps, "Sheet")})
        elif group == "underline_height":
            for name, face, rows in _underline_books():
                font_heights.underline_workbook(face, rows, folder / name)
                _fixed_copy(folder / name, files / name)
                out.append({"file": name, "steps": _on(_rows_steps(len(rows)), "Sheet")})
        elif group == "alignment_pdf":
            alignment.build(folder / "a.xlsx")
            _fixed_copy(folder / "a.xlsx", files / "alignment.xlsx")
            export = {"op": "save_as", "id": "pdf", "name": PDF, "format": "pdf"}
            steps = [{"op": "open"}, export, {"op": "close", "save": False}]
            out.append({"file": "alignment.xlsx", "steps": steps})
        elif group == "chart_level":
            for part in range(chart_level.PARTS):
                name = f"chart_level_{part}.xlsx"
                chart_level.build(folder / name, part)
                _fixed_copy(folder / name, files / name)
                pdf = f"chart_level_{part}.pdf"
                export = {"op": "save_as", "id": "pdf", "name": pdf, "format": "pdf"}
                steps = [{"op": "open"}, export, {"op": "close", "save": False}]
                out.append({"file": name, "steps": steps})
        elif group == "chart_factors":
            chart_factors.build(folder / "f.xlsx")
            _fixed_copy(folder / "f.xlsx", files / chart_factors.WORKBOOK.name)
            pdf = chart_factors.EXPORT.name
            export = {"op": "save_as", "id": "pdf", "name": pdf, "format": "pdf"}
            steps = [{"op": "open"}, export, {"op": "close", "save": False}]
            out.append({"file": chart_factors.WORKBOOK.name, "steps": steps})
        elif group == "chart_general":
            for part in range(chart_general.PARTS):
                name = f"chart_general_{part}.xlsx"
                chart_general.build(folder / name, part)
                _fixed_copy(folder / name, files / name)
                pdf = f"chart_general_{part}.pdf"
                export = {"op": "save_as", "id": "pdf", "name": pdf, "format": "pdf"}
                steps = [{"op": "open"}, export, {"op": "close", "save": False}]
                out.append({"file": name, "steps": steps})
        elif group == "picture_dialog":
            for _, w, h in picture_anchor.DIALOG:
                (files / picture_anchor.dialog_image(w, h)).write_bytes(picture_anchor.png(w, h))
            for normal in picture_anchor.HIDDEN_NORMALS:
                name = picture_anchor.file_name(normal, "hidden", group)
                _fixed_copy(picture_anchor.build(normal, "hidden", folder), files / name)
                out.append({"file": name, "steps": picture_anchor.dialog_steps(normal)})
        elif group == "palette":
            for kind in KINDS:
                name = f"palette_{kind}.xlsx"
                screen_palette.build(kind, folder / name)
                _fixed_copy(folder / name, files / name)
                steps = _rows_steps(len(screen_palette.TAGS))
                views = [
                    step
                    for top in TOPS
                    for step in (
                        {"op": "view", "id": f"view_{top}", "sheet": "palette", "zoom": 100,
                         "select": "AZ1", "scroll_row": top, "scroll_column": 1},
                        {"op": "capture_window", "id": f"shot_{top}",
                         "name": f"palette_{kind}_{top:02d}.png"},
                    )
                ]  # fmt: skip
                out.append({"file": name, "steps": _on([*steps[:2], *views, steps[2]], "palette")})
        else:
            for name, fmt in _refused_books(group):
                repair.build(name, [("format", fmt)], folder)
                _fixed_copy(folder / name, files / name)
                out.append({
                    "file": name,
                    "steps": [
                        {"op": "open"},
                        {"op": "read", "id": "cells", "range": "repair!B1:E1",
                         "props": ["text", "number_format"]},
                        {"op": "close", "save": False},
                    ],
                })  # fmt: skip
    return out


def _on(steps: list[dict[str, Any]], sheet: str) -> list[dict[str, Any]]:
    """The steps with their ranges on ``sheet``."""
    return [s | ({"range": f"{sheet}!{s['range']}"} if "range" in s else {}) for s in steps]


def manifest(group: str, job_id: str, books: list[dict[str, Any]], note: str) -> dict[str, Any]:
    from capture.job import manifest_for

    doc = manifest_for(group, job_id, books, note)
    doc["purpose"] = doc["purpose"].replace(
        "displayed text, widths and autofit per suite", GROUPS[group]
    )
    return doc


def _lines(group: str, result: Path, by_file: dict[str, Any]) -> tuple[str, list[str]]:
    """The layout file's column line and its rows."""
    from capture.job import _results

    if group == "angled_formats":
        got = _results(by_file["angled_formats.xlsx"])["heights"]["row_height"]
        rows = [
            f"{angle}\t{value!r}\t{fmt}\t{float(h):g}"
            for (angle, value, fmt), (h,) in zip(angled_formats.rows(), got, strict=True)
        ]
        return "angle\tvalue\tformat\trow_height", rows
    if group == "underline_height":
        rows = []
        for name, _, cases in _underline_books():
            got = _results(by_file[name])["heights"]["row_height"]
            rows += [f"{c[0]}\t{float(h):g}" for c, (h,) in zip(cases, got, strict=True)]
        return "tag\trow_height", rows
    if group == "chart_level":
        parts = range(chart_level.PARTS)
        for part in parts:
            _results(by_file[f"chart_level_{part}.xlsx"])
        pdfs = [result / "artifacts" / f"chart_level_{part}.pdf" for part in parts]
        return chart_level.COLUMNS, chart_level.read(*pdfs)
    if group == "chart_factors":
        _results(by_file[chart_factors.WORKBOOK.name])
        pdf = result / "artifacts" / chart_factors.EXPORT.name
        return chart_factors.COLUMNS, chart_factors.read(pdf)
    if group == "chart_general":
        parts = range(chart_general.PARTS)
        for part in parts:
            _results(by_file[f"chart_general_{part}.xlsx"])
        pdfs = [result / "artifacts" / f"chart_general_{part}.pdf" for part in parts]
        return chart_general.COLUMNS, chart_general.read(*pdfs)
    if group == "alignment_pdf":
        _results(by_file["alignment.xlsx"])
        read = alignment.read(result / "artifacts" / PDF)
        out = io.StringIO()
        writer = csv.writer(out, dialect="excel-tab", lineterminator="\n")
        for c, line in zip(alignment.cases(), read, strict=True):
            writer.writerow(
                [c.tag, c.value_type, c.value_repr, repr(c.format), line.text, line.align]
            )
        rows = out.getvalue().splitlines()
        return "tag\tvalue_type\tvalue_repr\tformat\ttext\talign", rows
    if group == "picture_dialog":
        rows = []
        for normal in picture_anchor.HIDDEN_NORMALS:
            _results(by_file[picture_anchor.file_name(normal, "hidden", group)])
            copy = picture_anchor.copy_name(normal, "hidden", group)
            rows += picture_anchor.dialog_lines(normal, result / "artifacts" / copy)
        return picture_anchor.COLUMNS, rows
    if group == "palette":
        rows = []
        for kind in KINDS:
            steps = _results(by_file[f"palette_{kind}.xlsx"])
            heights = [float(h) for (h,) in steps["heights"]["row_height"]]
            found: dict[int, tuple[tuple[int, int, int], int]] = {}
            for top in TOPS:
                image = read_png(result / "artifacts" / steps[f"shot_{top}"]["artifact"])
                for row, band in rows_in_view(image, top, heights, 96 / 72):
                    found.setdefault(row, screen_palette._text_color(image, image, band))
            rows += screen_palette.palette_lines(kind, found)
        return "palette\ttag\tmeasured\tpixels\tnearest\tcandidates (rgb:distance)", rows
    rows = []
    for name, fmt in _refused_books(group):
        wb = by_file[name]
        if wb["steps"] and wb["steps"][0].get("status") == "refused":
            rows.append(f"{fmt!r}\trefused\t")
            continue
        cells = _results(wb)["cells"]
        rows.append(f"{fmt!r}\topened\t{json.dumps(cells['text'][0], ensure_ascii=False)}")
    return "format\topen\ttexts", rows


def read(group: str, result: Path, outcome: dict[str, Any], out_dir: Path) -> Path:
    """The layout file of a group's result (checked by ``capture.job.read``)."""
    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    header = outcome["header"]
    columns, rows = _lines(group, result, by_file)
    path = out_dir / f"{group}.layout.tsv"
    head = [
        f"# suite: {group} (capture/windows_layouts.py)",
        "# platform: windows",
        f"# excel_build: {header['environment']['excel']['build']}",
        f"# job: {group}.job.json",
        f"# job_id: {header['job_id']}",
        f"# job_header: {json.dumps(header, sort_keys=True, ensure_ascii=False)}",
        columns,
    ]
    path.write_text("\n".join([*head, *rows]) + "\n", encoding="utf-8", newline="\n")
    return path
