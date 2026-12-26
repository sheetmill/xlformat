"""Capture suites as Excel capture jobs, and the suite files their results give.

    uv run python -m capture.job write GROUP JOB_ID OUT_DIR [PURPOSE_NOTE]
    uv run python -m capture.job read GROUP JOB_DIR RESULT_DIR

The job format is sheetmill's, version 1:
https://github.com/sheetmill/sheetmill/blob/dda138fddfd5e341e7f3853ac60876f0c3386413/docs/capture-jobs.md
A group whose suites are captured in a region names it in ``region``, which this version defines:
https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md#regional-settings
A group (``GROUPS``) is a list of suites run as one job, one workbook each. ``write`` makes the job
folder: the manifest (``job.json``) and each suite's workbook in ``files/``, built as
``capture/build.py`` builds it for Excel for Mac, with its zip entries' times and document
properties fixed, so that writing it again gives the same bytes and the SHA-256 the result
records. Each workbook's steps do in Excel what ``capture/capture_template.applescript`` does on
the Mac: a width-less column is copied as text (``copy_text``); a column at a width is set to it
(``set_size``, Excel's character units) and its cells' text read (``read``, the cell's displayed
text, one cell at a time), with the column's width read back in units and points; a column
whose width the file sets is read as it opens; a measure sheet is autofitted and each column's
width read; colors are the display format's font color of each width-less cell.

The group ``rows`` is the row-height capture of ``capture/row_heights.py`` instead: one workbook
per Normal font, opened, each row's height read in points. It writes
``tests/captures/windows/row_height.layout.tsv.gz`` in the Mac's layout schema, without the Mac's
standard-height lines (the format reads no sheet property; the row without an element stands for
it). The groups ``rows_wide``, ``rows_ppem`` and ``rows_more`` (``capture/rows_wide.py``) write
``tests/captures/windows/row_height_wide.layout.tsv.gz``, ``row_height_ppem.layout.tsv.gz`` and
``row_height_more.layout.tsv.gz``
in the same schema, each naming its own suite and manifest.

The group ``builtin`` is ``capture/builtin_formats.py``'s probe: one workbook per group of
built-in number format ids, each row's format read as stored and as shown locally and every
value cell's text at a column width of 40. It writes
``tests/captures/windows/builtin_formats.layout.tsv`` in the Mac's layout schema.

The group ``picture_anchor`` is ``capture/picture_anchor.py``'s capture: one workbook per Normal
font and kind, the picture it inserts beside them, writing
``tests/captures/windows/picture_anchor.layout.tsv``; ``picture_offsets`` its pictures at offsets
inside cells, ``tests/captures/windows/picture_offsets.layout.tsv``; ``picture_hidden`` edges just
after hidden lines' starts, ``tests/captures/windows/picture_hidden.layout.tsv``.

The groups of ``capture/windows_layouts.py`` (``angled_formats``, ``underline_height``,
``alignment_pdf``, ``palette``, ``picture_dialog``,
``refused_formats``) write
``tests/captures/windows/<group>.layout.tsv``.

The group ``shape_fit`` is ``capture/shape_fit.py``'s capture (text boxes fitted to their
text), writing ``tests/captures/windows/shape_fit.layout.tsv``; ``shape_lines``
``capture/shape_lines.py``'s window pictures, ``tests/captures/windows/shape_lines.layout.tsv``
(``shape_lines_rest`` the other 19 faces', ``shape_lines_rest.layout.tsv``; ``shape_lines_ppem``
every ppem from 2 to 96 at zoom 100, ``shape_lines_ppem.layout.tsv``; ``shape_lines_sizes`` every
whole and half point from 1 to 72 at zoom 100, ``shape_lines_sizes.layout.tsv``);
``shape_fitted`` every box of ``capture/shape_fit.py`` fitted by ``fit_shapes``, writing
``windows/shape_fitted.layout.tsv``, ``shape_fit_rest.layout.tsv`` and ``shape_kern.layout.tsv.gz``
(``shape_fitted_more`` the further pairs and italic lines, ``shape_kern_more.layout.tsv.gz`` and
``shape_fit_italic.layout.tsv``; ``shape_lines_italic`` italic lines' pictures;
``shape_fitted_chart`` the pairs of numbers and five more faces, ``shape_kern_chart.layout.tsv.gz``,
with a workbook naming every measured face, so that the header lists their font files).
The group ``border_rows`` is ``capture/border_rows.py``'s capture, writing
``tests/captures/windows/border_rows.layout.tsv``.
The group ``border_fonts`` is ``capture/border_fonts.py``'s, writing
``tests/captures/windows/border_fonts.layout.tsv``.
The group ``row_styles`` is ``capture/row_styles.py``'s, writing
``tests/captures/windows/row_styles.layout.tsv``.
The groups ``column_descents`` and ``table_buttons`` are those scripts' captures, writing
``tests/captures/windows/column_descents.layout.tsv`` and ``table_buttons.layout.tsv``.
The group ``drill_widths`` is ``capture/drill_widths.py``'s (Windows only), writing
``tests/captures/windows/drill_widths.layout.tsv``.
The group ``drill_headers`` is ``capture/drill_headers.py``'s (Windows only), writing
``tests/captures/windows/drill_headers.layout.tsv``.
The group ``drill_pass`` is ``capture/drill_pass.py``'s (Windows only), writing
``tests/captures/windows/drill_pass.layout.tsv``.
The group ``drill_trigger`` is ``capture/drill_trigger.py``'s, writing
``tests/captures/windows/drill_trigger.layout.tsv.gz`` and the Mac's inputs in
``capture/build/files/drill_trigger/``.
The group ``drill_groups`` is ``capture/drill_groups.py``'s (Windows only), writing
``tests/captures/windows/drill_groups.layout.tsv.gz``.
The groups ``drill_edge`` and ``drill_sizes`` are those scripts' captures, writing
``tests/captures/windows/drill_edge.layout.tsv.gz`` and ``drill_sizes.layout.tsv.gz``, and the Mac's
inputs in ``capture/build/files/drill_edge/`` and ``capture/build/files/drill_sizes/``.
The groups ``general_fit`` and ``pivot_labels`` are those scripts' captures, writing
``tests/captures/windows/general_fit.layout.tsv`` and ``pivot_labels.layout.tsv``, and the Mac's
inputs in ``capture/build/files/<group>/``; ``pivot_labels_more`` and
``pivot_label_sizes``, ``pivot_label_buttons`` and ``pivot_label_large`` are its other Normal fonts.
The groups ``drill_values``, ``drill_values_more``, ``drill_lines`` and ``drill_breaks`` are
``capture/drill_values.py``'s, writing
``tests/captures/windows/<group>.layout.tsv.gz`` and the Mac's inputs in
``capture/build/files/<group>/``.
The groups ``typed_width``, ``typed_decimals``, ``typed_repeats`` and ``typed_formats`` are
``capture/typed_width.py``'s, writing
``tests/captures/windows/<group>.layout.tsv``.
The group ``drop_down`` is ``capture/drop_down.py``'s, writing
``tests/captures/windows/drop_down.layout.tsv`` and the Mac's inputs in
``capture/build/files/drop_down/``.
The group ``autofit_normal`` is ``capture/autofit_normal.py``'s, writing
``tests/captures/windows/autofit_normal.layout.tsv``.

``read`` checks the manifest's and the inputs' SHA-256 against the result's and writes, per suite,
``tests/captures/windows/<suite>.tsv`` (gzipped above 50 KB) in the schema of the Mac's suite
files, and ``<suite>.measure.tsv`` for a measure suite; the measuring groups of
``capture/faces_windows.py`` and ``capture/autofit_windows.py`` write gzipped measure files to
``tests/captures/windows/faces/`` and ``tests/captures/windows/autofit/``. The header names the
group's manifest, copied beside the files byte for byte as ``<group>.job.json``, and holds the
result's ``header`` whole, as one line of JSON (``job_header``).
"""

from __future__ import annotations

import datetime as dt
import gzip
import hashlib
import io
import json
import re
import shutil
import sys
import tempfile
import zipfile
from dataclasses import replace
from pathlib import Path
from typing import Any

from capture import (
    autofit_windows,
    drill_values,
    faces_windows,
    pivot_labels,
    substitutes,
    typed_width,
    windows_layouts,
)
from capture.build import Manifest, build
from capture.capture import _width_text, make_rows, write_suite
from capture.cases import (
    BLANK_FONTS,
    CARRIAGE_RETURN_STYLES,
    LINE_FEED_STYLES,
    SMALL_TEXT_SUITES,
    SMALLER_CELL_SUITES,
    SUITES,
    TINY_SUITES,
    Suite,
    distinct_measure_cases,
)
from capture.schema import COLUMNS
from capture.tiers import assign_tiers, rule_description

ROOT = Path(__file__).resolve().parents[1]
WINDOWS = ROOT / "tests" / "captures" / "windows"
FIXED_TIME = "2026-01-01T00:00:00Z"
ZIP_TIME = (1980, 1, 1, 0, 0, 0)


def _family(name: str) -> str:
    return next((f for f in ("aptos_narrow", "arial") if f in name), "calibri")


_TABLES = tuple(name for name in SUITES if re.match(r"(?:measure|space_fill)(?:\d|_)", name))
GROUPS: dict[str, tuple[str, ...]] = {
    # the glyph tables: autofit widths of every measured face, and the space by fill counts
    **{
        f"tables_{family}": tuple(n for n in _TABLES if _family(n) == family)
        for family in ("calibri", "aptos_narrow", "arial")
    },
    # the rules: columns without a width, file widths at 1/256 steps, fills past 255
    # characters, file widths at every size, cell fonts against the Normal font, error values
    "rules": tuple(
        name
        for name in SUITES
        if re.fullmatch(
            r"column_default_\w+|column_boundary\d+|long_fills|column_file\w*"
            r"|cell_font_styles|cell_font_large|cell_font_arial|error_width",
            name,
        )
        and name not in SMALL_TEXT_SUITES
    ),
    # validation: rows the tables were not fitted on, in two jobs of about ten minutes
    "validation_numbers": (
        "numeric_core_width",
        "numeric_core_width_aptos_narrow11",
        "numeric_core_width_arial10",
        "cell_font_numeric",
    ),
    "validation_general": tuple(
        name
        for name in SUITES
        if re.fullmatch(
            r"general_points\w+|general_literals_points|general_zero_sign|general_cell_font\w*"
            r"|cell_font|column_narrow\d+|general_text_narrow|general_sign_narrow|width_fill"
            r"|width_general\w*|huge_values|letters|letters_upper|elapsed_decimals",
            name,
        )
    ),
    # merged cells: the block's width read as its columns' points
    "merged": ("merged11", "merged14"),
    # Excel's TEXT over every format of the other suites, computed when the workbook opens
    "text_function": ("text_function",),
    # what a cell shows without a width: dates and times, rounding, fractions, texts
    "dates": ("datetime", "clock_boundaries", "clock_formulas", "date1904", "letters1904"),
    "rounding": (
        "conditions_rounding",
        "rounding_15digit",
        "numeric_core",
        "scientific",
        "subnormal",
        "lone_zero",
    ),
    "fractions": ("fraction", "fraction_percent", "fraction_threshold", "fraction_ties"),
    "texts": (
        "text_overflow",
        "empty_text",
        "limits",
        "hidden_zeros",
        "hidden_zeros_control",
        "selection_fallback",
        "parser_check",
        "colors",
    ),
    "random_fractions": ("fraction_random",),
    "text_function_1904": ("text_function1904",),
    # every format and value of the 2023 capture
    "all_formats": ("capture2026",),
    "general_exponents": ("general_exponent3", "general_exponent_sweep"),
    # columns whose widths fall on half a device unit, fonts past the measured sizes, wide glyphs
    "half_points": tuple(n for n in SUITES if n.startswith("column_half_points_")),
    "large_fits": tuple(n for n in SUITES if n.startswith("fit_large_")),
    "advance_tenths": ("advance_tenths11", "advance_tenths12"),
    # what autofit and the width decisions measure a pad (`_x`) as
    "padding": ("padding", "padding_aptos_narrow"),
    # the same for the blank of a `?`
    "blanks": tuple(BLANK_FONTS),
    # line breaks in a text, at widths and under autofit
    "line_breaks": (
        "line_breaks",
        "line_breaks_aptos_narrow",
        *LINE_FEED_STYLES,
    ),
    "carriage_returns": tuple(CARRIAGE_RETURN_STYLES),
    # cells and Normal fonts so small that a character has no width, and fills with none
    "tiny_fonts": TINY_SUITES,
    "fill_breaks": ("fill_breaks",),
    # cells whose own padding is smaller than the Normal font's
    "smaller_cells": tuple(SMALLER_CELL_SUITES),
    # text and Normal fonts under 8 points
    "small_text": SMALL_TEXT_SUITES,
    # language tags, and letters that are no codes, in en-US; formats in the regions
    # of Germany, Spain and Mexico, and the narrow no-break space
    "language_tags": ("language_tags", "language_calendars"),
    "text_letters": ("text_letters", "decimal_holes"),
    "language_names": ("language_names", "language_forms", "language_cells", "text_codes"),
    "german": ("german_formats", "german_autofit", "german_text"),
    "narrow_space": ("narrow_space",),
    "spanish": ("spanish_formats", "spanish_autofit", "spanish_text"),
    "mexican": ("mexican_formats", "mexican_autofit", "mexican_text"),
    # whole-pixel glyph advances per face, style and ppem (capture/faces_windows.py)
    **faces_windows.register(),
    # the autofit bonus of long texts, every pixel to 45 Normal digit widths
    **autofit_windows.register(),
    # what Excel measures faces it may lack as, by name and by family (capture/substitutes.py)
    **substitutes.register(),
}


def _cell(sheet: str, letter: str, row: int) -> str:
    return f"{sheet}!{letter}{row}"


def _steps(suite: Suite, manifest: Manifest) -> list[dict[str, Any]]:
    """The steps of one suite's workbook: what the Mac's capture script does, as operations."""
    if suite.merged and suite.width_source != "file":
        msg = f"{suite.name}: merged columns are written as a job only with file widths"
        raise ValueError(msg)
    n = manifest.n_rows
    steps: list[dict[str, Any]] = [{"op": "open"}]
    if manifest.date1904:  # switched on in Excel, as on the Mac
        steps.append({"op": "workbook", "set": {"date1904": True}})
        steps.append({"op": "workbook", "id": "date_system", "get": ["date1904"]})
    for spec in manifest.columns:
        col = spec.letter
        cells = f"cases!{col}1:{col}{n}"
        key = f"{col.lower()}"
        if spec.method == "clipboard":
            steps.append({"op": "copy_text", "id": f"clip_{key}", "range": cells})
            continue
        if spec.method == "string_value":
            steps.append({"op": "set_size", "columns": f"cases!{col}:{col}", "width": spec.width})
        steps.append({"op": "read", "id": f"text_{key}", "range": cells, "props": ["text"]})
        # a merged block's width is its columns' points together, each read
        last = _block_end(suite, manifest, spec.letter)
        top = _cell("cases", col, 1) if last == col else f"cases!{col}1:{last}1"
        steps.append({
            "op": "read", "id": f"size_{key}", "range": top, "props": ["column_width", "width"],
        })  # fmt: skip
    if manifest.colors:
        steps.append({
            "op": "read_format", "id": "colors", "range": f"cases!B1:B{n}",
            "props": ["font.color"], "display": True,
        })  # fmt: skip
    if manifest.measure_cells:
        first = manifest.measure_cells[0].rstrip("0123456789")
        last = manifest.measure_cells[-1].rstrip("0123456789")
        steps.append({"op": "autofit", "id": "autofit", "columns": f"measure!{first}:{last}"})
        steps.append({
            "op": "read", "id": "measure", "range": f"measure!{first}1:{last}1",
            "props": ["column_width", "width"],
        })  # fmt: skip
    steps.append({"op": "close", "save": False})
    return steps


def _block_end(suite: Suite, manifest: Manifest, letter: str) -> str:
    """The last column of the block a capture column starts: itself unless merged."""
    if not suite.merged:
        return letter
    from openpyxl.utils import column_index_from_string, get_column_letter

    k = [c.letter for c in manifest.columns].index(letter)
    return get_column_letter(column_index_from_string(letter) + len(suite.merged[k]) - 1)


def _fixed_copy(raw: Path, path: Path) -> None:
    """``raw`` rewritten to ``path`` with fixed zip times and document dates."""
    with zipfile.ZipFile(raw) as source, zipfile.ZipFile(path, "w") as out:
        for info in source.infolist():
            data = source.read(info.filename)
            if info.filename == "docProps/core.xml":
                text = re.sub(
                    r"(<dcterms:(?:created|modified)[^>]*>)[^<]*(<)",
                    rf"\g<1>{FIXED_TIME}\2",
                    data.decode("utf-8"),
                )
                data = text.encode("utf-8")
            entry = zipfile.ZipInfo(info.filename, date_time=ZIP_TIME)
            entry.compress_type = zipfile.ZIP_DEFLATED
            entry.external_attr = 0o600 << 16
            out.writestr(entry, data)


def _built(name: str, files: Path) -> tuple[Suite, Manifest]:
    suite = SUITES[name]()
    with tempfile.TemporaryDirectory() as tmp:
        manifest = build(suite, Path(tmp))
        _fixed_copy(Path(manifest.workbook), files / f"{name}.xlsx")
    return suite, manifest


def manifest_for(group: str, job_id: str, steps: list[dict[str, Any]], note: str) -> dict[str, Any]:
    purpose = f"xlformat capture group {group}: displayed text, widths and autofit per suite"
    return {
        "schema": 1,
        "job_id": job_id,
        "package": "xlformat",
        "purpose": purpose + (f"; {note}" if note else ""),
        "limits": {"job_seconds": 3600, "step_seconds": 600},
        "audit": False,
        "workbooks": steps,
    }


def _row_workbooks(files: Path) -> list[dict[str, Any]]:
    """The row-height workbooks of ``capture/row_heights.py``, one per Normal font."""
    from capture import row_heights

    n = len(row_heights.rows())
    workbooks = []
    for normal in row_heights.fonts():
        name = row_heights.file_name(normal)
        with tempfile.TemporaryDirectory() as tmp:
            _fixed_copy(row_heights.build(normal, Path(tmp)), files / name)
        steps = [
            {"op": "open"},
            {"op": "read", "id": "heights", "range": f"rows!A1:A{n}", "props": ["row_height"]},
            {"op": "close", "save": False},
        ]
        workbooks.append({"file": name, "steps": steps})
    return workbooks


def _rows_wide_workbooks(files: Path, group: str) -> list[dict[str, Any]]:
    """The workbooks of ``capture/rows_wide.py``'s group, one per family and style."""
    from capture import row_heights, rows_wide

    workbooks = []
    for name, _label, cases in rows_wide.workbooks(group):
        with tempfile.TemporaryDirectory() as tmp:
            built = row_heights.build(rows_wide.NORMAL, Path(tmp), cases, name)
            _fixed_copy(built, files / name)
        steps = [
            {"op": "open"},
            {
                "op": "read",
                "id": "heights",
                "range": f"rows!A1:A{len(cases)}",
                "props": ["row_height"],
            },
            {"op": "close", "save": False},
        ]
        workbooks.append({"file": name, "steps": steps})
    return workbooks


def _builtin_workbooks(files: Path) -> list[dict[str, Any]]:
    """The built-in format workbooks of ``capture/builtin_formats.py``, one per id group."""
    from capture import builtin_formats as bf

    last = "ABCDEFGHIJ"[len(bf.VALUES)]
    workbooks = []
    for ids in bf.GROUPS:
        name = f"builtin_{ids.start}_{ids.stop - 1}.xlsx"
        with tempfile.TemporaryDirectory() as tmp:
            _fixed_copy(bf.build(list(ids), name, Path(tmp)), files / name)
        n = len(ids)
        steps = [
            {"op": "open"},
            {"op": "set_size", "columns": f"builtin!B:{last}", "width": 40},
            {"op": "read", "id": "formats", "range": f"builtin!B1:B{n}",
             "props": ["number_format", "number_format_local"]},
            {"op": "read", "id": "texts", "range": f"builtin!B1:{last}{n}", "props": ["text"]},
            {"op": "close", "save": False},
        ]  # fmt: skip
        workbooks.append({"file": name, "steps": steps})
    return workbooks


def write(group: str, job_id: str, out: Path, note: str = "") -> Path:
    """The job folder ``out/<job_id>``."""
    folder = out / job_id
    files = folder / "files"
    files.mkdir(parents=True)
    if group.startswith("screen_"):
        from capture import screen_windows

        doc = screen_windows.manifest(group, job_id, screen_windows.workbooks(group, files), note)
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group in windows_layouts.GROUPS:
        layout_books = windows_layouts.workbooks(group, files)
        doc = windows_layouts.manifest(group, job_id, layout_books, note)
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group == "turned_rows":
        from capture import turned_rows

        books = []
        for normal in turned_rows.NORMALS:
            name = turned_rows.file_name(normal)
            with tempfile.TemporaryDirectory() as tmp:
                _fixed_copy(turned_rows.build(normal, Path(tmp)), files / name)
            books.append({"file": name, "steps": turned_rows.job_steps()})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite", "the height of rows of turned text"
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group in ("note_box", "note_box_more"):
        from capture import note_box

        books = []
        kinds = note_box.KINDS_MORE if group == "note_box_more" else note_box.KINDS
        for normal in note_box.NORMALS:
            for kind in kinds:
                name = note_box.file_name(normal, kind)
                with tempfile.TemporaryDirectory() as tmp:
                    _fixed_copy(note_box.build(normal, kind, Path(tmp)), files / name)
                books.append({"file": name, "steps": note_box.job_steps(normal, kind)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite", "where Excel puts a note's box"
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group == "autofit_normal":
        from capture import autofit_normal

        books = []
        for normal, cell in autofit_normal.BOOKS:
            name = autofit_normal.file_name(normal, cell)
            with tempfile.TemporaryDirectory() as tmp:
                _fixed_copy(autofit_normal.build(normal, cell, Path(tmp)), files / name)
            books.append({"file": name, "steps": autofit_normal.job_steps(normal, cell)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite", "autofit of long texts"
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group == "drop_down":
        from capture import drop_down

        books = []
        for normal in drop_down.NORMALS:
            name = drop_down.file_name(normal)
            with tempfile.TemporaryDirectory() as tmp:
                _fixed_copy(drop_down.build(normal, Path(tmp)), files / name)
            books.append({"file": name, "steps": drop_down.job_steps(normal)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite", "columns fitted under drop-down buttons"
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group == "column_descents":
        from capture import column_descents

        books = []
        for normal in column_descents.NORMALS:
            name = column_descents.file_name(normal)
            with tempfile.TemporaryDirectory() as tmp:
                _fixed_copy(column_descents.build(normal, Path(tmp)), files / name)
            books.append({"file": name, "steps": column_descents.job_steps(normal)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite", "descents under styled columns"
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group == "drill_trigger":
        from capture import drill_trigger

        books = []
        for normal in drill_trigger.NORMALS:
            name = drill_trigger.file_name(normal)
            with tempfile.TemporaryDirectory() as tmp:
                _fixed_copy(drill_trigger.build(normal, Path(tmp)), files / name)
            books.append({"file": name, "steps": drill_trigger.job_steps(normal)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite",
            "columns Show Details fits or widens: the choice",
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group == "drill_groups":
        from capture import drill_groups

        books = []
        for normal in drill_groups.NORMALS:
            name = drill_groups.file_name(normal)
            with tempfile.TemporaryDirectory() as tmp:
                _fixed_copy(drill_groups.build(normal, Path(tmp)), files / name)
            books.append({"file": name, "steps": drill_groups.job_steps(normal)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite",
            "columns Show Details takes across fonts",
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group == "drill_sizes":
        from capture import drill_sizes

        books = []
        for normal in drill_sizes.NORMALS:
            name = drill_sizes.file_name(normal)
            with tempfile.TemporaryDirectory() as tmp:
                _fixed_copy(drill_sizes.build(normal, Path(tmp)), files / name)
            books.append({"file": name, "steps": drill_sizes.job_steps(normal)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite",
            "columns Show Details chooses between its routes for",
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group == "drill_edge":
        from capture import drill_edge

        books = []
        for normal in drill_edge.NORMALS:
            name = drill_edge.file_name(normal)
            with tempfile.TemporaryDirectory() as tmp:
                _fixed_copy(drill_edge.build(normal, Path(tmp)), files / name)
            books.append({"file": name, "steps": drill_edge.job_steps(normal)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite",
            "columns Show Details chooses between its routes for",
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group == "general_fit":
        from capture import general_fit

        books = []
        for normal in general_fit.NORMALS:
            name = general_fit.file_name(normal)
            with tempfile.TemporaryDirectory() as tmp:
                _fixed_copy(general_fit.build(normal, Path(tmp)), files / name)
            books.append({"file": name, "steps": general_fit.job_steps(normal)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite",
            "columns fitted to numbers",
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group in drill_values.SUITES:
        books = []
        for normal in drill_values.SUITES[group]:
            name = drill_values.file_name(normal)
            with tempfile.TemporaryDirectory() as tmp:
                _fixed_copy(drill_values.build(normal, Path(tmp)), files / name)
            books.append({"file": name, "steps": drill_values.job_steps(normal)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite",
            "columns Show Details fits for their values",
        )
        if group in drill_values.REGIONS:
            doc["region"] = drill_values.REGIONS[group]
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group in typed_width.SUITES:
        books = []
        for normal in typed_width.SUITES[group].normals:
            name = typed_width.file_name(group, normal)
            with tempfile.TemporaryDirectory() as tmp:
                _fixed_copy(typed_width.build(group, normal, Path(tmp)), files / name)
            books.append({"file": name, "steps": typed_width.job_steps(group, normal)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite",
            "columns widened for numbers typed into them",
        )
        doc["limits"] = {"job_seconds": 7200, "step_seconds": 600}  # over 1,200 entries typed
        if (region := typed_width.SUITES[group].region) is not None:
            doc["region"] = region
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group in pivot_labels.SUITES:
        books = []
        for normal in pivot_labels.SUITES[group]:
            name = pivot_labels.file_name(normal)
            with tempfile.TemporaryDirectory() as tmp:
                _fixed_copy(pivot_labels.build(group, normal, Path(tmp)), files / name)
            books.append({"file": name, "steps": pivot_labels.job_steps(group, normal)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite",
            "columns fitted to pivot labels",
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group == "drill_pass":
        from capture import drill_pass

        books = []
        for normal in drill_pass.NORMALS:
            name = drill_pass.file_name(normal)
            with tempfile.TemporaryDirectory() as tmp:
                _fixed_copy(drill_pass.build(normal, Path(tmp)), files / name)
            books.append({"file": name, "steps": drill_pass.job_steps(normal)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite",
            "columns Show Details widens on its header pass",
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group == "drill_headers":
        from capture import drill_headers

        books = []
        for normal in drill_headers.NORMALS:
            name = drill_headers.file_name(normal)
            with tempfile.TemporaryDirectory() as tmp:
                _fixed_copy(drill_headers.build(normal, Path(tmp)), files / name)
            books.append({"file": name, "steps": drill_headers.job_steps(normal)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite",
            "columns Show Details widens for headers",
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group == "drill_widths":
        from capture import drill_widths

        books = []
        for normal in drill_widths.NORMALS:
            name = drill_widths.file_name(normal)
            with tempfile.TemporaryDirectory() as tmp:
                _fixed_copy(drill_widths.build(normal, Path(tmp)), files / name)
            books.append({"file": name, "steps": drill_widths.job_steps(normal)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite", "columns Show Details widens"
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group == "table_buttons":
        from capture import table_buttons

        books = []
        for normal in table_buttons.NORMALS:
            name = table_buttons.file_name(normal, "windows")
            with tempfile.TemporaryDirectory() as tmp:
                _fixed_copy(table_buttons.build(normal, "windows", Path(tmp)), files / name)
            books.append({"file": name, "steps": table_buttons.job_steps(normal)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite", "columns fitted under table buttons"
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group == "row_styles":
        from capture import row_styles

        books = []
        for normal in row_styles.NORMALS:
            name = row_styles.file_name(normal)
            with tempfile.TemporaryDirectory() as tmp:
                _fixed_copy(row_styles.build(normal, Path(tmp)), files / name)
            books.append({"file": name, "steps": row_styles.job_steps(normal)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite", "rows with styles of their own"
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group == "border_fonts":
        from capture import border_fonts

        books = []
        for normal in border_fonts.NORMALS:
            name = border_fonts.file_name(normal)
            with tempfile.TemporaryDirectory() as tmp:
                _fixed_copy(border_fonts.build(normal, Path(tmp)), files / name)
            books.append({"file": name, "steps": border_fonts.job_steps(normal)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite", "rows marked by borders in small fonts"
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group in ("shape_fitted", "shape_fitted_more", "shape_fitted_chart"):
        from capture import shape_fit

        books = []
        chosen = {
            "shape_fitted": shape_fit.FITTED_GROUPS,
            "shape_fitted_more": shape_fit.MORE_GROUPS,
            "shape_fitted_chart": shape_fit.CHART_GROUPS,
        }[group]
        if group == "shape_fitted_chart":
            with tempfile.TemporaryDirectory() as tmp:
                _fixed_copy(shape_fit.build_faces(Path(tmp)), files / shape_fit.FACES_BOOK)
            steps = [{"op": "open"}, {"op": "close", "save": False}]
            books.append({"file": shape_fit.FACES_BOOK, "steps": steps})
        for name in chosen:
            with tempfile.TemporaryDirectory() as tmp:
                built = shape_fit.build(name, "windows", Path(tmp))
                _fixed_copy(built, files / shape_fit.file_name(name))
            books.append({"file": shape_fit.file_name(name), "steps": shape_fit.fitted_steps(name)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite", "text boxes fitted by fit_shapes"
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group in (
        "shape_lines",
        "shape_lines_rest",
        "shape_lines_ppem",
        "shape_lines_sizes",
        "shape_lines_multi",
        "shape_lines_offsets",
        "shape_lines_italic",
        "shape_lines_frame",
    ):
        from capture import shape_lines

        books = []
        for name in shape_lines.JOB_WORKBOOKS[group]:
            with tempfile.TemporaryDirectory() as tmp:
                built = shape_lines.build(name, Path(tmp))
                _fixed_copy(built, files / shape_lines.file_name(name))
            books.append(
                {"file": shape_lines.file_name(name), "steps": shape_lines.job_steps(name)}
            )
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite", "where a text box's lines are drawn"
        )
        if group in ("shape_lines_ppem", "shape_lines_sizes"):  # thousands of views
            doc["limits"] = {"job_seconds": 7200, "step_seconds": 600}
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group == "shape_fit":
        from capture import shape_fit

        books = []
        for name in shape_fit.FIT_GROUPS:
            with tempfile.TemporaryDirectory() as tmp:
                built = shape_fit.build(name, "windows", Path(tmp))
                _fixed_copy(built, files / shape_fit.file_name(name))
            books.append({"file": shape_fit.file_name(name), "steps": shape_fit.job_steps(name)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite", "text boxes fitted to their text"
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group == "border_rows":
        from capture import border_rows

        books = []
        for normal in border_rows.NORMALS:
            name = border_rows.file_name(normal)
            with tempfile.TemporaryDirectory() as tmp:
                _fixed_copy(border_rows.build(normal, Path(tmp)), files / name)
            books.append({"file": name, "steps": border_rows.job_steps(normal)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite", "rows beside thick borders"
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group in ("picture_offsets", "picture_hidden"):
        from capture import picture_anchor

        books = []
        sheets = picture_anchor.stored_sheets()
        normals, kinds, _ = picture_anchor.OFFSET_GROUPS[group]
        for normal in normals:
            for kind in kinds:
                name = picture_anchor.file_name(normal, kind, group)
                with tempfile.TemporaryDirectory() as tmp:
                    built = picture_anchor.build(normal, kind, Path(tmp))
                    _fixed_copy(built, files / name)
                sheet = sheets[normal.label, kind]
                steps = picture_anchor.offset_steps(normal, kind, sheet, group)
                books.append({"file": name, "steps": steps})
        (files / picture_anchor.IMAGE).write_bytes(picture_anchor.png())
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite",
            "where Excel anchors a picture at an offset",
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group == "picture_anchor":
        from capture import picture_anchor

        books = []
        for normal in picture_anchor.NORMALS:
            for kind in picture_anchor.KINDS:
                name = picture_anchor.file_name(normal, kind)
                with tempfile.TemporaryDirectory() as tmp:
                    _fixed_copy(picture_anchor.build(normal, kind, Path(tmp)), files / name)
                books.append({"file": name, "steps": picture_anchor.job_steps(normal, kind)})
        (files / picture_anchor.IMAGE).write_bytes(picture_anchor.png())
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite", "where Excel anchors a picture"
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group in (
        "wrap_fit",
        "wrap_lines",
        "wrap_held",
        "wrap_capped",
        "wrap_breaks",
        "wrap_buttons",
        "wrap_numbers",
        "wrap_bare_buttons",
        "wrap_small",
        "wrap_large",
    ):
        from capture import wrap_fit

        design = group.removeprefix("wrap_")
        books = []
        for normal, first, found in wrap_fit.workbooks(design):
            name = wrap_fit.file_name(normal, design, first)
            with tempfile.TemporaryDirectory() as tmp:
                made = wrap_fit.build(normal, Path(tmp), design=design, found=found, first=first)
                _fixed_copy(made, files / name)
            books.append({"file": name, "steps": wrap_fit.job_steps(design, found)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite", "wrapped cells and their AutoFit"
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group == "row_fit_accounting":
        from capture import row_fit

        name = row_fit.ACCOUNTING_FILE
        with tempfile.TemporaryDirectory() as tmp:
            built = row_fit.build(
                row_fit.FACES_NORMAL, Path(tmp), descent=(False, False), accounting=True
            )
            _fixed_copy(built, files / name)
        books = [{"file": name, "steps": row_fit.accounting_job_steps()}]
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite", "fitted rows as Excel saves them"
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group == "row_fit_faces":
        from capture import row_fit

        books = []
        for face in row_fit.FACES:
            name = row_fit.face_name(face)
            with tempfile.TemporaryDirectory() as tmp:
                built = row_fit.build(
                    row_fit.FACES_NORMAL, Path(tmp), descent=(False, False), face=face
                )
                _fixed_copy(built, files / name)
            books.append({"file": name, "steps": row_fit.faces_job_steps(face)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite", "fitted rows as Excel saves them"
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group == "row_fit":
        from capture import row_fit

        books = []
        for normal in row_fit.NORMALS:
            name = row_fit.file_name(normal)
            with tempfile.TemporaryDirectory() as tmp:
                _fixed_copy(row_fit.build(normal, Path(tmp)), files / name)
            books.append({"file": name, "steps": row_fit.job_steps(normal)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite", "fitted rows as Excel saves them"
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group == "col_widths":
        from capture import col_widths

        books = []
        for normal in col_widths.NORMALS:
            name = col_widths.file_name(normal)
            with tempfile.TemporaryDirectory() as tmp:
                _fixed_copy(col_widths.build(normal, Path(tmp)), files / name)
            books.append({"file": name, "steps": col_widths.job_steps(normal)})
        doc = manifest_for(group, job_id, books, note)
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite", "the column widths Excel stores"
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    if group in ("rows", "rows_wide", "rows_ppem", "rows_more", "rows_names", "builtin"):
        if group in ("rows_wide", "rows_ppem", "rows_more", "rows_names"):
            books = _rows_wide_workbooks(files, group)
        else:
            books = _row_workbooks(files) if group == "rows" else _builtin_workbooks(files)
        doc = manifest_for(group, job_id, books, note)
        what = "the built-in number formats" if group == "builtin" else "the height of every row"
        doc["purpose"] = doc["purpose"].replace(
            "displayed text, widths and autofit per suite", what
        )
        (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
        return folder
    workbooks = []
    regions = set()
    for name in GROUPS[group]:
        suite, manifest = _built(name, files)
        workbooks.append({"file": f"{name}.xlsx", "steps": _steps(suite, manifest)})
        regions.add(suite.region)
    doc = manifest_for(group, job_id, workbooks, note)
    (region,) = regions  # a job runs in one
    if region is not None:
        doc["region"] = region
    (folder / "job.json").write_text(json.dumps(doc, indent=1) + "\n", encoding="utf-8")
    return folder


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _hex(bgr: object) -> str:
    """Excel for Windows' ``Font.Color``, a BGR long, as the Mac's suites write it: ``RRGGBB``."""
    if not isinstance(bgr, (int, float)):
        msg = f"font color {bgr!r}"
        raise ValueError(msg)
    v = int(bgr)
    return f"{v & 0xFF:02X}{(v >> 8) & 0xFF:02X}{(v >> 16) & 0xFF:02X}"


def _number(v: object) -> str:
    assert isinstance(v, (int, float)), v
    return str(float(v))


def _clipboard(text: str | None, n: int) -> list[str]:
    cells = (text or "").replace("\r\n", "\n").replace("\r", "\n").split("\n")
    if len(cells) == n + 1 and cells[-1] == "":
        cells.pop()
    return cells


def _results(wb: dict[str, Any]) -> dict[str, Any]:
    if wb.get("status") != "ok":
        msg = f"{wb.get('file')}: workbook status {wb.get('status')!r}"
        raise ValueError(msg)
    out = {}
    for step in wb["steps"]:
        if step.get("status") != "ok":
            msg = f"{wb.get('file')}: step {step.get('op')} {step.get('id')}: {step.get('error')}"
            raise ValueError(msg)
        if "id" in step:
            out[step["id"]] = step.get("result")
    return out


def _suite_files(
    name: str, group: str, results: dict[str, Any], header: dict[str, Any]
) -> list[Path]:
    suite = SUITES[name]()
    with tempfile.TemporaryDirectory() as tmp:
        manifest = build(suite, Path(tmp))
    n = manifest.n_rows
    columns: dict[str, list[str]] = {}
    meta: dict[str, str] = {}
    for spec in manifest.columns:
        key = spec.letter.lower()
        if spec.method == "clipboard":
            columns[spec.letter] = _clipboard(results[f"clip_{key}"]["text"], n)
        else:
            columns[spec.letter] = [row[0] for row in results[f"text_{key}"]["text"]]
            size = results[f"size_{key}"]
            meta[f"actual_width_{spec.letter}"] = _number(size["column_width"][0][0])
            # a merged block: its columns' points together (a hidden column reads 0)
            meta[f"points_{spec.letter}"] = _number(sum(float(w) for w in size["width"][0]))
        if len(columns[spec.letter]) != n:
            msg = f"{name} column {spec.letter}: {len(columns[spec.letter])} cells, not {n}"
            raise ValueError(msg)
    colors = None
    if manifest.colors:
        colors = [_hex(row[0]["font.color"]) for row in results["colors"]["cells"]]
    made = make_rows(suite.cases, manifest, columns, meta, colors)
    if suite.merged:
        # a merged row's width is the block's points, as Excel for Windows measured them
        n = len(suite.cases)  # make_rows gives each capture column's rows in turn
        made = [
            replace(r, width=_width_text(float(meta[f"points_{manifest.columns[i // n].letter}"])))
            for i, r in enumerate(made)
        ]
    rows = assign_tiers(made, suite.fast_cap)
    env = header.get("environment", {})
    excel = env.get("excel", {})
    head = {
        "suite": name,
        "platform": "windows",
        "excel_build": str(excel.get("build", "")),
        "job": f"{group}.job.json",
        "job_id": str(header.get("job_id", "")),
        "workbook_font": f"{suite.font_name} {suite.font_size or 11}",
        "captured": dt.date.today().isoformat(),
        "generator": f"capture.cases.{name}, capture/job.py",
        "method": "; ".join(
            f"width {'none' if c.width is None else c.width}={c.method}" for c in manifest.columns
        )
        + ("; colors=display format font color per cell" if manifest.colors else ""),
        "numbers": "repr",
        "widths": "exact",
        "column_points": " ".join(
            f"{c.letter}={meta[f'points_{c.letter}']}"
            for c in manifest.columns
            if f"points_{c.letter}" in meta
        ),
        "tier_rule": rule_description(suite.fast_cap),
        **({"width_source": "file"} if suite.width_source == "file" else {}),
        **(
            {"sheet_format": " ".join(f"{k}={v:g}" for k, v in suite.sheet_format)}
            if suite.sheet_format
            else {}
        ),
        **({"show_zeros": "0"} if not suite.show_zeros else {}),
        **({"region": suite.region} if suite.region else {}),
        "job_header": json.dumps(header, sort_keys=True, ensure_ascii=False),
        "columns": " ".join(COLUMNS),
    }
    written = [write_suite(WINDOWS / f"{name}.tsv", head, rows)]
    if manifest.measure_cells:
        measured = results["measure"]
        widths = measured["column_width"][0]
        points = measured["width"][0]
        entries = distinct_measure_cases(suite.cases)
        fonts = any(c.font is not None for c in entries)
        path = WINDOWS / f"{name}.measure.tsv"
        with path.open("w", encoding="utf-8") as f:
            f.write(
                "# autofit column width (Excel units) per distinct (value, format); font: "
                f"{head['workbook_font']}; job: {group}.job.json, {head['job_id']}\n"
            )
            f.write(
                "value_type\tvalue_repr\tformat\tautofit_width\tautofit_points"
                + ("\tcell_font\n" if fonts else "\n")
            )
            for case, w, pt in zip(entries, widths, points, strict=True):
                font = ("\t" + (case.font.label if case.font else "")) if fonts else ""
                f.write(
                    f"{case.value_type}\t{case.value_repr}\t{case.format!r}\t{_number(w)}"
                    f"\t{_number(pt)}{font}\n"
                )
        written.append(path)
    return written


def _faces_file(
    name: str, group: str, results: dict[str, Any], header: dict[str, Any], folder: Path
) -> Path:
    """A measuring suite's autofit widths: ``<folder>/<suite>.measure.tsv.gz``.

    The measure file of the Mac's faces captures, gzipped, its second line the job's header.
    """
    suite = SUITES[name]()
    with tempfile.TemporaryDirectory() as tmp:
        manifest = build(suite, Path(tmp))
    entries = distinct_measure_cases(suite.cases)
    measured = results["measure"]
    widths, points = measured["column_width"][0], measured["width"][0]
    if not (len(entries) == len(widths) == len(points) == len(manifest.measure_cells)):
        msg = f"{name}: {len(widths)} widths for {len(entries)} measure cells"
        raise ValueError(msg)
    excel = header.get("environment", {}).get("excel", {})
    lines = [
        "# autofit column width (Excel units) per distinct (value, format); font: "
        f"{suite.font_name} {suite.font_size}; job: {group}.job.json, "
        f"{header.get('job_id', '')}; excel_build: {excel.get('build', '')}",
        "# job_header: " + json.dumps(header, sort_keys=True, ensure_ascii=False),
        "value_type\tvalue_repr\tformat\tautofit_width\tautofit_points\tcell_font",
    ]
    for case, w, pt in zip(entries, widths, points, strict=True):
        label = case.font.label if case.font else ""
        lines.append(
            f"{case.value_type}\t{case.value_repr}\t{case.format!r}\t{_number(w)}"
            f"\t{_number(pt)}\t{label}"
        )
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / f"{name}.measure.tsv.gz"
    text = "\n".join(lines) + "\n"
    path.write_bytes(gzip.compress(text.encode("utf-8"), mtime=0))
    return path


def read(group: str, job: Path, result: Path) -> list[Path]:
    """The suite files from a job folder and its result folder (``result.json``)."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    if header["manifest_sha256"] != _sha256(job / "job.json"):
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    for name, entry in header["inputs"].items():
        if entry["sha256"] != _sha256(job / "files" / name):
            sys.exit(f"the result's input {name} is not this job's")
    WINDOWS.mkdir(parents=True, exist_ok=True)
    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    written: list[Path] = []
    if group.startswith("screen_"):
        from capture import screen_windows

        written += screen_windows.read(group, job, result, outcome, WINDOWS)
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group in windows_layouts.GROUPS:
        written.append(windows_layouts.read(group, result, outcome, WINDOWS))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group == "turned_rows":
        from capture import turned_rows

        written.append(turned_rows.read_job(outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group in ("note_box", "note_box_more"):
        from capture import note_box

        written.append(note_box.read_job(result, outcome, group == "note_box_more"))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group == "autofit_normal":
        from capture import autofit_normal

        written.append(autofit_normal.read_job(result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group == "drop_down":
        from capture import drop_down

        written.append(drop_down.read_job(result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group == "column_descents":
        from capture import column_descents

        written.append(column_descents.read_job(result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group == "drill_trigger":
        from capture import drill_trigger

        written.append(drill_trigger.read_job(result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group == "drill_groups":
        from capture import drill_groups

        written.append(drill_groups.read_job(result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group == "drill_sizes":
        from capture import drill_sizes

        written.append(drill_sizes.read_job(result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group == "drill_edge":
        from capture import drill_edge

        written.append(drill_edge.read_job(result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group == "general_fit":
        from capture import general_fit

        written.append(general_fit.read_job(result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group in drill_values.SUITES:
        written.append(drill_values.read_job(group, result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group in typed_width.SUITES:
        written.append(typed_width.read_job(group, result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group in pivot_labels.SUITES:
        written.append(pivot_labels.read_job(group, result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group == "drill_pass":
        from capture import drill_pass

        written.append(drill_pass.read_job(result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group == "drill_headers":
        from capture import drill_headers

        written.append(drill_headers.read_job(result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group == "drill_widths":
        from capture import drill_widths

        written.append(drill_widths.read_job(result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group == "table_buttons":
        from capture import table_buttons

        written.append(table_buttons.read_job(result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group == "row_styles":
        from capture import row_styles

        written.append(row_styles.read_job(result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group == "border_fonts":
        from capture import border_fonts

        written.append(border_fonts.read_job(result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group in ("shape_fitted", "shape_fitted_more", "shape_fitted_chart"):
        from capture import shape_fit

        if group == "shape_fitted":
            written += shape_fit.read_fitted(result, outcome)
        elif group == "shape_fitted_more":
            written += shape_fit.read_fitted_more(result, outcome)
        else:
            written += shape_fit.read_fitted_chart(result, outcome)
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group in (
        "shape_lines",
        "shape_lines_rest",
        "shape_lines_ppem",
        "shape_lines_sizes",
        "shape_lines_multi",
        "shape_lines_offsets",
        "shape_lines_italic",
        "shape_lines_frame",
    ):
        from capture import shape_lines

        written.append(shape_lines.read_job(result, outcome, group))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group == "shape_fit":
        from capture import shape_fit

        written.append(shape_fit.read_job(result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group == "border_rows":
        from capture import border_rows

        written.append(border_rows.read_job(result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group in ("picture_offsets", "picture_hidden"):
        from capture import picture_anchor

        written.append(picture_anchor.read_offsets_job(result, outcome, group))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group == "picture_anchor":
        from capture import picture_anchor

        written.append(picture_anchor.read_job(result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group in (
        "wrap_fit",
        "wrap_lines",
        "wrap_held",
        "wrap_capped",
        "wrap_breaks",
        "wrap_buttons",
        "wrap_numbers",
        "wrap_bare_buttons",
        "wrap_small",
        "wrap_large",
    ):
        from capture import wrap_fit

        written.append(wrap_fit.read_job(outcome, group.removeprefix("wrap_")))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group == "row_fit_accounting":
        from capture import row_fit

        written.append(row_fit.read_accounting_job(result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group == "row_fit_faces":
        from capture import row_fit

        written.append(row_fit.read_faces_job(result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group == "row_fit":
        from capture import row_fit

        written.append(row_fit.read_job(result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group == "col_widths":
        from capture import col_widths

        written.append(col_widths.read_job(result, outcome))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    if group in ("rows", "rows_wide", "rows_ppem", "rows_more", "rows_names", "builtin"):
        if group in ("rows_wide", "rows_ppem", "rows_more", "rows_names"):
            written.append(_rows_wide_layout(by_file, header, group))
        else:
            layout = _row_layout if group == "rows" else _builtin_layout
            written.append(layout(by_file, header))
        shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
        return written
    for name in GROUPS[group]:
        results = _results(by_file[f"{name}.xlsx"])
        if group in faces_windows.JOB_GROUPS:
            written.append(_faces_file(name, group, results, header, faces_windows.FACES_DIR))
            continue
        if group in autofit_windows.JOB_GROUPS:
            written.append(_faces_file(name, group, results, header, autofit_windows.AUTOFIT_DIR))
            continue
        if group in substitutes.JOB_GROUPS:
            written.append(_faces_file(name, group, results, header, substitutes.WINDOWS_DIR))
            continue
        written += _suite_files(name, group, results, header)
    shutil.copyfile(job / "job.json", WINDOWS / f"{group}.job.json")
    return written


def _row_layout(by_file: dict[str, Any], header: dict[str, Any]) -> Path:
    from capture import row_heights

    cases = row_heights.rows()
    path = WINDOWS / "row_height.layout.tsv.gz"
    with gzip.GzipFile(path, "wb", mtime=0) as raw, io.TextIOWrapper(raw, "utf-8") as out:
        out.write("# suite: row_height (capture.row_heights, capture/job.py); Excel for Windows\n")
        out.write("# platform: windows\n# job: rows.job.json\n")
        out.write(f"# job_id: {header.get('job_id', '')}\n")
        out.write(
            "# method: one workbook per Normal font, opened by the job; the row height of each "
            "row read in points; no standard-height line (the row without an element stands "
            "for it); <sheetFormatPr> as openpyxl writes it (no customHeight)\n"
        )
        out.write(f"# job_header: {json.dumps(header, sort_keys=True, ensure_ascii=False)}\n")
        out.write("normal_font\trow\ttag\theight\n")
        for normal in row_heights.fonts():
            got = _results(by_file[row_heights.file_name(normal)])["heights"]["row_height"]
            if len(got) != len(cases):
                msg = f"{normal.label}: {len(got)} heights, not {len(cases)}"
                raise ValueError(msg)
            for r, (case, (height,)) in enumerate(zip(cases, got, strict=True), 1):
                out.write(f"{normal.label}\t{r}\t{case.tag}\t{float(height):g}\n")
    return path


def _rows_wide_layout(by_file: dict[str, Any], header: dict[str, Any], group: str) -> Path:
    from capture import rows_wide

    path = rows_wide.layout_path(group)
    suite = path.name.split(".")[0]
    with gzip.GzipFile(path, "wb", mtime=0) as raw, io.TextIOWrapper(raw, "utf-8") as out:
        out.write(f"# suite: {suite} (capture.rows_wide, capture/job.py); Excel for Windows\n")
        out.write(f"# platform: windows\n# job: {group}.job.json\n")
        out.write(f"# job_id: {header.get('job_id', '')}\n")
        out.write(
            "# method: one workbook per family and style, Normal font Calibri 11, opened by the "
            "job; the row height of each row read in points; <sheetFormatPr> as openpyxl writes "
            "it (no customHeight)\n"
        )
        out.write(f"# job_header: {json.dumps(header, sort_keys=True, ensure_ascii=False)}\n")
        out.write("workbook\trow\ttag\theight\n")
        for name, _label, cases in rows_wide.workbooks(group):
            got = _results(by_file[name])["heights"]["row_height"]
            if len(got) != len(cases):
                msg = f"{name}: {len(got)} heights, not {len(cases)}"
                raise ValueError(msg)
            for r, (case, (height,)) in enumerate(zip(cases, got, strict=True), 1):
                out.write(f"{name}\t{r}\t{case.tag}\t{float(height):g}\n")
    return path


def _builtin_layout(by_file: dict[str, Any], header: dict[str, Any]) -> Path:
    from capture import builtin_formats as bf

    path = WINDOWS / "builtin_formats.layout.tsv"
    lines = [
        "# suite: builtin_formats (capture.builtin_formats, capture/job.py); Excel for Windows",
        "# platform: windows",
        "# job: builtin.job.json",
        f"# job_id: {header.get('job_id', '')}",
        "# method: <xf numFmtId> with no <numFmt>, the cell's text at column width 40, number "
        "format and number format local of the cell; values: "
        + ", ".join(f"{label}={value!r}" for label, value in bf.VALUES),
        f"# job_header: {json.dumps(header, sort_keys=True, ensure_ascii=False)}",
        "\t".join(["id", "number_format", "number_format_local", *(v for v, _ in bf.VALUES)]),
    ]
    for ids in bf.GROUPS:
        wb = by_file[f"builtin_{ids.start}_{ids.stop - 1}.xlsx"]
        if wb.get("steps") and wb["steps"][0].get("status") == "refused":
            lines += [f"{i}\trefused" for i in ids]
            continue
        got = _results(wb)
        formats, texts = got["formats"], got["texts"]["text"]
        for k, ident in enumerate(ids):
            fields = [formats["number_format"][k][0], formats["number_format_local"][k][0]]
            lines.append("\t".join([str(ident), *(repr(str(x)) for x in fields + texts[k])]))
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return path


def main(argv: list[str]) -> None:
    if argv[:1] == ["write"] and len(argv) in (4, 5):
        print(write(argv[1], argv[2], Path(argv[3]), argv[4] if len(argv) == 5 else ""))
    elif argv[:1] == ["read"] and len(argv) == 4:
        for path in read(argv[1], Path(argv[2]), Path(argv[3])):
            print(path)
    else:
        sys.exit(__doc__)


if __name__ == "__main__":
    main(sys.argv[1:])
