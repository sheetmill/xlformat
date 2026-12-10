"""The room a pivot table's labels take in the column Excel fits to them: both platforms.

    uv run python -m capture.job write pivot_labels JOB_ID OUT_DIR       # a Windows job
    uv run python -m capture.job read pivot_labels JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_labels run GROUP ...   # drives Excel for Mac over the copies

Two groups, ``pivot_labels`` and ``pivot_labels_more``, six Normal fonts each (:data:`SUITES`:
one job of twelve runs Excel past the job's memory limit). One workbook per font; each case of
:func:`cases` has its own source on ``data`` and its own table on ``pivot``, :data:`ACROSS`
columns from the next, so a column is fitted to one table. In each, one label is long and the
others one letter, so it decides its column: a row label at each depth of compact tables of one
to six row fields, without a table style (so drawn regular) and some in ``PivotStyleLight16``
(outer labels bold); a subtotal at the bottom of its group; and the outer of two column fields'
labels. A label comes in widths half a digit apart (:func:`labels`), over a whole step of
AutoFit's long-text bonus.

A third group, ``pivot_label_sizes``, has one label at each of three depths under eight faces at
twelve sizes, for the size of the button. ``pivot_label_buttons`` is the same under the other
faces measured on the Mac at 8 to 13 points, where its button follows no rule found, and six faces
at 8.5 and 10.5. (Windows has no Helvetica: there its workbooks show the face Excel puts in its
place.) ``pivot_label_large`` has those faces at 14 to 24 points, and four at more half sizes.

The Windows job builds each table (``pivot_table``, ``pivot_settings``) and refreshes it, which
fits it, and its saved copy is the Mac's input (``capture/build/files/<group>/``,
``capture/job_copies.py``): Excel for Mac sets
each fitted column wide, changes a value and refreshes. Writes
``tests/captures/windows/<group>.layout.tsv`` and ``tests/captures/<group>.layout.tsv``.
"""

from __future__ import annotations

import json
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from capture.border_rows import _sheets, write_layout
from capture.cases import CellFont
from capture.cli import checked
from capture.job_copies import copies_dir, job_copy

ROOT = Path(__file__).resolve().parents[1]
CAPTURES = ROOT / "tests" / "captures"
OTHER_FACES = (
    "Aptos",
    "Arial Black",
    "Book Antiqua",
    "Bookman Old Style",
    "Calibri Light",
    "Candara",
    "Century Gothic",
    "Comic Sans MS",
    "Consolas",
    "Courier",
    "Garamond",
    "Georgia",
    "Haettenschweiler",
    "Helvetica",
    "Impact",
    "Lucida Console",
    "Rockwell",
    "Tahoma",
    "Trebuchet MS",
)
"""The faces measured on the Mac that ``pivot_label_sizes`` leaves out."""
SUITES = {
    "pivot_labels": (
        CellFont("Calibri", 11),
        CellFont("Aptos Narrow", 12),
        CellFont("Arial", 10),
        CellFont("Arial", 12),
        CellFont("Times New Roman", 11),
        CellFont("Verdana", 10),
    ),
    "pivot_labels_more": (
        CellFont("Tahoma", 9),
        CellFont("Georgia", 11),
        CellFont("Cambria", 11),
        CellFont("Calibri", 16),
        CellFont("Courier New", 10),
        CellFont("Verdana", 14),
    ),
    "pivot_label_sizes": tuple(
        CellFont(face, size)
        for face in ("Calibri", "Aptos Narrow", "Arial", "Times New Roman", "Verdana", "Cambria",
                     "Courier New", "Arial Narrow")
        for size in (8, 9, 10, 11, 12, 13, 14, 15, 16, 18, 20, 24)
    ),
    "pivot_label_buttons": (
        *(
            CellFont(face, size)
            for face in OTHER_FACES
            for size in (8, 9, 10, 11, 12, 13)
            if (face, size) not in (("Georgia", 11), ("Tahoma", 9))  # in pivot_labels_more
        ),
        *(
            CellFont(face, size)
            for face in ("Calibri", "Aptos Narrow", "Arial", "Verdana", "Times New Roman",
                         "Courier New")
            for size in (8.5, 10.5)
        ),
    ),
    "pivot_label_large": (
        *(CellFont(face, size) for face in OTHER_FACES for size in (14, 15, 16, 18, 20, 24)),
        *(
            CellFont(face, size)
            for face in ("Consolas", "Courier", "Garamond", "Lucida Console")
            for size in (8.5, 9.5, 10.5)
        ),
    ),
}  # fmt: skip
ONE_LABEL = ("pivot_label_sizes", "pivot_label_buttons", "pivot_label_large")
"""The groups with one label at each of three depths."""
ACROSS = 8  # columns from one table's first to the next's
FIELDS = "ABCDEF"
WIDE = 60
COLUMNS = "normal_font\tcase\tkind\tfields\tlevel\tstyle\tlabel\twidth"


@dataclass(frozen=True, slots=True)
class Case:
    """``kind``: ``row`` label, ``subtotal`` at the bottom, or ``column`` label; of ``fields``
    fields, the long label in the one at ``level`` (from 0, the outermost); ``size``: which of
    :func:`labels`."""

    kind: str
    fields: int
    level: int
    styled: bool
    size: int


def cases(suite: str) -> tuple[Case, ...]:
    """A group's cases; :data:`ONE_LABEL` groups have one at each of the first three depths."""
    if suite in ONE_LABEL:
        return tuple(Case("row", 3, level, False, 4) for level in range(3))
    depths = ((1, 0), (2, 0), (2, 1), (4, 2), *((6, level) for level in range(6)))
    return (
        *(Case("row", n, level, False, k) for n, level in depths for k in range(8)),
        *(Case("row", 4, level, True, k) for level in range(4) for k in (0, 3, 6)),
        *(Case("subtotal", 4, level, False, k) for level in range(3) for k in (0, 2, 4, 6)),
        *(Case("column", 2, 0, False, k) for k in (0, 2, 4, 6)),
    )


def labels(normal: CellFont) -> tuple[str, ...]:
    """Eight labels of ``m`` and ``i``, their regular widths nearest 14 of the Normal font's
    digits and each half digit up to 17.5 (by xlformat's measure, on Windows; Arial's for
    Helvetica, which it has no measure of there)."""
    from xlformat import Font, digit_width, text_width

    font = Font("Arial" if normal.name == "Helvetica" else normal.name, normal.size)
    digit = digit_width(font, platform="windows")
    pool = {
        "m" * m + "i" * i: text_width("m" * m + "i" * i, font, platform="windows")
        for m in range(1, 26)
        for i in range(12)
    }
    out: list[str] = []
    for k in range(8):
        want = (14 + k / 2) * digit
        out.append(min((t for t in pool if t not in out), key=lambda t: (abs(pool[t] - want), t)))
    return tuple(out)


def file_name(normal: CellFont) -> str:
    return f"pivot_labels_{normal.label.replace(' ', '_').lower()}.xlsx"


def input_name(normal: CellFont) -> str:
    return file_name(normal).replace(".xlsx", ".built.xlsx")


def copy_name(normal: CellFont) -> str:
    return file_name(normal).replace(".xlsx", ".mac.xlsx")


def _letter(column: int) -> str:
    out = ""
    while column:
        column, r = divmod(column - 1, 26)
        out = chr(65 + r) + out
    return out


def _fields(case: Case) -> list[str]:
    """The source's fields: the row fields, the column fields, the value."""
    if case.kind == "column":
        return ["R", "A", "B", "V"]
    return [*FIELDS[: case.fields], "V"]


def build(suite: str, normal: CellFont, directory: Path) -> Path:
    """The workbook for one Normal font: the sources, five rows apart, and an empty sheet."""
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils.indexed_list import IndexedList

    wb = Workbook()
    scheme = "minor" if normal.name == "Calibri" else None
    base = Font(name=normal.name, sz=normal.size, family=2, scheme=scheme)
    wb._fonts = IndexedList([base])
    for style in wb._named_styles:
        if style.name == "Normal":
            style.font = base
    ws = wb.active
    ws.title = "data"
    texts = labels(normal)
    for k, case in enumerate(cases(suite)):
        fields = _fields(case)
        long = case.level + (case.kind == "column")
        for c, name in enumerate(fields, start=1):
            ws.cell(1 + 5 * k, c, name)
            last = c == len(fields)
            ws.cell(2 + 5 * k, c, 3 if last else texts[case.size] if c == long + 1 else "a")
            ws.cell(3 + 5 * k, c, 4 if last else "b")
    wb.create_sheet("pivot")
    directory.mkdir(parents=True, exist_ok=True)
    path = (directory / file_name(normal)).resolve()
    wb.save(path)
    return path


def first(k: int) -> int:
    """The k-th table's first column on ``pivot``."""
    return 1 + ACROSS * k


def fitted(case: Case) -> tuple[tuple[str, int, str], ...]:
    """What is read of a case: its kind, the column from the table's first, the label's suffix.

    The outer column field's items are ``b`` and the long label, each over one item and its
    total: the label is in the fourth column and its total in the fifth.
    """
    if case.kind == "column":
        return (("column", 3, ""), ("column total", 4, " Total"))
    return ((case.kind, 0, " Total" if case.kind == "subtotal" else ""),)


def job_steps(suite: str, normal: CellFont) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job."""
    steps: list[dict[str, Any]] = [{"op": "open"}]
    for k, case in enumerate(cases(suite)):
        fields = _fields(case)
        table: dict[str, Any] = {
            "op": "pivot_table",
            "source": f"data!A{1 + 5 * k}:{_letter(len(fields))}{3 + 5 * k}",
            "destination": f"pivot!{_letter(first(k))}3",
            "name": f"PT{k + 1}",
            "rows": ["R"] if case.kind == "column" else fields[:-1],
            "values": [{"field": "V", "function": "sum"}],
        }
        if case.kind == "column":
            table["columns"] = ["A", "B"]
        settings: list[dict[str, Any]] = [{"data_field": "Sum of V", "caption": "S"}]
        if not case.styled:
            settings.append({"style": ""})
        if case.kind == "subtotal":
            settings.append({"field": FIELDS[case.level], "subtotal_location": "bottom"})
        steps += [
            table,
            {"op": "pivot_settings", "pivot": f"PT{k + 1}", "settings": settings},
            {"op": "refresh_pivot", "pivot": f"PT{k + 1}"},
        ]
    steps.append({"op": "save_as", "name": input_name(normal), "format": "xlsx"})
    steps.append({"op": "close", "save": False})
    return steps


def rows(suite: str, normal: CellFont, copy: Path) -> list[str]:
    """Each case's label and the stored width of the column it is in (``-``: the default)."""
    xml = _sheets(copy)["pivot"]
    widths: dict[int, str] = {}
    for start, end, width in re.findall(r'<col min="(\d+)" max="(\d+)" width="([\d.]+)"', xml):
        widths |= dict.fromkeys(range(int(start), int(end) + 1), width)
    texts = labels(normal)
    out = []
    for k, case in enumerate(cases(suite)):
        style = "PivotStyleLight16" if case.styled else "-"
        for kind, offset, suffix in fitted(case):
            label = texts[case.size] + suffix
            width = widths.get(first(k) + offset, "-")
            values = (f"PT{k + 1}", kind, str(case.fields), str(case.level), style, label, width)
            out.append("\t".join([normal.label, *values]))
    return out


def read_job(suite: str, result: Path, outcome: dict[str, Any]) -> Path:
    """The Windows layout file, and the Mac's inputs, from a job's result."""
    from capture.drop_down import strip_saved

    lines: list[str] = []
    inputs = copies_dir(suite)
    inputs.mkdir(parents=True, exist_ok=True)
    for normal in SUITES[suite]:
        built = result / "artifacts" / input_name(normal)
        lines += rows(suite, normal, built)
        strip_saved(built, inputs / input_name(normal))
    header = {
        "suite": f"{suite} (capture/pivot_labels.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": f"{suite}.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "pivot_table, pivot_settings and refresh_pivot; save_as xlsx; columns read",
    }
    return write_layout(CAPTURES / "windows" / f"{suite}.layout.tsv", header, lines, COLUMNS)


def statements(suite: str) -> list[str]:
    """The Mac's AppleScript statements (``capture/note_box.applescript`` runs them)."""
    out = []
    for k, case in enumerate(cases(suite)):
        value = f"{_letter(len(_fields(case)))}{3 + 5 * k}"
        out += [
            f'set column width of (entire column of range "{_letter(first(k) + offset)}1" of '
            f'worksheet "pivot" of active workbook) to {WIDE}'
            for _, offset, _ in fitted(case)
        ]
        out += [
            f'set value of range "{value}" of worksheet "data" of active workbook to 5',
            f'refresh table (pivot table "PT{k + 1}" of worksheet "pivot" of active workbook)',
        ]
    return out


def run(suite: str) -> Path:
    """Drive Excel for Mac over a Windows job's copies; the group's layout file."""
    import shutil

    from capture.build import BUILD_DIR, WORKBOOK_DIR
    from capture.edition import edition_line, excel_build
    from capture.excel_watch import osascript_or_exit
    from capture.note_box import SCRIPT

    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    directory = WORKBOOK_DIR / "pivot_labels"
    directory.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    for normal in SUITES[suite]:
        path = directory / file_name(normal)
        shutil.copyfile(job_copy(suite, input_name(normal)), path)
        copy = path.with_name(copy_name(normal))
        copy.unlink(missing_ok=True)
        proc = osascript_or_exit(
            str(SCRIPT), str(path), str(copy), copy.name, *statements(suite), seconds=900.0
        )
        if proc.returncode != 0:
            sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
        lines += rows(suite, normal, copy)
        print(f"{normal.label}: saved", flush=True)
    header = {
        "suite": f"{suite} (capture/pivot_labels.py)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        "method": "the Windows job's copies opened; through AppleScript each label's column set "
        "wide, a value changed and the table refreshed; saved as xlsx; columns read",
    }
    return write_layout(CAPTURES / f"{suite}.layout.tsv", header, lines, COLUMNS)


def main(argv: list[str]) -> None:
    for suite in checked(argv, __doc__, ("run",))[1:]:
        print(run(suite))


if __name__ == "__main__":
    main(sys.argv[1:])
