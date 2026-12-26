"""The values that make Show Details fit its whole table: both platforms.

    uv run python -m capture.job write drill_values JOB_ID OUT_DIR       # the Windows job
    uv run python -m capture.job read drill_values JOB_DIR RESULT_DIR
    uv run python -m capture.drill_values run       # drives Excel for Mac over the job's copies

(and ``drill_values_more``, ``run_more``, the other Normal fonts.) The pivot tables of
``capture/drill_trigger.py``, each with one value of interest in column B, under a header too short
to make the choice itself, or one that only widens its column (CAPTURING.md section 2 item 123). The
sheet Show Details makes keeps three formats from the source, short dates, dates with a time and
times, and shows any other number under General. The tables of :func:`cases`, chosen by xlformat's
measure for each platform's default column (eight characters on Windows, ten on the Mac):

- ``text``: a text a table, its width stepped by a device unit around the default column;
- ``text_wide``: the same around a column its header widens;
- ``date``: every width the three formats have near the default column;
- ``date_wide``, ``number_wide``: one date and one number, the header's width stepped instead;
- ``number``: numbers under General, short and long;
- ``fitted``: a text that fits the table, beside long numbers in column C.

``drill_lines`` (``run_lines``) is the same with texts and headers that hold line breaks
(:func:`line_cases`): the first or the last line stepped around the column's edge, short lines
whose total is, and some far past it. ``drill_breaks`` (``run_breaks``) has short ones
(:func:`break_cases`).

``drill_german`` (``run_german``) is ``drill_values`` in an Excel running in Germany's region, its
dates in the built-in formats 14, 22 and 19. The Windows job names the region in ``region``:
https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md#regional-settings

The Windows job builds the pivot tables, saves the Mac's input
(``capture/build/files/<suite>/``, ``capture/job_copies.py``) and
drills each grand total; Excel for Mac drills the same copies. Each new sheet's ``<col>`` elements,
headers and records' values and formats are read. Writes ``tests/captures/<suite>.layout.tsv.gz``
and its ``windows/`` twin.
"""

from __future__ import annotations

import datetime as dt
import json
import sys
from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path
from typing import TYPE_CHECKING, Any

from capture import drill_trigger
from capture.cases import CellFont
from capture.cli import checked
from capture.job_copies import copies_dir, job_copy

if TYPE_CHECKING:
    from xlformat import Font

ROOT = Path(__file__).resolve().parents[1]
MAC = ROOT / "tests" / "captures"
WINDOWS = MAC / "windows"
SUITES: dict[str, tuple[CellFont, ...]] = {
    "drill_values": (
        CellFont("Calibri", 11),
        CellFont("Georgia", 9),
        CellFont("Comic Sans MS", 9),
        CellFont("Trebuchet MS", 8),
        CellFont("Book Antiqua", 10),
        CellFont("Tahoma", 9),
    ),
    "drill_values_more": (
        CellFont("Times New Roman", 14),
        CellFont("Georgia", 14),
        CellFont("Century Gothic", 18),
        CellFont("Aptos Narrow", 12),
        CellFont("Comic Sans MS", 11),
        CellFont("Arial Narrow", 8),
    ),
    "drill_lines": (
        CellFont("Calibri", 12),
        CellFont("Arial", 10),
        CellFont("Verdana", 10),
        CellFont("Georgia", 16),
    ),
    "drill_breaks": (
        CellFont("Calibri", 10),
        CellFont("Arial", 12),
        CellFont("Cambria", 11),
        CellFont("Courier New", 10),
        # line feeds no wider than a space on Windows
        CellFont("Consolas", 11),
        CellFont("Arial Narrow", 12),
    ),
    "drill_german": (
        CellFont("Arial", 11),
        CellFont("Verdana", 9),
        CellFont("Times New Roman", 12),
    ),
}
REGIONS = {"drill_german": "de-DE"}
SHORT = "Ab"
DATE, DATE_TIME, TIME = "m/d/yyyy", "m/d/yyyy h:mm", "h:mm:ss AM/PM"
IDS = {"mm-dd-yy": 14, "m/d/yy h:mm": 22, TIME: 19}
"""openpyxl's names of the built-in formats, which it stores as the id alone."""
NUMBERS = (
    12345678,
    123456789,
    1234567890,
    12345678901,
    123456789012,
    -12345678,
    -1234567890,
    -123456789012,
    1234567.891,
    123456789.12,
    0.123456789,
    1.5e-20,
)
WIDE_NUMBER = 123456789012
BESIDE = (12345678901, 1234567.891, 0.123456789, -123456789012)
PLATFORMS = {"windows": (8, 0.75, 22), "mac": (10, 1.0, 21)}
"""A new sheet's default column in characters, a device unit in points, and the units the header
pass adds to the bold header (item 123)."""


@dataclass(frozen=True)
class Case:
    """A table: its kind, its header, the value of interest, its format and column C's value."""

    kind: str
    header: str
    value: str | float | dt.datetime
    number_format: str = "General"
    beside: float = 3


def dates() -> list[tuple[dt.datetime | float, str]]:
    """Dates and times of every length, in the formats Show Details keeps."""
    out: list[tuple[dt.datetime | float, str]] = []
    for month, day in ((1, 1), (12, 1), (12, 25)):
        out.append((dt.datetime(2024, month, day), DATE))
        out += [(dt.datetime(2024, month, day, h, 45), DATE_TIME) for h in (1, 13)]
    return out + [(h / 24 + 0.01, TIME) for h in (1, 12, 13, 23)]


@lru_cache(maxsize=64)
def _pool(font: Font, platform: str) -> dict[int, str]:
    """A text of ``m``, ``0`` and ``i`` for each width in device units."""
    from xlformat import text_width

    unit = PLATFORMS[platform][1]
    out: dict[int, str] = {}
    for m in range(25):
        for z in range(4):
            for i in range(12):
                text = "H" + "m" * m + "0" * z + "i" * i
                width = round(text_width(text, font, platform=platform) / unit)
                if width not in out or len(text) < len(out[width]):
                    out[width] = text
    return out


def cases(normal: CellFont) -> tuple[Case, ...]:
    """The tables under one Normal font."""
    if normal in SUITES["drill_lines"]:
        return line_cases(normal)
    if normal in SUITES["drill_breaks"]:
        return break_cases(normal)
    from xlformat import (
        Font,
        RegionalSettings,
        autofit_width,
        builtin_format,
        digit_width,
        file_column_metrics,
        format_value,
        show_details_widths,
        text_width,
    )

    font = Font(normal.name, normal.size)
    bold = Font(normal.name, normal.size, bold=True)
    german = normal in SUITES["drill_german"]
    regional = RegionalSettings("de-DE") if german else None
    out: list[Case] = []
    for platform, (characters, unit, room) in PLATFORMS.items():
        default = file_column_metrics(
            None, base_col_width=characters, normal_font=font, platform=platform
        ).points
        column = round(default / unit)
        digit = round(digit_width(font, platform=platform) / unit)
        padding = 2 * -(-digit // 4) + 1
        texts, bolds = _pool(font, platform), _pool(bold, platform)

        def widened(width: int, at: float = default, name: str = platform) -> str | None:
            """A header that widens its column to ``width`` units and leaves the rest alone."""
            header = bolds.get(width - PLATFORMS[name][2])  # noqa: B023
            if header is None or width * PLATFORMS[name][1] <= at:
                return None
            made = show_details_widths([header], font, default_points=at, platform=name)
            return None if made.fits_table else header

        steps = range(column - padding - 3, column + 3)
        out += [Case("text", SHORT, texts[width]) for width in steps if width in texts]
        wide = next(
            (
                (w, h)
                for w in range((12 if platform == "windows" else 15) * digit + room, column, -1)
                if (h := widened(w)) is not None
            ),
            None,
        )
        if wide is not None:
            steps = range(wide[0] - padding - 4, wide[0] + 2)
            out += [Case("text_wide", wide[1], texts[width]) for width in steps if width in texts]
        measured = []
        for value, code in dates():
            shown = code
            if german:
                code = {DATE: "mm-dd-yy", DATE_TIME: "m/d/yy h:mm", TIME: TIME}[code]
                shown = builtin_format(IDS[code], platform=platform, regional_settings=regional)
            text = format_value(value, shown, platform=platform, regional_settings=regional)
            measured.append((round(text_width(text, font, platform=platform) / unit), value, code))
        seen = set()
        for width, value, code in measured:
            if column - padding - 6 <= width <= column + 4 and width not in seen:
                seen.add(width)
                out.append(Case("date", SHORT, value, code))
        for width, value, code in sorted(measured, key=lambda m: -m[0]):
            headers = [widened(width + padding + k) for k in range(-2, 4)]
            if None not in headers:
                out += [Case("date_wide", h, value, code) for h in headers if h is not None]
                break
        shown = format_value(WIDE_NUMBER, "General")
        fitted = autofit_width(
            shown, font, normal_font=font, platform=platform, general_number=True
        )
        for k in range(-4, 5):
            header = widened(round(fitted / unit) + k)
            if header is not None:
                out.append(Case("number_wide", header, WIDE_NUMBER))
    out += [Case("number", SHORT, n) for n in NUMBERS]
    out += [Case("fitted", SHORT, "m" * 20, beside=b) for b in BESIDE]
    return tuple(dict.fromkeys(out))


def line_cases(normal: CellFont) -> tuple[Case, ...]:
    """The tables of ``drill_lines`` under one Normal font: values, then headers, with line breaks.

    A line of ``edge`` units is the narrowest that alone fits the table (:func:`cases`).
    """
    from xlformat import Font, digit_width, file_column_metrics, text_width

    font = Font(normal.name, normal.size)
    bold = Font(normal.name, normal.size, bold=True)
    out: list[Case] = []
    for platform, (characters, unit, room) in PLATFORMS.items():
        column = round(
            file_column_metrics(
                None, base_col_width=characters, normal_font=font, platform=platform
            ).points
            / unit
        )
        digit = round(digit_width(font, platform=platform) / unit)
        space = round(text_width(" ", font, platform=platform) / unit)
        edge = column - 2 * -(-digit // 4) - 1
        texts, bolds = _pool(font, platform), _pool(bold, platform)
        short = min(texts, key=lambda w: abs(w - edge // 2))
        out += [
            Case("total", SHORT, f"{texts[short]}\n{texts[total - short]}")
            for total in range(edge - space - 2, edge + 3)  # both lines short
            if total - short in texts
        ]
        for width in range(edge - 2, edge + 2):
            if width in texts:
                out.append(Case("first", SHORT, f"{texts[width]}\nii"))
                out.append(Case("last", SHORT, f"ii\n{texts[width]}"))
        # headers: the pass widens a column to the bold text and ``room``
        limit = column - room
        half = min(bolds, key=lambda w: abs(w - limit // 2))
        steps = range(limit - 1, limit + 4, 2)
        out += [
            Case("header", f"{bolds[half]}\n{bolds[total - half]}", "a")
            for total in steps
            if total - half in bolds
        ]
        out += [Case("header", f"{bolds[width]}\nii", "a") for width in steps if width in bolds]
    far = "m" * 20
    half_text = "m" * 8
    out += [
        Case("far", SHORT, text)
        for text in (
            f"{far}\nab",
            f"ab\n{far}",
            f"{half_text}\n{half_text}",
            f"{half_text}\r\n{half_text}",
            "\n".join(["mmmm"] * 5),
            f"{far}\n",
            f"{half_text}\n\n{half_text}",
        )
    ]
    out += [Case("far", f"{far}\nab", "a"), Case("far", f"ab\n{far}", "a")]
    return tuple(dict.fromkeys(out))


def file_name(normal: CellFont) -> str:
    return f"drill_values_{normal.label.replace(' ', '_').lower()}.xlsx"


def input_name(normal: CellFont) -> str:
    return file_name(normal).replace(".xlsx", ".built.xlsx")


def copy_name(normal: CellFont, platform: str) -> str:
    return file_name(normal).replace(".xlsx", f".{platform}.xlsx")


def build(normal: CellFont, directory: Path) -> Path:
    """The workbook for one Normal font: the sources and an empty ``pivot`` sheet."""
    from openpyxl import load_workbook

    tables = cases(normal)
    path = drill_trigger.write_book(
        normal, tuple(c.header for c in tables), directory / file_name(normal)
    )
    wb = load_workbook(path)
    ws = wb["data"]
    for k, case in enumerate(tables):
        first = 1 + 4 * k
        for row in (2, 3):
            # a date column holds dates alone; any other a short value beside the one of interest
            short = "b" if isinstance(case.value, str) else 5
            other = case.value if case.number_format != "General" else short
            value = case.value if row == 2 else other
            if isinstance(value, str):  # XML reads a bare carriage return as a line feed
                value = value.replace("\r", "_x000D_")
            cell = ws.cell(row, first + 1, value)
            cell.number_format = case.number_format
        ws.cell(2, first + 2, case.beside)
    wb.save(path)
    return path


def job_steps(normal: CellFont) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job."""
    return drill_trigger.drill_steps(
        len(cases(normal)), built=input_name(normal), saved=copy_name(normal, "windows")
    )


def break_cases(normal: CellFont) -> tuple[Case, ...]:
    """The tables of ``drill_breaks`` under one Normal font: short texts and headers with a line
    break, then their width without it stepped by three device units up to the column's edge."""
    from xlformat import Font, file_column_metrics

    font = Font(normal.name, normal.size)
    bold = Font(normal.name, normal.size, bold=True)
    shorts = ("a\nb", "a\n", "\nb", "a\r\nb", "a\tb", "ab", "a\n\nb")
    out = [Case("short", SHORT, text) for text in shorts]
    out += [Case("short header", text, "a") for text in ("A\nb", "Ab\n", "A\r\nb", "Abc")]
    longer = ("mmmmm", "mmmmmm", "mmmmmmm", "mmmmmmmm", "0000000", "00000000", "000000000")
    out += [Case("long header", f"{text}\ni", "a") for text in longer]
    for platform, (characters, unit, room) in PLATFORMS.items():
        column = round(
            file_column_metrics(
                None, base_col_width=characters, normal_font=font, platform=platform
            ).points
            / unit
        )
        texts, bolds = _pool(font, platform), _pool(bold, platform)
        for widths, edge, header in ((texts, column, False), (bolds, column - room, True)):
            for width in range(edge - 33, edge + 1, 3):
                if width in widths:
                    text = f"{widths[width]}\ni"
                    out.append(
                        Case("step header", text, "a") if header else Case("step", SHORT, text)
                    )
    return tuple(dict.fromkeys(out))


def _escape(text: str) -> str:
    """A text for the layout file: its line breaks written as escapes."""
    return text.replace("_x000D_", "\\r").replace("\r", "\\r").replace("\n", "\\n")


def rows(normal: CellFont, copy: Path) -> list[str]:
    """Each drilled sheet's lines (``drill_trigger.rows``) and its first record: the values and
    number formats of B2 and C2, with whether B2 and B1 wrap where a value has a line break."""
    from openpyxl import load_workbook

    out = []
    wb = load_workbook(copy)
    for drilled in drill_trigger.rows(normal, copy):
        line = _escape(drilled)
        out.append(line)
        _, sheet, what, _ = line.split("\t")
        if what == "cols":
            held = [
                (wb[sheet].cell(2, c).value, wb[sheet].cell(2, c).number_format) for c in (2, 3)
            ]
            text = "|".join(f"{value}|{code}" for value, code in held)
            out.append(
                "\t".join([normal.label, sheet, "record", _escape(text).replace("\t", "\\t")])
            )
            if normal in (*SUITES["drill_lines"], *SUITES["drill_breaks"]):
                wraps = "|".join(
                    str(bool(wb[sheet][ref].alignment.wrap_text)) for ref in ("B2", "B1")
                )
                out.append("\t".join([normal.label, sheet, "wraps", wraps]))
    return out


def read_job(suite: str, result: Path, outcome: dict[str, Any]) -> Path:
    """A suite's Windows layout file and Mac inputs from a job's result."""
    from capture.drop_down import strip_saved

    lines: list[str] = []
    inputs = copies_dir(suite)
    inputs.mkdir(parents=True, exist_ok=True)
    for normal in SUITES[suite]:
        lines += rows(normal, result / "artifacts" / copy_name(normal, "windows"))
        strip_saved(result / "artifacts" / input_name(normal), inputs / input_name(normal))
    header = {
        "suite": f"{suite} (capture/drill_values.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": f"{suite}.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "pivot_table, then drill_down (Range.ShowDetail) on each grand total; save_as "
        "xlsx; the new sheets read",
    }
    return drill_trigger.write_layout(WINDOWS / f"{suite}.layout.tsv", header, lines)


def run(suite: str) -> Path:
    """Drive Excel for Mac over a suite's inputs; the layout file."""
    import shutil

    from capture.build import BUILD_DIR, WORKBOOK_DIR
    from capture.capture import check_region
    from capture.edition import edition_line, excel_build
    from capture.excel_watch import osascript_or_exit
    from capture.note_box import SCRIPT

    region = REGIONS.get(suite)
    check_region(suite, region)
    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    directory = WORKBOOK_DIR / suite
    directory.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    for normal in SUITES[suite]:
        path = directory / file_name(normal)
        shutil.copyfile(job_copy(suite, input_name(normal)), path)
        copy = directory / copy_name(normal, "mac")
        copy.unlink(missing_ok=True)
        statements = [
            f'set show detail of range "{drill_trigger.grand_total(k)}" of worksheet "pivot" of '
            "active workbook to true"
            for k in range(len(cases(normal)))
        ]
        proc = osascript_or_exit(
            str(SCRIPT), str(path), str(copy), copy.name, *statements, seconds=900.0
        )
        if proc.returncode != 0:
            sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
        lines += rows(normal, copy)
        print(f"{normal.label}: saved", flush=True)
    header = {
        "suite": f"{suite} (capture/drill_values.py)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        **({"region": region} if region else {}),
        "method": "the Windows job's built copies opened, each grand total drilled through "
        "AppleScript's show detail; saved as xlsx; the new sheets read",
    }
    return drill_trigger.write_layout(MAC / f"{suite}.layout.tsv", header, lines)


_ACTIONS = {
    "run": "drill_values",
    "run_more": "drill_values_more",
    "run_lines": "drill_lines",
    "run_breaks": "drill_breaks",
    "run_german": "drill_german",
}


def main(argv: list[str]) -> None:
    action = checked(argv, __doc__, tuple(_ACTIONS))[0]
    print(run(_ACTIONS[action]))


if __name__ == "__main__":
    main(sys.argv[1:])
