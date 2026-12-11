"""The edges of Show Details' choice between its two routes: both platforms.

    uv run python -m capture.job write drill_edge JOB_ID OUT_DIR       # the Windows job
    uv run python -m capture.job read drill_edge JOB_DIR RESULT_DIR
    uv run python -m capture.drill_edge run       # drives Excel for Mac over the job's copies

The tables of ``capture/drill_trigger.py`` (``R``, a header of interest, ``x``; short values), under
the Normal fonts of :data:`NORMALS`, most in faces its captures and ``capture/drill_groups.py``'s
do not use. Headers made of ``m``, ``0`` and ``i`` hit exact bold widths (:func:`headers`): on
Windows each pixel from 3 under to 3 over twelve of the Normal font's digits, and the same
around the width at which the header with its button outgrows the default column, twice each,
with the smallest and the largest regular width; on the Mac each point around fifteen digits,
and each half digit from 8 to 20.

The Windows job builds the pivot tables, saves the Mac's input
(``capture/build/files/drill_edge/``, ``capture/job_copies.py``) and
drills each grand total; Excel for Mac drills the same copies. Writes
``tests/captures/windows/drill_edge.layout.tsv.gz`` and ``tests/captures/drill_edge.layout.tsv.gz``.
"""

from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any

from capture import drill_trigger
from capture.cases import CellFont
from capture.cli import checked
from capture.job_copies import copies_dir, job_copy

ROOT = Path(__file__).resolve().parents[1]
MAC_OUT = ROOT / "tests" / "captures" / "drill_edge.layout.tsv"
WINDOWS_OUT = ROOT / "tests" / "captures" / "windows" / "drill_edge.layout.tsv"
NORMALS = (
    CellFont("Aptos", 11),
    CellFont("Cambria", 11),
    CellFont("Trebuchet MS", 10),
    CellFont("Trebuchet MS", 11),
    CellFont("Georgia", 8),
    CellFont("Georgia", 9),
    CellFont("Comic Sans MS", 10),
    CellFont("Book Antiqua", 12),
    CellFont("Bookman Old Style", 10),
    CellFont("Arial Narrow", 8),
    CellFont("Arial Narrow", 12),
    CellFont("Courier New", 10),
    CellFont("Century Gothic", 12),
    CellFont("Garamond", 14),
    CellFont("Tahoma", 9),
    CellFont("Verdana", 10),
)
# pixels the header pass adds to the bold header on Windows (CAPTURING.md section 2 item 122)
BUTTON = 22


def pick(normal: CellFont, targets: list[tuple[str, list[float], bool]]) -> tuple[str, ...]:
    """Texts of ``m``, ``0`` and ``i`` whose bold widths are the targets.

    Each target list is for a platform, in its device units; with ``True`` a width gets the text
    of the smallest and that of the largest regular width, else the smallest alone. A width no
    text has is left out.
    """
    from xlformat import Font, text_width

    font = Font(normal.name, normal.size)
    bold = Font(normal.name, normal.size, bold=True)
    pool = [
        "H" + "m" * m + "0" * z + "i" * i for m in range(13) for z in range(5) for i in range(31)
    ]
    out: list[str] = []
    for platform, wanted, both in targets:
        unit = 0.75 if platform == "windows" else 1.0
        found: dict[float, list[tuple[float, int, str]]] = {}
        for text in pool:
            width = round(text_width(text, bold, platform=platform) / unit, 3)
            regular = text_width(text, font, platform=platform)
            found.setdefault(width, []).append((regular, len(text), text))
        for target in wanted:
            texts = sorted(found.get(target, []))
            for _, _, text in texts[:1] + (texts[-1:] if both else []):
                if text not in out:
                    out.append(text)
    return tuple(out)


def headers(normal: CellFont) -> tuple[str, ...]:
    """The headers of interest for one Normal font, chosen by xlformat's measure."""
    from xlformat import Font, digit_width, file_column_metrics

    font = Font(normal.name, normal.size)
    digit = round(digit_width(font, platform="windows") / 0.75)
    default = round(file_column_metrics(None, normal_font=font, platform="windows").points / 0.75)
    edges = (12 * digit, default - BUTTON)
    mac = digit_width(font, platform="mac")
    return pick(
        normal,
        [
            ("windows", [float(e + k) for e in edges for k in range(-3, 4)], True),
            ("mac", [15 * mac + k for k in range(-3, 4)], True),
            ("mac", [float(int(mac * n / 2)) for n in range(16, 41)], False),
        ],
    )


def file_name(normal: CellFont) -> str:
    return f"drill_edge_{normal.label.replace(' ', '_').lower()}.xlsx"


def input_name(normal: CellFont) -> str:
    return file_name(normal).replace(".xlsx", ".built.xlsx")


def copy_name(normal: CellFont, platform: str) -> str:
    return file_name(normal).replace(".xlsx", f".{platform}.xlsx")


def build(normal: CellFont, directory: Path) -> Path:
    """The workbook for one Normal font."""
    return drill_trigger.write_book(normal, headers(normal), directory / file_name(normal))


def job_steps(normal: CellFont) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job."""
    return drill_trigger.drill_steps(
        len(headers(normal)), built=input_name(normal), saved=copy_name(normal, "windows")
    )


def read_job(result: Path, outcome: dict[str, Any]) -> Path:
    """The Windows layout file, and the Mac's inputs, from a job's result."""
    return read_suite("drill_edge", NORMALS, result, outcome)


def read_suite(
    suite: str, normals: tuple[CellFont, ...], result: Path, outcome: dict[str, Any]
) -> Path:
    """A suite's Windows layout file and Mac inputs (``drill_sizes`` shares this)."""
    from capture.drop_down import strip_saved

    lines: list[str] = []
    inputs = copies_dir(suite)
    inputs.mkdir(parents=True, exist_ok=True)
    for normal in normals:
        built = input_name(normal).replace("drill_edge", suite)
        saved = copy_name(normal, "windows").replace("drill_edge", suite)
        lines += drill_trigger.rows(normal, result / "artifacts" / saved)
        strip_saved(result / "artifacts" / built, inputs / built)
    header = {
        "suite": f"{suite} (capture/{suite}.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": f"{suite}.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "pivot_table, then drill_down (Range.ShowDetail) on each grand total; save_as "
        "xlsx; the new sheets read",
    }
    return drill_trigger.write_layout(WINDOWS_OUT.with_name(f"{suite}.layout.tsv"), header, lines)


def run() -> Path:
    """Drive Excel for Mac over the Windows job's built copies; the layout file."""
    return run_suite("drill_edge", {n: len(headers(n)) for n in NORMALS})


def run_suite(suite: str, counts: dict[CellFont, int]) -> Path:
    """Excel for Mac over a suite's inputs, ``counts`` tables a Normal font."""
    import shutil

    from capture.build import BUILD_DIR, WORKBOOK_DIR
    from capture.edition import edition_line, excel_build
    from capture.excel_watch import osascript_or_exit
    from capture.note_box import SCRIPT

    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    directory = WORKBOOK_DIR / suite
    directory.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    for normal, count in counts.items():
        built = input_name(normal).replace("drill_edge", suite)
        path = directory / file_name(normal).replace("drill_edge", suite)
        shutil.copyfile(job_copy(suite, built), path)
        copy = path.with_name(copy_name(normal, "mac").replace("drill_edge", suite))
        copy.unlink(missing_ok=True)
        statements = [
            f'set show detail of range "{drill_trigger.grand_total(k)}" of worksheet "pivot" of '
            "active workbook to true"
            for k in range(count)
        ]
        proc = osascript_or_exit(
            str(SCRIPT), str(path), str(copy), copy.name, *statements, seconds=900.0
        )
        if proc.returncode != 0:
            sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
        lines += drill_trigger.rows(normal, copy)
        print(f"{normal.label}: saved", flush=True)
    header = {
        "suite": f"{suite} (capture/{suite}.py)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        "method": "the Windows job's built copies opened, each grand total drilled through "
        "AppleScript's show detail; saved as xlsx; the new sheets read",
    }
    return drill_trigger.write_layout(MAC_OUT.with_name(f"{suite}.layout.tsv"), header, lines)


def main(argv: list[str]) -> None:
    checked(argv, __doc__, ("run",))
    print(run())


if __name__ == "__main__":
    main(sys.argv[1:])
