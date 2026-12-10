"""Show Details' choice between its two routes at small and large Normal fonts: both platforms.

    uv run python -m capture.job write drill_sizes JOB_ID OUT_DIR       # the Windows job
    uv run python -m capture.job read drill_sizes JOB_DIR RESULT_DIR
    uv run python -m capture.drill_sizes run       # drives Excel for Mac over the job's copies

``capture/drill_edge.py``'s method over Normal fonts whose digits it lacks: 4 points and 8 to 10
on the Mac, 10 to 14 pixels on Windows. The headers step around one and a half times the default
column's characters (12 digits on Windows, 15 on the Mac) and around the width at which the
header with its button reaches the default column, on each platform. Writes
``tests/captures/windows/drill_sizes.layout.tsv.gz`` and
``tests/captures/drill_sizes.layout.tsv.gz``;
the Mac's inputs go in ``capture/build/files/drill_sizes/`` (``capture/job_copies.py``).
"""

from __future__ import annotations

import sys
from pathlib import Path
from typing import Any

from capture import drill_edge, drill_trigger
from capture.cases import CellFont
from capture.cli import checked

NORMALS = (
    CellFont("Calibri", 8),
    CellFont("Arial Narrow", 9),
    CellFont("Times New Roman", 8),
    CellFont("Trebuchet MS", 8),
    CellFont("Calibri", 16),
    CellFont("Arial", 14),
    CellFont("Verdana", 12),
    CellFont("Tahoma", 14),
    CellFont("Calibri", 18),
    CellFont("Arial", 16),
    CellFont("Verdana", 14),
    CellFont("Tahoma", 16),
    CellFont("Calibri", 20),
    CellFont("Verdana", 16),
)


def headers(normal: CellFont) -> tuple[str, ...]:
    """The headers of interest for one Normal font, chosen by xlformat's measure."""
    from xlformat import Font, digit_width, file_column_metrics

    font = Font(normal.name, normal.size)
    digit = round(digit_width(font, platform="windows") / 0.75)
    default = round(file_column_metrics(None, normal_font=font, platform="windows").points / 0.75)
    mac = digit_width(font, platform="mac")
    # a sheet Excel for Mac makes has ten characters a column (baseColWidth 10), not eight
    mac_default = file_column_metrics(None, normal_font=font, platform="mac").points + 2 * mac
    return drill_edge.pick(
        normal,
        [
            ("windows", [float(12 * digit + k) for k in range(-2, 3)], False),
            ("windows", [float(default - 23 + k) for k in range(-3, 4)], False),
            ("mac", [15 * mac + k for k in range(-4, 13)], False),
            ("mac", [mac_default - 22 + k for k in range(-3, 4)], False),
        ],
    )


def file_name(normal: CellFont) -> str:
    return drill_edge.file_name(normal).replace("drill_edge", "drill_sizes")


def build(normal: CellFont, directory: Path) -> Path:
    """The workbook for one Normal font."""
    return drill_trigger.write_book(normal, headers(normal), directory / file_name(normal))


def job_steps(normal: CellFont) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job."""
    return drill_trigger.drill_steps(
        len(headers(normal)),
        built=drill_edge.input_name(normal).replace("drill_edge", "drill_sizes"),
        saved=drill_edge.copy_name(normal, "windows").replace("drill_edge", "drill_sizes"),
    )


def read_job(result: Path, outcome: dict[str, Any]) -> Path:
    """The Windows layout file, and the Mac's inputs, from a job's result."""
    return drill_edge.read_suite("drill_sizes", NORMALS, result, outcome)


def run() -> Path:
    """Drive Excel for Mac over the Windows job's built copies; the layout file."""
    return drill_edge.run_suite("drill_sizes", {n: len(headers(n)) for n in NORMALS})


def main(argv: list[str]) -> None:
    checked(argv, __doc__, ("run",))
    print(run())


if __name__ == "__main__":
    main(sys.argv[1:])
