"""The workbooks a Windows job builds and saves for Excel for Mac to open.

``capture/job.py read GROUP`` puts a job's copies, Excel's saved paths and names removed, in
``capture/build/files/<suite>/``, and the suite's script opens them from there on the Mac. They are
not committed. Running the suite's committed Windows job again makes the same tables, though not the
same bytes, since Excel writes new ids and times:

    uv run python -m capture.job write GROUP JOB_ID OUT_DIR     # run the job on Windows
    uv run python -m capture.job read GROUP JOB_DIR RESULT_DIR  # the Windows layout and the copies
    uv run python -m capture.<script> run                       # Excel for Mac over the copies

``XLFORMAT_JOB_COPIES`` names another folder holding a folder a suite, for a Mac without that build
folder.
"""

from __future__ import annotations

import os
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]


def copies_dir(suite: str) -> Path:
    """The folder of a suite's copies."""
    base = os.environ.get("XLFORMAT_JOB_COPIES")
    return (Path(base) if base else ROOT / "capture" / "build" / "files") / suite


def job_copy(suite: str, name: str) -> Path:
    """One of a suite's copies, for the Mac to open; exits saying how to make a missing one."""
    path = copies_dir(suite) / name
    if not path.is_file():
        sys.exit(
            f"{path} is missing: run the suite's Windows job and `capture.job read`, which make it "
            "(capture/job_copies.py)"
        )
    return path
