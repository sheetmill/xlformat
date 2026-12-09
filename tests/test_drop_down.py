"""Columns Excel fits under drop-down buttons: ``drop_down`` (CAPTURING.md item 115).

The workbooks under ``tests/files/drop_down/`` are the Windows job's saved copies, the Mac's
input: they carry no saved path, no ``lastModifiedBy`` and no refresher's name.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

FILES = Path(__file__).parent / "files" / "drop_down"


def test_the_committed_workbooks_carry_no_path_or_name() -> None:
    books = sorted(FILES.glob("*.xlsx"))
    assert len(books) == 4
    for book in books:
        with zipfile.ZipFile(book) as z:
            for name in z.namelist():
                text = z.read(name).decode("utf-8", "replace")
                assert "absPath" not in text, (book, name)
                assert "lastModifiedBy" not in text, (book, name)
                assert not re.search(r"/Users/|[A-Za-z]:\\\\|\\\\Users\\\\", text), (book, name)
                for who in re.findall(r'refreshedBy="([^"]*)"', text):
                    assert who == "xlformat", (book, name)
