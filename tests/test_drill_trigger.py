"""When Show Details fits its whole table: ``drill_trigger`` (CAPTURING.md item 123).

The Mac's inputs under ``tests/files/drill_trigger/`` are the Windows job's built copies (pivot
tables made, nothing drilled), Excel's saved paths and names removed.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

FILES = Path(__file__).parent / "files" / "drill_trigger"


def test_the_committed_workbooks_carry_no_path_or_name() -> None:
    books = sorted(FILES.glob("*.xlsx"))
    assert len(books) == 8
    for book in books:
        with zipfile.ZipFile(book) as z:
            for name in z.namelist():
                text = z.read(name).decode("utf-8", "replace")
                assert "absPath" not in text, (book, name)
                assert "lastModifiedBy" not in text, (book, name)
                assert not re.search(r"/Users/|[A-Za-z]:\\\\|\\\\Users\\\\", text), (book, name)
                for who in re.findall(r'refreshedBy="([^"]*)"', text):
                    assert who == "xlformat", (book, name)
