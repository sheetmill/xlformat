"""When Show Details fits its whole table: ``drill_trigger`` (CAPTURING.md item 123).

The Mac's inputs under ``tests/files/`` (``drill_trigger/``, ``drill_edge/``, ``drill_sizes/``) are
the Windows jobs' built copies (pivot tables made, nothing drilled), Excel's saved paths and names
removed.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest

FILES = Path(__file__).parent / "files"


@pytest.mark.parametrize(
    ("folder", "count"), [("drill_trigger", 8), ("drill_edge", 16), ("drill_sizes", 14)]
)
def test_the_committed_workbooks_carry_no_path_or_name(folder: str, count: int) -> None:
    books = sorted((FILES / folder).glob("*.xlsx"))
    assert len(books) == count
    for book in books:
        with zipfile.ZipFile(book) as z:
            for name in z.namelist():
                text = z.read(name).decode("utf-8", "replace")
                assert "absPath" not in text, (book, name)
                assert "lastModifiedBy" not in text, (book, name)
                assert not re.search(r"/Users/|[A-Za-z]:\\\\|\\\\Users\\\\", text), (book, name)
                for who in re.findall(r'refreshedBy="([^"]*)"', text):
                    assert who == "xlformat", (book, name)
