"""The scripts that drive Excel do so only when asked (an explicit action, parsed by argparse).

Nothing here runs a script: the helper is called directly, and the scripts' sources are read.
"""

from __future__ import annotations

import ast
from pathlib import Path

import pytest
from capture.cli import checked

CAPTURE = Path(__file__).resolve().parents[1] / "capture"
# what a script calls when it drives Excel
DRIVES_EXCEL = ("osascript", "answers", "capture")


def test_an_action_is_required_and_checked() -> None:
    assert checked(["run", "x"], "doc", ("build", "run")) == ["run", "x"]
    for argv in ([], ["bogus"], ["run", "--unknown"]):
        with pytest.raises(SystemExit) as raised:
            checked(argv, "doc", ("build", "run"))
        assert raised.value.code == 2
    with pytest.raises(SystemExit) as raised:
        checked(["--help"], "doc", ("build", "run"))
    assert raised.value.code == 0
    assert checked(["run", "--out", "d"], "doc", ("run",), options=("--out",)) == [
        "run",
        "--out",
        "d",
    ]


def _calls(tree: ast.AST) -> set[str]:
    names = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Call):
            f = node.func
            names.add(f.attr if isinstance(f, ast.Attribute) else getattr(f, "id", ""))
    return names


def test_every_script_that_drives_excel_checks_its_action() -> None:
    missing = []
    for path in sorted(CAPTURE.glob("*.py")):
        tree = ast.parse(path.read_text(encoding="utf-8"))
        main = [n for n in tree.body if isinstance(n, ast.If) and "__main__" in ast.unparse(n.test)]
        if not main or not _calls(tree) & set(DRIVES_EXCEL):
            continue
        # the helper, or argparse with required arguments of its own (capture.py: SUITE ...)
        if "checked" in _calls(tree) or "ArgumentParser" in _calls(tree):
            continue
        missing.append(path.name)
    assert missing == []
