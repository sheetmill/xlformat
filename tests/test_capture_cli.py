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


def _bindings(tree: ast.Module, module: str) -> dict[str, tuple[str, str]]:
    """Each name a module calls by, as (module, function): its own functions and its imports."""
    names = {n.name: (module, n.name) for n in tree.body if isinstance(n, ast.FunctionDef)}
    for node in ast.walk(tree):
        if isinstance(node, ast.ImportFrom) and (node.module or "").startswith("capture."):
            for alias in node.names:
                names[alias.asname or alias.name] = (node.module.split(".")[1], alias.name)
    return names


def _modules(tree: ast.Module) -> dict[str, str]:
    """Each name bound to a capture module (``import capture.invalid as invalid``)."""
    found = {}
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for alias in node.names:
                if alias.name.startswith("capture.") and alias.asname:
                    found[alias.asname] = alias.name.split(".")[1]
        elif isinstance(node, ast.ImportFrom) and node.module == "capture":
            for alias in node.names:
                found[alias.asname or alias.name] = alias.name
    return found


def _callees(body: ast.AST, names: dict[str, tuple[str, str]], modules: dict[str, str]) -> set:
    """The (module, function) pairs a piece of code calls, as far as the bindings resolve."""
    out = set()
    for node in ast.walk(body):
        if not isinstance(node, ast.Call):
            continue
        f = node.func
        if isinstance(f, ast.Name) and f.id in names:
            out.add(names[f.id])
        elif (
            isinstance(f, ast.Attribute) and isinstance(f.value, ast.Name) and f.value.id in modules
        ):
            out.add((modules[f.value.id], f.attr))
    return out


def _runs_osascript(body: ast.AST) -> bool:
    return any(isinstance(n, ast.Constant) and n.value == "osascript" for n in ast.walk(body))


def _driving_mains() -> dict[str, bool]:
    """Each script with a ``__main__`` block: whether that block reaches osascript.

    A function drives Excel when its body runs ``osascript`` (a literal ``"osascript"``) or calls
    a function that does, in its own module or one it imports from ``capture``; repeated until
    nothing more is marked.
    """
    trees = {p.stem: ast.parse(p.read_text(encoding="utf-8")) for p in CAPTURE.glob("*.py")}
    funcs, calls = {}, {}
    for module, tree in trees.items():
        names, modules = _bindings(tree, module), _modules(tree)
        for node in tree.body:
            if isinstance(node, ast.FunctionDef):
                funcs[(module, node.name)] = _runs_osascript(node)
                calls[(module, node.name)] = _callees(node, names, modules)
    changed = True
    while changed:
        changed = False
        for key, callees in calls.items():
            if not funcs[key] and any(funcs.get(c, False) for c in callees):
                funcs[key] = changed = True
    result = {}
    for module, tree in trees.items():
        names, modules = _bindings(tree, module), _modules(tree)
        for node in tree.body:
            if isinstance(node, ast.If) and "__main__" in ast.unparse(node.test):
                reached = _callees(node, names, modules)
                result[module] = _runs_osascript(node) or any(funcs.get(c, False) for c in reached)
    return result


def test_a_script_reaching_excel_through_a_helper_checks_its_action() -> None:
    # capture.invalid.check runs osascript through capture.excel_watch: a script calling it from
    # __main__ drives Excel as surely as one calling osascript itself
    driving = _driving_mains()
    assert driving["invalid"]
    assert driving["letters"]
    assert driving["elapsed_forms"]
    missing = []
    for module, drives in sorted(driving.items()):
        if not drives:
            continue
        calls = _calls(ast.parse((CAPTURE / f"{module}.py").read_text(encoding="utf-8")))
        if "checked" not in calls and "ArgumentParser" not in calls:
            missing.append(module)
    assert missing == []
