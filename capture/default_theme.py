"""What Excel writes into a workbook it makes: its theme's fonts and a text box's run defaults.

    uv run python -m capture.default_theme run     # drives Excel for Mac

Excel makes a new workbook, draws a text box with text on its first sheet through AppleScript
(``capture/default_theme.applescript``) and saves it. The saved theme gives the minor (body) and
major (headings) latin fonts, which a shape's text takes when its runs name none; the text box's
first run gives the attributes Excel writes for text in a shape it draws (``sz``, ``kern``,
``latin``). Writes ``tests/captures/default_theme.layout.tsv``.
"""

from __future__ import annotations

import re
import sys
import zipfile
from pathlib import Path

from capture.cli import checked

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = Path(__file__).with_name("default_theme.applescript")
OUT = ROOT / "tests" / "captures" / "default_theme.layout.tsv"


def read(copy: Path) -> list[tuple[str, str]]:
    """(what, value) pairs from a saved workbook."""
    with zipfile.ZipFile(copy) as z:
        names = z.namelist()
        theme = z.read("xl/theme/theme1.xml").decode("utf-8")
        drawings = [z.read(n).decode("utf-8") for n in names if n.startswith("xl/drawings/drawing")]
    out = []
    for kind in ("minorFont", "majorFont"):
        block = re.search(rf"<a:{kind}>(.*?)</a:{kind}>", theme, flags=re.S)
        latin = re.search(r'<a:latin typeface="([^"]*)"', block.group(1)) if block else None
        out.append((f"theme {kind} latin", latin.group(1) if latin else "-"))
    run = re.search(r"<a:r>\s*<a:rPr([^>]*)/?>(.*?)</a:r>", "".join(drawings), flags=re.S)
    if run is None:
        out.append(("text box run", "-"))
    else:
        attrs = dict(re.findall(r'(\w+)="([^"]*)"', run.group(1)))
        latin = re.search(r'<a:latin typeface="([^"]*)"', run.group(2))
        out.extend((f"text box run {key}", attrs.get(key, "-")) for key in ("sz", "kern", "b", "i"))
        out.append(("text box run latin", latin.group(1) if latin else "-"))
    return out


def run() -> Path:
    from capture.build import WORKBOOK_DIR
    from capture.edition import edition_line, excel_build
    from capture.excel_watch import osascript_or_exit

    folder = WORKBOOK_DIR / "default_theme"
    folder.mkdir(parents=True, exist_ok=True)
    copy = folder / "default_theme.saved.xlsx"
    copy.unlink(missing_ok=True)
    proc = osascript_or_exit(str(SCRIPT), str(copy), seconds=300.0)
    if proc.returncode != 0:
        sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
    note = proc.stdout.strip()
    rows = [*read(copy), ("script", note)]
    header = [
        "# suite: default_theme (capture/default_theme.py)",
        "# platform: mac",
        f"# excel_build: {excel_build()}",
        f"# edition: {edition_line().removeprefix('# edition: ')}",
        "# method: a new workbook made by Excel through AppleScript, a text box drawn and saved",
    ]
    OUT.write_text("\n".join([*header, "what\tvalue", *(f"{a}\t{b}" for a, b in rows)]) + "\n")
    return OUT


def main(argv: list[str]) -> None:
    checked(argv, __doc__, ("run",))
    print(run())


if __name__ == "__main__":
    main(sys.argv[1:])
