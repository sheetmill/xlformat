"""When Show Details fits its whole table rather than widening headers alone: both platforms.

    uv run python -m capture.job write drill_trigger JOB_ID OUT_DIR       # the Windows job
    uv run python -m capture.job read drill_trigger JOB_DIR RESULT_DIR
    uv run python -m capture.drill_trigger run       # drives Excel for Mac over the job's copies

Show Details either fits every column of its table (``bestFit``, CAPTURING.md section 2 item 121) or
widens only the columns whose header with its button outgrows them (item 122). Item 122 saw the
choice follow the Normal font's digit width with no header outgrowing its column. Here each table
has one header of interest in column B, between ``R`` (the pivot table's row field) and ``x`` (its
value), over two records of short values, so only that header can make the choice. Per Normal font
of :data:`NORMALS` (digits of 7 pixels and wider on Windows), the headers of :func:`headers` step
from well under the default column to over it, from phrases whose regular and bold widths cross it
at different places, and one table has only short headers (``Ab``).

One workbook per Normal font: sheet ``data`` holds every table's source side by side, sheet
``pivot`` a compact pivot table for each (``R`` down, the sum of ``x``), 8 rows apart. The
Windows job builds them, saves a copy (the Mac's input), and drills each grand total in turn
(``drill_down``); Excel for Mac opens that copy and drills the same cells (AppleScript's ``show
detail``). Each new sheet's ``<col>`` elements, ``<sheetFormatPr>`` and header cells are read.
Writes ``tests/captures/windows/drill_trigger.layout.tsv.gz`` and
``tests/captures/drill_trigger.layout.tsv.gz``; the Mac's inputs go in
``capture/build/files/drill_trigger/`` (``capture/job_copies.py``).
"""

from __future__ import annotations

import gzip
import json
import re
import sys
import zipfile
from pathlib import Path
from typing import Any

from capture.cases import CellFont
from capture.cli import checked
from capture.job_copies import copies_dir, job_copy

ROOT = Path(__file__).resolve().parents[1]
MAC_OUT = ROOT / "tests" / "captures" / "drill_trigger.layout.tsv"
WINDOWS_OUT = ROOT / "tests" / "captures" / "windows" / "drill_trigger.layout.tsv"
NORMALS = (
    CellFont("Calibri", 11),
    CellFont("Aptos Narrow", 11),
    CellFont("Arial", 10),
    CellFont("Tahoma", 9),
    CellFont("Calibri", 12),
    CellFont("Verdana", 10),
    CellFont("Arial", 12),
    CellFont("Calibri", 14),
)
PHRASES = (
    "Customer account number by region",
    "Mmmmmmmmmmmmmmmmmmmm",
    "Wiiiiiiiiiiiiiiiiiiiiiiiiiiiiii",
    "00000000000000000000",
    "Bbbbbbbbbbbbbbbbbbbbbbbbbbb",
)
SHORT = "Ab"
STEP = 8  # rows from one pivot table to the next
GZIP_ABOVE = 50_000  # bytes
COLUMNS = "normal_font\tsheet\twhat\tvalue"


def headers(normal: CellFont) -> tuple[str, ...]:
    """The headers of interest for one Normal font: ``Ab``, then every prefix of the phrases
    whose regular width (by xlformat's measure, chosen once) lies from 20 points under the
    default column to 12 points over it, one per regular and bold width pair."""
    from xlformat import Font, file_column_metrics, text_width

    font = Font(normal.name, normal.size)
    bold = Font(normal.name, normal.size, bold=True)
    default = file_column_metrics(None, normal_font=font, platform="windows").points
    seen: set[tuple[float, float]] = set()
    out = [SHORT]
    for phrase in PHRASES:
        for n in range(1, len(phrase) + 1):
            text = phrase[:n].rstrip()
            plain = text_width(text, font, platform="windows")
            if not default - 20 <= plain <= default + 12:
                continue
            pair = (plain, text_width(text, bold, platform="windows"))
            if pair in seen or text in out:
                continue
            seen.add(pair)
            out.append(text)
    return tuple(out)


def file_name(normal: CellFont) -> str:
    return f"drill_trigger_{normal.label.replace(' ', '_').lower()}.xlsx"


def input_name(normal: CellFont) -> str:
    return file_name(normal).replace(".xlsx", ".built.xlsx")


def copy_name(normal: CellFont, platform: str) -> str:
    return file_name(normal).replace(".xlsx", f".{platform}.xlsx")


def _letter(column: int) -> str:
    out = ""
    while column:
        column, r = divmod(column - 1, 26)
        out = chr(65 + r) + out
    return out


def source(k: int) -> str:
    """The k-th table's source range on ``data`` (three columns, a blank one between)."""
    first = 1 + 4 * k
    return f"data!{_letter(first)}1:{_letter(first + 2)}3"


def grand_total(k: int) -> str:
    """The k-th pivot table's grand total cell on ``pivot``."""
    return f"B{3 + STEP * k + 3}"


def build(normal: CellFont, directory: Path) -> Path:
    """The workbook for one Normal font: the sources and an empty ``pivot`` sheet."""
    return write_book(normal, headers(normal), directory / file_name(normal))


def write_book(normal: CellFont, texts: tuple[str, ...], path: Path) -> Path:
    """The sources of one table per header of interest, and an empty ``pivot`` sheet."""
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils.indexed_list import IndexedList

    wb = Workbook()
    scheme = "minor" if normal.name == "Calibri" else None
    base = Font(name=normal.name, sz=normal.size, family=2, scheme=scheme)
    wb._fonts = IndexedList([base])
    for style in wb._named_styles:
        if style.name == "Normal":
            style.font = base
    ws = wb.active
    ws.title = "data"
    for k, header in enumerate(texts):
        first = 1 + 4 * k
        for c, value in enumerate(("R", header, "x")):
            ws.cell(1, first + c, value)
        for r, (x, text) in enumerate(((3, "a"), (4, "b")), start=2):
            ws.cell(r, first, text)
            ws.cell(r, first + 1, text)
            ws.cell(r, first + 2, x)
    wb.create_sheet("pivot")
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path.resolve()


def job_steps(normal: CellFont) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job."""
    return drill_steps(
        len(headers(normal)), built=input_name(normal), saved=copy_name(normal, "windows")
    )


def drill_steps(count: int, *, built: str | None, saved: str) -> list[dict[str, Any]]:
    """The job's steps: the pivot tables, a copy named ``built``, each grand total drilled."""
    steps: list[dict[str, Any]] = [{"op": "open"}]
    steps += [
        {
            "op": "pivot_table",
            "source": source(k),
            "destination": f"pivot!A{3 + STEP * k}",
            "name": f"PT{k + 1}",
            "rows": ["R"],
            "values": [{"field": "x", "function": "sum"}],
        }
        for k in range(count)
    ]
    if built is not None:
        steps.append({"op": "save_as", "name": built, "format": "xlsx"})
    steps += [
        {"op": "drill_down", "id": f"t{k + 1}", "range": f"pivot!{grand_total(k)}"}
        for k in range(count)
    ]
    steps.append({"op": "save_as", "name": saved, "format": "xlsx"})
    steps.append({"op": "close", "save": False})
    return steps


def _shared(z: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    sst = z.read("xl/sharedStrings.xml").decode("utf-8")
    return [
        "".join(re.findall(r"<t[^>]*>([^<]*)</t>", si))
        for si in re.findall(r"<si>(.*?)</si>", sst, flags=re.S)
    ]


def rows(normal: CellFont, copy: Path) -> list[str]:
    """Each drilled sheet: its header row's texts, ``<sheetFormatPr>`` and ``<col>`` elements."""
    from capture.border_rows import _sheets

    with zipfile.ZipFile(copy) as z:
        shared = _shared(z)
    out = []
    for sheet, xml in _sheets(copy).items():
        if sheet in ("data", "pivot"):
            continue
        texts = []
        for _ref, attrs, body in re.findall(r'<c r="([A-Z]+)1"([^>]*)>(.*?)</c>', xml):
            v = re.search(r"<v>([^<]*)</v>", body)
            text = v[1] if v else ""
            texts.append(shared[int(text)] if 't="s"' in attrs and text else text)
        fmt = re.search(r"<sheetFormatPr[^>]*>", xml)
        out.append("\t".join([normal.label, sheet, "headers", "|".join(texts)]))
        out.append("\t".join([normal.label, sheet, "format", fmt[0] if fmt else ""]))
        out.append(
            "\t".join([normal.label, sheet, "cols", "".join(re.findall(r"<col [^>]*/>", xml))])
        )
    return out


def write_layout(path: Path, header: dict[str, str], lines: list[str]) -> Path:
    """Write a layout file, gzipped (``.gz`` added to the name) above 50 KB."""
    head = [f"# {k}: {v}" for k, v in header.items()]
    data = ("\n".join([*head, COLUMNS, *lines]) + "\n").encode("utf-8")
    if len(data) > GZIP_ABOVE:
        path = path.with_name(path.name + ".gz")
        data = gzip.compress(data, mtime=0)
    path.write_bytes(data)
    return path


def read_layout(path: Path) -> list[tuple[str, str, dict[str, str]]]:
    """Each drilled sheet of a layout file: its Normal font, name, and lines by kind."""
    raw = path.read_bytes()
    text = (gzip.decompress(raw) if path.suffix == ".gz" else raw).decode("utf-8")
    out: dict[tuple[str, str], dict[str, str]] = {}
    for line in [x for x in text.splitlines() if not x.startswith("#")][1:]:
        label, sheet, what, value = line.split("\t")
        out.setdefault((label, sheet), {})[what] = value
    return [(label, sheet, kinds) for (label, sheet), kinds in out.items()]


def read_job(result: Path, outcome: dict[str, Any]) -> Path:
    """The Windows layout file, and the Mac's inputs, from a job's result."""
    from capture.drop_down import strip_saved

    lines: list[str] = []
    inputs = copies_dir("drill_trigger")
    inputs.mkdir(parents=True, exist_ok=True)
    for normal in NORMALS:
        lines += rows(normal, result / "artifacts" / copy_name(normal, "windows"))
        strip_saved(result / "artifacts" / input_name(normal), inputs / input_name(normal))
    header = {
        "suite": "drill_trigger (capture/drill_trigger.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": "drill_trigger.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "pivot_table, then drill_down (Range.ShowDetail) on each grand total; save_as "
        "xlsx; the new sheets read",
    }
    return write_layout(WINDOWS_OUT, header, lines)


def statements(normal: CellFont) -> list[str]:
    """The Mac's AppleScript statements (``capture/note_box.applescript`` runs them)."""
    ws = 'worksheet "pivot" of active workbook'
    return [
        f'set show detail of range "{grand_total(k)}" of {ws} to true'
        for k in range(len(headers(normal)))
    ]


def run() -> Path:
    """Drive Excel for Mac over the Windows job's built copies; the layout file."""
    import shutil

    from capture.build import BUILD_DIR, WORKBOOK_DIR
    from capture.edition import edition_line, excel_build
    from capture.excel_watch import osascript_or_exit
    from capture.note_box import SCRIPT

    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    for normal in NORMALS:
        directory = WORKBOOK_DIR / "drill_trigger"
        directory.mkdir(parents=True, exist_ok=True)
        path = directory / file_name(normal)
        shutil.copyfile(job_copy("drill_trigger", input_name(normal)), path)
        copy = path.with_name(copy_name(normal, "mac"))
        copy.unlink(missing_ok=True)
        proc = osascript_or_exit(
            str(SCRIPT), str(path), str(copy), copy.name, *statements(normal), seconds=900.0
        )
        if proc.returncode != 0:
            sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
        lines += rows(normal, copy)
        print(f"{normal.label}: saved", flush=True)
    header = {
        "suite": "drill_trigger (capture/drill_trigger.py)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        "method": "the Windows job's built copies opened, each grand total drilled through "
        "AppleScript's show detail; saved as xlsx; the new sheets read",
    }
    return write_layout(MAC_OUT, header, lines)


def main(argv: list[str]) -> None:
    checked(argv, __doc__, ("run",))
    print(run())


if __name__ == "__main__":
    main(sys.argv[1:])
