"""What a country's settings give Excel that no system states: format letters, General's name.

    uv run python -m capture.countries run OUT LOCALE...   # Excel for Mac, once per locale
    uv run python -m capture.countries job CODE JOB_ID DIR  # a Windows job under a country code

Excel takes them from the country: on Windows from the user's country code (``iCountry``), on the
Mac from the locale. ``International`` gives the letters and the name; the built-in ids 15 to 17,
shown under a short date with another separator than a slash, give whether the month's name stands
between spaces. A few more formats show what Excel makes of the locale's own patterns, and every
month's and day's names.

``run`` quits and starts Excel for each locale, so it refuses to run unless ``CAPTURE_LOCALE``
allows it (CAPTURING.md section 2), or beside an open workbook. A locale is ``fr_FR``, or
``fr_FR+dots`` with the short date ``dd.MM.yyyy`` and French as Excel's language, without which
macOS keeps the locale's own date. After a ``+`` further preferences may stand:
``en_US+AppleICUDateFormatStrings={...}``. Nothing is stored: each is a launch argument. A Windows
job names its values in ``regional_settings``:
https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md#regional-settings
"""

from __future__ import annotations

import json
import os
import subprocess
import sys
import tempfile
import time
from collections.abc import Callable
from pathlib import Path
from typing import Any

from capture import builtin_formats as bf
from capture.build import WORKBOOK_DIR
from capture.cli import checked
from capture.edition import edition_line, excel_build
from capture.excel_watch import osascript

APP = "Microsoft Excel"
HERE = Path(__file__).resolve().parent
IDS = (*range(5, 9), *range(14, 23), *range(37, 45), 45)
FORMATS = (
    "General", "#,##0.00", "[$-F800]", "[$-F400]", "h:mm AM/PM", "yyyy-mm-dd", "m/d/yyyy",
    "0.0E+00",
)  # fmt: skip
NAMES = (
    *((f"2026-{m:02d}", 46023 + d, "mmmm|mmm") for m, d in enumerate(
        (0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334), 1)),
    *((f"day {k}", 46026 + k, "dddd|ddd") for k in range(7)),
)  # fmt: skip
"""Each month of 2026, then Sunday to Saturday."""
DOTS = {"1": "dd.MM.yyyy"}
WINDOWS_DOTS = {"sShortDate": "dd.MM.yyyy", "sDate": ".", "iDate": "1"}
INTERNATIONAL = (
    "country_code", "country_setting", "decimal separator", "thousands separator",
    "list separator", "column separator", "row separator", "date_separator", "time separator",
    "date_order", "year code", "month_code", "day code", "hour code", "minute_code",
    "second code", "currency_code", "currency_before", "currency_digits", "currency_negative",
    "twenty_four_hour clock", "general format name", "metric", "month_leading_zero",
    "day leading zero",
)  # fmt: skip


def names_book(path: Path) -> Path:
    """Every month's and day's long and short name, a row each, a column a form."""
    from openpyxl import Workbook

    wb = Workbook()
    ws = wb.active
    ws.title = "builtin"
    for r, (_, serial, codes) in enumerate(NAMES, 1):
        for c, code in enumerate(codes.split("|"), 2):
            ws.cell(row=r, column=c, value=serial).number_format = code
    wb.save(path)
    return path


Book = tuple[Path, list[str], int]
"""A workbook, what each of its rows holds and how many value columns it has."""


def books(folder: Path) -> list[Book]:
    """The workbooks, what each of their rows holds and how many value columns they have."""
    from capture.regional import _write

    folder.mkdir(parents=True, exist_ok=True)
    values = len(bf.VALUES)
    return [
        (bf.build(list(IDS), "country_ids.xlsx", folder), [f"id {i}" for i in IDS], values),
        (
            _write([(f, None) for f in FORMATS], folder / "country_formats.xlsx"),
            [repr(f) for f in FORMATS],
            values,
        ),
        (names_book(folder / "country_names.xlsx"), [n for n, _, _ in NAMES], 2),
    ]


def arguments(spec: str) -> list[str]:
    """Excel for Mac's launch arguments for one locale of the command line."""
    locale, *more = spec.split("+")
    given: dict[str, Any] = {"AppleLocale": locale}
    for item in more:
        name, _, value = item.partition("=")
        if name == "dots":
            given["AppleLanguages"] = [locale.partition("@")[0].replace("_", "-")]
            given["AppleICUDateFormatStrings"] = DOTS
        else:
            given[name] = json.loads(value)
    return [x for k, v in given.items() for x in (f"-{k}", _plist(v))]


def _plist(value: object) -> str:
    """A value in the property list form launch arguments take; a locale stays bare."""
    if isinstance(value, dict):
        return "{" + "".join(f"{k}={_quoted(v)};" for k, v in value.items()) + "}"
    if isinstance(value, list):
        return "(" + ",".join(f'"{v}"' for v in value) + ")"
    return str(value)


def _quoted(value: object) -> str:
    return f'"{value}"' if isinstance(value, str) else _plist(value)


def _running() -> bool:
    return subprocess.run(["pgrep", "-x", APP], capture_output=True).returncode == 0


def _tell(*lines: str) -> str:
    done = subprocess.run(
        ["osascript", "-e", "\n".join([f'tell application "{APP}"', *lines, "end tell"])],
        capture_output=True, text=True, timeout=30,
    )  # fmt: skip
    return done.stdout.rstrip("\n") if done.returncode == 0 else f"error: {done.stderr.strip()}"


def _quit() -> None:
    if _running():
        _tell("close every workbook saving no", "quit saving no")
    for _ in range(200):
        if not _running():
            return
        time.sleep(0.1)
    sys.exit("Excel did not quit")


def _start(launch: list[str]) -> None:
    subprocess.run(["open", "-a", APP, "--args", *launch], check=True)
    for _ in range(200):
        time.sleep(0.2)
        count = _tell("count workbooks") if _running() else "0"
        if not count.startswith("error") and count != "0":  # its launch workbook is open
            _tell("close every workbook saving no")
            return
    sys.exit("Excel did not start")


def _international() -> dict[str, str]:
    got = _tell(
        "set out to {}", "set t to character id 9",
        *(f'set end of out to "{k}" & t & ((get international data type {k}) as text)'
          for k in INTERNATIONAL),
        "set AppleScript's text item delimiters to linefeed", "return out as text",
    )  # fmt: skip
    return dict(line.split("\t", 1) for line in got.split("\n") if "\t" in line)


def _system(launch: list[str]) -> dict[str, Any]:
    """What macOS gives a process started with the same arguments (``mac_values``)."""
    code = (
        "import ctypes, json, sys; "
        "ctypes.CDLL('/System/Library/Frameworks/Foundation.framework/Foundation'); "
        "from dataclasses import asdict; from xlformat import RegionalSettings; "
        "from xlformat._system import mac_values\n"
        "try: found = asdict(RegionalSettings.from_system())\n"
        "except (LookupError, ValueError) as error: found = str(error)\n"
        "print(json.dumps({**mac_values(), 'from_system': found}))"
    )
    done = subprocess.run(
        [sys.executable, "-c", code, *launch], capture_output=True, text=True, check=True
    )
    found: dict[str, Any] = json.loads(done.stdout)
    return found


def run(out: Path, specs: list[str], books: Callable[[Path], list[Book]] = books) -> None:
    """Capture each locale in an Excel for Mac of its own; ``out`` is written after each."""
    if not os.environ.get("CAPTURE_LOCALE"):
        sys.exit("run quits Excel: set CAPTURE_LOCALE to allow it (CAPTURING.md section 2)")
    if _running() and _tell("count workbooks") != "0":
        sys.exit("a workbook is open in Excel: nothing run")
    made = books(WORKBOOK_DIR / "countries")
    doc: dict[str, Any] = {"excel_build": excel_build(), "edition": edition_line(), "locales": {}}
    out.parent.mkdir(parents=True, exist_ok=True)
    for spec in specs:
        started = time.monotonic()
        _quit()
        launch = arguments(spec)
        _start(launch)
        found: dict[str, Any] = {"international": _international(), "rows": []}
        for path, labels, columns in made:
            proc = osascript(
                str(bf.SCRIPT), str(path.resolve()), path.name, str(len(labels)), str(columns),
                seconds=120.0,
            )  # fmt: skip
            if proc.returncode != 0:
                sys.exit(f"{spec}: {path.name}: {proc.stderr.strip()[-200:]}")
            lines = [line.split(bf.US) for line in proc.stdout.rstrip("\n").split("\n")]
            found["rows"] += [[a, *b[1:]] for a, b in zip(labels, lines, strict=True)]
        found["system"] = _system(launch)
        found["seconds"] = round(time.monotonic() - started, 1)
        doc["locales"][spec] = found
        out.write_text(json.dumps(doc, ensure_ascii=False), encoding="utf-8")
        print(f"{spec}: {found['seconds']} s", flush=True)
    _quit()


def manifest(
    settings: dict[str, str],
    job_id: str,
    files: Path,
    books: Callable[[Path], list[Book]] = books,
    group: str = "countries",
) -> dict[str, Any]:
    """The Windows job under some regional settings, its workbooks written into ``files``."""
    from capture.job import _fixed_copy, manifest_for

    workbooks = []
    with tempfile.TemporaryDirectory() as tmp:
        for path, labels, columns in books(Path(tmp)):
            _fixed_copy(path, files / path.name)
            n, last = len(labels), "ABCDEFGHIJ"[columns]
            steps = [
                {"op": "open"},
                {"op": "set_size", "columns": f"builtin!B:{last}", "width": 40},
                {"op": "read", "id": "formats", "range": f"builtin!B1:B{n}",
                 "props": ["number_format_local"]},
                {"op": "read", "id": "texts", "range": f"builtin!B1:{last}{n}", "props": ["text"]},
                {"op": "close", "save": False},
            ]  # fmt: skip
            workbooks.append({"file": path.name, "steps": steps})
    doc = manifest_for(group, job_id, workbooks, "")
    held = "a country's format letters and General name"
    if group != "countries":
        held = "the viewer's own language, half days and separators"
    doc["purpose"] = f"xlformat capture group {group}: {held}"
    return doc | {"regional_settings": settings}


def job(
    settings: dict[str, str],
    job_id: str,
    folder: Path,
    books: Callable[[Path], list[Book]] = books,
    group: str = "countries",
) -> Path:
    """The job folder ``folder/<job_id>``."""
    out = folder / job_id
    (out / "files").mkdir(parents=True)
    doc = manifest(settings, job_id, out / "files", books, group)
    (out / "job.json").write_text(json.dumps(doc, indent=1, ensure_ascii=False) + "\n", "utf-8")
    return out


def main(argv: list[str]) -> None:
    """Command-line entry point."""
    match argv:
        case ["run", out, *specs] if specs:
            run(Path(out), specs)
        case ["job", code, job_id, folder]:
            more = json.loads(code) if code.startswith("{") else {"iCountry": code, **WINDOWS_DOTS}
            print(job(more, job_id, Path(folder)))
        case _:
            sys.exit(__doc__)


if __name__ == "__main__":
    main(checked(sys.argv[1:], __doc__, ("run", "job")))
