"""What each regional setting changes in cells and in ``TEXT``, one setting at a time.

    uv run python -m capture.regional run SETTING             # in Excel for Mac, started in it
    uv run python -m capture.regional job SETTING JOB_ID DIR  # a Windows job, for the runner
    uv run python -m capture.regional write mac FOLDER        # the layout file from the Mac's runs
    uv run python -m capture.regional write windows FOLDER    # from job folders and their results

Three workbooks, the same under every setting of :data:`SETTINGS`: the built-in number format ids
named without a code, a few formats a file states, and ``TEXT`` under a few codes, each under the
values of ``capture/builtin_formats.py`` in columns 40 wide. ``CURRENCY`` runs only the ids that
lay out money, under every pair of Windows' ``iCurrency`` and ``iNegCurr``; a Mac has no setting for
them. What is read: each row's number format as shown locally, and every cell's text.

``run`` refuses an Excel started in other settings (``CAPTURE_LOCALE``, CAPTURING.md section 2). The
layout file names each run: the Mac's locale, or the job and the SHA-256 of its manifest, which
``job`` writes again. A manifest names the settings in ``region`` and ``regional_settings``:
https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md#regional-settings
"""

from __future__ import annotations

import gzip
import hashlib
import json
import os
import sys
import tempfile
from collections.abc import Sequence
from pathlib import Path
from typing import Any

from capture import builtin_formats as bf
from capture.build import BUILD_DIR, WORKBOOK_DIR
from capture.cli import checked
from capture.edition import edition_line, excel_build
from capture.excel_watch import answers, osascript

ROOT = Path(__file__).resolve().parents[1]
CAPTURES = ROOT / "tests" / "captures"
NAME = "regional_settings.layout.tsv.gz"
RUNS = BUILD_DIR / "regional"
_DOTS = {"sShortDate": "dd.MM.yyyy", "sDate": ".", "iDate": "1"}
_ICU_DATES = "AppleICUDateFormatStrings"
_ICU_NUMBERS = "AppleICUNumberSymbols"

# name -> (Windows' region and values, the Mac's region and preferences or None: it has no such one,
# the fields of ``RegionalSettings`` they stand for)
SETTINGS: dict[str, tuple[dict[str, Any], dict[str, Any] | None, dict[str, Any]]] = {
    "stock": ({}, {}, {}),
    "german": ({"region": "de-DE"}, {"region": "de-DE"}, {"region": "de-DE"}),
    "decimal": (
        {"sDecimal": "|"}, {_ICU_NUMBERS: {"0": "|", "10": "|"}}, {"decimal_separator": "|"},
    ),
    "thousands": (
        {"sThousand": "_"}, {_ICU_NUMBERS: {"1": "_", "17": "_"}}, {"thousands_separator": "_"},
    ),
    "thousands_apostrophe": (
        {"sThousand": "'"}, {_ICU_NUMBERS: {"1": "'", "17": "'"}}, {"thousands_separator": "'"},
    ),
    "short_date": (_DOTS, {_ICU_DATES: {"1": "dd.MM.yyyy"}}, {"short_date": "dd.mm.yyyy"}),
    "short_date_iso": (
        {"sShortDate": "yyyy-MM-dd", "sDate": "-", "iDate": "2"},
        {_ICU_DATES: {"1": "yyyy-MM-dd"}},
        {"short_date": "yyyy-mm-dd"},
    ),
    "short_date_order": (
        {"sShortDate": "d/M/yyyy", "iDate": "1"},
        {_ICU_DATES: {"1": "d/M/yyyy"}},
        {"short_date": "d/m/yyyy"},
    ),
    "short_date_spaced": (
        {"sShortDate": "d. M. yyyy", "sDate": ". ", "iDate": "1"},
        {_ICU_DATES: {"1": "d. M. yyyy"}},
        {"short_date": "d. m. yyyy"},
    ),
    "long_date": (
        {"sLongDate": "dddd, d. MMMM yyyy"},
        {_ICU_DATES: {"3": "d. MMMM y", "4": "EEEE, d. MMMM y"}},
        {"long_date": "dddd, d. mmmm yyyy"},
    ),
    "time": (
        {"sTimeFormat": "HH:mm:ss", "sShortTime": "HH:mm", "iTime": "1", "iTLZero": "1"},
        {"AppleICUTimeFormatStrings": {"1": "HH:mm", "2": "HH:mm:ss", "3": "HH:mm:ss z"}},
        {"time": "hh:mm:ss"},
    ),
    "am_pm": (
        {"s1159": "vorm.", "s2359": "nachm."},
        {"AppleICUDateTimeSymbols": {"5": ["vorm.", "nachm."]}},
        {"am_pm": ("vorm.", "nachm.")},
    ),
    "currency": ({"sCurrency": "€"}, {"AppleLocale": "en_US@currency=EUR"}, {"currency": "€"}),
    "currency_letters": (
        {"sCurrency": "CHF"}, {"AppleLocale": "en_US@currency=CHF"}, {"currency": "CHF"},
    ),
    "currency_point": ({"sCurrency": "Kč."}, None, {"currency": "Kč."}),
    "german_iso": (
        {"region": "de-DE", "sShortDate": "yyyy-MM-dd", "sDate": "-", "iDate": "2"},
        None,
        {"region": "de-DE", "short_date": "yyyy-mm-dd"},
    ),
    "german_slash": (
        {"region": "de-DE", "sShortDate": "dd/MM/yyyy", "sDate": "/", "iDate": "1"},
        None,
        {"region": "de-DE", "short_date": "dd/mm/yyyy"},
    ),
    "german_12_hours": (
        {"region": "de-DE", "sTimeFormat": "h:mm:ss tt", "sShortTime": "h:mm tt", "iTime": "0",
         "iTLZero": "0"},
        None,
        {"region": "de-DE", "time": "h:mm:ss AM/PM"},
    ),
    "german_francs": (
        {"region": "de-DE", "sCurrency": "CHF", "iCurrency": "2", "iNegCurr": "12"},
        None,
        {"region": "de-DE", "currency": "CHF", "currency_pattern": "$ n",
         "negative_currency_pattern": "$ -n"},
    ),
}  # fmt: skip
POSITIVE = ("$n", "n$", "$ n", "n $")
NEGATIVE = (
    "($n)", "-$n", "$-n", "$n-", "(n$)", "-n$", "n-$", "n$-", "-n $", "-$ n", "n $-", "$ n-",
    "$ -n", "n- $", "($ n)", "(n $)",
)  # fmt: skip
CURRENCY = {
    f"currency_{p}_{n}": (
        {"iCurrency": str(p), "iNegCurr": str(n)},
        None,
        {"currency_pattern": a, "negative_currency_pattern": b},
    )
    for p, a in enumerate(POSITIVE)
    for n, b in enumerate(NEGATIVE)
}
ALL = SETTINGS | CURRENCY

IDS = tuple(range(82))
LAYOUT_IDS = (*range(5, 9), *range(37, 45))
FORMATS: tuple[str, ...] = (
    "General", '"x"General', "#,##0.00", "0.0,", "0 , 0", "0.0.0", "?,???.??", "$#,##0.00",
    "0.00E+00", "# ?/?", '#,##0.00\\ "€";\\-#,##0.00\\ "€"', "m/d/yyyy", "mm/dd/yy",
    "[$-409]m/d/yyyy", "[$-407]d/m/yyyy", "d\\/m", 'd"/"m', "yyyy-mm-dd", "dd.mm.yyyy", "d-mmm-yy",
    "mmmm d, yyyy", "[h]/mm", "h/mm", "[$-F800]", "[$-F400]", "h:mm AM/PM", "h:mm A/P",
    "[$-409]h:mm AM/PM", "[$-407]h:mm AM/PM", "[$-409]mmmm", "[$-407]mmmm", "mm:ss.0", "s.00",
)  # fmt: skip
TEXT: tuple[str, ...] = (
    "0.00", "0,00", "0|00", "#,##0", "#_##0", "#.##0,00", "#'##0", "m/d/yyyy", "d.m.yyyy",
    "d-m-yyyy", "TT.MM.JJJJ", "TT/MM/JJJJ", "yyyy", "General", "Standard", "h:mm AM/PM",
    "[$-F800]", "[$-F400]", "[$-409]mmmm", "[$-407]MMMM", "s.00", "s,00", "s|00", "# ?/?", "0/0",
    "0.0/x",
)  # fmt: skip
Row = tuple[str, list[str]]  # what the row holds, and its local format and texts


def _write(
    rows: list[tuple[str, str | None]],
    path: Path,
    values: Sequence[tuple[str, object]] = bf.VALUES,
) -> Path:
    """A workbook of formats, or of ``TEXT`` (a code as a formula's text), a row each."""
    from openpyxl import Workbook
    from openpyxl.styles.numbers import BUILTIN_FORMATS_REVERSE

    saved = dict(BUILTIN_FORMATS_REVERSE)
    BUILTIN_FORMATS_REVERSE.clear()  # every format stays a code the file states
    try:
        wb = Workbook()
        ws = wb.active
        ws.title = "builtin"
        for r, (code, how) in enumerate(rows, 1):
            for c, (_, value) in enumerate(values, 2):
                cell = ws.cell(row=r, column=c)
                if how == "text":
                    quoted = code.replace('"', '""')
                    given = f'"{value}"' if isinstance(value, str) else repr(value)
                    cell.value = f'=TEXT({given},"{quoted}")'
                    continue
                cell.value = value
                if isinstance(value, str):
                    cell.data_type = "s"
                cell.number_format = code
        wb.save(path)
    finally:
        BUILTIN_FORMATS_REVERSE.update(saved)
    return path


def books(setting: str, folder: Path) -> list[tuple[Path, list[str]]]:
    """The setting's workbooks and what each of their rows holds."""
    ids = LAYOUT_IDS if setting in CURRENCY else IDS
    out = [(bf.build(list(ids), "regional_ids.xlsx", folder), [f"id {i}" for i in ids])]
    if setting in SETTINGS:
        formats = _write([(f, None) for f in FORMATS], folder / "regional_formats.xlsx")
        texts = _write([(f, "text") for f in TEXT], folder / "regional_text.xlsx")
        out += [(formats, [repr(f) for f in FORMATS]), (texts, [f"TEXT {f!r}" for f in TEXT])]
    return out


def _asked(setting: str, side: int) -> tuple[str | None, dict[str, Any]]:
    values = dict(ALL[setting][side] or {})
    return values.pop("region", None), values


def run(setting: str) -> None:
    """Capture one setting in an Excel for Mac started in it; writes ``RUNS/<setting>.json``."""
    if ALL[setting][1] is None:
        sys.exit(f"{setting}: Excel for Mac has no such setting")
    region, values = _asked(setting, 1)
    given = json.loads(os.environ.get("CAPTURE_LOCALE") or "{}")
    if (given.get("region") or None, given.get("regional_settings") or {}) != (region, values):
        sys.exit(f"{setting}: Excel was started in {given}")
    if not answers():
        sys.exit("Excel does not answer: nothing run")
    rows: list[Row] = []
    for path, labels in books(setting, WORKBOOK_DIR / "regional"):
        proc = osascript(
            str(bf.SCRIPT), str(path.resolve()), path.name, str(len(labels)), str(len(bf.VALUES)),
            seconds=120.0 + 2 * len(labels),
        )  # fmt: skip
        if proc.returncode != 0:
            sys.exit(f"{path.name}: {proc.stderr.strip()[-200:]}")
        lines = [line.split(bf.US) for line in proc.stdout.rstrip("\n").split("\n")]
        rows += [(a, b[1:]) for a, b in zip(labels, lines, strict=True)]
    RUNS.mkdir(parents=True, exist_ok=True)
    keep = (
        "name",
        "region",
        "regional_settings",
        "short_date",
        "full_date",
        "decimal",
        "thousands",
    )
    doc = {
        "locale": {k: given[k] for k in keep if k in given},
        "excel_build": excel_build(),
        "edition": edition_line(),
        "rows": rows,
    }
    (RUNS / f"{setting}.json").write_text(json.dumps(doc, ensure_ascii=False), encoding="utf-8")
    print(f"{setting}: {len(rows)} rows")


def manifest(setting: str, job_id: str, files: Path) -> dict[str, Any]:
    """The setting's job, its workbooks written into ``files``."""
    from capture.job import _fixed_copy, manifest_for

    last = "ABCDEFGHIJ"[len(bf.VALUES)]
    workbooks = []
    with tempfile.TemporaryDirectory() as tmp:
        for path, labels in books(setting, Path(tmp)):
            _fixed_copy(path, files / path.name)
            n = len(labels)
            steps = [
                {"op": "open"},
                {"op": "set_size", "columns": f"builtin!B:{last}", "width": 40},
                {"op": "read", "id": "formats", "range": f"builtin!B1:B{n}",
                 "props": ["number_format_local"]},
                {"op": "read", "id": "texts", "range": f"builtin!B1:{last}{n}", "props": ["text"]},
                {"op": "close", "save": False},
            ]  # fmt: skip
            workbooks.append({"file": path.name, "steps": steps})
    doc = manifest_for("regional", job_id, workbooks, "")
    doc["purpose"] = f"xlformat capture group regional: cells and TEXT under the setting {setting}"
    region, values = _asked(setting, 0)
    return (
        doc
        | ({"region": region} if region else {})
        | ({"regional_settings": values} if values else {})
    )


def job(setting: str, job_id: str, folder: Path) -> Path:
    """The job folder ``folder/<job_id>``."""
    out = folder / job_id
    (out / "files").mkdir(parents=True)
    doc = manifest(setting, job_id, out / "files")
    (out / "job.json").write_text(json.dumps(doc, indent=1, ensure_ascii=False) + "\n", "utf-8")
    return out


def _windows_runs(folder: Path) -> tuple[list[str], dict[str, list[Row]]]:
    """Header lines and rows from ``folder/<setting>/{job.json,result.json}``."""
    from capture.job import _results

    head: list[str] = []
    runs: dict[str, list[Row]] = {}
    for setting in ALL:
        at = folder / setting
        if not (at / "result.json").exists():
            continue
        result = json.loads((at / "result.json").read_text(encoding="utf-8"))
        header, sha = result["header"], hashlib.sha256((at / "job.json").read_bytes()).hexdigest()
        if result["status"] != "ok" or header["manifest_sha256"] != sha:
            sys.exit(f"{setting}: not this job's result, or not ok")
        if not head:
            env = header["environment"]
            head.append(f"# excel_build: {env['excel']['build']}")
            head.append(f"# runner_version: {header['runner_version']}")
        asked = {k: v for k, v in zip(("region", "values"), _asked(setting, 0), strict=True) if v}
        head.append(
            f"# run: {setting} {json.dumps(asked, ensure_ascii=False)} {header['job_id']} {sha}"
        )
        rows: list[Row] = []
        with tempfile.TemporaryDirectory() as tmp:
            labels = {p.name: names for p, names in books(setting, Path(tmp))}
        for wb in result["workbooks"]:
            got = _results(wb)
            local, texts = got["formats"]["number_format_local"], got["texts"]["text"]
            rows += [
                (label, [str(local[k][0]), *map(str, texts[k])])
                for k, label in enumerate(labels[wb["file"]])
            ]
        runs[setting] = rows
    return head, runs


def _mac_runs(folder: Path) -> tuple[list[str], dict[str, list[Row]]]:
    head: list[str] = []
    runs: dict[str, list[Row]] = {}
    for setting in SETTINGS:
        path = folder / f"{setting}.json"
        if not path.exists():
            continue
        doc = json.loads(path.read_text(encoding="utf-8"))
        if not head:
            head += [f"# excel_build: {doc['excel_build']}", doc["edition"]]
        head.append(f"# run: {setting} {json.dumps(doc['locale'], ensure_ascii=False)}")
        runs[setting] = [(a, b) for a, b in doc["rows"]]
    return head, runs


def write(platform: str, folder: Path) -> Path:
    """The platform's layout file from the runs kept in ``folder``."""
    head, runs = _mac_runs(folder) if platform == "mac" else _windows_runs(folder)
    path = CAPTURES / NAME if platform == "mac" else CAPTURES / "windows" / NAME
    lines = [
        "# suite: regional_settings (capture/regional.py)",
        f"# platform: {platform}",
        *head,
        "# method: the cell's text at column width 40 and its number format local, under each "
        "setting; values: " + ", ".join(f"{label}={value!r}" for label, value in bf.VALUES),
        "\t".join(["setting", "row", "number_format_local", *(label for label, _ in bf.VALUES)]),
    ]
    for setting, rows in runs.items():
        lines += ["\t".join([setting, label, *map(repr, cells)]) for label, cells in rows]
    path.write_bytes(gzip.compress(("\n".join(lines) + "\n").encode("utf-8"), mtime=0))
    return path


def main(argv: list[str]) -> None:
    """Command-line entry point."""
    match argv:
        case ["run", setting] if setting in ALL:
            run(setting)
        case ["job", setting, job_id, folder] if setting in ALL:
            print(job(setting, job_id, Path(folder)))
        case ["write", ("mac" | "windows") as platform, folder]:
            print(write(platform, Path(folder)))
        case _:
            sys.exit(__doc__)


if __name__ == "__main__":
    main(checked(sys.argv[1:], __doc__, ("run", "job", "write")))
