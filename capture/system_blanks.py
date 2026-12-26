"""How Excel for Windows shows and reads the no-break spaces that its regions' settings hold.

    uv run python -m capture.system_blanks job RUN JOB_ID DIR  # a run's Windows job
    uv run python -m capture.system_blanks gather DIR  # from DIR/<run>/{job,result}.json

Windows writes a no-break space (U+00A0) or a narrow one (U+202F) between thousands, in the half
days and before them in the time. Each run of :data:`RUNS` gives a region's settings exactly as
Windows holds them, or with blanks of both kinds put into the time and the long date. The
workbooks are those of ``capture/countries.py`` and ``TEXT`` under formats with each kind of blank
(:data:`TEXTS`). Only Windows has the runs: the Mac's locales are captured with their own blanks.
A job names its values in ``regional_settings``, no-break spaces among them:
https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md#regional-settings
"""

from __future__ import annotations

import gzip
import hashlib
import json
import sys
from pathlib import Path

from capture import countries
from capture.cli import checked

CAPTURES = Path(__file__).resolve().parents[1] / "tests" / "captures"
GROUP = "system_blanks"
NAME = f"{GROUP}.layout.tsv.gz"
KEPT = (
    "LocaleName", "iCountry", "sList", "sDecimal", "sThousand", "sCurrency", "iCurrency",
    "iNegCurr", "sShortDate", "sLongDate", "sTimeFormat", "s1159", "s2359", "iFirstDayOfWeek",
)  # fmt: skip
RUNS: dict[str, tuple[str, dict[str, str]]] = {
    "es-ar": ("es-AR", {}),
    "es-ve": ("es-VE", {}),
    "cs-cz": ("cs-CZ", {}),
    "fr-fr": ("fr-FR", {}),
    "es-ve.dates": (
        "es-VE",
        {"sTimeFormat": "h:mm:ss\u00a0tt", "sLongDate": "dddd\u202fd MMMM\u00a0yyyy"},
    ),
}
"""A run's region, and the values it holds that are not Windows' own there."""
_BLANKS = (" ", "\u00a0", "\u202f")
TEXTS: tuple[str, ...] = (
    *(f"#{blank}##0,00" for blank in _BLANKS),
    "h:mm AM/PM",
    *(f"h:mm a.{blank}m./p.{blank}m." for blank in _BLANKS),
    "h:mm a.m./p.m.",
)
VALUES = (("number", 1234567.891), ("morning", 0.0729166666666667), ("afternoon", 0.5729166666667))


def books(folder: Path) -> list[countries.Book]:
    """The workbooks, what each of their rows holds and how many value columns they have."""
    from capture.regional import _write

    made = countries.books(folder)
    path = _write([(code, "text") for code in TEXTS], folder / "blank_texts.xlsx", VALUES)
    return [*made, (path, [f"TEXT {code!r}" for code in TEXTS], len(VALUES))]


def settings(name: str) -> dict[str, str]:
    """A run's registry values."""
    from capture.country_fit import windows_locales

    region, own = RUNS[name]
    held = {**windows_locales()[region], "LocaleName": region}
    return {key: held[key] for key in KEPT} | own


def gather(source: Path) -> Path:
    """Write the layout file: a line for the system, then one a row."""
    from capture.job import _results

    head: list[str] = []
    lines: list[str] = []
    labels = (
        [f"id {i}" for i in countries.IDS],
        [repr(code) for code in countries.FORMATS],
        [name for name, _, _ in countries.NAMES],
        [f"TEXT {code!r}" for code in TEXTS],
    )
    for name in RUNS:
        job = (source / name / "job.json").read_bytes()
        result = json.loads((source / name / "result.json").read_text(encoding="utf-8"))
        header, sha = result["header"], hashlib.sha256(job).hexdigest()
        if result["status"] != "ok" or header["manifest_sha256"] != sha:
            sys.exit(f"{name}: not this job's result, or not ok")
        head = head or [f"# excel_build: {header['environment']['excel']['build']}"]
        head.append(f"# run: {name} {header['job_id']} {sha}")
        system = json.dumps(result["region"]["values"], ensure_ascii=False)
        lines.append(f"{name}\tsystem\t{system}")
        for wb, rows in zip(result["workbooks"], labels, strict=True):
            got = _results(wb)
            local, texts = got["formats"]["number_format_local"], got["texts"]["text"]
            for k, row in enumerate(rows):
                cells = [str(local[k][0]), *map(str, texts[k])]
                lines.append(f"{name}\t{row}\t{json.dumps(cells, ensure_ascii=False)}")
    top = [
        f"# suite: {GROUP} (capture/{GROUP}.py)",
        "# platform: windows",
        *head,
        "# method: a fresh Excel in each run; system: what the registry holds; then each row's "
        "number format local and texts at column width 40",
        "run\trow\tcells",
    ]
    path = CAPTURES / "windows" / NAME
    path.write_bytes(gzip.compress(("\n".join([*top, *lines]) + "\n").encode("utf-8"), mtime=0))
    return path


def main(argv: list[str]) -> None:
    """Command-line entry point."""
    match argv:
        case ["job", name, job_id, folder] if name in RUNS:
            print(countries.job(settings(name), job_id, Path(folder), books, GROUP))
        case ["gather", source]:
            print(gather(Path(source)))
        case _:
            sys.exit(__doc__)


if __name__ == "__main__":
    main(checked(sys.argv[1:], __doc__, ("job", "gather")))
