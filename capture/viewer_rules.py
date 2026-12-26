"""How the viewer's own language, half days and separators are read, in eleven regions.

    uv run python -m capture.viewer_rules run OUT [RUN...]  # Excel for Mac, once per run
    uv run python -m capture.viewer_rules job RUN JOB_ID DIR  # a run's Windows job
    uv run python -m capture.viewer_rules gather mac FILE     # the layout file from OUT
    uv run python -m capture.viewer_rules gather windows DIR  # from DIR/<run>/{job,result}.json

Three workbooks, the same in every run of :data:`RUNS`: cells under each region's own language tag
beside every other's (:data:`TAGS`), ``TEXT`` under each region's half days written as a marker
(:data:`MARKERS`), and ``TEXT`` under conditions whose bound holds a separator
(:data:`CONDITIONS`). A run is a region, or a region with one value customized. As in
``capture/countries.py``, whose loop runs them, the system's values stand beside what Excel shows.
A Windows job names its values in ``regional_settings``:
https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md#regional-settings
"""

from __future__ import annotations

import gzip
import hashlib
import json
import re
import sys
from pathlib import Path
from typing import Any

from capture import countries
from capture.cli import checked

CAPTURES = Path(__file__).resolve().parents[1] / "tests" / "captures"
GROUP = "viewer_rules"
NAME = f"{GROUP}.layout.tsv.gz"
LANGUAGE_IDS = {
    "en-US": 0x409, "de-DE": 0x407, "fr-FR": 0x40C, "es-ES": 0xC0A, "es-MX": 0x80A, "es-CO": 0x240A,
    "cs-CZ": 0x405, "pt-PT": 0x816, "hu-HU": 0x40E, "el-GR": 0x408, "ko-KR": 0x412,
}  # fmt: skip
_CODES = ("mmm", "mmmm", "ddd", "h:mm AM/PM")
TAGS: tuple[str, ...] = (
    *_CODES, "dddd",
    *(f"[$-{n:X}]{code}" for n in LANGUAGE_IDS.values() for code in _CODES),
    *(f"[$-{tag}]{code}" for tag in LANGUAGE_IDS for code in ("mmm", "h:mm AM/PM")),
    *(f"[$-{n & 0x3FF:X}]mmm" for n in LANGUAGE_IDS.values()),
    *(f"[$-{tag.partition('-')[0]}]mmm" for tag in LANGUAGE_IDS),
)  # fmt: skip
_MARKERS = (
    "AM/PM", "am/pm", "Am/Pm", "A/P", "a/p", "a. m./p. m.", "a.\u00a0m./p.\u00a0m.",
    "a.\u202fm./p.\u202fm.", "a.m./p.m.", "A. M./P. M.", "A.M./P.M.", "p. m./a. m.", "p.m./a.m.",
    "a. m.", "a.m.", "a./p.", "vorm./nachm.", "VORM./NACHM.", "vorm/nachm", "nachm./vorm.", "vorm.",
    "v/n", "dop./odp.", "de./du.", "\u03c0\u03bc/\u03bc\u03bc", "\uc624\uc804/\uc624\ud6c4",
)  # fmt: skip
MARKERS = (*_MARKERS, *(f"h:mm {m}" for m in _MARKERS), "[$-409]h:mm AM/PM", "[$-409]h:mm A/P")
CONDITIONS: tuple[str, ...] = tuple(
    f'[{bound}]"in";"out"'
    for bound in (
        ">1234,4", ">1,234", ">1.234", ">1234.4", ">1,2,3", ">1.2.3", ">,5", ">.5", ">1,", ">1.",
        ">1.234,4", ">1,234.4", ">1,2.5", ">1234 4", ">1\u00a0234", ">1\u202f234", ">1'234",
        ">1234'4", ">1_234", ">1234_4", ">1234x", ">1234%", "> 1234,4", ">-1,5", "<0,5", "=1,5",
        "<>1,5",
    )
)  # fmt: skip
TIMES = (
    ("february", 46054.375), ("march", 46086.5628125), ("september", 46274.75),
    ("december", 46370.25),
)  # fmt: skip
NUMBERS = tuple((repr(x), x) for x in (0, 1, 5, 123, 1234.2, 1234.45, 1235, 12344.2, 12345))
_HALF_DAYS = ("vorm.", "nachm.")
_SYMBOLS = "AppleICUDateTimeSymbols"  # 1 and 2 months, 3 and 4 days, 5 the half days
CUSTOMIZED: dict[str, tuple[dict[str, str] | None, dict[str, Any]]] = {
    "half_days": (
        dict(zip(("s1159", "s2359"), _HALF_DAYS, strict=True)),
        {_SYMBOLS: {"5": list(_HALF_DAYS)}},
    ),
    "thousands": ({"sThousand": "_"}, {"AppleICUNumberSymbols": {"1": "_", "17": "_"}}),
    "names": (
        None,  # Windows has no setting for names
        {_SYMBOLS: {
            "1": [f"Month{k}" for k in range(1, 13)], "2": [f"Mo{k}." for k in range(1, 13)],
            "3": [f"Day{k}" for k in range(1, 8)], "4": [f"D{k}." for k in range(1, 8)],
        }},
    ),
}  # fmt: skip
RUNS = (
    *LANGUAGE_IDS, "en-US.half_days", "es-MX.half_days", "fr-FR.half_days", "en-US.thousands",
    "en-US.names", "fr-FR.names",
)  # fmt: skip


def books(folder: Path) -> list[countries.Book]:
    """The workbooks, what each of their rows holds and how many value columns they have."""
    from capture.regional import _write

    folder.mkdir(parents=True, exist_ok=True)
    parts = (
        ("tags", TAGS, None, TIMES),
        ("markers", MARKERS, "text", TIMES),
        ("conditions", CONDITIONS, "text", NUMBERS),
    )
    return [
        (
            _write([(code, how) for code in codes], folder / f"viewer_{name}.xlsx", values),
            [f"{name} {code!r}" for code in codes],
            len(values),
        )
        for name, codes, how, values in parts
    ]


def _split(name: str) -> tuple[str, str]:
    region, _, custom = name.partition(".")
    return region, custom


def mac_spec(name: str) -> str:
    """A run as ``capture/countries.py`` takes a locale."""
    region, custom = _split(name)
    given: dict[str, Any] = {"AppleLanguages": [region]}
    if custom:
        given |= CUSTOMIZED[custom][1]
    more = (f"{k}={json.dumps(v, ensure_ascii=False)}" for k, v in given.items())
    return "+".join([region.replace("-", "_"), *more])


def windows_settings(name: str) -> dict[str, str]:
    """A run's registry values: what Windows itself holds for the region, and the customized one.

    With a plain blank for each no-break space, which these runs did not hold
    (``capture/system_blanks.py``'s do).
    """
    from capture.country_fit import windows_locales

    region, custom = _split(name)
    own = windows_locales()[region]
    kept = (
        "iCountry", "sList", "sDecimal", "sThousand", "sCurrency", "iCurrency", "iNegCurr",
        "sShortDate", "sLongDate", "sTimeFormat", "s1159", "s2359", "iFirstDayOfWeek",
    )  # fmt: skip
    return {k: re.sub("[\xa0\u202f]", " ", own[k]) for k in kept} | {"LocaleName": region} | (
        (CUSTOMIZED[custom][0] or {}) if custom else {}
    )  # fmt: skip


def on_windows(name: str) -> bool:
    """Whether Windows has a setting for the run."""
    custom = _split(name)[1]
    return not custom or CUSTOMIZED[custom][0] is not None


def gather(platform: str, source: Path) -> Path:
    """Write the platform's layout file: a line for the system, one for Excel, one a row."""
    from capture.job import _results

    runs: list[tuple[str, dict[str, Any], list[tuple[str, list[str]]]]] = []
    if platform == "mac":
        doc = json.loads(source.read_text(encoding="utf-8"))
        head = [f"# excel_build: {doc['excel_build']}", doc["edition"]]
        for name in RUNS:
            found = doc["locales"][mac_spec(name)]
            found["system"].pop("from_system", None)
            runs.append((name, found["system"], [(a, b) for a, *b in found["rows"]]))
    else:
        head = []
        for name in filter(on_windows, RUNS):
            job = (source / name / "job.json").read_bytes()
            result = json.loads((source / name / "result.json").read_text(encoding="utf-8"))
            header, sha = result["header"], hashlib.sha256(job).hexdigest()
            if result["status"] != "ok" or header["manifest_sha256"] != sha:
                sys.exit(f"{name}: not this job's result, or not ok")
            head = head or [f"# excel_build: {header['environment']['excel']['build']}"]
            head.append(f"# run: {name} {header['job_id']} {sha}")
            rows = []
            for wb, (part, codes) in zip(
                result["workbooks"],
                (("tags", TAGS), ("markers", MARKERS), ("conditions", CONDITIONS)),
                strict=True,
            ):
                got = _results(wb)
                local, texts = got["formats"]["number_format_local"], got["texts"]["text"]
                rows += [
                    (f"{part} {code!r}", [str(local[k][0]), *map(str, texts[k])])
                    for k, code in enumerate(codes)
                ]
            runs.append((name, result["region"]["values"], rows))
    lines = [
        "# suite: viewer_rules (capture/viewer_rules.py)",
        f"# platform: {platform}",
        *head,
        "# method: a fresh Excel in each run; system: what the system holds; then each row's "
        "number format local and texts at column width 40",
        "run\trow\tcells",
    ]
    for name, system, rows in runs:
        lines.append(f"{name}\tsystem\t{json.dumps(system, ensure_ascii=False)}")
        lines += [f"{name}\t{row}\t{json.dumps(v, ensure_ascii=False)}" for row, v in rows]
    path = (CAPTURES if platform == "mac" else CAPTURES / "windows") / NAME
    path.write_bytes(gzip.compress(("\n".join(lines) + "\n").encode("utf-8"), mtime=0))
    return path


def main(argv: list[str]) -> None:
    """Command-line entry point."""
    match argv:
        case ["run", out, *names] if set(names) <= set(RUNS):
            countries.run(Path(out), [mac_spec(n) for n in names or RUNS], books)
        case ["job", name, job_id, folder] if name in RUNS and on_windows(name):
            print(countries.job(windows_settings(name), job_id, Path(folder), books, GROUP))
        case ["gather", ("mac" | "windows") as platform, source]:
            print(gather(platform, Path(source)))
        case _:
            sys.exit(__doc__)


if __name__ == "__main__":
    main(checked(sys.argv[1:], __doc__, ("run", "job", "gather")))
