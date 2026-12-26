"""How the viewer's own tag, half days and a condition's bound are read (CAPTURING.md item 174).

``viewer_rules.layout.tsv.gz``, on both platforms: eleven regions, and regions with their half days
or thousands separator customized, each with what the system held. The settings are read from that.
"""

from __future__ import annotations

import gzip
import hashlib
import json
import re
from ast import literal_eval
from functools import cache
from pathlib import Path
from typing import Any

import pytest

pytest.importorskip("openpyxl")

from capture import countries, country_fit, faces, viewer_rules
from xlformat import RegionalSettings, autofit_width, format_value, text_function

CAPTURES = Path(__file__).parent / "captures"
FONT = ("Calibri", 11)
Rows = dict[str, list[str]]


@cache
def _runs(platform: str) -> dict[str, tuple[dict[str, Any], Rows]]:
    """Each run's system values and rows: the local format, then a text a value."""
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    text = gzip.decompress((folder / viewer_rules.NAME).read_bytes()).decode("utf-8")
    out: dict[str, tuple[dict[str, Any], Rows]] = {}
    for line in [x for x in text.split("\n") if x and not x.startswith("#")][1:]:
        name, row, cells = line.split("\t", 2)
        if row == "system":
            out[name] = (json.loads(cells), {})
        else:
            out[name][1][row] = json.loads(cells)
    return out


CASES = [("mac", n) for n in viewer_rules.RUNS] + [
    ("windows", n) for n in filter(viewer_rules.on_windows, viewer_rules.RUNS)
]


def misses(platform: str, name: str) -> dict[str, list[tuple[object, str, str]]]:
    """The rows the package shows otherwise: value, Excel's text and the package's."""
    system, rows = _runs(platform)[name]
    settings = RegionalSettings(**country_fit.fields(platform, name.partition(".")[0], system))
    out: dict[str, list[tuple[object, str, str]]] = {}
    for row, (_, *texts) in rows.items():
        part, _, quoted = row.partition(" ")
        code = literal_eval(quoted)
        values = viewer_rules.NUMBERS if part == "conditions" else viewer_rules.TIMES
        for (_, value), want in zip(values, texts, strict=True):
            if part == "tags":
                got = format_value(
                    value, code, column_width=40, font=FONT, normal_font=FONT, platform=platform,
                    regional_settings=settings,
                )  # fmt: skip
            else:
                found = text_function(value, code, platform=platform, regional_settings=settings)
                got = str(found)
                want = "#VALUE!" if re.fullmatch(r"#[^ ]+!", want) else want  # localized
            if got != want:
                out.setdefault(row, []).append((value, want, got))
    return out


# known deviation: Letters that are no code in TEXT, in a few regions
LEFT = {
    ("mac", "de-DE"): 3, ("mac", "cs-CZ"): 1, ("mac", "hu-HU"): 35, ("mac", "el-GR"): 22,
    ("mac", "ko-KR"): 4, ("windows", "de-DE"): 3, ("windows", "cs-CZ"): 1,
    ("windows", "hu-HU"): 35, ("windows", "el-GR"): 22,
}  # fmt: skip


@pytest.mark.excel
@pytest.mark.parametrize(("platform", "name"), CASES)
def test_own_tags_markers_and_bounds(platform: str, name: str) -> None:
    left = misses(platform, name)
    assert {row for row in left if not row.startswith("markers ")} == set()
    assert len(left) == LEFT.get((platform, name), 0), left


@pytest.mark.excel
def test_the_windows_runs_are_these_jobs(tmp_path: Path) -> None:
    text = gzip.decompress((CAPTURES / "windows" / viewer_rules.NAME).read_bytes()).decode("utf-8")
    runs = re.findall(r"^# run: (\S+) (\S+) ([0-9a-f]{64})$", text, re.M)
    assert [name for name, _, _ in runs] == list(filter(viewer_rules.on_windows, viewer_rules.RUNS))
    for name, job_id, sha in runs[::5]:
        settings = viewer_rules.windows_settings(name)
        made = countries.job(settings, job_id, tmp_path, viewer_rules.books, viewer_rules.GROUP)
        assert hashlib.sha256((made / "job.json").read_bytes()).hexdigest() == sha, name


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_the_narrow_no_break_space(platform: str) -> None:
    """``narrow_space`` (item 175): one between two letters, as Excel fits a column to it."""
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    normal, points = faces.read_measure(folder / "narrow_space.measure.tsv")
    assert normal.startswith("Calibri 11")
    off = {}
    for label in dict.fromkeys(label for label, _ in points):
        family, _, size = label.rpartition(" ")
        got = [
            autofit_width(text, (family, float(size)), normal_font=FONT, platform=platform)
            for text in ("xx", "x\u202fx")
        ]
        excel = [points[label, text] for text in ("xx", "x\u202fx")]
        if got != excel:
            off[label] = excel[1] - got[1]
    assert off == ({"Aptos Narrow 12": 1.0} if platform == "mac" else {"Verdana 10": -0.75})


def test_a_callers_own_half_days_are_the_marker() -> None:
    settings = RegionalSettings("de-DE", am_pm=("vorm.", "nachm."))
    for code in ("h:mm AM/PM", "h:mm vorm./nachm.", "h:mm VORM./NACHM."):
        assert text_function(0.75, code, regional_settings=settings) == "6:00 nachm."
    assert text_function(0.75, "h:mm A/P", regional_settings=settings) == "18:00 A/P"
    assert str(text_function(0.75, "A/P", regional_settings=settings)) == "#VALUE!"


def test_a_callers_own_names_are_not_the_tags() -> None:
    months = tuple(f"M{k}" for k in range(1, 13))
    settings = RegionalSettings(short_month_names=months)
    assert format_value(46086, "mmm", regional_settings=settings) == "M3"
    assert format_value(46086, "[$-409]mmm", regional_settings=settings) == "Mar"
