"""The Windows captures were made by the jobs committed beside them, from inputs written here.

Each ``tests/captures/windows/<group>.job.json`` is the manifest a job ran; every suite file of
the group names it and holds the job's result header (``job_header``). Writing the group's job
again from its ``job_id`` must give the same manifest, byte for byte, and inputs with the SHA-256
the result recorded.

Writing a group's workbooks takes seconds, so the result (the manifest and each input's SHA-256)
is kept in pytest's cache under a key of everything that can change the bytes: the group, its
job_id and note, every file of ``capture/``, ``src/xlformat/`` and ``tests/captures/``, and the
versions of openpyxl, Python and zlib. A cold cache, as in CI, writes every group.
"""

from __future__ import annotations

import gzip
import hashlib
import json
import os
import sys
import zlib
from functools import cache
from pathlib import Path

import pytest

pytest.importorskip("openpyxl")

import openpyxl
from capture.job import GROUPS, write
from capture.schema import read_header

from capture import autofit_windows, faces_windows, substitutes

ROOT = Path(__file__).parent.parent
WINDOWS = Path(__file__).parent / "captures" / "windows"
# the groups whose job writes one layout file instead of suite files
LAYOUTS = {
    "rows": "row_height.layout.tsv.gz",
    "rows_wide": "row_height_wide.layout.tsv.gz",
    "rows_ppem": "row_height_ppem.layout.tsv.gz",
    "rows_more": "row_height_more.layout.tsv.gz",
    "rows_names": "row_height_names.layout.tsv.gz",
    "builtin": "builtin_formats.layout.tsv",
    "col_widths": "col_widths.layout.tsv",
    "turned_rows": "turned_rows.layout.tsv",
    "row_fit": "row_fit.layout.tsv",
    "row_fit_faces": "row_fit_faces.layout.tsv",
    "row_fit_accounting": "row_fit_accounting.layout.tsv",
    "wrap_fit": "wrap_fit.layout.tsv",
    "angled_formats": "angled_formats.layout.tsv",
    "alignment_pdf": "alignment_pdf.layout.tsv",
    "chart_general": "chart_general.layout.tsv",
    "chart_factors": "chart_factors.layout.tsv",
    "chart_level": "chart_level.layout.tsv",
    "refused_formats": "refused_formats.layout.tsv",
    "refused_codes": "refused_codes.layout.tsv",
    "palette": "palette.layout.tsv",
    "underline_height": "underline_height.layout.tsv",
    "wrap_lines": "wrap_lines.layout.tsv",
    "wrap_held": "wrap_held.layout.tsv",
    "wrap_capped": "wrap_capped.layout.tsv",
    "wrap_breaks": "wrap_breaks.layout.tsv",
    "wrap_buttons": "wrap_buttons.layout.tsv",
    "wrap_numbers": "wrap_numbers.layout.tsv",
    "wrap_bare_buttons": "wrap_bare_buttons.layout.tsv",
    "wrap_small": "wrap_small.layout.tsv",
    "wrap_large": "wrap_large.layout.tsv",
    "note_box": "note_box.layout.tsv",
    "shape_fit": "shape_fit.layout.tsv",
    "shape_lines": "shape_lines.layout.tsv",
    "shape_fitted": "shape_fitted.layout.tsv",
    "shape_lines_rest": "shape_lines_rest.layout.tsv",
    "shape_lines_ppem": "shape_lines_ppem.layout.tsv",
    "shape_lines_sizes": "shape_lines_sizes.layout.tsv",
    "shape_lines_multi": "shape_lines_multi.layout.tsv",
    "shape_lines_offsets": "shape_lines_offsets.layout.tsv",
    "shape_fitted_more": "shape_fit_italic.layout.tsv",
    "shape_fitted_chart": "shape_kern_chart.layout.tsv.gz",
    "shape_lines_italic": "shape_lines_italic.layout.tsv",
    "shape_lines_frame": "shape_lines_frame.layout.tsv",
    "note_box_more": "note_box_more.layout.tsv",
    "picture_anchor": "picture_anchor.layout.tsv",
    "picture_offsets": "picture_offsets.layout.tsv",
    "picture_hidden": "picture_hidden.layout.tsv",
    "picture_dialog": "picture_dialog.layout.tsv",
    "border_rows": "border_rows.layout.tsv",
    "border_fonts": "border_fonts.layout.tsv",
    "row_styles": "row_styles.layout.tsv",
    "column_descents": "column_descents.layout.tsv",
    "table_buttons": "table_buttons.layout.tsv",
    "drill_widths": "drill_widths.layout.tsv",
    "drill_headers": "drill_headers.layout.tsv",
    "drill_pass": "drill_pass.layout.tsv",
    "drill_trigger": "drill_trigger.layout.tsv.gz",
    "drill_groups": "drill_groups.layout.tsv.gz",
    "drill_edge": "drill_edge.layout.tsv.gz",
    "drill_sizes": "drill_sizes.layout.tsv.gz",
    "drill_values": "drill_values.layout.tsv.gz",
    "drill_values_more": "drill_values_more.layout.tsv.gz",
    "drill_lines": "drill_lines.layout.tsv.gz",
    "drill_breaks": "drill_breaks.layout.tsv.gz",
    "drill_german": "drill_german.layout.tsv.gz",
    "typed_width": "typed_width.layout.tsv",
    "typed_decimals": "typed_decimals.layout.tsv",
    "typed_repeats": "typed_repeats.layout.tsv",
    "typed_formats": "typed_formats.layout.tsv",
    "typed_german": "typed_german.layout.tsv",
    "general_fit": "general_fit.layout.tsv",
    "pivot_labels": "pivot_labels.layout.tsv",
    "pivot_labels_more": "pivot_labels_more.layout.tsv",
    "pivot_label_sizes": "pivot_label_sizes.layout.tsv",
    "pivot_label_buttons": "pivot_label_buttons.layout.tsv",
    "pivot_label_large": "pivot_label_large.layout.tsv",
    "drop_down": "drop_down.layout.tsv",
    "autofit_normal": "autofit_normal.layout.tsv",
}
JOBS = sorted(WINDOWS.glob("*.job.json")) if WINDOWS.exists() else []


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _header(group: str) -> dict[str, object]:
    """The job header of the group's first suite file, checked equal in every other one."""
    if group.startswith("screen_"):  # the first of its layout files
        names = (f"{group}.layout.tsv", f"{group}_rules.layout.tsv", f"{group}_vertical.layout.tsv")
        group_layouts = [WINDOWS / name for name in names if (WINDOWS / name).exists()]
        assert group_layouts, group
        path = group_layouts[0]
        with path.open(encoding="utf-8") as f:
            line = next(x for x in f if x.startswith("# job_header: "))
        screen_header: dict[str, object] = json.loads(line.removeprefix("# job_header: "))
        for other in group_layouts[1:]:
            assert (
                f"# job_header: {json.dumps(screen_header, sort_keys=True, ensure_ascii=False)}\n"
                in (other.read_text(encoding="utf-8"))
            )
        return screen_header
    measured = (
        dict.fromkeys(faces_windows.JOB_GROUPS, faces_windows.FACES_DIR)
        | dict.fromkeys(autofit_windows.JOB_GROUPS, autofit_windows.AUTOFIT_DIR)
        | dict.fromkeys(substitutes.JOB_GROUPS, substitutes.WINDOWS_DIR)
    )
    if group in measured:  # each measure file's second line, the same in all
        faces_headers = set()
        for name in GROUPS[group]:
            with gzip.open(measured[group] / f"{name}.measure.tsv.gz", "rt") as f:
                f.readline()
                faces_headers.add(f.readline().removeprefix("# job_header: "))
        assert len(faces_headers) == 1
        faces_header: dict[str, object] = json.loads(faces_headers.pop())
        return faces_header
    if group in LAYOUTS:  # a layout file holds the header of its group
        path = WINDOWS / LAYOUTS[group]
        opener = gzip.open if path.suffix == ".gz" else open
        with opener(path, "rt", encoding="utf-8") as f:
            line = next(x for x in f if x.startswith("# job_header: "))
        layout_header: dict[str, object] = json.loads(line.removeprefix("# job_header: "))
        return layout_header
    headers = []
    for name in GROUPS[group]:
        path = next(p for p in (WINDOWS / f"{name}.tsv", WINDOWS / f"{name}.tsv.gz") if p.exists())
        meta = read_header(path)
        assert meta["job"] == f"{group}.job.json"
        headers.append(meta["job_header"])
    assert len(set(headers)) == 1
    result: dict[str, object] = json.loads(headers[0])
    return result


@cache
def _sources() -> str:
    """A digest of every file the written job can depend on, and of the tools' versions.

    The suites' cases are built by ``capture/`` (some from the captures' own rows), the workbooks
    with openpyxl; ``capture/build/`` holds local output only and is left out.
    """
    digest = hashlib.sha256()
    folders = (ROOT / "capture", ROOT / "src" / "xlformat", ROOT / "tests" / "captures")
    for folder in folders:
        found = []
        for top, dirs, files in os.walk(folder):
            here = Path(top)
            # pruned, not walked: capture/build/ holds a great many local files
            dirs[:] = [
                d for d in dirs if d != "__pycache__" and here / d != ROOT / "capture" / "build"
            ]
            found += [here / name for name in files]
        for path in sorted(found):
            parts = path.relative_to(ROOT).parts
            digest.update("/".join(parts).encode() + b"\0" + path.read_bytes())
    for version in (openpyxl.__version__, sys.version, zlib.ZLIB_RUNTIME_VERSION):
        digest.update(version.encode() + b"\0")
    return digest.hexdigest()


def _written(
    group: str, job_id: str, note: str, tmp_path: Path, request: pytest.FixtureRequest
) -> tuple[str, dict[str, str]]:
    """The written job's manifest and its inputs' SHA-256, from pytest's cache when it has them."""
    store = getattr(request.config, "cache", None)  # absent under -p no:cacheprovider
    key = (
        "xlformat/jobs/"
        + hashlib.sha256(json.dumps([group, job_id, note, _sources()]).encode()).hexdigest()
    )
    if store is not None:
        kept = store.get(key, None)
        if kept is not None:
            return kept["manifest"], kept["inputs"]
    folder = write(group, job_id, tmp_path, note)
    manifest = (folder / "job.json").read_text(encoding="utf-8")
    inputs = {p.name: _sha256(p) for p in sorted((folder / "files").iterdir())}
    if store is not None:
        store.set(key, {"manifest": manifest, "inputs": inputs})
    return manifest, inputs


@pytest.mark.parametrize("job", JOBS, ids=[p.name.removesuffix(".job.json") for p in JOBS])
def test_job_regenerates(job: Path, tmp_path: Path, request: pytest.FixtureRequest) -> None:
    group = job.name.removesuffix(".job.json")
    header = _header(group)
    committed = json.loads(job.read_text(encoding="utf-8"))
    assert header["job_id"] == committed["job_id"]
    assert header["manifest_sha256"] == _sha256(job)
    prefix = committed["purpose"].split("; ", 1)
    note = prefix[1] if len(prefix) == 2 else ""
    manifest, written = _written(group, str(committed["job_id"]), note, tmp_path, request)
    assert manifest.encode("utf-8") == job.read_bytes()
    inputs = header["inputs"]
    assert isinstance(inputs, dict)
    assert sorted(inputs) == sorted(written)
    for name, entry in inputs.items():
        assert entry["sha256"] == written[name], name


# these hold a job a setting or a country, each named in the header (tests/test_regional.py and
# tests/test_system.py)
MANY_JOBS = ("regional_settings", "countries", "viewer_rules", "system_blanks")
LAYOUT_FILES = [
    p for p in sorted(WINDOWS.glob("*.layout.tsv*")) if not p.name.startswith(MANY_JOBS)
]


@pytest.mark.parametrize("path", LAYOUT_FILES, ids=lambda p: p.name.split(".")[0])
def test_a_layout_file_names_the_manifest_of_its_job(path: Path) -> None:
    opener = gzip.open if path.suffix == ".gz" else open
    with opener(path, "rt", encoding="utf-8") as f:
        lines = dict(
            line.rstrip("\n").removeprefix("# ").split(": ", 1)
            for line in f
            if line.startswith(("# job: ", "# job_id: "))
        )
    assert set(lines) == {"job", "job_id"}, path.name
    manifest = WINDOWS / lines["job"]
    assert manifest.exists(), lines["job"]
    assert json.loads(manifest.read_text(encoding="utf-8"))["job_id"] == lines["job_id"]
