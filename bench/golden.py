"""Render every captured row in every mode and write the outputs, for byte-for-byte comparison.

Usage::

    uv run python -m bench.golden [OUT] [--shard I/N] [--baseline FILE]
    uv run python -m bench.golden OUT --combine PART [PART ...] [--baseline FILE]

For each row of every suite under ``tests/captures``: ``format_cell`` width-less, at the
character width when the row has a whole width, and in Excel mode with the row's column width,
cell font and Normal font, as ``tests/test_captures.py`` renders it; ``text_function`` for a
``text:`` row. Every field of each ``FormattedCell`` (or the exception) goes on one line, and an
error value is written as its pair (``error:#N/A:7``), not its ``repr``, so a change in how an
error prints moves no line. Each suite's lines follow a line ``@ <suite>``.

``--shard I/N`` renders the I-th of N parts (1-based), the suites balanced by file size;
``--combine`` joins the parts into the suites' order, the same file one unsharded run writes.
OUT (default ``capture/build/golden.txt``) is gzip-compressed when it ends in ``.gz``. Prints
the SHA-256 of the uncompressed output; two runs that print the same digest rendered every row
identically. ``--baseline`` compares the output with a saved one suite by suite (a suite
added since then shifts nothing) and prints each differing suite's count of differing lines and
the first of them; the exit status is 3 when any differ.
"""

from __future__ import annotations

import argparse
import gzip
import hashlib
import itertools
import re
import sys
from collections.abc import Iterator
from pathlib import Path
from typing import IO, cast

from capture.schema import read_rows

from xlformat import (
    ExcelError,
    Font,
    RegionalSettings,
    column_metrics_from_points,
    file_column_metrics,
    format_cell,
    text_function,
)

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tests"))

from test_captures import SUITE_FILES, _cell_font, _excel_value  # noqa: E402

FORMAT = "# golden 2: one block per suite; errors as error:<text>:<error_type>\n"
SHOWN_DIFFERENCES = 10


def _value(value: object) -> str:
    """A value as text: an error by its pair, anything else by its ``repr``."""
    if isinstance(value, ExcelError):
        return f"error:{value.text}:{value.error_type}"
    return repr(value)


def _cell(value: object, fmt: str, **kwargs: object) -> str:
    try:
        c = format_cell(value, fmt, **kwargs)  # type: ignore[arg-type]
    except Exception as exc:
        return f"<{type(exc).__name__}: {exc}>"
    fields = (c.text, c.full_text, c.color, c.align, c.fill, c.overflow)
    return "(" + ", ".join(_value(f) for f in fields) + ")"


def _suite_name(path: Path) -> str:
    return f"windows/{path.name}" if path.parent.name == "windows" else path.name


def suite_lines(path: Path) -> list[str]:
    """One line per row and mode of one suite."""
    out: list[str] = []
    header, rows = read_rows(path)
    m = re.match(r"(.+?) (\d+(?:\.\d+)?)\b", header.get("workbook_font", ""))
    normal = Font(m[1], float(m[2])) if m else Font("Calibri", 11.0)
    file_widths = header.get("width_source") == "file"
    platform = header.get("platform", "mac")  # Excel for Windows' captures name it
    sheet_format = dict(kv.split("=") for kv in header.get("sheet_format", "").split())
    # a suite captured in a region is rendered in it, by its own platform
    region: dict[str, object] = (
        {"regional_settings": RegionalSettings(header["region"])} if "region" in header else {}
    )
    where = "windows/" if platform == "windows" else ""
    for row in rows:
        value = _excel_value(row, header)
        fmt = row.format_string
        d = row.date1904 == "1"
        key = f"{where}{path.name}|{row.tag}|{row.value_repr}|{row.format}|{row.width}"
        if row.tag.startswith("merged:"):
            width = column_metrics_from_points(
                row.width_value or 0, normal, platform=platform
            ).width
            cell = _cell(value, fmt, column_width=width, normal_font=normal, platform=platform)
            out.append(f"{key}|excel|{cell}")
            continue
        if row.tag.startswith("text:"):
            text = text_function(value, fmt, date1904=d, platform=platform, **region)  # type: ignore[arg-type]
            out.append(f"{key}|text|{_value(text)}")
            continue
        out.append(f"{key}|none|{_cell(value, fmt, date1904=d, **region)}")
        width = row.width_value
        if file_widths:
            width = file_column_metrics(
                width,
                base_col_width=float(sheet_format.get("baseColWidth", 8)),
                default_col_width=(
                    float(sheet_format["defaultColWidth"])
                    if "defaultColWidth" in sheet_format
                    else None
                ),
                normal_font=normal,
                platform=platform,
            ).width
        if width is not None:
            font = _cell_font(row.tag) or normal
            out.append(
                f"{key}|excel|"
                + _cell(
                    value,
                    fmt,
                    column_width=width,
                    font=font,
                    normal_font=normal,
                    date1904=d,
                    platform=platform,
                    **region,
                )
            )
            if width == int(width) and width >= 1:
                out.append(
                    f"{key}|chars|{_cell(value, fmt, width=int(width), date1904=d, **region)}"
                )
    return out


def shard(paths: list[Path], index: int, count: int) -> list[Path]:
    """The suites of part ``index`` (1-based) of ``count``, balanced by file size."""
    loads = [0] * count
    parts: list[list[Path]] = [[] for _ in range(count)]
    for path in sorted(paths, key=lambda p: (-p.stat().st_size, str(p))):
        lightest = loads.index(min(loads))
        parts[lightest].append(path)
        loads[lightest] += path.stat().st_size
    chosen = set(parts[index - 1])
    return [p for p in paths if p in chosen]


def _open(path: Path, mode: str) -> IO[str]:
    if path.suffix == ".gz":
        return cast(IO[str], gzip.open(path, mode + "t", encoding="utf-8", compresslevel=6))
    return path.open(mode, encoding="utf-8")


class _Writer:
    """Writes text to a file while hashing it and counting renderings."""

    def __init__(self, path: Path) -> None:
        path.parent.mkdir(parents=True, exist_ok=True)
        self.file = _open(path, "w")
        self.sha = hashlib.sha256()
        self.renderings = 0

    def write(self, text: str) -> None:
        self.file.write(text)
        self.sha.update(text.encode())

    def block(self, name: str, lines: list[str]) -> None:
        self.write(f"@ {name}\n")
        if lines:
            self.write("\n".join(lines) + "\n")
        self.renderings += len(lines)

    def close(self) -> str:
        self.file.close()
        return self.sha.hexdigest()


def _blocks(path: Path) -> Iterator[tuple[str, list[str]]]:
    """The ``(suite, lines)`` blocks of a written file."""
    name: str | None = None
    lines: list[str] = []
    with _open(path, "r") as f:
        for line in f:
            if line.startswith("# golden"):
                continue
            if line.startswith("@ "):
                if name is not None:
                    yield name, lines
                name, lines = line[2:].rstrip("\n"), []
            else:
                lines.append(line.rstrip("\n"))
    if name is not None:
        yield name, lines


def _digests(path: Path) -> dict[str, tuple[int, str]]:
    """Each suite's line count and the SHA-256 of its lines, read without holding the file."""
    return {
        name: (len(lines), hashlib.sha256("\n".join(lines).encode()).hexdigest())
        for name, lines in _blocks(path)
    }


def _suite_lines(path: Path, names: set[str]) -> dict[str, list[str]]:
    """The lines of the named suites only."""
    return {name: lines for name, lines in _blocks(path) if name in names}


def compare(out: Path, baseline: Path) -> int:
    """Print how ``out`` differs from ``baseline``, suite by suite; the number of lines that differ.

    Suites are matched by name, so a suite added since the baseline shifts nothing: it is listed
    as new and counts no difference. A suite the baseline holds and ``out`` lacks counts all its
    lines. Each differing suite gets its count of differing lines and its first lines that differ.
    """
    old, new = _digests(baseline), _digests(out)
    added = [name for name in new if name not in old]
    gone = [name for name in old if name not in new]
    changed = {name for name in old if name in new and old[name] != new[name]}
    before, after = _suite_lines(baseline, changed), _suite_lines(out, changed)
    counts: dict[str, int] = {name: old[name][0] for name in gone}
    shown = 0
    for name in [n for n in old if n in changed]:
        pairs = itertools.zip_longest(before[name], after[name])
        for number, (a, b) in enumerate(pairs, start=1):
            if a == b:
                continue
            counts[name] = counts.get(name, 0) + 1
            if shown < SHOWN_DIFFERENCES:
                shown += 1
                print(f"{name}, line {number}:\n  baseline {a!r}\n  now      {b!r}")
    if added:
        print(f"{len(added)} suites new since the baseline: {', '.join(added)}")
    if gone:
        print(f"{len(gone)} suites the baseline holds are missing: {', '.join(gone)}")
    for name, count in sorted(counts.items(), key=lambda item: (-item[1], item[0])):
        print(f"  {count:>9,}  {name}")
    differ = sum(counts.values())
    if differ:
        print(f"{differ:,} lines in {len(counts)} suites differ from {baseline}")
    else:
        print(f"every suite in both is identical to {baseline} ({len(old)} suites)")
    return differ


def main() -> int:
    """Render (or combine), write, print the digest, compare with a baseline."""
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0])
    parser.add_argument("out", nargs="?", type=Path, default=ROOT / "capture/build/golden.txt")
    parser.add_argument("--shard", help="I/N: render the I-th of N parts")
    parser.add_argument("--combine", nargs="+", type=Path, help="join these parts into OUT")
    parser.add_argument("--baseline", type=Path, help="a saved output to compare with")
    args = parser.parse_args()
    writer = _Writer(args.out)
    writer.write(FORMAT)
    if args.combine:
        blocks: dict[str, list[str]] = {}
        for part in args.combine:
            blocks.update(_blocks(part))
        names = [_suite_name(p) for p in SUITE_FILES]
        if set(blocks) != set(names):
            parser.error(f"the parts hold {len(blocks)} of {len(names)} suites")
        for name in names:
            writer.block(name, blocks.pop(name))
    else:
        paths = list(SUITE_FILES)
        if args.shard:
            index, count = (int(n) for n in args.shard.split("/"))
            paths = shard(paths, index, count)
        for path in paths:
            writer.block(_suite_name(path), suite_lines(path))
    digest = writer.close()
    print(f"{writer.renderings:,} renderings, sha256 {digest}  ({args.out})")
    if args.baseline is not None and compare(args.out, args.baseline):
        return 3
    return 0


if __name__ == "__main__":
    sys.exit(main())
