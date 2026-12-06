"""Where Excel anchors a picture it inserts at a cell: both platforms.

    uv run python -m capture.picture_anchor run      # drives Excel for Mac: every font and kind
    uv run python -m capture.picture_anchor probe    # drives Excel for Mac: Calibri 11, ``plain``
    uv run python -m capture.job write picture_anchor JOB_ID OUT_DIR    # the Windows job
    uv run python -m capture.job read picture_anchor JOB_DIR RESULT_DIR

One workbook per Normal font of :data:`NORMALS` and kind of :data:`KINDS`, a sheet ``pictures``:
Excel sets the kind's column widths (dialog units) and row heights (points), hides its columns and
rows, inserts a picture (:data:`IMAGE`, a 40 by 20 pixel PNG made here) at each of its placements
and saves an xlsx copy. On the Mac AppleScript's ``make new picture`` puts it at the cell's ``left
position`` and ``top`` plus the placement's offset, then sets its size with the aspect ratio
unlocked (``capture/picture_anchor.applescript``); on Windows the job's ``add_picture`` puts it at
the cell's corner at the placement's size (``Shapes.AddPicture2``), so placements with an offset are
Mac only, and the cell's own position is not read (``-``). The copy's drawing gives each picture's
``twoCellAnchor`` (``from`` and ``to``: column, offset, row, offset; 0-based, offsets in EMUs) and
its ``a:off`` and ``a:ext`` (EMUs); Excel's object model gives the cell's left and top and the
picture's left, top, width and height (points) as it kept them; the sheet gives the stored ``<col>``
and ``<row>`` sizes and ``<sheetFormatPr>``. Writes ``tests/captures/picture_anchor.layout.tsv``
(Mac) and its ``windows/`` twin.
"""

from __future__ import annotations

import json
import re
import struct
import sys
import zipfile
import zlib
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from capture.cases import CellFont
from capture.cli import checked
from capture.note_box import NORMALS, base_workbook

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = Path(__file__).with_name("picture_anchor.applescript")
MAC_OUT = ROOT / "tests" / "captures" / "picture_anchor.layout.tsv"
WINDOWS_OUT = ROOT / "tests" / "captures" / "windows" / "picture_anchor.layout.tsv"
SHEET = "pictures"
IMAGE = "picture_anchor.png"
COLUMNS = (
    "normal_font\tkind\tplacement\tanchor\toff_ext\tcell_left_top\tpicture_left_top_width_height"
)


@dataclass(frozen=True, slots=True)
class Placement:
    """A picture at a cell: its size and its offset from the cell's corner, in points."""

    cell: str
    width: float
    height: float
    dx: float = 0.0
    dy: float = 0.0

    @property
    def label(self) -> str:
        """``B2 37.3x13.7+5+3``: the cell, the size, then the offset if any."""
        shift = f"+{self.dx!r}+{self.dy!r}" if self.dx or self.dy else ""
        return f"{self.cell} {self.width!r}x{self.height!r}{shift}"


@dataclass(frozen=True, slots=True)
class Kind:
    """A sheet's sizes, hidden columns and rows, defaults, and the pictures it gets."""

    pictures: tuple[Placement, ...]
    widths: tuple[tuple[str, float], ...] = ()  # (columns such as "B:B", dialog units)
    heights: tuple[tuple[str, float], ...] = ()  # (rows such as "2:2", points)
    hidden: tuple[str, ...] = ()  # columns ("C:C") and rows ("3:3")
    sheet_format: tuple[tuple[str, float], ...] = ()  # <sheetFormatPr> attributes in the file


P = Placement
_EDGES = (
    P("XFD1", 100.0, 50.0),
    P("XFA1", 300.0, 40.0),
    P("A1048576", 50.0, 100.0),
    P("A1048570", 60.0, 200.0),
    P("XFD1048576", 100.0, 100.0),
    P("XFB1048574", 37.3, 13.7),
)
KINDS = {
    "plain": Kind(
        pictures=(
            P("A1", 100.0, 50.0),
            P("B2", 37.3, 13.7),
            P("D5", 250.0, 180.0),
            P("H10", 64.5, 20.25),
            P("Z40", 10.0, 10.0),
            P("B2", 100.0, 50.0, 5.0, 3.0),
            P("C3", 37.3, 13.7, 10.5, 2.25),
            P("B2", 40.0, 30.0, 80.0, 30.0),
            P("E7", 0.4, 0.6, 0.3, 0.7),
            *_EDGES,
        ),
    ),
    "sizes": Kind(
        widths=(
            ("B:B", 0.5),
            ("C:C", 1.0),
            ("D:D", 3.0),
            ("E:E", 5.5),
            ("F:F", 12.7),
            ("G:G", 30.0),
            ("H:H", 2.0),
            ("I:I", 8.0),
        ),
        heights=(
            ("2:2", 3.0),
            ("3:3", 7.5),
            ("4:4", 12.75),
            ("5:5", 21.0),
            ("6:6", 33.3),
            ("7:7", 50.25),
            ("8:8", 9.6),
            ("9:9", 80.1),
            ("10:12", 13.4),
        ),
        pictures=(
            P("A1", 300.0, 200.0),
            P("B2", 20.0, 5.0),
            P("C3", 50.0, 40.0),
            P("E5", 100.0, 100.0),
            P("A10", 64.0, 40.2),
            P("A13", 30.0, 30.0),
            P("D4", 33.0, 50.0, 1.5, 6.0),
            P("F8", 40.0, 90.0, 0.0, 9.0),
        ),
    ),
    "hidden": Kind(
        hidden=("C:C", "E:F", "3:3", "6:7"),
        pictures=(
            P("B2", 200.0, 100.0),
            P("D5", 30.0, 30.0),
            P("C3", 50.0, 50.0),
            P("A6", 50.0, 50.0),
            P("E1", 40.0, 20.0),
            P("G2", 40.0, 20.0),
            P("B2", 48.0, 15.0),
            P("A1", 100.0, 30.0, 60.0, 20.0),
        ),
    ),
    "edges": Kind(
        widths=(("XEZ:XFD", 20.0),),
        heights=(("1048570:1048576", 40.0),),
        pictures=_EDGES,
    ),
    "default_width": Kind(
        sheet_format=(("defaultColWidth", 15.0),),
        pictures=(P("A1", 100.0, 50.0), P("B2", 200.0, 100.0), P("XFD1", 100.0, 50.0)),
    ),
    "base_width": Kind(
        sheet_format=(("baseColWidth", 12.0),),
        pictures=(P("A1", 100.0, 50.0), P("B2", 200.0, 100.0), P("XFD1", 100.0, 50.0)),
    ),
    "default_height": Kind(
        sheet_format=(("defaultRowHeight", 24.0), ("customHeight", 1)),
        pictures=(P("A1", 100.0, 50.0), P("B2", 200.0, 100.0), P("A1048576", 50.0, 100.0)),
    ),
}


def file_name(normal: CellFont, kind: str) -> str:
    return f"picture_anchor_{kind}_{normal.label.replace(' ', '_').lower()}.xlsx"


def copy_name(normal: CellFont, kind: str) -> str:
    return file_name(normal, kind).replace(".xlsx", ".saved.xlsx")


def png(width: int = 40, height: int = 20) -> bytes:
    """A one-color RGB PNG without a resolution chunk."""

    def chunk(tag: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(tag + data)
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", crc)

    header = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    pixels = b"".join(b"\x00" + b"\x40\x90\xd0" * width for _ in range(height))
    return b"".join([b"\x89PNG\r\n\x1a\n", chunk(b"IHDR", header),
                     chunk(b"IDAT", zlib.compress(pixels, 9)), chunk(b"IEND", b"")])  # fmt: skip


def build(normal: CellFont, kind: str, directory: Path | None = None) -> Path:
    """The workbook for one Normal font and kind, and the image beside it (Excel's container by
    default)."""
    if directory is None:
        from capture.build import WORKBOOK_DIR

        directory = WORKBOOK_DIR / "picture_anchor"
    path = base_workbook(
        normal, KINDS[kind].sheet_format, directory / file_name(normal, kind), SHEET
    )
    (directory / IMAGE).write_bytes(png())
    return path


def _setup(kind: str) -> list[tuple[str, str, Any]]:
    """The sizes and hidden lines of a kind: (what, range, value)."""
    k = KINDS[kind]
    out: list[tuple[str, str, Any]] = [("columns", c, w) for c, w in k.widths]
    out += [("rows", r, h) for r, h in k.heights]
    out += [("rows" if r[0].isdigit() else "columns", r, None) for r in k.hidden]
    return out


def statements(kind: str) -> list[str]:
    """The Mac's arguments for a kind: ``do:`` statements, then ``pic:`` placements."""
    out = []
    for what, where, value in _setup(kind):
        if value is None:
            line = "row" if what == "rows" else "column"
            out.append(f'do:set hidden of entire {line} of range "{where}" of active sheet to true')
        elif what == "columns":
            out.append(f'do:set column width of range "{where}" of active sheet to {value!r}')
        else:
            out.append(f'do:set row height of range "{where}" of active sheet to {value!r}')
    out += [
        f"pic:{p.cell}|{p.dx!r}|{p.dy!r}|{p.width!r}|{p.height!r}" for p in KINDS[kind].pictures
    ]
    return out


def windows_pictures(kind: str) -> tuple[Placement, ...]:
    """The placements the Windows job can make: those at the cell's corner."""
    return tuple(p for p in KINDS[kind].pictures if not (p.dx or p.dy))


def job_steps(normal: CellFont, kind: str) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job."""
    steps: list[dict[str, Any]] = [{"op": "open"}]
    for what, where, value in _setup(kind):
        if value is None:
            steps.append({"op": "hide", what: f"{SHEET}!{where}", "hidden": True})
        else:
            key = "width" if what == "columns" else "height"
            steps.append({"op": "set_size", what: f"{SHEET}!{where}", key: value})
    steps += [{"op": "add_picture", "file": IMAGE, "range": f"{SHEET}!{p.cell}",
               "width": p.width, "height": p.height} for p in windows_pictures(kind)]  # fmt: skip
    steps.append({"op": "save_as", "name": copy_name(normal, kind), "format": "xlsx"})
    steps.append({"op": "close", "save": False})
    return steps


def _drawing(copy: Path) -> tuple[list[tuple[str, str]], str]:
    """Each picture's anchor and ``off``/``ext`` in document order, and the sheet's XML."""
    with zipfile.ZipFile(copy) as z:
        names = z.namelist()
        sheet = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
        drawing = "".join(
            z.read(n).decode("utf-8")
            for n in sorted(names)
            if re.match(r"xl/drawings/drawing\d+\.xml$", n)
        )
    out = []
    for anchor in re.findall(r"<xdr:twoCellAnchor.*?</xdr:twoCellAnchor>", drawing, flags=re.S):
        corners = re.search(r"<xdr:from>(.*?)</xdr:from><xdr:to>(.*?)</xdr:to>", anchor, flags=re.S)
        numbers = re.findall(r">(-?\d+)<", corners[1]) + re.findall(r">(-?\d+)<", corners[2])
        off = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"/><a:ext cx="(\d+)" cy="(\d+)"/>', anchor)
        edit = re.search(r'editAs="(\w+)"', anchor)
        out.append((" ".join(numbers) + (f" {edit[1]}" if edit else ""), " ".join(off.groups())))
    return out, sheet


def _sheet_line(sheet: str) -> str:
    cols = "".join(re.findall(r"<col [^>]*/>", sheet))
    sized = " ".join(r for r in re.findall(r"<row [^>]*>", sheet) if "ht=" in r or "hidden" in r)
    fmt = re.search(r"<sheetFormatPr[^>]*>", sheet)
    return "\t".join([fmt[0] if fmt else "", cols, sized, "", ""])


def rows(
    normal: CellFont, kind: str, copy: Path, placements: tuple[Placement, ...], measured: list[str]
) -> list[str]:
    """The layout lines of one saved copy: each picture, then the sheet's stored sizes.

    ``measured`` holds, per placement, the object model's cell left and top and the picture's
    left, top, width and height, as ``"cell_left cell_top"`` and ``"left top width height"``
    joined by a tab.
    """
    pictures, sheet = _drawing(copy)
    if len(pictures) != len(placements) or len(measured) != len(placements):
        counts = f"{len(pictures)} pictures, {len(measured)} readings, {len(placements)} placed"
        msg = f"{copy.name}: {counts}"
        raise ValueError(msg)
    out = []
    for p, (anchor, off), seen in zip(placements, pictures, measured, strict=True):
        out.append("\t".join([normal.label, kind, p.label, anchor, off, seen]))
    out.append("\t".join([normal.label, kind, "sheet", _sheet_line(sheet)]))
    return out


def write_layout(path: Path, header: dict[str, str], lines: list[str]) -> Path:
    head = [f"# {k}: {v}" for k, v in header.items()]
    path.write_text("\n".join([*head, COLUMNS, *lines]) + "\n", encoding="utf-8")
    return path


def _number(value: object) -> str:
    return repr(float(value))  # type: ignore[arg-type]


def run(probe: bool = False) -> Path:
    """Drive Excel for Mac over every Normal font and kind (``probe``: Calibri 11, ``plain``)."""
    from capture.build import BUILD_DIR
    from capture.edition import edition_line, excel_build
    from capture.excel_watch import osascript_or_exit

    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    for normal in NORMALS[:1] if probe else NORMALS:
        for kind in ("plain",) if probe else KINDS:
            path = build(normal, kind)
            copy = path.with_name(copy_name(normal, kind))
            copy.unlink(missing_ok=True)
            proc = osascript_or_exit(
                str(SCRIPT), str(path), str(copy), copy.name, str(path.with_name(IMAGE)),
                *statements(kind), seconds=600.0,
            )  # fmt: skip
            if proc.returncode != 0:
                sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
            measured = []
            for line in proc.stdout.strip().splitlines():
                values = [_number(v.replace(",", ".")) for v in line.split()]
                measured.append(" ".join(values[:2]) + "\t" + " ".join(values[2:]))
            lines += rows(normal, kind, copy, KINDS[kind].pictures, measured)
            print(f"{normal.label} {kind}: saved", flush=True)
    header = {
        "suite": "picture_anchor (capture/picture_anchor.py)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        "method": "sizes and hidden set and pictures made through AppleScript; saved as xlsx; "
        "drawing read",
    }
    out = BUILD_DIR / "picture_anchor.probe.layout.tsv" if probe else MAC_OUT
    return write_layout(out, header, lines)


def read_job(result: Path, outcome: dict[str, Any]) -> Path:
    """The Windows layout file from a job's result (``capture/job.py read``)."""
    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    lines: list[str] = []
    for normal in NORMALS:
        for kind in KINDS:
            steps = by_file[file_name(normal, kind)]["steps"]
            added = [s["result"] for s in steps if s.get("op") == "add_picture"]
            measured = []
            for got in added:
                size = " ".join(_number(got[k]) for k in ("left", "top", "width", "height"))
                measured.append(f"- -\t{size}")  # the job reads no cell's position
            copy = result / "artifacts" / copy_name(normal, kind)
            lines += rows(normal, kind, copy, windows_pictures(kind), measured)
    header = {
        "suite": "picture_anchor (capture/picture_anchor.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": "picture_anchor.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "set_size, hide and add_picture (at the cell's corner); save_as xlsx; "
        "drawing read",
    }
    return write_layout(WINDOWS_OUT, header, lines)


def main(argv: list[str]) -> None:
    args = checked(argv, __doc__, ("run", "probe"))
    print(run(probe=args[0] == "probe"))


if __name__ == "__main__":
    main(sys.argv[1:])
