"""Where Excel anchors a picture it inserts at a cell: both platforms.

    uv run python -m capture.picture_anchor run      # drives Excel for Mac: every font and kind
    uv run python -m capture.picture_anchor probe    # drives Excel for Mac: Calibri 11, ``plain``
    uv run python -m capture.picture_anchor offsets  # drives Excel for Mac: the offsets group
    uv run python -m capture.picture_anchor hidden   # drives Excel for Mac: picture_hidden
    uv run python -m capture.picture_anchor dialog   # drives Excel for Mac and its Insert dialog
    uv run python -m capture.job write picture_anchor JOB_ID OUT_DIR    # the Windows job
    uv run python -m capture.job read picture_anchor JOB_DIR RESULT_DIR
    uv run python -m capture.job write picture_offsets JOB_ID OUT_DIR   # Windows: offsets
    uv run python -m capture.job read picture_offsets JOB_DIR RESULT_DIR
    uv run python -m capture.job write picture_hidden JOB_ID OUT_DIR    # Windows: hidden edges
    uv run python -m capture.job read picture_hidden JOB_DIR RESULT_DIR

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

The Windows group ``picture_offsets`` puts pictures at an offset inside a cell through
``add_picture``'s ``left`` and ``top`` (points on the sheet): the Mac's offset placements and
:data:`OFFSETS`, on the same sheets, each position the cell's corner as ``SheetGrid`` walks the
sheet's stored sizes in the ``picture_anchor`` capture plus the offset; it writes
``tests/captures/windows/picture_offsets.layout.tsv``. The Mac's ``offsets`` action makes the
same placements through AppleScript, writing ``tests/captures/picture_offsets.layout.tsv``. The
group ``picture_hidden`` (:data:`HIDDEN_EDGES`, the ``hidden`` sheet under Calibri 11 and Arial
10) puts edges within a device unit after a hidden line's start, on both platforms (the Mac's
``hidden`` action), writing ``picture_hidden.layout.tsv`` and its ``windows/`` twin. The Mac's
``dialog`` action inserts the pictures of :data:`DIALOG` as a person does, through the Insert
dialog at their own size (``capture/picture_dialog.applescript``, System Events), writing
``tests/captures/picture_dialog.layout.tsv``.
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


_DEFAULTS_OFFSETS = (P("B2", 200.0, 100.0, 10.3, 5.1), P("A1", 100.0, 50.0, 70.0, 20.0))
# Windows only: more pictures at an offset inside a cell (``add_picture``'s ``left`` and ``top``,
# each given only where its offset is not 0; at most 169,000 points, so at the sheet's last
# columns and rows only the other one)
OFFSETS = {
    "plain": (
        P("D5", 20.0, 10.0, 0.25, 0.5),
        P("H10", 30.0, 10.0, 47.9, 14.9),
        P("A1", 20.0, 20.0, 48.0, 15.0),
        P("B2", 20.0, 20.0, 0.75, 0.75),
        P("Z40", 10.0, 10.0, 100.1, 50.2),
        P("XFD1", 100.0, 50.0, 0.0, 7.5),
        P("XFA1", 300.0, 40.0, 0.0, 3.3),
        P("A1048576", 50.0, 100.0, 12.25, 0.0),
    ),
    "sizes": (
        P("C3", 20.0, 20.0, 0.75, 3.3),
        P("B2", 30.0, 10.0, 0.3, 1.5),
        P("I9", 40.0, 40.0, 10.0, 70.0),
        P("A10", 64.0, 40.2, 20.5, 13.0),
    ),
    "hidden": (
        P("B2", 20.0, 20.0, 48.0, 0.0),
        P("B2", 20.0, 20.0, 0.0, 15.0),
        P("B5", 30.0, 30.0, 47.75, 0.25),
        P("D2", 20.0, 20.0, 0.25, 14.75),
        P("D5", 10.0, 10.0, 0.0, 0.1),
    ),
    "edges": (
        P("XFD1", 100.0, 50.0, 0.0, 7.5),
        P("XEZ1", 300.0, 40.0, 0.0, 3.3),
        P("A1048570", 60.0, 200.0, 5.5, 0.0),
        P("A1048576", 50.0, 100.0, 12.25, 0.0),
    ),
    "default_width": _DEFAULTS_OFFSETS,
    "base_width": _DEFAULTS_OFFSETS,
    "default_height": _DEFAULTS_OFFSETS,
}
LEFT_TOP_MAX = 169000.0


def file_name(normal: CellFont, kind: str, suite: str = "picture_anchor") -> str:
    return f"{suite}_{kind}_{normal.label.replace(' ', '_').lower()}.xlsx"


def copy_name(normal: CellFont, kind: str, suite: str = "picture_anchor") -> str:
    return file_name(normal, kind, suite).replace(".xlsx", ".saved.xlsx")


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


def statements(kind: str, pictures: tuple[Placement, ...] | None = None) -> list[str]:
    """The Mac's arguments for a kind: ``do:`` statements, then ``pic:`` placements (the kind's
    own, or ``pictures``)."""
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
        f"pic:{p.cell}|{p.dx!r}|{p.dy!r}|{p.width!r}|{p.height!r}"
        for p in (KINDS[kind].pictures if pictures is None else pictures)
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


def offset_pictures(kind: str) -> tuple[Placement, ...]:
    """The Windows offsets group's placements: the Mac's offset ones, then :data:`OFFSETS`."""
    return tuple(p for p in KINDS[kind].pictures if p.dx or p.dy) + OFFSETS[kind]


# picture_hidden: edges within a device unit (a Windows pixel is 0.75 points, a Mac unit a point)
# after a hidden line's start, on the ``hidden`` sheet (C, E:F, 3 and 6:7 hidden)
HIDDEN_EDGES = (
    *(P("D2", 10.0, 10.0, dx, 0.0) for dx in (0.1, 0.5, 0.7, 0.75, 1.0, 1.5)),
    P("G2", 10.0, 10.0, 0.25, 0.0),
    P("H2", 10.0, 10.0, 0.25, 0.0),
    *(P("A4", 10.0, 10.0, 0.0, dy) for dy in (0.1, 0.5, 0.75, 1.0)),
    P("A8", 10.0, 10.0, 0.0, 0.25),
    P("D4", 10.0, 10.0, 0.25, 0.25),
    P("B2", 48.25, 10.0),
    P("B2", 53.25, 10.0),
    P("A2", 10.0, 15.25),
    P("A2", 10.0, 12.95),
)
HIDDEN_NORMALS = (CellFont("Calibri", 11), CellFont("Arial", 10))
# group: (Normal fonts, kinds, the placements of a kind)
OFFSET_GROUPS = {
    "picture_offsets": (NORMALS, tuple(KINDS), offset_pictures),
    "picture_hidden": (HIDDEN_NORMALS, ("hidden",), lambda kind: HIDDEN_EDGES),
}


# picture_dialog (Mac): pictures inserted by the Insert dialog at their own size, a PNG without a
# resolution going in at half a point a pixel, on the ``hidden`` sheet: (cell, width, height in
# pixels). Right edges 0.5 point past hidden C's and E:F's starts, on C's start, 1.5 and 17 past;
# bottom edges 0.5 past hidden row 3's and 6:7's starts (15.5 points under Calibri 11, 13.5 under
# Arial 10, whose rows are 15 and 13), and well past.
DIALOG = (
    ("B2", 107, 20),
    ("B2", 106, 20),
    ("B2", 109, 20),
    ("B2", 140, 20),
    ("D2", 107, 20),
    ("A2", 20, 31),
    ("A2", 20, 27),
    ("A2", 20, 80),
    ("A5", 20, 31),
    ("A5", 20, 27),
)
DIALOG_SCRIPT = Path(__file__).with_name("picture_dialog.applescript")


def dialog_image(width: int, height: int) -> str:
    return f"picture_dialog_{width}x{height}.png"


def offsets_out(group: str, platform: str) -> Path:
    folder = ROOT / "tests" / "captures"
    return (folder / "windows" if platform == "windows" else folder) / f"{group}.layout.tsv"


def _cell_number(cell: str) -> tuple[int, int]:
    m = re.fullmatch(r"([A-Z]+)(\d+)", cell)
    assert m is not None
    column = 0
    for ch in m[1]:
        column = column * 26 + ord(ch) - 64
    return int(m[2]), column


def _attrs(text: str) -> dict[str, str]:
    return dict(re.findall(r'([\w:]+)="([^"]*)"', text))


def grid_arguments(sheet_format: str, cols: str, rows: str) -> dict[str, Any]:
    """``SheetGrid``'s arguments from a sheet's ``<sheetFormatPr>``, ``<col>`` and ``<row>``
    elements, as a layout file's ``sheet`` line holds them."""
    fmt = _attrs(sheet_format)
    widths, hidden_columns = {}, []
    for col in re.findall(r"<col ([^>]*)/>", cols):
        a = _attrs(col)
        for c in range(int(a["min"]), int(a["max"]) + 1):
            if a.get("hidden") == "1":
                hidden_columns.append(c)
            elif "width" in a:
                widths[c] = float(a["width"])
    heights, hidden_rows = {}, []
    for row in re.findall(r"<row ([^>]*)>", rows):
        a = _attrs(row)
        if a.get("hidden") == "1":
            hidden_rows.append(int(a["r"]))
        elif "ht" in a:
            heights[int(a["r"])] = float(a["ht"])
    return {
        "column_widths": widths,
        "row_heights": heights,
        "hidden_columns": hidden_columns,
        "hidden_rows": hidden_rows,
        "base_col_width": float(fmt.get("baseColWidth", 8)),
        "default_col_width": float(fmt["defaultColWidth"]) if "defaultColWidth" in fmt else None,
        "default_row_height": float(fmt["defaultRowHeight"]),
    }


def stored_sheets(path: Path = WINDOWS_OUT) -> dict[tuple[str, str], list[str]]:
    """A layout file's ``sheet`` lines by (Normal font label, kind)."""
    lines = path.read_text(encoding="utf-8").splitlines()
    rows_ = [x.split("\t") for x in lines if x and not x.startswith("#")][1:]
    return {(r[0], r[1]): r for r in rows_ if r[2] == "sheet"}


def offset_steps(
    normal: CellFont, kind: str, sheet: list[str], group: str = "picture_offsets"
) -> list[dict[str, Any]]:
    """A workbook's steps in a Windows offsets group's job. Each position in points is the cell's
    corner as ``SheetGrid`` walks ``sheet`` (the same sheet's stored sizes in the
    ``picture_anchor`` capture) plus the offset."""
    from xlformat import Font, SheetGrid

    face, size = normal.label.rsplit(" ", 1)
    grid = SheetGrid(**grid_arguments(*sheet[3:6]), normal_font=Font(face, float(size)),
                     platform="windows")  # fmt: skip
    steps = [s for s in job_steps(normal, kind) if s["op"] != "add_picture"]
    tail = steps[-2:]
    steps = steps[:-2]
    for p in OFFSET_GROUPS[group][2](kind):
        row, column = _cell_number(p.cell)
        step: dict[str, Any] = {"op": "add_picture", "file": IMAGE, "range": f"{SHEET}!{p.cell}",
                                "width": p.width, "height": p.height}  # fmt: skip
        if p.dx:
            step["left"] = grid.column_left(column) + p.dx
        if p.dy:
            step["top"] = grid.row_top(row) + p.dy
        if max(step.get("left", 0.0), step.get("top", 0.0)) > LEFT_TOP_MAX:
            msg = f"{normal.label} {kind} {p.label}: past {LEFT_TOP_MAX} points"
            raise ValueError(msg)
        steps.append(step)
    tail[0] = {**tail[0], "name": copy_name(normal, kind, group)}
    return [*steps, *tail]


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


def run(probe: bool = False, group: str | None = None) -> Path:
    """Drive Excel for Mac over every Normal font and kind (``probe``: Calibri 11, ``plain``;
    ``group``: an offsets group's fonts, kinds and placements, :data:`OFFSET_GROUPS`)."""
    from capture.build import BUILD_DIR
    from capture.edition import edition_line, excel_build
    from capture.excel_watch import osascript_or_exit

    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    normals, kinds, placements = OFFSET_GROUPS[group] if group else (NORMALS, tuple(KINDS), None)
    if probe:
        normals, kinds = NORMALS[:1], ("plain",)
    for normal in normals:
        for kind in kinds:
            suite = group or "picture_anchor"
            pictures = placements(kind) if placements else KINDS[kind].pictures
            path = build(normal, kind)
            path = path.rename(path.with_name(file_name(normal, kind, suite)))
            copy = path.with_name(copy_name(normal, kind, suite))
            copy.unlink(missing_ok=True)
            proc = osascript_or_exit(
                str(SCRIPT), str(path), str(copy), copy.name, str(path.with_name(IMAGE)),
                *statements(kind, pictures), seconds=600.0,
            )  # fmt: skip
            if proc.returncode != 0:
                sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
            measured = []
            for line in proc.stdout.strip().splitlines():
                values = [_number(v.replace(",", ".")) for v in line.split()]
                measured.append(" ".join(values[:2]) + "\t" + " ".join(values[2:]))
            lines += rows(normal, kind, copy, pictures, measured)
            print(f"{normal.label} {kind}: saved", flush=True)
    name = group or "picture_anchor"
    header = {
        "suite": f"{name} (capture/picture_anchor.py)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        "method": "sizes and hidden set and pictures made through AppleScript; saved as xlsx; "
        "drawing read",
    }
    out = BUILD_DIR / "picture_anchor.probe.layout.tsv" if probe else MAC_OUT
    if group:
        out = offsets_out(group, "mac")
    return write_layout(out, header, lines)


def _screen_locked() -> bool:
    import subprocess

    script = (
        "ObjC.import('CoreGraphics'); var d = ObjC.deepUnwrap(ObjC.castRefToObject("
        "$.CGSessionCopyCurrentDictionary())); JSON.stringify(d || {})"
    )
    found = subprocess.run(["osascript", "-l", "JavaScript", "-e", script],
                           capture_output=True, text=True, check=True)  # fmt: skip
    return bool(json.loads(found.stdout or "{}").get("CGSSessionScreenIsLocked"))


def run_dialog() -> Path:
    """Drive Excel for Mac and its Insert dialog (System Events) over :data:`DIALOG`."""
    from capture.build import BUILD_DIR
    from capture.edition import edition_line, excel_build
    from capture.excel_watch import osascript_or_exit

    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    kind = "hidden"
    setup = [x for x in statements(kind, ()) if x.startswith("do:")]
    placements = tuple(P(c, w / 2, h / 2) for c, w, h in DIALOG)
    for normal in HIDDEN_NORMALS:
        if _screen_locked():
            sys.exit("stopped: the screen is locked")
        path = build(normal, kind)
        path = path.rename(path.with_name(file_name(normal, kind, "picture_dialog")))
        for _, w, h in DIALOG:
            (path.parent / dialog_image(w, h)).write_bytes(png(w, h))
        copy = path.with_name(copy_name(normal, kind, "picture_dialog"))
        copy.unlink(missing_ok=True)
        pics = [f"pic:{c}|{path.parent / dialog_image(w, h)}" for c, w, h in DIALOG]
        proc = osascript_or_exit(str(DIALOG_SCRIPT), str(path), str(copy), copy.name, *setup,
                                 *pics, seconds=900.0)  # fmt: skip
        if proc.returncode != 0:
            sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
        measured = []
        for line in proc.stdout.strip().splitlines():
            values = [_number(v.replace(",", ".")) for v in line.split()]
            measured.append("- -\t" + " ".join(values))  # the cell's position is not read
        lines += rows(normal, kind, copy, placements, measured)
        print(f"{normal.label} {kind}: saved", flush=True)
    header = {
        "suite": "picture_dialog (capture/picture_anchor.py)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        "method": "sizes and hidden set through AppleScript; each picture inserted by Insert > "
        "Picture > Place over Cells > Picture from File... at its own size (System Events), its "
        "size in the placement column half its pixels; saved as xlsx; drawing read",
    }
    return write_layout(ROOT / "tests" / "captures" / "picture_dialog.layout.tsv", header, lines)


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


def dialog_steps(normal: CellFont) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job of :data:`DIALOG`: each picture by Insert > Pictures >
    Place over Cells > This Device (Alt, N, P, O, D), its path typed into the file dialog."""
    steps = [s for s in job_steps(normal, "hidden") if s["op"] != "add_picture"]
    tail = {**steps[-2], "name": copy_name(normal, "hidden", "picture_dialog")}
    pictures = []
    for k, (cell, w, h) in enumerate(DIALOG):
        keys: list[Any] = [{"key": "alt"}, {"wait": 1}, "n", {"wait": 1}, "p", {"wait": 1}, "o",
                           {"wait": 1}, "d", {"wait": 3}, {"input_path": dialog_image(w, h)},
                           {"wait": 1}, {"key": "enter"}, {"wait": 4}]  # fmt: skip
        pictures.append({"op": "press_keys", "id": f"pic_{k}", "select": cell, "keys": keys})
    return [*steps[:-2], *pictures, tail, steps[-1]]


def dialog_lines(normal: CellFont, copy: Path) -> list[str]:
    """The layout lines of a saved copy of the Windows job; a picture's size in the placement
    column is its pixels at 96 to an inch."""
    placements = tuple(P(c, w * 0.75, h * 0.75) for c, w, h in DIALOG)
    return rows(normal, "hidden", copy, placements, ["- -\t- - - -"] * len(DIALOG))


def read_offsets_job(result: Path, outcome: dict[str, Any], group: str = "picture_offsets") -> Path:
    """A Windows offsets group's layout file from a job's result (``capture/job.py read``)."""
    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    lines: list[str] = []
    normals, kinds, placements = OFFSET_GROUPS[group]
    for normal in normals:
        for kind in kinds:
            steps = by_file[file_name(normal, kind, group)]["steps"]
            added = [s["result"] for s in steps if s.get("op") == "add_picture"]
            measured = []
            for got in added:
                size = " ".join(_number(got[k]) for k in ("left", "top", "width", "height"))
                measured.append(f"- -\t{size}")  # the job reads no cell's position
            copy = result / "artifacts" / copy_name(normal, kind, group)
            lines += rows(normal, kind, copy, placements(kind), measured)
    header = {
        "suite": f"{group} (capture/picture_anchor.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": f"{group}.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "set_size, hide and add_picture at a left and top in points (each given where "
        "its offset is not 0); save_as xlsx; drawing read",
    }
    return write_layout(offsets_out(group, "windows"), header, lines)


def main(argv: list[str]) -> None:
    args = checked(argv, __doc__, ("run", "probe", "offsets", "hidden", "dialog"))
    if args[0] == "dialog":
        print(run_dialog())
        return
    group = {"offsets": "picture_offsets", "hidden": "picture_hidden"}.get(args[0])
    print(run(probe=args[0] == "probe", group=group))


if __name__ == "__main__":
    main(sys.argv[1:])
