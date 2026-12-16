"""Where Excel draws the lines of a text box, from the screen, on both platforms.

    uv run python -m capture.shape_lines build DIR     # the workbooks, without Excel
    uv run python -m capture.shape_lines run           # drives Excel for Mac, then reads
    uv run python -m capture.shape_lines read          # measure the saved captures again

One row a case, column A filled magenta and cyan in turn (each row's band on screen, as
``capture/screen_vertical.py`` reads them). In column B a text box anchored at the row's top:
insets of 0, unwrapped, anchored at the top, no fill and no line, holding two paragraphs of
``HHH`` in the case's face, style and size; beside it, at the same top, a black rectangle with no
text, whose top is where Excel draws the box's top. The run opens each workbook at each of its
zooms (``small``, 6 to 18 points, at 400 and 100; ``large``, 24 and 36, at 200 and 100;
``huge``, 72, at 100; ``rest``, the other 19 faces of the Mac's tables at 8, 11, 14 and 20
points, at 400 and 100; on Windows ``ppem1`` to ``ppem4``, the faces with Windows' tables at
every ppem from 2 to 96 at zoom 100, ``keys``, sizes that share a ppem with a table size, and
``sizes1`` to ``sizes4``, every whole and half point from 1 to 72; ``multi``, ``offsets`` and
``italic``, ten lines each, at 200 and 100), scrolls each row to the top and captures Excel's
window. ``frame`` puts each case's row below a spacer row and views it second, so a sheet
gridline lies above it (``measure_frame``, ``shape_frame.layout.tsv``). In each row the
rectangle's first ink row is the box's top, and the edge
below each line's last ink row (the H stems' bottom) its baseline: the first baseline below the
box's top and the pitch of the two lines, in points, the pixels divided by the row's band height
in pixels over its height in points (the zoom and the display's scale both in it).

The run needs the display on and Excel in front, with no workbook open; it closes each workbook
without saving. No clipboard. Writes ``tests/captures/shape_lines.layout.tsv``; the captures stay
in ``capture/build/shape_lines/``.
"""

from __future__ import annotations

import json
import math
import sys
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from capture.cli import checked
from capture.shape_fit import DRAWING_NS, EMU, Run, _run_xml

ROOT = Path(__file__).resolve().parents[1]
OUTPUT = ROOT / "tests" / "captures" / "shape_lines.layout.tsv"
FACES = (
    "Calibri",
    "Arial",
    "Times New Roman",
    "Courier New",
    "Arial Narrow",
    "Aptos",
    "Georgia",
    "Consolas",
)
WORKBOOKS = {
    "small": ((6, 7.5, 9, 10, 11, 12, 14, 18), (400, 100)),
    "large": ((24, 36), (200, 100)),
    "huge": ((72,), (100,)),
    "rest": ((8, 11, 14, 20), (400, 100)),
}
PPEMS = tuple(range(2, 97))  # a DrawingML size is at least 1 point
"""Windows' pixels an em at 96 dpi and zoom 100 in the per-ppem workbooks: ``ppem * 0.75``
points, from 1.5."""
KEY_SIZES = (7.6, 11, 20, 36.3)
"""Sizes that land on the ppem of a table size (10, 15, 27, 48: 7.5, 11.25, 20.25, 36 points)."""
KEY_FACES = ("Calibri", "Arial", "Times New Roman")


def ppem_faces() -> tuple[str, ...]:
    """The faces with Windows' cell tables and widths in shapes (every face but Helvetica and
    MS Sans Serif)."""
    from xlformat import _faces_mac
    from xlformat._measure import measured_fonts

    return tuple(f for f in sorted(measured_fonts(platform="windows")) if f in _faces_mac.FACES)


PPEM_GROUPS = 4
for _k in range(1, PPEM_GROUPS + 1):
    WORKBOOKS[f"ppem{_k}"] = ((), (100,))
WORKBOOKS["keys"] = (KEY_SIZES, (100,))
MULTI_FACES = ("Calibri", "Arial", "Times New Roman", "Aptos", "Courier New", "Georgia")
WORKBOOKS["multi"] = ((9, 11, 14, 20), (200, 100))
"""Ten lines each: every baseline, to tell a pitch of whole grid steps from one placed line by
line, and the layout pitch over nine lines at zoom 200."""
OFFSET_FACES = ("Calibri", "Arial", "Times New Roman")
OFFSETS = tuple(k / 8 for k in range(8))
WORKBOOKS["offsets"] = ((9, 11, 14), (200, 100))
"""Ten lines each, the text box an eighth of a point further below its row's top each row (0 to
0.875): where each line lands on the screen's grid, measured from the row's top."""
WORKBOOKS["italic"] = ((9, 11, 14, 20), (200, 100))
"""Ten lines each in the eight faces, italic and bold italic: the layout of italic lines at zoom
200, and their places at zoom 100."""
ITALIC_STYLES = ("italic", "bold italic")
WORKBOOKS["frame"] = ((9, 11, 14), (200, 100))
"""Ten lines each, each case's row below a spacer row and viewed second in its window, so that
the gridline above it is a sheet gridline (not the column headers' edge): where the gridline, the
row's fill, the reference rectangle and each line are drawn. Also a few boxes whose lines are not
one font at single spacing (:data:`VARIANTS`), as evidence."""
FRAME_FACES = ("Calibri", "Arial", "Times New Roman")
SPACED = ("frame",)
SPACER_POINTS = 12.0
VARIANTS = {
    "spcbef12": ('<a:spcBef><a:spcPts val="1200"/></a:spcBef>', 0.0),
    "lnspc150": ('<a:lnSpc><a:spcPct val="150000"/></a:lnSpc>', 0.0),
    "lnspc18pt": ('<a:lnSpc><a:spcPts val="1800"/></a:lnSpc>', 0.0),
    "mixed20": ("", 20.0),  # every other paragraph at 20 points
}
"""A paragraph property (``a:pPr`` child) for every paragraph, and the size of every other
paragraph (0: the case's own)."""


def sheet_row(workbook: str, k: int) -> int:
    """The 1-based sheet row of case ``k`` (from 0): below its spacer row where spaced."""
    return 2 * k + 2 if workbook in SPACED else k + 1


def view_row(workbook: str, k: int) -> int:
    """The row scrolled to the top of case ``k``'s view: its spacer row where spaced."""
    return 2 * k + 1 if workbook in SPACED else k + 1


TABLE_SIZES = tuple(k / 2 for k in range(2, 145))
"""The sizes of Windows' zoom-100 table, a size a row: every whole and half point from 1 to 72
(a size places by itself, not its ppem: CAPTURING.md section 2 item 152)."""
SIZE_GROUPS = 4
for _k in range(1, SIZE_GROUPS + 1):
    WORKBOOKS[f"sizes{_k}"] = ((), (100,))
REST = (
    "Aptos Narrow",
    "Arial Black",
    "Book Antiqua",
    "Bookman Old Style",
    "Calibri Light",
    "Cambria",
    "Candara",
    "Century Gothic",
    "Comic Sans MS",
    "Courier",
    "Garamond",
    "Haettenschweiler",
    "Helvetica",
    "Impact",
    "Lucida Console",
    "Rockwell",
    "Tahoma",
    "Trebuchet MS",
    "Verdana",
)
"""The other faces the Mac's tables measure, in workbook ``rest``."""
VIEWS = [(workbook, zoom) for workbook, (_, zooms) in WORKBOOKS.items() for zoom in zooms]
JOB_WORKBOOKS = {
    "shape_lines": ("small", "large", "huge"),
    "shape_lines_rest": ("rest",),
    "shape_lines_ppem": (*(f"ppem{k}" for k in range(1, PPEM_GROUPS + 1)), "keys"),
    "shape_lines_sizes": tuple(f"sizes{k}" for k in range(1, SIZE_GROUPS + 1)),
    "shape_lines_multi": ("multi",),
    "shape_lines_offsets": ("offsets",),
    "shape_lines_italic": ("italic",),
    "shape_lines_frame": ("frame",),
}
"""The workbooks of each Windows job (``capture/job.py``), by its group."""
TEXT = "HHH"
RECT_LEFT = 340.0  # points right of the box's left: past the widest text
COLUMNS = "case\tface\tstyle\tsize\tzoom\tpx_per_pt\ttop_px\tbaselines_px\tfirst_baseline\tpitch"


@dataclass(frozen=True, slots=True)
class Case:
    face: str
    style: str
    size: float
    lines: int = 2
    offset: float = 0.0  # the text box's top below its row's top, in points
    variant: str = ""  # a key of VARIANTS: paragraph spacing or mixed sizes

    @property
    def name(self) -> str:
        tail = "" if self.lines == 2 else f"-lines{self.lines}"
        if self.offset:
            tail += f"-off{self.offset:g}"
        if self.variant:
            tail += f"-{self.variant}"
        style = self.style.replace(" ", "")
        return f"{self.face.replace(' ', '')}-{style}-{self.size:g}{tail}"

    @property
    def row_height(self) -> float:
        """Room for the lines and a margin, at most Excel's 409 points."""
        tallest = max(self.size, VARIANTS.get(self.variant, ("", 0.0))[1])
        spacing = 2.0 if VARIANTS.get(self.variant, ("", 0.0))[0] else 1.0  # spaced paragraphs
        return float(min(409, math.ceil(tallest * (1.6 * spacing * self.lines) + self.offset) + 6))


def cases(workbook: str) -> list[Case]:
    sizes, _ = WORKBOOKS[workbook]
    if workbook.startswith("sizes"):
        k = int(workbook.removeprefix("sizes"))
        chosen = ppem_faces()[k - 1 :: SIZE_GROUPS]
        return [Case(face, "regular", size) for face in chosen for size in TABLE_SIZES]
    if workbook.startswith("ppem"):
        k = int(workbook.removeprefix("ppem"))
        chosen = ppem_faces()[k - 1 :: PPEM_GROUPS]
        return [Case(face, "regular", p * 0.75) for face in chosen for p in PPEMS]
    if workbook == "offsets":
        return [
            Case(face, "regular", size, 10, offset)
            for face in OFFSET_FACES
            for size in sizes
            for offset in OFFSETS
        ]
    if workbook == "frame":
        plain = [Case(face, "regular", size, 10) for face in FRAME_FACES for size in sizes]
        return plain + [Case("Calibri", "regular", 11, 6, variant=v) for v in VARIANTS]
    if workbook == "italic":
        return [
            Case(face, style, size, 10)
            for face in FACES
            for style in ITALIC_STYLES
            for size in sizes
        ]
    if workbook == "multi":
        return [Case(face, "regular", size, 10) for face in MULTI_FACES for size in sizes]
    faces = {"rest": REST, "keys": KEY_FACES}.get(workbook, FACES)
    found = [Case(face, "regular", size) for face in faces for size in sizes]
    if workbook == "small":
        found += [Case(face, "bold", 11) for face in FACES]
    return found


def file_name(workbook: str) -> str:
    return f"shape_lines_{workbook}.xlsx"


def _anchor(k: int, left: float, width: float, height: float, body: str, down: float = 0.0) -> str:
    cx, cy = round(width * EMU), round(height * EMU)
    return (
        f"<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>{round(left * EMU)}"
        f"</xdr:colOff><xdr:row>{k}</xdr:row><xdr:rowOff>{round(down * EMU)}</xdr:rowOff>"
        "</xdr:from>"
        f'<xdr:ext cx="{cx}" cy="{cy}"/>{body}<xdr:clientData/></xdr:oneCellAnchor>'
    )


def _shapes(k: int, case: Case) -> str:
    run = Run(TEXT, case.face, case.size, case.style)
    ppr, other = VARIANTS.get(case.variant, ("", 0.0))
    ppr = f"<a:pPr>{ppr}</a:pPr>" if ppr else ""
    big = Run(TEXT, case.face, other, case.style) if other else run
    paragraphs = "".join(
        f"<a:p>{ppr}{_run_xml(big if j % 2 else run)}</a:p>" for j in range(case.lines)
    )
    height = case.row_height - 4
    box = (
        f'<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{2 * k + 2}" '
        f'name="text-{case.name}"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr><a:xfrm>'
        f'<a:off x="0" y="0"/><a:ext cx="{round(320 * EMU)}" cy="{round(height * EMU)}"/>'
        f'</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/>'
        f'</a:ln></xdr:spPr><xdr:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" '
        f'bIns="0" rtlCol="0" anchor="t"><a:noAutofit/></a:bodyPr><a:lstStyle/>{paragraphs}'
        f"</xdr:txBody></xdr:sp>"
    )
    rect = (
        f'<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{2 * k + 3}" '
        f'name="top-{case.name}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" '
        f'y="0"/><a:ext cx="{round(20 * EMU)}" cy="{round(6 * EMU)}"/></a:xfrm><a:prstGeom '
        f'prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="000000"/>'
        f"</a:solidFill><a:ln><a:noFill/></a:ln></xdr:spPr></xdr:sp>"
    )
    # the rectangle stays at the row's top, on the grid; the text box lies the offset below it
    return _anchor(k, 0, 320, height, box, case.offset) + _anchor(k, RECT_LEFT, 20, 6, rect)


def build(workbook: str, directory: Path) -> Path:
    """The workbook: marker fills in column A, each case's row height, the shapes."""
    from openpyxl import Workbook
    from openpyxl.styles import PatternFill

    directory.mkdir(parents=True, exist_ok=True)
    path = directory / file_name(workbook)
    wb = Workbook()
    ws = wb.active
    ws.title = "lines"
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 80
    found = cases(workbook)
    for k, case in enumerate(found):
        rows = [(sheet_row(workbook, k), case.row_height)]
        if workbook in SPACED:
            rows.append((view_row(workbook, k), SPACER_POINTS))
        for row, height in rows:
            color = "FF00FF" if row % 2 else "00FFFF"
            ws.cell(row, 1).fill = PatternFill("solid", fgColor=color)
            ws.row_dimensions[row].height = height
    wb.save(path)
    shapes = "".join(_shapes(sheet_row(workbook, k) - 1, c) for k, c in enumerate(found))
    drawing = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr {DRAWING_NS}>'
        f"{shapes}</xdr:wsDr>"
    )
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    sheet = parts["xl/worksheets/sheet1.xml"].decode("utf-8")
    sheet = sheet.replace(
        "</worksheet>",
        '<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'r:id="rIdShapes"/></worksheet>',
    )
    assert sheet.count('r:id="rIdShapes"') == 1
    parts["xl/worksheets/sheet1.xml"] = sheet.encode("utf-8")
    parts["xl/worksheets/_rels/sheet1.xml.rels"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships '
        b'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship '
        b'Id="rIdShapes" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
        b'relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>'
    )
    parts["xl/drawings/drawing1.xml"] = drawing.encode("utf-8")
    types = (
        parts["[Content_Types].xml"]
        .decode("utf-8")
        .replace(
            "</Types>",
            '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/'
            'vnd.openxmlformats-officedocument.drawing+xml"/></Types>',
        )
    )
    parts["[Content_Types].xml"] = types.encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return path


def _shots(workbook: str, zoom: int) -> Path:
    from capture.build import BUILD_DIR

    return BUILD_DIR / "shape_lines" / f"{workbook}_{zoom}"


def capture_workbook(workbook: str, zoom: int) -> None:
    """Open one workbook at its zoom, capture a view per row at the top, close it."""
    from capture.build import WORKBOOK_DIR
    from capture.screen_vertical import _capture, _request, _window_id, read_png, rows_in_view

    path = build(workbook, WORKBOOK_DIR / "shape_lines")
    name = path.name
    folder = _shots(workbook, zoom)
    folder.mkdir(parents=True, exist_ok=True)
    for old in folder.glob("*.png"):
        old.unlink()
    found = cases(workbook)
    _request("open", str(path), name, seconds=120.0)
    try:
        reported = _request("zoom", name, str(zoom))
        if float(reported) != zoom:
            sys.exit(f"asked for zoom {zoom}, Excel reports {reported}")
        if _request("scrollcolumn", name, "1") != "1":
            sys.exit("column A could not be scrolled to the left edge")
        last_row = sheet_row(workbook, len(found) - 1)
        heights = _request("heights", name, str(last_row), seconds=120.0)
        (folder / "heights.txt").write_text(heights + "\n", encoding="utf-8")
        window = _window_id(name.removesuffix(".xlsx"))
        points = [float(h) for h in heights.split(",")]
        scale = None  # pixels a point, from the first view's first row
        missed = []
        for k in range(len(found)):
            top, row = view_row(workbook, k), sheet_row(workbook, k)
            if _request("scroll", name, str(top)) != str(top):
                sys.exit(f"row {top} could not be scrolled to the top")
            shot = folder / f"top_{k + 1:03d}.png"
            _capture(window, shot)
            rows = rows_in_view(read_png(shot), top, points, scale)
            if not rows or rows[0][0] != top or row not in dict(rows):
                missed.append(k + 1)  # measure() skips it and says so
                continue
            if scale is None:  # from the case's own row: a spacer is too short to give it
                first, last = dict(rows)[row]
                scale = (last - first + 1) / points[row - 1]
        (folder / "missed.txt").write_text(" ".join(map(str, missed)) + "\n", encoding="utf-8")
    finally:
        _request("close", name)
    print(f"{workbook} at zoom {zoom}: captured {len(found)} views", flush=True)


def _ink_runs(image: object, x0: int, x1: int, y0: int, y1: int) -> list[tuple[int, int]]:
    """(first, last) pixel rows of each run of rows holding ink between x0 and x1."""
    from capture.screen_vertical import is_ink

    runs: list[tuple[int, int]] = []
    start = None
    for y in range(y0, y1 + 2):
        inked = y <= y1 and any(is_ink(image.rgb(x, y)) for x in range(x0, x1))  # type: ignore[attr-defined]
        if inked and start is None:
            start = y
        elif not inked and start is not None:
            runs.append((start, y - 1))
            start = None
    return runs


def measure(workbook: str, zoom: int) -> list[str]:
    """Each case's line on the Mac, from the run's pictures."""
    folder = _shots(workbook, zoom)
    heights = [float(h) for h in (folder / "heights.txt").read_text().strip().split(",")]
    missed_file = folder / "missed.txt"
    missed = set(map(int, missed_file.read_text().split())) if missed_file.exists() else set()
    pictures = {
        top: folder / f"top_{top:03d}.png"
        for top in range(1, len(cases(workbook)) + 1)
        if top not in missed
    }
    return measure_pictures(workbook, zoom, heights, pictures)


def measure_pictures(
    workbook: str,
    zoom: int,
    heights: list[float],
    pictures: dict[int, Path],
    device_px: float | None = None,
) -> list[str]:
    """Each case's line: the box's top, the two baselines, and their distances in points.

    ``pictures`` maps a row to the view with it at the top; ``device_px``, the pixels a sheet
    point where the picture says (Windows: its dpi over 72 times the zoom), else each row's band
    over its height.
    """
    from capture.screen_vertical import (
        _bands,
        _marker_column,
        _marker_right,
        read_png,
        rows_in_view,
    )

    lines = []
    scale: float | None = device_px  # pixels a point, for matching bands to rows
    for top, case in enumerate(cases(workbook), start=1):
        if top not in pictures:
            print(f"{case.name}: row {top} was not found whole in its view; left out")
            continue
        image = read_png(pictures[top])
        try:
            _marker_column(image)
        except SystemExit:  # a view Excel scrolled away from column A
            print(f"{case.name} at zoom {zoom}: no marker column in its view; left out")
            continue
        if scale is None:
            first, last = rows_in_view(image, top, heights)[0][1]
            scale = (last - first + 1) / heights[top - 1]
        if device_px is not None:
            # Windows: the view's visible range says the row is at the top, so its band is the
            # first; its height is the row's whole pixels less the gridline, not a match
            y0, y1 = _bands(image)[0]
        else:
            rows = rows_in_view(image, top, heights, scale)
            if not rows or rows[0][0] != top:
                print(f"{case.name}: row {top} not matched in its view; left out")
                continue
            y0, y1 = rows[0][1]
        # pixels a sheet point, the zoom included
        px = device_px if device_px is not None else (y1 - y0 + 1) / heights[top - 1]
        left = _marker_right(image, y0 + 2, _marker_column(image)) + 1
        split = left + round(RECT_LEFT * px * 0.95)
        rect = _ink_runs(image, split, split + round(60 * px), y0, y1)
        text = _ink_runs(image, left + 2, split - 2, y0, y1)
        if not rect or len(text) != case.lines:
            print(f"{case.name} at zoom {zoom}: rectangle {rect}, text lines {text}; left out")
            continue
        box_top = rect[0][0]
        baselines = [last + 1 for _, last in text]
        lines.append(
            "\t".join(
                [
                    case.name,
                    case.face,
                    case.style,
                    f"{case.size:g}",
                    str(zoom),
                    f"{px:.4f}",
                    str(box_top),
                    ",".join(map(str, baselines)),
                    f"{(baselines[0] - box_top) / px:.3f}",
                    f"{(baselines[-1] - baselines[0]) / px / (len(baselines) - 1):.3f}",
                ]
            )
        )
    return lines


def zooms(workbooks: list[str]) -> str:
    """The workbooks and their zooms for a method line, those of the same zooms together."""
    together: dict[tuple[int, ...], list[str]] = {}
    for workbook in workbooks:
        together.setdefault(WORKBOOKS[workbook][1], []).append(workbook)
    return "; ".join(
        f"{', '.join(books)} at zoom {' and '.join(map(str, zoom))}"
        for zoom, books in together.items()
    )


def method(workbooks: list[str], windows: bool) -> str:
    """A layout file's method line: how its views were taken and what is measured in them."""
    how = "window captures (view, capture_window)" if windows else "window captures"
    if any(w in SPACED for w in workbooks):
        return (
            f"{how}, {zooms(workbooks)}, each case's row second in its view, below a spacer row; "
            "device pixels of the view: the gridline above the row, column A's fill, the "
            "rectangle's first ink row and each line's baseline"
        )
    scale = "dpi / 72 x zoom / 100" if windows else "band pixels / row points"
    return (
        f"{how}, {zooms(workbooks)}, each case's row at the window's top; pixels from the "
        f"rectangle's top; points = pixels / ({scale})"
    )


def write() -> Path:
    from capture.edition import edition_line, excel_build

    lines = [
        line
        for workbook, zoom in VIEWS
        if workbook not in SPACED  # their own file (write_frame)
        if (_shots(workbook, zoom) / "heights.txt").exists()  # the views captured
        for line in measure(workbook, zoom)
    ]
    header = {
        "suite": "shape_lines (capture/shape_lines.py)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        "method": method(
            [
                w
                for w in WORKBOOKS
                if w not in SPACED
                and any((_shots(w, z) / "heights.txt").exists() for z in WORKBOOKS[w][1])
            ],
            windows=False,
        ),
    }
    head = [f"# {k}: {v}" for k, v in header.items()]
    OUTPUT.write_text("\n".join([*head, COLUMNS, *lines]) + "\n", encoding="utf-8")
    return OUTPUT


FRAME_OUT = ROOT / "tests" / "captures" / "shape_frame.layout.tsv"
FRAME_COLUMNS = (
    "case\tface\tstyle\tsize\tvariant\tzoom\tpx_per_pt\tgrid_px\tfill_px\trect_px\tbaselines_px"
)


def measure_frame(
    workbook: str,
    zoom: int,
    heights: list[float],
    pictures: dict[int, Path],
    device_px: float | None = None,
) -> list[str]:
    """Each case of a spaced workbook: in device pixels of its view, the gridline above its row
    (first and last pixel row that is neither white nor ink, in column B where the box holds no
    text), the first pixel row of column A's fill, the reference rectangle's first ink row, and
    the edge below each line's last ink row.

    ``pictures`` maps a case (from 1) to its view, the case's spacer row at the top.
    """
    from capture.screen_vertical import _bands, _marker_column, _marker_right, is_ink, read_png

    lines = []
    for k, case in enumerate(cases(workbook)):
        if k + 1 not in pictures:
            print(f"{case.name} at zoom {zoom}: not found whole in its view; left out")
            continue
        image = read_png(pictures[k + 1])
        bands = _bands(image)
        if len(bands) < 2:
            print(f"{case.name} at zoom {zoom}: {len(bands)} bands; left out")
            continue
        y0, y1 = bands[1]  # the case's row, below its spacer
        row = sheet_row(workbook, k)
        px = device_px if device_px is not None else (y1 - y0 + 1) / heights[row - 1]
        left = _marker_right(image, y0 + 2, _marker_column(image)) + 1
        split = left + round(RECT_LEFT * px * 0.95)
        rect = _ink_runs(image, split, split + round(60 * px), y0 - 4, y1)
        text = _ink_runs(image, left + 2, split - 2, y0, y1)
        grid_x = left + round(200 * px)
        grid = [
            y
            for y in range(bands[0][1] + 1 - 2, y0 + 4)
            if sum(
                1
                for x in (grid_x, grid_x + 3, grid_x + 6)
                if min(image.rgb(x, y)) < 245 and not is_ink(image.rgb(x, y))
            )
            >= 2
        ]
        if not rect or len(text) != case.lines or not grid:
            print(f"{case.name} at zoom {zoom}: rectangle {rect}, lines {len(text)}, grid {grid}")
            continue
        lines.append(
            "\t".join(
                [
                    case.name,
                    case.face,
                    case.style,
                    f"{case.size:g}",
                    case.variant or "-",
                    str(zoom),
                    f"{px:.4f}",
                    f"{grid[0]},{grid[-1]}",
                    str(y0),
                    str(rect[0][0]),
                    ",".join(str(last + 1) for _, last in text),
                ]
            )
        )
    return lines


def write_frame() -> Path:
    """The Mac's frame file from the run's pictures."""
    from capture.edition import edition_line, excel_build

    lines = []
    for workbook, zoom in VIEWS:
        if workbook not in SPACED or not (_shots(workbook, zoom) / "heights.txt").exists():
            continue
        folder = _shots(workbook, zoom)
        heights = [float(h) for h in (folder / "heights.txt").read_text().strip().split(",")]
        # every view saved: measure_frame finds the case's row as its view's second band
        pictures = {
            k: folder / f"top_{k:03d}.png"
            for k in range(1, len(cases(workbook)) + 1)
            if (folder / f"top_{k:03d}.png").exists()
        }
        lines += measure_frame(workbook, zoom, heights, pictures)
    header = {
        "suite": "shape_frame (capture/shape_lines.py)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        "method": method(list(SPACED), windows=False),
    }
    head = [f"# {k}: {v}" for k, v in header.items()]
    FRAME_OUT.write_text("\n".join([*head, FRAME_COLUMNS, *lines]) + "\n", encoding="utf-8")
    return FRAME_OUT


def main(argv: list[str]) -> None:
    action, *rest = checked(argv, __doc__, ("build", "run", "read"))
    if action == "build":
        directory = Path(rest[0]) if rest else ROOT / "capture" / "build" / "shape_lines_books"
        for workbook in WORKBOOKS:
            print(build(workbook, directory))
        return
    if action == "run":
        chosen = rest or ["small", "large", "huge", "rest"]  # the Mac's
        for workbook, zoom in VIEWS:
            if workbook in chosen:
                capture_workbook(workbook, zoom)
    if any(w in SPACED for w in rest):
        print(write_frame())
        return
    print(write())


if __name__ == "__main__":
    main(sys.argv[1:])


FAR_CELL = "AZ1"  # the active cell, off the pictures


def job_steps(workbook: str) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job: each row at the top of a view, at each zoom."""
    n = len(cases(workbook))
    last_row = sheet_row(workbook, n - 1)
    steps: list[dict[str, Any]] = [
        {"op": "open"},
        {"op": "read", "id": "heights", "range": f"lines!A1:A{last_row}", "props": ["row_height"]},
    ]
    for zoom in WORKBOOKS[workbook][1]:
        for top in range(1, n + 1):
            steps.append({
                "op": "view", "id": f"view_z{zoom}_r{top}", "sheet": "lines", "zoom": zoom,
                "select": FAR_CELL, "scroll_row": view_row(workbook, top - 1), "scroll_column": 1,
            })  # fmt: skip
            steps.append({
                "op": "capture_window", "id": f"shot_z{zoom}_r{top}",
                "name": f"shape_lines_{workbook}_z{zoom}_r{top:03d}.png",
            })  # fmt: skip
    steps.append({"op": "close", "save": False})
    return steps


WINDOWS_OUT = ROOT / "tests" / "captures" / "windows" / "shape_lines.layout.tsv"


def read_job(result: Path, outcome: dict[str, Any], group: str = "shape_lines") -> Path:
    """The Windows layout file of a job's result (``capture/job.py read``)."""
    from capture.job import _results
    from capture.screen_windows import _first_row

    by_file = {wb["file"]: wb for wb in outcome["workbooks"]}
    lines: list[str] = []
    for workbook, zoom in VIEWS:
        if workbook not in JOB_WORKBOOKS[group]:
            continue
        if workbook in SPACED:
            lines += _windows_frame(workbook, zoom, result, _results(by_file[file_name(workbook)]))
            continue
        steps = _results(by_file[file_name(workbook)])
        heights = [float(row[0]) for row in steps["heights"]["row_height"]]
        pictures, device_px = {}, None
        for top in range(1, len(cases(workbook)) + 1):
            seen, shot = steps[f"view_z{zoom}_r{top}"], steps[f"shot_z{zoom}_r{top}"]
            if float(seen["zoom"]) != zoom:
                sys.exit(f"{workbook}: zoom {seen['zoom']} where {zoom} was asked")
            if _first_row(seen["visible_range"]) != top:
                print(f"{workbook} z{zoom}: row {top} not at the top ({seen['visible_range']})")
                continue
            device_px = float(shot["dpi"]) / 72 * zoom / 100
            pictures[top] = result / "artifacts" / shot["artifact"]
        lines += measure_pictures(workbook, zoom, heights, pictures, device_px)
    header = {
        "suite": f"{group} (capture/shape_lines.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": f"{group}.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": method(list(JOB_WORKBOOKS[group]), windows=True),
    }
    head = [f"# {k}: {v}" for k, v in header.items()]
    out = WINDOWS_OUT.with_name(f"{group}.layout.tsv")
    columns = FRAME_COLUMNS if any(w in SPACED for w in JOB_WORKBOOKS[group]) else COLUMNS
    out.write_text("\n".join([*head, columns, *lines]) + "\n", encoding="utf-8")
    return out


def _windows_frame(workbook: str, zoom: int, result: Path, steps: dict[str, Any]) -> list[str]:
    """A spaced workbook's lines from a Windows job's views (``measure_frame``)."""
    from capture.screen_windows import _first_row

    heights = [float(row[0]) for row in steps["heights"]["row_height"]]
    pictures, device_px = {}, 0.0
    for k in range(1, len(cases(workbook)) + 1):
        seen, shot = steps[f"view_z{zoom}_r{k}"], steps[f"shot_z{zoom}_r{k}"]
        if float(seen["zoom"]) != zoom:
            sys.exit(f"{workbook}: zoom {seen['zoom']} where {zoom} was asked")
        if _first_row(seen["visible_range"]) != view_row(workbook, k - 1):
            print(f"{workbook} z{zoom}: case {k} not at its place ({seen['visible_range']})")
            continue
        device_px = float(shot["dpi"]) / 72 * zoom / 100
        pictures[k] = result / "artifacts" / shot["artifact"]
    return measure_frame(workbook, zoom, heights, pictures, device_px)
