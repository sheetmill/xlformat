"""Where Excel for Mac draws the lines of a text box, from the screen.

    uv run python -m capture.shape_lines build DIR     # the workbooks, without Excel
    uv run python -m capture.shape_lines run           # drives Excel for Mac, then reads
    uv run python -m capture.shape_lines read          # measure the saved captures again

One row a case, column A filled magenta and cyan in turn (each row's band on screen, as
``capture/screen_vertical.py`` reads them). In column B a text box anchored at the row's top:
insets of 0, unwrapped, anchored at the top, no fill and no line, holding two paragraphs of
``HHH`` in the case's face, style and size; beside it, at the same top, a black rectangle with no
text, whose top is where Excel draws the box's top. The run opens each workbook at each of its
zooms (``small``, 6 to 18 points, at 400 and 100; ``large``, 24 and 36, at 200 and 100;
``huge``, 72, at 100), scrolls each row to the top and
captures Excel's window. In each row the rectangle's first ink row is the box's top, and the edge
below each line's last ink row (the H stems' bottom) its baseline: the first baseline below the
box's top and the pitch of the two lines, in points, the pixels divided by the row's band height
in pixels over its height in points (the zoom and the display's scale both in it).

The run needs the display on and Excel in front, with no workbook open; it closes each workbook
without saving. No clipboard. Writes ``tests/captures/shape_lines.layout.tsv``; the captures stay
in ``capture/build/shape_lines/``.
"""

from __future__ import annotations

import math
import sys
import zipfile
from dataclasses import dataclass
from pathlib import Path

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
}
VIEWS = [(workbook, zoom) for workbook, (_, zooms) in WORKBOOKS.items() for zoom in zooms]
TEXT = "HHH"
RECT_LEFT = 340.0  # points right of the box's left: past the widest text
COLUMNS = "case\tface\tstyle\tsize\tzoom\tpx_per_pt\ttop_px\tbaselines_px\tfirst_baseline\tpitch"


@dataclass(frozen=True, slots=True)
class Case:
    face: str
    style: str
    size: float

    @property
    def name(self) -> str:
        return f"{self.face.replace(' ', '')}-{self.style}-{self.size:g}"

    @property
    def row_height(self) -> float:
        """Room for the two lines and a margin, at most Excel's 409 points."""
        return float(min(409, math.ceil(self.size * 3.2) + 6))


def cases(workbook: str) -> list[Case]:
    sizes, _ = WORKBOOKS[workbook]
    found = [Case(face, "regular", size) for face in FACES for size in sizes]
    if workbook == "small":
        found += [Case(face, "bold", 11) for face in FACES]
    return found


def file_name(workbook: str) -> str:
    return f"shape_lines_{workbook}.xlsx"


def _anchor(k: int, left: float, width: float, height: float, body: str) -> str:
    cx, cy = round(width * EMU), round(height * EMU)
    return (
        f"<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>{round(left * EMU)}"
        f"</xdr:colOff><xdr:row>{k}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
        f'<xdr:ext cx="{cx}" cy="{cy}"/>{body}<xdr:clientData/></xdr:oneCellAnchor>'
    )


def _shapes(k: int, case: Case) -> str:
    run = Run(TEXT, case.face, case.size, case.style)
    paragraphs = "".join(f"<a:p>{_run_xml(run)}</a:p>" for _ in range(2))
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
    return _anchor(k, 0, 320, height, box) + _anchor(k, RECT_LEFT, 20, 6, rect)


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
        color = "FF00FF" if k % 2 == 0 else "00FFFF"
        ws.cell(k + 1, 1).fill = PatternFill("solid", fgColor=color)
        ws.row_dimensions[k + 1].height = case.row_height
    wb.save(path)
    shapes = "".join(_shapes(k, c) for k, c in enumerate(found))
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
        heights = _request("heights", name, str(len(found)), seconds=120.0)
        (folder / "heights.txt").write_text(heights + "\n", encoding="utf-8")
        window = _window_id(name.removesuffix(".xlsx"))
        points = [float(h) for h in heights.split(",")]
        scale = None  # pixels a point, from the first view's first row
        missed = []
        for top in range(1, len(found) + 1):
            if _request("scroll", name, str(top)) != str(top):
                sys.exit(f"row {top} could not be scrolled to the top")
            shot = folder / f"top_{top:03d}.png"
            _capture(window, shot)
            rows = rows_in_view(read_png(shot), top, points, scale)
            if not rows or rows[0][0] != top:
                missed.append(top)  # measure() skips it and says so
                continue
            if scale is None:
                first, last = rows[0][1]
                scale = (last - first + 1) / points[0]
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
    """Each case's line: the box's top, the two baselines, and their distances in points."""
    from capture.screen_vertical import _marker_column, _marker_right, read_png, rows_in_view

    folder = _shots(workbook, zoom)
    heights = [float(h) for h in (folder / "heights.txt").read_text().strip().split(",")]
    lines = []
    missed_file = folder / "missed.txt"
    missed = set(map(int, missed_file.read_text().split())) if missed_file.exists() else set()
    scale: float | None = None  # pixels a point, from the first view measured
    for top, case in enumerate(cases(workbook), start=1):
        if top in missed:
            print(f"{case.name}: row {top} was not found whole in its view; left out")
            continue
        image = read_png(folder / f"top_{top:03d}.png")
        if scale is None:
            first, last = rows_in_view(image, top, heights)[0][1]
            scale = (last - first + 1) / heights[top - 1]
        rows = rows_in_view(image, top, heights, scale)
        if not rows or rows[0][0] != top:
            print(f"{case.name}: row {top} not matched in its view; left out")
            continue
        y0, y1 = rows[0][1]
        px = (y1 - y0 + 1) / heights[top - 1]  # pixels a sheet point, the zoom included
        left = _marker_right(image, y0 + 2, _marker_column(image)) + 1
        split = left + round(RECT_LEFT * px * 0.95)
        rect = _ink_runs(image, split, split + round(60 * px), y0, y1)
        text = _ink_runs(image, left + 2, split - 2, y0, y1)
        if not rect or len(text) != 2:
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
                    f"{(baselines[1] - baselines[0]) / px:.3f}",
                ]
            )
        )
    return lines


def write() -> Path:
    from capture.edition import edition_line, excel_build

    lines = [line for workbook, zoom in VIEWS for line in measure(workbook, zoom)]
    header = {
        "suite": "shape_lines (capture/shape_lines.py)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        "method": "window captures at zoom 400 (6 to 18 points) or 200 (24, 36), and 100; "
        "pixels from the rectangle's top; points = pixels / (band pixels / row points)",
    }
    head = [f"# {k}: {v}" for k, v in header.items()]
    OUTPUT.write_text("\n".join([*head, COLUMNS, *lines]) + "\n", encoding="utf-8")
    return OUTPUT


def main(argv: list[str]) -> None:
    action, *rest = checked(argv, __doc__, ("build", "run", "read"))
    if action == "build":
        directory = Path(rest[0]) if rest else ROOT / "capture" / "build" / "shape_lines_books"
        for workbook in WORKBOOKS:
            print(build(workbook, directory))
        return
    if action == "run":
        for workbook, zoom in VIEWS:
            capture_workbook(workbook, zoom)
    print(write())


if __name__ == "__main__":
    main(sys.argv[1:])
