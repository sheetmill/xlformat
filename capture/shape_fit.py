"""Text in shapes: the size Excel gives a text box that fits its text, on both platforms.

    uv run python -m capture.shape_fit build DIR       # the workbooks, without Excel
    uv run python -m capture.shape_fit run             # drives Excel for Mac
    uv run python -m capture.shape_fit pairs           # drives Excel for Mac: kerning pairs
    uv run python -m capture.shape_fit rest            # drives Excel for Mac: 19 more faces
    uv run python -m capture.shape_fit pairs_more      # drives Excel for Mac: more kerning pairs
    uv run python -m capture.shape_fit italic          # drives Excel for Mac: italic lines
    uv run python -m capture.shape_fit pairs_part GROUP  # drives Excel for Mac: one workbook
    uv run python -m capture.shape_fit pairs_join      # the parts' layout file
    uv run python -m capture.job write shape_fit JOB_ID OUT_DIR      # the Windows job
    uv run python -m capture.job read shape_fit JOB_DIR RESULT_DIR

Each case is one text box (DrawingML ``xdr:sp`` with ``txBox="1"``, no fill, no line) whose body
has insets of 0 and ``<a:spAutoFit/>`` ("resize shape to fit text"), written at a size it does not
fit (72 by 36 points). Unwrapped (``wrap="none"``), the box Excel fits is the text's width and
its lines' height; wrapped (``wrap="square"``, the ``break`` cases), the width stays and the
height counts the lines. One workbook per group of cases (:data:`GROUPS`), each in two forms:
``open``, opened and saved as an xlsx copy, and on the Mac ``fit``, every box's "resize shape to
fit text" set again through AppleScript before saving (``capture/shape_fit.applescript``). The
copy's drawing gives each box's ``a:ext`` in EMUs (12,700 a point). Cases:

- ``width``: the paragraph ``LONG`` and twenty ``e`` in each face of :data:`FACES`, regular, bold
  and italic, at each size of :data:`SIZES`;
- ``kern``: kerning pairs with no ``kern`` attribute, ``kern="1200"`` and ``kern="0"``;
- ``break``: a wrapped box exactly as wide as a line's words, a tenth of a point more or less,
  with a word after them or none: whether the space at a break takes room;
- ``height``: 1, 2 and 10 lines (paragraphs) in each face at each size, regular, and bold at
  11 points; a line of two sizes; line spacing of 150% and paragraph spacing of 18 points.

``pairs``: for Calibri, Aptos, Arial and Times New Roman, regular and bold, one workbook each:
every pair of :data:`PAIR_CHARS` (letters and punctuation, the space among them) but two spaces,
at 100 points with ``kern="1200"`` and without, and two longer texts both ways, fitted on the
Mac; writes ``tests/captures/shape_kern.layout.tsv.gz``.

``rest``: one and ten lines in the other 19 faces of the Mac's tables at twelve sizes, fitted on
the Mac; writes ``tests/captures/shape_fit_rest.layout.tsv``.

``pairs_more``: ``pairs`` for Aptos Narrow and Arial Narrow, regular and bold, and for its four
faces in italic and bold italic; writes ``tests/captures/shape_kern_more.layout.tsv.gz``.
``italic``: one and ten lines in the eight faces, italic and bold italic, at the twelve sizes of
``rest``; writes ``tests/captures/shape_fit_italic.layout.tsv``.

``pairs_chart`` (``pairs_part`` for each workbook of :data:`MAC_CHART_GROUPS`, one Excel run
each, then ``pairs_join``): the pairs with a digit or one of ``+%$/`` in the twenty faces and
styles of ``pairs`` and ``pairs_more``, and every pair of the letters, punctuation, digits and
``+%$/`` in Cambria, Tahoma, Verdana, Georgia and Courier New, regular and bold; writes
``tests/captures/shape_kern_chart.layout.tsv.gz``.

Writes ``tests/captures/shape_fit.layout.tsv`` (Mac) and ``tests/captures/windows/
shape_fit.layout.tsv``: per case and form, the box's width and height in points as stored.
"""

from __future__ import annotations

import json
import re
import sys
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape

from capture.cli import checked

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = Path(__file__).with_name("shape_fit.applescript")
OPEN_SCRIPT = Path(__file__).with_name("note_box.applescript")
MAC_OUT = ROOT / "tests" / "captures" / "shape_fit.layout.tsv"
WINDOWS_OUT = ROOT / "tests" / "captures" / "windows" / "shape_fit.layout.tsv"
EMU = 12700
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
WINDOWS_ONLY = ("MS Sans Serif", "Courier")
SIZES = (6, 7.5, 9, 10, 11, 12, 14, 18, 24, 36, 72)
STYLES = ("regular", "bold", "italic")
LONG = "THE LAZY BROWN FOX HIDES UNDER THE WIDE OAK TREE BY THE RIVER"
PAIRS = "AV To WA Ty LT Yo"
COLUMNS = "case\tgroup\tform\tface\tstyle\tsize\tkern\twrap_width\ttext\twidth\theight"
START = (72.0, 36.0)  # the size each box is written at, in points


@dataclass(frozen=True, slots=True)
class Run:
    """A run of text in one font."""

    text: str
    face: str
    size: float
    style: str = "regular"
    kern: float | None = None


@dataclass(frozen=True, slots=True)
class Case:
    """One text box: its paragraphs of runs, its wrap width (None: unwrapped), its spacing."""

    name: str
    paragraphs: tuple[tuple[Run, ...], ...]
    wrap_width: float | None = None
    spacing: str = ""  # an a:pPr child: line spacing or space before

    @property
    def first(self) -> Run:
        return self.paragraphs[0][0]

    @property
    def text(self) -> str:
        return "|".join("".join(r.text for r in p) for p in self.paragraphs)


def _label(face: str, style: str, size: float) -> str:
    return f"{face.replace(' ', '')}-{style.replace(' ', '')}-{size:g}"


def _units_width(text: str, face: str, size: float, style: str = "regular") -> float:
    """The width of ``text`` in the units the Mac's tables hold, unrounded (for the break cases)."""
    from xlformat._measure import _mac_face

    e, units = _mac_face(face, style)
    return sum(units[c] for c in text) * size / e


def width_cases() -> list[Case]:
    cases = []
    for face in FACES:
        for size in SIZES:
            for style in STYLES:
                label = _label(face, style, size)
                cases.append(Case(f"long-{label}", ((Run(LONG, face, size, style),),)))
            cases.append(
                Case(f"e20-{_label(face, 'regular', size)}", ((Run("e" * 20, face, size),),))
            )
    cases.extend(
        Case(f"long-{_label(face, 'regular', size)}", ((Run(LONG, face, size),),))
        for face in WINDOWS_ONLY
        for size in (9, 11, 14)
    )
    return cases


def kern_cases() -> list[Case]:
    cases = []
    for face in ("Calibri", "Arial", "Times New Roman"):
        for size in (9, 11, 12, 14, 24):
            for kern in (None, 12.0, 0.0):
                tag = "none" if kern is None else f"{kern:g}"
                name = f"kern{tag}-{_label(face, 'regular', size)}"
                cases.append(Case(name, ((Run(PAIRS, face, size, kern=kern),),)))
    return cases


def break_cases() -> list[Case]:
    """A wrapped box as wide as the first words, a tenth of a point either side, with and
    without a word after them."""
    cases = []
    for face, size, words in (
        ("Times New Roman", 14, "HIDES UNDER THE WIDE OAK"),
        ("Calibri", 11, "THE LAZY BROWN FOX HIDES UNDER"),
    ):
        exact = _units_width(words, face, size)
        for after in ("", " TREE"):
            for delta in (-0.1, 0.1):
                name = f"break{'-next' if after else ''}{delta:+g}-{_label(face, 'regular', size)}"
                run = Run(words + after, face, size)
                cases.append(Case(name, ((run,),), wrap_width=round(exact + delta, 4)))
    return cases


def height_cases() -> list[Case]:
    cases = []
    for face in FACES:
        for size in SIZES:
            for lines in (1, 2, 10):
                runs = tuple((Run("HELLO", face, size),) for _ in range(lines))
                cases.append(Case(f"lines{lines}-{_label(face, 'regular', size)}", runs))
        for lines in (1, 10):
            runs = tuple((Run("HELLO", face, 11, "bold"),) for _ in range(lines))
            cases.append(Case(f"lines{lines}-{_label(face, 'bold', 11)}", runs))
    for lines in (1, 3):
        mixed = tuple(
            (Run("HELLO ", "Calibri", 11), Run("WORLD", "Calibri", 20)) for _ in range(lines)
        )
        cases.append(Case(f"mixed{lines}-Calibri-11-20", mixed))
    ten = tuple((Run("HELLO", "Calibri", 11),) for _ in range(10))
    cases.append(
        Case(
            "lnspc150-lines10-Calibri-11",
            ten,
            spacing='<a:lnSpc><a:spcPct val="150000"/></a:lnSpc>',
        )
    )
    cases.append(
        Case(
            "spcbef18-lines10-Calibri-11",
            ten,
            spacing='<a:spcBef><a:spcPts val="1800"/></a:spcBef>',
        )
    )
    cases.append(
        Case(
            "lnspc18pt-lines10-Calibri-11", ten, spacing='<a:lnSpc><a:spcPts val="1800"/></a:lnSpc>'
        )
    )
    return cases


GROUPS = {"width": width_cases, "kern": kern_cases, "break": break_cases, "height": height_cases}

REST_SIZES = (6, 8, 9, 10, 11, 12, 14, 18, 20, 24, 36, 72)
REST_OUT = ROOT / "tests" / "captures" / "shape_fit_rest.layout.tsv"


def rest_cases() -> list[Case]:
    """One and ten lines in each of the Mac's other 19 faces at :data:`REST_SIZES`."""
    from capture.shape_lines import REST

    found = []
    for face in REST:
        for size in REST_SIZES:
            for lines in (1, 10):
                runs = tuple((Run("HELLO", face, size),) for _ in range(lines))
                found.append(Case(f"lines{lines}-{_label(face, 'regular', size)}", runs))
    return found


GROUPS["rest"] = rest_cases

PAIR_FACES = ("Calibri", "Aptos", "Arial", "Times New Roman")
PAIR_STYLES = ("regular", "bold")
PAIR_SIZE = 100.0
PAIR_CHARS = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz" + " .,;:'\"-()?!"
CHECKS = (LONG, 'AVATAR WAVY Typography: "LT, Yo, To." (Fly away!)')
PAIRS_OUT = ROOT / "tests" / "captures" / "shape_kern.layout.tsv.gz"


def pair_group(face: str, style: str) -> str:
    return f"pairs_{face.replace(' ', '').lower()}_{style.replace(' ', '')}"


def pair_cases(face: str, style: str) -> list[Case]:
    """Every pair of :data:`PAIR_CHARS` but two spaces, kerned (``kern="1200"``) and not, at
    :data:`PAIR_SIZE`; then each text of :data:`CHECKS` both ways."""
    found = []
    texts = [a + b for a in PAIR_CHARS for b in PAIR_CHARS if a + b != "  "]
    for k, text in enumerate([*texts, *CHECKS]):
        for kern in (12.0, None):
            tag = "kern12" if kern is not None else "kernnone"
            run = Run(text, face, PAIR_SIZE, style, kern)
            found.append(Case(f"{tag}-{k}", ((run,),)))
    return found


for _face in PAIR_FACES:
    for _style in PAIR_STYLES:
        GROUPS[pair_group(_face, _style)] = lambda f=_face, s=_style: pair_cases(f, s)

ITALIC_STYLES = ("italic", "bold italic")
PAIRS_MORE = (
    *((face, style) for face in ("Aptos Narrow", "Arial Narrow") for style in PAIR_STYLES),
    *((face, style) for face in PAIR_FACES for style in ITALIC_STYLES),
)
"""``pairs_more``: Excel's default body face (Aptos Narrow) and Arial Narrow, regular and bold,
and the four faces of ``pairs`` in italic and bold italic."""
PAIRS_MORE_OUT = ROOT / "tests" / "captures" / "shape_kern_more.layout.tsv.gz"
for _face, _style in PAIRS_MORE:
    GROUPS[pair_group(_face, _style)] = lambda f=_face, s=_style: pair_cases(f, s)


def italic_cases() -> list[Case]:
    """One and ten lines in each face of :data:`FACES`, italic and bold italic, at
    :data:`REST_SIZES`: the layout of italic lines."""
    return [
        Case(
            f"lines{lines}-{_label(face, style, size)}",
            tuple((Run("HELLO", face, size, style),) for _ in range(lines)),
        )
        for face in FACES
        for style in ITALIC_STYLES
        for size in REST_SIZES
        for lines in (1, 10)
    ]


GROUPS["italic"] = italic_cases
ITALIC_OUT = ROOT / "tests" / "captures" / "shape_fit_italic.layout.tsv"

NUMBER_CHARS = "0123456789+%$/"
"""``pairs_chart``: the characters of numbers as charts and cells write them, beyond
:data:`PAIR_CHARS` (which has the sign, the point, the comma, the parentheses and ``E``)."""
ALL_PAIR_CHARS = PAIR_CHARS + NUMBER_CHARS
NUMBER_CHECK = "Q1 2024: $1,234.56 (78%) -1.5E+09 +10/11/2024 1111 7.47"
CHART_FACES = ("Cambria", "Tahoma", "Verdana", "Georgia", "Courier New")
PAIRS_CHART_FACES = tuple((face, style) for face in CHART_FACES for style in PAIR_STYLES)
"""``pairs_chart``: every pair of :data:`ALL_PAIR_CHARS` in five more faces chart titles are
written in, regular and bold."""
PAIRS_CHART_DIGITS = (
    *((face, style) for face in PAIR_FACES for style in PAIR_STYLES),
    *PAIRS_MORE,
)
"""``pairs_chart``: the pairs with a character of :data:`NUMBER_CHARS` in every face and style
of ``pairs`` and ``pairs_more``."""
PAIRS_CHART_OUT = ROOT / "tests" / "captures" / "shape_kern_chart.layout.tsv.gz"
PAIRS_CHART_PARTS = ROOT / "capture" / "build" / "shape_kern_chart"


def digit_group(face: str, style: str) -> str:
    return f"digits_{face.replace(' ', '').lower()}_{style.replace(' ', '')}"


def pair_texts(face: str, style: str, digits: bool) -> list[str]:
    """The pairs of a ``pairs_chart`` workbook, then its check texts: with ``digits`` those with a
    character of :data:`NUMBER_CHARS`, else every pair of :data:`ALL_PAIR_CHARS` but two
    spaces."""
    chars = ALL_PAIR_CHARS
    texts = [
        a + b
        for a in chars
        for b in chars
        if a + b != "  " and (not digits or a in NUMBER_CHARS or b in NUMBER_CHARS)
    ]
    return [*texts, *((NUMBER_CHECK,) if digits else (*CHECKS, NUMBER_CHECK))]


def texts_cases(face: str, style: str, texts: list[str]) -> list[Case]:
    """Each text kerned (``kern="1200"``) and not, at :data:`PAIR_SIZE`."""
    found = []
    for k, text in enumerate(texts):
        for kern in (12.0, None):
            tag = "kern12" if kern is not None else "kernnone"
            found.append(Case(f"{tag}-{k}", ((Run(text, face, PAIR_SIZE, style, kern),),)))
    return found


for _face, _style in PAIRS_CHART_FACES:
    GROUPS[pair_group(_face, _style)] = lambda f=_face, s=_style: texts_cases(
        f, s, pair_texts(f, s, digits=False)
    )
for _face, _style in PAIRS_CHART_DIGITS:
    GROUPS[digit_group(_face, _style)] = lambda f=_face, s=_style: texts_cases(
        f, s, pair_texts(f, s, digits=True)
    )
CHART_GROUPS = (
    *(pair_group(f, s) for f, s in PAIRS_CHART_FACES),
    *(digit_group(f, s) for f, s in PAIRS_CHART_DIGITS),
)
"""The workbooks of ``pairs_chart`` on Windows, in the order of its layout file."""

QUARTERS = 4
"""On the Mac each face's workbook of every pair is split in four, so that each run of Excel for
Mac fits a quarter of the boxes: it fits a sheet of fewer boxes in much less than its share of
the time."""


def quarter_group(face: str, style: str, q: int) -> str:
    return f"{pair_group(face, style)}_{q}"


def _quarter(face: str, style: str, q: int) -> list[Case]:
    texts = pair_texts(face, style, digits=False)
    n = len(texts)
    return texts_cases(face, style, texts[q * n // QUARTERS : (q + 1) * n // QUARTERS])


for _face, _style in PAIRS_CHART_FACES:
    for _q in range(QUARTERS):
        GROUPS[quarter_group(_face, _style, _q)] = lambda f=_face, s=_style, q=_q: _quarter(f, s, q)
MAC_CHART_GROUPS = (
    *(quarter_group(f, s, q) for f, s in PAIRS_CHART_FACES for q in range(QUARTERS)),
    *(digit_group(f, s) for f, s in PAIRS_CHART_DIGITS),
)
"""The workbooks of ``pairs_chart`` on the Mac, in the order of its layout file."""


FIT_GROUPS = ("width", "kern", "break", "height")


def cases(group: str, platform: str) -> list[Case]:
    """A group's cases; the faces only Windows has, on Windows only."""
    found = GROUPS[group]()
    if platform == "mac" and group == "width":  # the Windows-only faces' runs
        found = [c for c in found if c.first.face not in WINDOWS_ONLY]
    return found


def _run_xml(run: Run) -> str:
    attrs = f'lang="en-US" sz="{round(run.size * 100)}"'
    if "bold" in run.style:
        attrs += ' b="1"'
    if "italic" in run.style:
        attrs += ' i="1"'
    if run.kern is not None:
        attrs += f' kern="{round(run.kern * 100)}"'
    face = escape(run.face, {'"': "&quot;"})
    return (
        f'<a:r><a:rPr {attrs}><a:solidFill><a:srgbClr val="000000"/></a:solidFill>'
        f'<a:latin typeface="{face}"/><a:cs typeface="{face}"/></a:rPr>'
        f"<a:t>{escape(run.text)}</a:t></a:r>"
    )


def _shape_xml(case: Case, k: int) -> str:
    width = case.wrap_width if case.wrap_width is not None else START[0]
    cx, cy = round(width * EMU), round(START[1] * EMU)
    wrap = "square" if case.wrap_width is not None else "none"
    ppr = f"<a:pPr>{case.spacing}</a:pPr>" if case.spacing else ""
    paragraphs = "".join(f"<a:p>{ppr}{''.join(map(_run_xml, p))}</a:p>" for p in case.paragraphs)
    return (
        f"<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff>"
        f"<xdr:row>{2 * k + 1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>"
        f'<xdr:ext cx="{cx}" cy="{cy}"/><xdr:sp macro="" textlink="">'
        f'<xdr:nvSpPr><xdr:cNvPr id="{k + 2}" name="{case.name}"/><xdr:cNvSpPr txBox="1"/>'
        f'</xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/>'
        f'</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/>'
        f'</a:ln></xdr:spPr><xdr:txBody><a:bodyPr wrap="{wrap}" lIns="0" tIns="0" rIns="0" '
        f'bIns="0" rtlCol="0" anchor="t"><a:spAutoFit/></a:bodyPr><a:lstStyle/>{paragraphs}'
        f"</xdr:txBody></xdr:sp><xdr:clientData/></xdr:oneCellAnchor>"
    )


DRAWING_NS = (
    'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
)


def file_name(group: str) -> str:
    return f"shape_fit_{group}.xlsx"


def copy_name(group: str, form: str) -> str:
    return f"shape_fit_{group}.{form}.saved.xlsx"


def build(group: str, platform: str, directory: Path) -> Path:
    """The workbook of one group: a sheet with the boxes in its drawing."""
    from openpyxl import Workbook

    directory.mkdir(parents=True, exist_ok=True)
    path = directory / file_name(group)
    wb = Workbook()
    wb.active.title = "shapes"
    wb.active["A1"] = "x"
    wb.save(path)
    shapes = "".join(_shape_xml(c, k) for k, c in enumerate(cases(group, platform)))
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
    types = parts["[Content_Types].xml"].decode("utf-8")
    types = types.replace(
        "</Types>",
        '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/'
        'vnd.openxmlformats-officedocument.drawing+xml"/></Types>',
    )
    parts["[Content_Types].xml"] = types.encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return path


def sizes(copy: Path) -> dict[str, tuple[float, float]]:
    """Each box's stored width and height in points, by name, from a saved copy."""
    with zipfile.ZipFile(copy) as z:
        names = [n for n in z.namelist() if re.fullmatch(r"xl/drawings/drawing\d+\.xml", n)]
        xml = "".join(z.read(n).decode("utf-8") for n in names)
    found = {}
    for sp in re.findall(r"<xdr:sp\b.*?</xdr:sp>", xml, flags=re.S):
        name = re.search(r'<xdr:cNvPr [^>]*name="([^"]+)"', sp)
        ext = re.search(r'<a:xfrm[^>]*>.*?<a:ext cx="(\d+)" cy="(\d+)"', sp, flags=re.S)
        if name and ext:
            found[name.group(1)] = (int(ext.group(1)) / EMU, int(ext.group(2)) / EMU)
    return found


def rows(group: str, form: str, platform: str, copy: Path) -> list[str]:
    """The layout lines of one saved copy."""
    stored = sizes(copy)
    lines = []
    for case in cases(group, platform):
        run = case.first
        width, height = stored[case.name]
        kern = "-" if run.kern is None else f"{run.kern:g}"
        wrap = "-" if case.wrap_width is None else f"{case.wrap_width:g}"
        lines.append(
            "\t".join(
                [
                    case.name,
                    group,
                    form,
                    run.face,
                    run.style,
                    f"{run.size:g}",
                    kern,
                    wrap,
                    case.text,
                    f"{width:.6g}",
                    f"{height:.6g}",
                ]
            )
        )
    return lines


def write_layout(path: Path, header: dict[str, str], lines: list[str]) -> Path:
    head = [f"# {k}: {v}" for k, v in header.items()]
    path.write_text("\n".join([*head, COLUMNS, *lines]) + "\n", encoding="utf-8")
    return path


def _excel(group: str, form: str) -> Path:
    """Build a group's workbook in Excel's container and have Excel save its copy; the copy."""
    from capture.build import WORKBOOK_DIR
    from capture.excel_watch import osascript_or_exit

    path = build(group, "mac", WORKBOOK_DIR / "shape_fit")
    copy = path.with_name(copy_name(group, form))
    copy.unlink(missing_ok=True)
    script = SCRIPT if form == "fit" else OPEN_SCRIPT
    proc = osascript_or_exit(str(script), str(path), str(copy), copy.name, seconds=3600.0)
    if proc.returncode != 0:
        sys.exit(f"osascript failed ({proc.returncode}):\n{proc.stderr}")
    print(f"{group} {form}: saved", flush=True)
    return copy


def _mac_header(method: str) -> dict[str, str]:
    from capture.edition import edition_line, excel_build

    return {
        "suite": "shape_fit (capture/shape_fit.py)",
        "platform": "mac",
        "excel_build": excel_build(),
        "edition": edition_line().removeprefix("# edition: "),
        "method": method,
    }


def run() -> Path:
    """Drive Excel for Mac over the fitting groups in both forms; the layout file."""
    lines: list[str] = []
    for group in FIT_GROUPS:
        for form in ("open", "fit"):
            lines += rows(group, form, "mac", _excel(group, form))
    method = (
        "text boxes with spAutoFit opened and saved as xlsx (open), and with resize shape to "
        "fit text set through AppleScript first (fit); a:ext read"
    )
    return write_layout(MAC_OUT, _mac_header(method), lines)


def rest() -> Path:
    """Drive Excel for Mac over the other faces' line heights, fitted; their layout file."""
    lines = rows("rest", "fit", "mac", _excel("rest", "fit"))
    method = "text boxes with resize shape to fit text set through AppleScript; a:ext read"
    header = _mac_header(method) | {"suite": "shape_fit_rest (capture/shape_fit.py rest)"}
    return write_layout(REST_OUT, header, lines)


def pairs(more: bool = False) -> Path:
    """Drive Excel for Mac over the kerning pairs, fitted; the gzipped layout file."""
    import gzip

    chosen = PAIRS_MORE if more else [(f, s) for f in PAIR_FACES for s in PAIR_STYLES]
    out_path, action = (PAIRS_MORE_OUT, "pairs_more") if more else (PAIRS_OUT, "pairs")
    suite = "shape_kern_more" if more else "shape_kern"
    lines: list[str] = []
    for face, style in chosen:
        group = pair_group(face, style)
        lines += rows(group, "fit", "mac", _excel(group, "fit"))
    method = (
        f"text boxes with resize shape to fit text set through AppleScript, each pair at "
        f"{PAIR_SIZE:g} points with kern=1200 and without; a:ext read"
    )
    header = _mac_header(method) | {"suite": f"{suite} (capture/shape_fit.py {action})"}
    head = [f"# {k}: {v}" for k, v in header.items()]
    text = "\n".join([*head, COLUMNS, *lines]) + "\n"
    with gzip.GzipFile(out_path, "wb", mtime=0) as out:
        out.write(text.encode("utf-8"))
    return out_path


_CHART_METHOD = (
    f"text boxes with resize shape to fit text set through AppleScript, each text at "
    f"{PAIR_SIZE:g} points with kern=1200 and without; a:ext read"
)


def pairs_part(group: str) -> Path:
    """Drive Excel for Mac over one workbook of ``pairs_chart``; its part of the layout file,
    under :data:`PAIRS_CHART_PARTS` (one run a workbook, so others may use Excel between)."""
    if group not in MAC_CHART_GROUPS:
        sys.exit(f"{group}: not a workbook of pairs_chart on the Mac")
    lines = rows(group, "fit", "mac", _excel(group, "fit"))
    header = _mac_header(_CHART_METHOD) | {
        "suite": "shape_kern_chart (capture/shape_fit.py pairs_part)"
    }
    PAIRS_CHART_PARTS.mkdir(parents=True, exist_ok=True)
    return write_layout(PAIRS_CHART_PARTS / f"{group}.layout.tsv", header, lines)


def join_layout(out_path: Path, parts: list[Path]) -> Path:
    """The parts' rows under the first part's header, gzipped; every header must agree."""
    import gzip

    head: list[str] | None = None
    lines: list[str] = []
    for part in parts:
        text = part.read_text(encoding="utf-8").splitlines()
        own = [line for line in text if line.startswith("#")]
        if head is None:
            head = own
        elif own != head:
            sys.exit(f"{part}: its header differs from {parts[0]}'s")
        body = [line for line in text if not line.startswith("#")]
        if body[0] != COLUMNS:
            sys.exit(f"{part}: unexpected columns")
        lines += body[1:]
    assert head is not None
    with gzip.GzipFile(out_path, "wb", mtime=0) as out:
        out.write(("\n".join([*head, COLUMNS, *lines]) + "\n").encode("utf-8"))
    return out_path


def pairs_join() -> Path:
    """``tests/captures/shape_kern_chart.layout.tsv.gz`` from the Mac's parts."""
    return join_layout(
        PAIRS_CHART_OUT, [PAIRS_CHART_PARTS / f"{g}.layout.tsv" for g in MAC_CHART_GROUPS]
    )


def italic() -> Path:
    """Drive Excel for Mac over the italic line heights, fitted; their layout file."""
    lines = rows("italic", "fit", "mac", _excel("italic", "fit"))
    method = "text boxes with resize shape to fit text set through AppleScript; a:ext read"
    header = _mac_header(method) | {"suite": "shape_fit_italic (capture/shape_fit.py italic)"}
    return write_layout(ITALIC_OUT, header, lines)


def job_steps(group: str) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job: opened and saved."""
    return [
        {"op": "open"},
        {"op": "save_as", "name": copy_name(group, "open"), "format": "xlsx"},
        {"op": "close", "save": False},
    ]


def read_job(result: Path, outcome: dict[str, Any]) -> Path:
    """The Windows layout file from a job's result (``capture/job.py read``)."""
    lines: list[str] = []
    for group in FIT_GROUPS:
        lines += rows(group, "open", "windows", result / "artifacts" / copy_name(group, "open"))
    header = {
        "suite": "shape_fit (capture/shape_fit.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": "shape_fit.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "text boxes with spAutoFit opened and saved as xlsx; a:ext read",
    }
    return write_layout(WINDOWS_OUT, header, lines)


def main(argv: list[str]) -> None:
    action, *args = checked(
        argv,
        __doc__,
        ("build", "run", "pairs", "rest", "pairs_more", "italic", "pairs_part", "pairs_join"),
    )
    if action == "build":
        directory = Path(args[0]) if args else ROOT / "capture" / "build" / "shape_fit"
        for group in GROUPS:
            print(build(group, "windows", directory))
    elif action == "run":
        print(run())
    elif action == "rest":
        print(rest())
    elif action == "italic":
        print(italic())
    elif action == "pairs_part":
        print(pairs_part(args[0]))
    elif action == "pairs_join":
        print(pairs_join())
    else:
        print(pairs(more=action == "pairs_more"))


if __name__ == "__main__":
    main(sys.argv[1:])


FITTED_GROUPS = (
    *FIT_GROUPS,
    "rest",
    *(pair_group(f, st) for f in PAIR_FACES for st in PAIR_STYLES),
)
"""The workbooks of the Windows job that fits every box (``capture/job.py``, group
``shape_fitted``)."""
WINDOWS_FITTED_OUT = ROOT / "tests" / "captures" / "windows" / "shape_fitted.layout.tsv"
WINDOWS_REST_OUT = ROOT / "tests" / "captures" / "windows" / "shape_fit_rest.layout.tsv"
WINDOWS_PAIRS_OUT = ROOT / "tests" / "captures" / "windows" / "shape_kern.layout.tsv.gz"


def fitted_steps(group: str) -> list[dict[str, Any]]:
    """A workbook's steps in the Windows job that fits every box (``fit_shapes``)."""
    return [
        {"op": "open"},
        {"op": "fit_shapes", "id": "fit"},
        {"op": "save_as", "name": copy_name(group, "fit"), "format": "xlsx"},
        {"op": "close", "save": False},
    ]


MORE_GROUPS = (*(pair_group(f, st) for f, st in PAIRS_MORE), "italic")
"""The workbooks of the Windows job ``shape_fitted_more`` (``capture/job.py``)."""
WINDOWS_PAIRS_MORE_OUT = WINDOWS_PAIRS_OUT.with_name("shape_kern_more.layout.tsv.gz")
WINDOWS_ITALIC_OUT = WINDOWS_PAIRS_OUT.with_name("shape_fit_italic.layout.tsv")


def read_fitted_more(result: Path, outcome: dict[str, Any]) -> list[Path]:
    """Windows' layout files of ``shape_fitted_more``, as the Mac's ``pairs_more``, ``italic``."""
    import gzip

    def copy(group: str) -> Path:
        return result / "artifacts" / copy_name(group, "fit")

    header = {
        "suite": "shape_fitted_more (capture/shape_fit.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": "shape_fitted_more.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "text boxes with resize shape to fit text set by fit_shapes, saved as xlsx; "
        "a:ext read",
    }
    italic_header = header | {"suite": "shape_fit_italic (capture/shape_fit.py)"}
    written = [
        write_layout(
            WINDOWS_ITALIC_OUT, italic_header, rows("italic", "fit", "windows", copy("italic"))
        )
    ]
    pair_lines = [
        line
        for face, style in PAIRS_MORE
        for line in rows(pair_group(face, style), "fit", "windows", copy(pair_group(face, style)))
    ]
    pair_header = header | {"suite": "shape_kern_more (capture/shape_fit.py)"}
    head = [f"# {k}: {v}" for k, v in pair_header.items()]
    with gzip.GzipFile(WINDOWS_PAIRS_MORE_OUT, "wb", mtime=0) as out:
        out.write(("\n".join([*head, COLUMNS, *pair_lines]) + "\n").encode("utf-8"))
    written.append(WINDOWS_PAIRS_MORE_OUT)
    return written


def read_fitted(result: Path, outcome: dict[str, Any]) -> list[Path]:
    """The Windows layout files of the fitting job: as the Mac's ``run``, ``rest`` and ``pairs``."""
    import gzip

    def copy(group: str) -> Path:
        return result / "artifacts" / copy_name(group, "fit")

    header = {
        "suite": "shape_fitted (capture/shape_fit.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": "shape_fitted.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "text boxes with resize shape to fit text set by fit_shapes, saved as xlsx; "
        "a:ext read",
    }
    lines = [line for g in FIT_GROUPS for line in rows(g, "fit", "windows", copy(g))]
    written = [write_layout(WINDOWS_FITTED_OUT, header, lines)]
    rest_header = header | {"suite": "shape_fit_rest (capture/shape_fit.py)"}
    written.append(
        write_layout(WINDOWS_REST_OUT, rest_header, rows("rest", "fit", "windows", copy("rest")))
    )
    pair_lines = [
        line
        for face in PAIR_FACES
        for style in PAIR_STYLES
        for line in rows(pair_group(face, style), "fit", "windows", copy(pair_group(face, style)))
    ]
    pair_header = header | {"suite": "shape_kern (capture/shape_fit.py)"}
    head = [f"# {k}: {v}" for k, v in pair_header.items()]
    with gzip.GzipFile(WINDOWS_PAIRS_OUT, "wb", mtime=0) as out:
        out.write(("\n".join([*head, COLUMNS, *pair_lines]) + "\n").encode("utf-8"))
    written.append(WINDOWS_PAIRS_OUT)
    return written


FACES_BOOK = "shape_fit_faces.xlsx"
"""A workbook with a cell in every face either platform's tables measure, so that the Windows
job's header lists each face's font files and their versions (``environment.fonts``)."""


def build_faces(directory: Path) -> Path:
    """:data:`FACES_BOOK`: one cell a face, in each of its four styles."""
    from openpyxl import Workbook
    from openpyxl.styles import Font

    import xlformat

    faces = sorted({*xlformat.measured_fonts(), *xlformat.measured_fonts(platform="windows")})
    wb = Workbook()
    ws = wb.active
    for row, face in enumerate(faces, start=1):
        for column, (bold, italic) in enumerate(
            ((False, False), (True, False), (False, True), (True, True)), start=1
        ):
            cell = ws.cell(row=row, column=column, value=face)
            cell.font = Font(name=face, size=11, bold=bold, italic=italic)
    directory.mkdir(parents=True, exist_ok=True)
    path = directory / FACES_BOOK
    wb.save(path)
    return path


WINDOWS_PAIRS_CHART_OUT = WINDOWS_PAIRS_OUT.with_name("shape_kern_chart.layout.tsv.gz")


def read_fitted_chart(result: Path, outcome: dict[str, Any]) -> list[Path]:
    """Windows' layout file of ``shape_fitted_chart``, as the Mac's ``pairs_chart``."""
    import gzip

    header = {
        "suite": "shape_kern_chart (capture/shape_fit.py)",
        "platform": "windows",
        "excel_build": outcome["header"]["environment"]["excel"]["build"],
        "job": "shape_fitted_chart.job.json",
        "job_id": outcome["header"]["job_id"],
        "job_header": json.dumps(outcome["header"], sort_keys=True),
        "method": "text boxes with resize shape to fit text set by fit_shapes, saved as xlsx; "
        "a:ext read",
    }
    lines = [
        line
        for group in CHART_GROUPS
        for line in rows(group, "fit", "windows", result / "artifacts" / copy_name(group, "fit"))
    ]
    head = [f"# {k}: {v}" for k, v in header.items()]
    with gzip.GzipFile(WINDOWS_PAIRS_CHART_OUT, "wb", mtime=0) as out:
        out.write(("\n".join([*head, COLUMNS, *lines]) + "\n").encode("utf-8"))
    return [WINDOWS_PAIRS_CHART_OUT]
