"""How wide Excel takes a chart's category labels when it decides whether they stay level.

    uv run --group capture python -m capture.chart_level build PATH   # the workbook alone
    uv run --group capture python -m capture.chart_level run          # drives Excel for Mac
    uv run python -m capture.chart_level predict      # capture/predictions/chart_level.tsv
    uv run python -m capture.chart_level score FILE [PLATFORM]  # mac (the default) or windows
    uv run python -m capture.chart_level write PDF BUILD EDITION  # the Mac's file from an export

Each case of :func:`cases` is a chart whose category labels are all as wide as its widest: a
column chart over text categories (every label the same text, digits and letters without a space
or a kerned pair), or a line chart over a date axis of consecutive days (``m/d/yyyy`` and
``mm/dd``, digits, and ``dddd``, names), the labels in one of :data:`FACES` at one of
:data:`SIZES`, the chart's width spread so that the labels' drawn width lies from 0.7 to 1.15
of their slot. The value axis is fixed (0 to 6 by 1) in Calibri 7; the title, ``c<k>x``, names
the chart's page in Excel's PDF export. pdfminer.six gives, per chart, whether a category label's
characters are upright (level) or turned, and the plot's inside width (the value gridlines'
length), at the scale the label characters' size shows.

Writes ``tests/captures/chart_level.layout.tsv`` (the Mac) and, through
``capture/windows_layouts.py`` (group ``chart_level``),
``tests/captures/windows/chart_level.layout.tsv``. The workbook is written inside Excel's
container and closed without saving; alerts are off while the script runs; the clipboard is not
used. CAPTURING.md section 2 item 164.
"""

from __future__ import annotations

import datetime as dt
import math
import random
import shutil
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from capture.build import BUILD_DIR, WORKBOOK_DIR
from capture.cli import checked

ROOT = Path(__file__).resolve().parents[1]
OUTPUT = ROOT / "tests" / "captures" / "chart_level.layout.tsv"
WORKBOOK = WORKBOOK_DIR / "chart_level.xlsx"
EXPORT = WORKBOOK_DIR / "chart_level.pdf"
SCRIPT = Path(__file__).with_name("pdf_export.applescript")
PREDICTIONS = ROOT / "capture" / "predictions" / "chart_level.tsv"
FACES = (
    "Aptos Narrow", "Calibri", "Arial", "Times New Roman", "Verdana", "Georgia", "Courier New",
    "Tahoma",
)  # fmt: skip
SIZES = (8.0, 10.0, 12.0, 14.0, 16.0, 20.0)
DATE_FORMATS = ("m/d/yyyy", "mm/dd", "dddd")
HEIGHT = 300.0
PART = 50  # charts per workbook of the Windows job
PARTS = 16
COLUMNS = "k\tkind\tface\tsize\tcount\twidth\tlabel\tformat\tangle\tinside\tscale\tlevel"
FIRST_DAY = dt.date(2024, 10, 10)  # its next days are all two-digit months and days


@dataclass(frozen=True, slots=True)
class Case:
    """A chart: its kind (``text`` or ``date``), face, size, categories, width, label."""

    kind: str
    face: str
    size: float
    count: int
    width: float
    label: str  # the text categories' label; for dates the widest label the format writes
    date_format: str = ""


def drawn(text: str, face: str, size: float, platform: str = "windows") -> float:
    import xlformat

    return xlformat.text_width(text, (face, size), platform=platform, layout="drawing")


def kern_free(text: str, face: str) -> bool:
    import xlformat

    font = xlformat.Font(face, 20.0)
    plain = xlformat.text_width(text, font, platform="windows", layout="drawing")
    kerned = xlformat.text_width(text, font, platform="windows", layout="drawing", kerning=12)
    return plain == kerned


def date_labels(fmt: str, count: int) -> list[str]:
    import xlformat

    days = [FIRST_DAY + dt.timedelta(days=i) for i in range(count)]
    return [str(xlformat.format_value(d, fmt)) for d in days]


def _inside(width: float) -> float:
    """A rough plot inside width for a chart this wide, to aim the cases (measured after)."""
    return width - 50.0


def cases() -> list[Case]:
    """768 charts: text labels of 0 to all digits, dates in three formats."""
    rng = random.Random(164)
    found: list[Case] = []
    letters = "xnoeuacs"
    for face in FACES:
        for size in SIZES:
            for j in range(13):
                length = rng.randint(3, 8)
                digits = length if j == 0 else 0 if j == 1 else rng.randint(0, length)
                for _ in range(20):
                    chars = [rng.choice("0123456789") for _ in range(digits)]
                    chars += [rng.choice(letters) for _ in range(length - digits)]
                    rng.shuffle(chars)
                    label = "".join(chars)
                    if kern_free(label, face):
                        break
                else:
                    continue
                w = drawn(label, face, size)
                count = rng.randint(4, 12)
                ratio = rng.uniform(0.7, 1.15)
                width = min(600.0, max(160.0, w / ratio * count + 50.0))
                found.append(Case("text", face, size, count, round(width, 1), label))
            for fmt in DATE_FORMATS:
                count = rng.randint(4, 10)
                w = max(drawn(t, face, size) for t in date_labels(fmt, count))
                ratio = rng.uniform(0.7, 1.15)
                width = min(600.0, max(160.0, w / ratio * count + 50.0))
                label = max(date_labels(fmt, count), key=lambda t: drawn(t, face, size))
                found.append(Case("date", face, size, count, round(width, 1), label, fmt))
    return found


def _font(face: str, size: float) -> Any:
    from openpyxl.chart.text import RichText
    from openpyxl.drawing.text import CharacterProperties, Font, Paragraph, ParagraphProperties

    props = CharacterProperties(latin=Font(typeface=face), sz=round(size * 100))
    paragraph = Paragraph(pPr=ParagraphProperties(defRPr=props), endParaRPr=props)
    paragraph.r = []
    return RichText(p=[paragraph])


def _title(text: str) -> Any:
    """A title of ``text`` in Calibri 7, smaller than any category label."""
    from openpyxl.chart.text import RichText, Text
    from openpyxl.chart.title import Title
    from openpyxl.drawing.text import CharacterProperties, Font, Paragraph, RegularTextRun

    props = CharacterProperties(latin=Font(typeface="Calibri"), sz=700, b=False)
    run = RegularTextRun(rPr=props, t=text)
    return Title(tx=Text(rich=RichText(p=[Paragraph(r=[run])])), overlay=False)


def build(path: Path = WORKBOOK, part: int | None = None) -> Path:
    """The data on the first sheet, then one sheet per chart; with ``part`` that :data:`PART`."""
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, LineChart, Reference
    from openpyxl.chart.axis import DateAxis
    from openpyxl.chart.data_source import NumFmt

    wb = Workbook()
    ws = wb.active
    ws.title = "data"
    for k, case in enumerate(cases()):
        if part is not None and k // PART != part:
            continue
        column = 2 * (k % 50) + 1
        top = 13 * (k // 50) + 1
        for i in range(case.count):
            if case.kind == "text":
                ws.cell(row=top + i, column=column, value=case.label)
            else:
                cell = ws.cell(row=top + i, column=column, value=FIRST_DAY + dt.timedelta(days=i))
                cell.number_format = case.date_format
            ws.cell(row=top + i, column=column + 1, value=5)
        chart = LineChart() if case.kind == "date" else BarChart()
        if case.kind == "text":
            chart.type = "col"
            chart.grouping = "clustered"
        chart.legend = None
        chart.title = _title(f"c{k}x")
        last = top + case.count - 1
        chart.add_data(Reference(ws, min_col=column + 1, min_row=top, max_row=last))
        chart.set_categories(Reference(ws, min_col=column, min_row=top, max_row=last))
        if case.kind == "date":
            chart.x_axis = DateAxis(crossAx=100)
            chart.x_axis.number_format = case.date_format
            chart.x_axis.numFmt = NumFmt(formatCode=case.date_format, sourceLinked=False)
            chart.x_axis.majorTimeUnit = "days"
            chart.x_axis.baseTimeUnit = "days"
            chart.x_axis.majorUnit = 1
            chart.y_axis.crossAx = 500
        chart.x_axis.delete = False
        chart.y_axis.delete = False
        chart.x_axis.txPr = _font(case.face, case.size)
        chart.y_axis.txPr = _font("Calibri", 7.0)
        chart.y_axis.scaling.min, chart.y_axis.scaling.max, chart.y_axis.majorUnit = 0, 6, 1
        chart.width, chart.height = case.width / 72 * 2.54, HEIGHT / 72 * 2.54  # in cm
        sheet = wb.create_sheet(f"c{k}")
        sheet.add_chart(chart, "A1")
        sheet.print_area = "A1:Z30"
        sheet.page_setup.orientation = "landscape"
        sheet.page_setup.fitToWidth, sheet.page_setup.fitToHeight = 1, 1
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def read(*pdfs: Path) -> list[str]:
    """Per chart: the category labels' angle (degrees, 0 level), the plot's inside width in
    points and the export's scale."""
    import re

    from pdfminer.high_level import extract_pages
    from pdfminer.layout import LAParams, LTChar, LTCurve

    def walk(box: object, out: list[object]) -> None:
        out.append(box)
        if hasattr(box, "__iter__") and not isinstance(box, LTChar):
            for child in box:  # type: ignore[attr-defined]
                walk(child, out)

    every = cases()
    lines = {}
    for pdf in pdfs:
        for page in extract_pages(pdf, laparams=LAParams(char_margin=0.2, word_margin=0.05)):
            items: list[object] = []
            walk(page, items)
            chars = [c for c in items if isinstance(c, LTChar)]
            # a character's box is its font size high at the page's scale (upright); the title
            # and the value labels are the 7-point text, the category labels larger, a turned
            # label's box taller still; a label may hold "c1x", so only the title's text counts
            upright = [c for c in chars if abs(c.matrix[1]) < 1e-6]
            sizes = {round(c.size, 2) for c in upright}
            if len(sizes) < 2 and len(upright) == len(chars):
                continue  # the data sheet's pages: one size of text
            small = min(sizes)
            titled = [c for c in upright if c.size < small * 1.05]
            text = "".join(c.get_text() for c in sorted(titled, key=lambda c: (-c.y0, c.x0)))
            found = re.findall(r"c(\d+)x", text)
            if len(found) != 1:
                continue
            k = int(found[0])
            case = every[k]
            scale = small / 7.0
            labels = [c for c in chars if c not in titled]
            angles = {round(math.degrees(math.atan2(c.matrix[1], c.matrix[0]))) for c in labels}
            angle = max(angles, key=abs) if angles else 0
            # level labels share one baseline; Excel for Windows draws turned labels as outlines,
            # not text, so a page without them has its labels turned
            rise = max(c.y0 for c in labels) - min(c.y0 for c in labels) if labels else 0.0
            level = int(bool(labels) and angle == 0 and rise <= 0.3 * case.size * scale)
            rules = [
                (round(r.x0, 2), round(r.x1, 2))
                for r in items
                if isinstance(r, LTCurve) and abs(r.y1 - r.y0) < 0.6 and r.x1 - r.x0 > 20
            ]
            spans = [s for s in set(rules) if rules.count(s) >= 3]
            inside = max((x1 - x0 for x0, x1 in spans), default=float("nan")) / scale
            lines[k] = (
                f"{k}\t{case.kind}\t{case.face}\t{case.size:g}\t{case.count}\t{case.width:g}\t"
                f"{case.label}\t{case.date_format or '-'}\t{angle}\t{inside:.3f}\t{scale:.4f}\t"
                f"{level}"
            )
    missing = [k for k in range(len(every)) if k not in lines]
    if missing:
        print(f"charts not in the PDF: {missing[:20]} ({len(missing)})")
    return [lines[k] for k in sorted(lines)]


# --- the forms, frozen before the run ------------------------------------------------------------

FORMS = (
    "drawing", "pad_size", "pad_fixed", "digits_x1.2", "all_x1.15", "digits_11pt", "digits_normal",
)  # fmt: skip
"""How wide each form takes a label: the drawing width; each digit 0.115 x the size wider; each
digit 1.04 points wider; digits 1.2 times as wide; every character 1.15 times; each digit as wide
as the face's digit at 11 points; each digit as wide as the workbook's Normal font's (Calibri 11).
"""


def form_widths(label: str, face: str, size: float, platform: str) -> dict[str, float]:
    digits = sum(ch.isdigit() for ch in label)
    w = drawn(label, face, size, platform)
    own = sum(drawn(ch, face, size, platform) for ch in label if ch.isdigit())
    return {
        "drawing": w,
        "pad_size": w + digits * 0.115 * size,
        "pad_fixed": w + digits * 1.04,
        "digits_x1.2": w + 0.2 * own,
        "all_x1.15": 1.15 * w,
        "digits_11pt": w - own + digits * drawn("0", face, 11.0, platform),
        "digits_normal": w - own + digits * drawn("0", "Calibri", 11.0, platform),
    }


def predict() -> Path:
    """Each chart's widest label under every form, both platforms: frozen before the run."""
    head = "k\tplatform\t" + "\t".join(FORMS)
    lines = ["# predictions for chart_level, written before the run (capture/chart_level.py)"]
    lines.append("# rule: level when the form's width <= r x the slot (inside width / count), r")
    lines.append("# fitted per form and platform on the charts whose labels have no digit")
    lines.append(head)
    for k, case in enumerate(cases()):
        labels = [case.label] if case.kind == "text" else date_labels(case.date_format, case.count)
        for platform in ("mac", "windows"):
            widths = [form_widths(t, case.face, case.size, platform) for t in labels]
            best = {f: max(w[f] for w in widths) for f in FORMS}
            lines.append(f"{k}\t{platform}\t" + "\t".join(f"{best[f]:.4f}" for f in FORMS))
    PREDICTIONS.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return PREDICTIONS


def score(path: Path, platform: str) -> str:
    """Every figure of CAPTURING.md item 164 for one platform's layout file.

    1. As predicted: each form's ratio to the slot fitted on every label without a digit (text and
       ``dddd`` dates), then every label with a digit scored. 2. With the fit narrowed after the
       run to the text labels without a digit, each form scored on text labels with a digit, date
       labels with a digit, ``dddd`` dates and all dates. 3. A rule found after the run, not among
       the predictions: a date axis keeps its labels level while 1.2 times its first label's drawing
       width fits the slot, with no fitted ratio; and the same with the widest label.
    """

    def rows(p: Path) -> list[list[str]]:
        body = [x.split("\t") for x in p.read_text(encoding="utf-8").splitlines()]
        return [x for x in body if not x[0].startswith("#")][1:]

    want = {
        r[0]: dict(zip(FORMS, map(float, r[2:]), strict=True))
        for r in rows(PREDICTIONS)
        if r[1] == platform
    }
    got = [r for r in rows(path) if r[9] != "nan"]
    every = cases()

    def digits(r: list[str]) -> bool:
        return any(ch.isdigit() for ch in r[6])

    def ratio(r: list[str], form: str) -> float:
        return want[r[0]][form] / (float(r[9]) / int(r[4]))

    def fit(form: str, chosen: list[list[str]]) -> float:
        pairs = [(ratio(r, form), r[11] == "1") for r in chosen]
        return max(
            sorted({x for x, _ in pairs}), key=lambda c: sum((x <= c) == lv for x, lv in pairs)
        )

    def right(form: str, cut: float, chosen: list[list[str]]) -> str:
        return f"{sum((ratio(r, form) <= cut) == (r[11] == '1') for r in chosen)}/{len(chosen)}"

    out = ["1. as predicted (ratio fitted on every label without a digit):"]
    for form in FORMS:
        cut = fit(form, [r for r in got if not digits(r)])
        held = right(form, cut, [r for r in got if digits(r)])
        out.append(f"   {form:14} r={cut:.3f}  digit labels {held}")
    letters = [r for r in got if r[1] == "text" and not digits(r)]
    groups = {
        "text digit labels": [r for r in got if r[1] == "text" and digits(r)],
        "date digit labels": [r for r in got if r[1] == "date" and digits(r)],
        "dddd": [r for r in got if r[7] == "dddd"],
        "all dates": [r for r in got if r[1] == "date"],
    }
    out.append(f"2. ratio fitted on the {len(letters)} text labels without a digit:")
    for form in FORMS:
        cut = fit(form, letters)
        cells = "  ".join(f"{name} {right(form, cut, chosen)}" for name, chosen in groups.items())
        out.append(f"   {form:14} r={cut:.3f}  {cells}")
    out.append("3. found after the run: 1.2 x the first (or the widest) label's width <= the slot")
    first: dict[str, list[int]] = {}
    widest: dict[str, list[int]] = {}
    narrower = 0
    for r in groups["all dates"]:
        case = every[int(r[0])]
        labels = date_labels(case.date_format, case.count)
        widths = [drawn(t, case.face, case.size, platform) for t in labels]
        slot = float(r[9]) / int(r[4])
        level = r[11] == "1"
        narrower += widths[0] < max(widths)
        for table, w in ((first, widths[0]), (widest, max(widths))):
            table.setdefault(case.date_format, [0, 0])
            table[case.date_format][0] += (1.2 * w <= slot) == level
            table[case.date_format][1] += 1
    for name, table in (("first", first), ("widest", widest)):
        cells = "  ".join(f"{fmt} {a}/{n}" for fmt, (a, n) in table.items())
        total = sum(a for a, _ in table.values()), sum(n for _, n in table.values())
        out.append(f"   {name:7} {cells}  all {total[0]}/{total[1]}")
    out.append(f"   charts whose first label is narrower than the widest: {narrower}")
    return "\n".join(out)


def write(pdf: Path, build: str, edition: str) -> Path:
    """The Mac's layout file from an export and the build and edition of the Excel that made it."""
    lines = read(pdf)
    head = [
        "# suite: chart_level (capture/chart_level.py run)",
        f"# excel_build: {build}",
        f"# edition: {edition}",
        "# method: column and date charts, category labels in each face and size, exported as "
        "PDF; pdfminer.six",
    ]
    OUTPUT.write_text("\n".join([*head, COLUMNS, *lines]) + "\n", encoding="utf-8")
    return OUTPUT


def run() -> Path:
    """Drive Excel for Mac: build, export, read; the layout file."""
    from capture.edition import edition_line, excel_build
    from capture.excel_watch import osascript_or_exit

    build()
    EXPORT.unlink(missing_ok=True)
    result = osascript_or_exit(str(SCRIPT), str(WORKBOOK), str(EXPORT), seconds=1800.0)
    if result.returncode != 0:
        sys.exit(f"osascript failed: {result.stderr.strip()}")
    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    shutil.copy2(EXPORT, BUILD_DIR / EXPORT.name)
    lines = read(BUILD_DIR / EXPORT.name)
    head = [
        "# suite: chart_level (capture/chart_level.py run)",
        f"# excel_build: {excel_build()}",
        edition_line(),
        "# method: column and date charts, category labels in each face and size, exported as "
        "PDF; pdfminer.six",
    ]
    OUTPUT.write_text("\n".join([*head, COLUMNS, *lines]) + "\n", encoding="utf-8")
    return OUTPUT


def main(argv: list[str]) -> None:
    action, *args = checked(argv, __doc__, ("build", "run", "predict", "score", "write"))
    if action == "build":
        print(build(Path(args[0]) if args else WORKBOOK))
    elif action == "write":
        print(write(Path(args[0]), args[1], args[2]))
    elif action == "predict":
        print(predict())
    elif action == "score":
        print(score(Path(args[0]), args[1] if len(args) > 1 else "mac"))
    else:
        print(run())


if __name__ == "__main__":
    main(sys.argv[1:])
