"""What a chart's value axis writes under General, read from Excel's PDF export.

    uv run --group capture python -m capture.chart_general build PATH   # the workbook alone
    uv run --group capture python -m capture.chart_general run          # drives Excel for Mac
    uv run python -m capture.chart_general predict    # capture/predictions/chart_general.tsv
    uv run python -m capture.chart_general score FILE # a layout file against the predictions

Each case of :func:`cases` is a value axis with fixed bounds and major unit, so its labels are
known numbers: ``low + k * unit`` for ``k`` from 0 to :data:`STEPS`. Each is drawn four times
(:data:`CHARTS`), in a clustered column chart (a vertical value axis) and a clustered bar chart
(a horizontal one), the axis' number format ``General`` of its own (``sourceLinked="0"``) and
linked to the source cells, which are General (``sourceLinked="1"``, as Insert > Chart writes
it); no legend, :data:`SIZE` points,
each on a sheet of its own inside the print area (a page), titled with its number. Excel
exports the workbook as PDF; pdfminer.six gives each page's characters, grouped into labels by
their baseline and the gaps between them, read in the axis' order (bottom to top, left to
right).

Writes ``tests/captures/chart_general.layout.tsv`` (the Mac) and, through ``capture/
windows_layouts.py`` (group ``chart_general``), ``tests/captures/windows/chart_general.layout.tsv``:
per label the case, the chart kind, the axis, whether its format is linked, ``k``, the value's
``repr`` as Python computes ``low + k * unit`` and the text Excel wrote. The workbook is written
inside Excel's container and closed without saving; alerts are off while the script runs; the
clipboard is not used.
CAPTURING.md section 2 items 162 and 163.
"""

from __future__ import annotations

import shutil
import sys
from dataclasses import dataclass
from fractions import Fraction
from pathlib import Path

from capture.build import BUILD_DIR, WORKBOOK_DIR
from capture.cli import checked

ROOT = Path(__file__).resolve().parents[1]
OUTPUT = ROOT / "tests" / "captures" / "chart_general.layout.tsv"
WORKBOOK = WORKBOOK_DIR / "chart_general.xlsx"
EXPORT = WORKBOOK_DIR / "chart_general.pdf"
SCRIPT = Path(__file__).with_name("pdf_export.applescript")
STEPS = 4  # labels low, low + unit, ..., low + 4 units
COLUMNS = "case\tkind\taxis\tlinked\tk\tvalue\ttext"
KINDS = (("col", "vertical"), ("bar", "horizontal"))
CHARTS = tuple((kind, axis, linked) for linked in (False, True) for kind, axis in KINDS)
"""Each case's charts: the axis' own General, then General linked to the source cells'."""
SIZE = (460.0, 300.0)  # each chart's width and height in points
PART = 50  # charts a workbook of the Windows job
PARTS = 12
PRINT_AREA = "A1:K22"  # each chart's sheet: the chart within it, printed on one page


@dataclass(frozen=True, slots=True)
class Case:
    """An axis from ``low`` to ``low + STEPS * unit`` by ``unit``."""

    name: str
    low: float
    unit: float

    def values(self) -> list[float]:
        return [self.low + k * self.unit for k in range(STEPS + 1)]


def cases() -> list[Case]:
    """Labels of 1 to 16 characters and more: whole numbers, decimals, both signs."""
    found = []
    for e in range(-9, 16):
        for m in (1, 1.25, 2.5):
            unit = m * 10.0**e
            found.append(Case(f"up-{m:g}e{e}", 0.0, unit))
        found.append(Case(f"down-1.25e{e}", -STEPS * 1.25 * 10.0**e, 1.25 * 10.0**e))
        found.append(Case(f"third-e{e}", 0.0, float(Fraction(1, 3) * 10**e)))
        found.append(Case(f"off-e{e}", 1.23456789 * 10.0 ** (e + 2), 10.0**e))
    return found


def build(path: Path = WORKBOOK, part: int | None = None) -> Path:
    """The workbook: the data on its first sheet, then a sheet a chart, each chart titled with
    its number (``c0x``, ``c1x``, ...) so that its page in the export names it; with ``part``
    the charts of that :data:`PART` only (Excel for Windows' export of all of them at once
    outlasts a job step)."""
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, Reference
    from openpyxl.chart.data_source import NumFmt

    wb = Workbook()
    ws = wb.active
    ws.title = "data"
    k = 0
    for case in cases():
        for kind, _, linked in CHARTS:
            if part is not None and k // PART != part:
                k += 1
                continue
            top = 4 * k + 1
            low, high = case.low, case.low + STEPS * case.unit
            for i, share in enumerate((0.2, 0.4, 0.6, 0.8)):
                ws.cell(row=top + i, column=1, value="abcd"[i])
                ws.cell(row=top + i, column=2, value=low + share * (high - low))
            chart = BarChart()
            chart.type = kind
            chart.grouping = "clustered"
            chart.legend = None
            chart.title = f"c{k}x"
            chart.add_data(Reference(ws, min_col=2, min_row=top, max_row=top + 3))
            chart.set_categories(Reference(ws, min_col=1, min_row=top, max_row=top + 3))
            axis = chart.y_axis
            axis.scaling.min, axis.scaling.max, axis.majorUnit = low, high, case.unit
            axis.numFmt = NumFmt(formatCode="General", sourceLinked=linked)
            chart.x_axis.delete = False
            axis.delete = False
            chart.width, chart.height = SIZE[0] / 72 * 2.54, SIZE[1] / 72 * 2.54  # in cm
            sheet = wb.create_sheet(f"c{k}")
            sheet.add_chart(chart, "A1")
            sheet.print_area = PRINT_AREA
            sheet.page_setup.fitToWidth, sheet.page_setup.fitToHeight = 1, 1
            sheet.sheet_properties.pageSetUpPr.fitToPage = True
            k += 1
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def page_labels(*pdfs: Path) -> dict[int, list[tuple[str, float, float]]]:
    """Chart number -> each label on its page: its text and its first character's x and y; the
    pages without one chart title (``c<k>x``) left out, the category names ``a`` to ``d`` too."""
    import re

    from pdfminer.high_level import extract_pages
    from pdfminer.layout import LAParams, LTChar

    def chars(box: object) -> list[LTChar]:
        if isinstance(box, LTChar):
            return [box]
        if hasattr(box, "__iter__"):
            return [c for child in box for c in chars(child)]  # type: ignore[attr-defined]
        return []

    labels: dict[int, list[tuple[str, float, float]]] = {}
    pages = (
        p
        for pdf in pdfs
        for p in extract_pages(pdf, laparams=LAParams(char_margin=0.2, word_margin=0.05))
    )
    for page in pages:
        found = sorted(chars(page), key=lambda c: (round(c.y0, 1), c.x0))
        words: list[list[LTChar]] = []
        for c in found:
            last = words[-1][-1] if words else None
            if last is not None and abs(c.y0 - last.y0) < 0.5 and c.x0 - last.x1 < 0.3 * c.size:
                words[-1].append(c)
            else:
                words.append([c])
        texts = [("".join(c.get_text() for c in w).strip(), w[0].x0, w[0].y0) for w in words]
        titles = [int(m.group(1)) for t, _, _ in texts if (m := re.fullmatch(r"c(\d+)x", t))]
        if len(titles) != 1:
            continue  # the data sheet's pages
        if titles[0] in labels:
            sys.exit(f"chart {titles[0]} on two pages")
        labels[titles[0]] = [
            t for t in texts if t[0] and t[0] not in "abcd" and not re.fullmatch(r"c\d+x", t[0])
        ]
    return labels


def read(*pdfs: Path) -> list[str]:
    """The layout lines from an export: each chart's labels, in the axis' order."""
    labels = page_labels(*pdfs)
    lines = []
    k = 0
    for case in cases():
        for kind, axis, linked in CHARTS:
            if k not in labels:
                sys.exit(f"chart {k} ({case.name} {kind}) not in the PDF")
            ordered = sorted(labels[k], key=lambda t: t[2] if axis == "vertical" else t[1])
            texts = [t[0] for t in ordered]
            if len(texts) != STEPS + 1:
                print(f"{case.name} {kind}: {len(ordered)} labels {texts}")
                texts = (texts + ["?"] * (STEPS + 1))[: STEPS + 1]
            for i, (value, text) in enumerate(zip(case.values(), texts, strict=True)):
                lines.append(f"{case.name}\t{kind}\t{axis}\t{int(linked)}\t{i}\t{value!r}\t{text}")
            k += 1
    return lines


def run() -> Path:
    """Drive Excel for Mac: build, export, read; the layout file."""
    from capture.edition import edition_line, excel_build
    from capture.excel_watch import osascript_or_exit

    build()
    EXPORT.unlink(missing_ok=True)
    result = osascript_or_exit(str(SCRIPT), str(WORKBOOK), str(EXPORT), seconds=900.0)
    if result.returncode != 0:
        sys.exit(f"osascript failed: {result.stderr.strip()}")
    BUILD_DIR.mkdir(parents=True, exist_ok=True)
    shutil.copy2(EXPORT, BUILD_DIR / EXPORT.name)
    lines = read(BUILD_DIR / EXPORT.name)
    head = [
        "# suite: chart_general (capture/chart_general.py run)",
        f"# excel_build: {excel_build()}",
        edition_line(),
        "# method: column and bar charts with fixed axes, General, exported as PDF; pdfminer.six",
    ]
    OUTPUT.write_text("\n".join([*head, COLUMNS, *lines]) + "\n", encoding="utf-8")
    return OUTPUT


PREDICTIONS = ROOT / "capture" / "predictions" / "chart_general.tsv"


def predicted_width(axis: str, linked: bool) -> int:
    """The prediction written before item 163's run: General at 11 characters on a horizontal
    axis linked to its source, else at 9 (item 162)."""
    return 11 if axis == "horizontal" and linked else 9


def predict() -> Path:
    """Write each label's predicted text, before the run."""
    import xlformat

    lines = ["# predictions for chart_general, written before the run (capture/chart_general.py)"]
    lines.append(COLUMNS.replace("\ttext", "\tpredicted"))
    for case in cases():
        for kind, axis, linked in CHARTS:
            width = predicted_width(axis, linked)
            for i, value in enumerate(case.values()):
                text = xlformat.format_value(value, "General", width=width)
                lines.append(f"{case.name}\t{kind}\t{axis}\t{int(linked)}\t{i}\t{value!r}\t{text}")
    PREDICTIONS.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return PREDICTIONS


def score(path: Path) -> str:
    """How many labels of a layout file the predictions give, by axis and link; the misses."""

    def rows(p: Path) -> list[list[str]]:
        body = [x.split("\t") for x in p.read_text(encoding="utf-8").splitlines()]
        return [x for x in body if not x[0].startswith("#")][1:]

    want = {tuple(r[:5]): r[6] for r in rows(PREDICTIONS)}
    tally: dict[tuple[str, str], list[int]] = {}
    misses = []
    for r in rows(path):
        if r[6] == "?":
            continue
        hit = want[tuple(r[:5])] == r[6]
        counts = tally.setdefault((r[2], r[3]), [0, 0])
        counts[0] += hit
        counts[1] += 1
        if not hit:
            misses.append(f"  {' '.join(r[:6])}: {r[6]!r}, predicted {want[tuple(r[:5])]!r}")
    out = [f"{axis} linked={linked}: {a}/{n}" for (axis, linked), (a, n) in sorted(tally.items())]
    return "\n".join(out + misses)


def main(argv: list[str]) -> None:
    action, *args = checked(argv, __doc__, ("build", "run", "predict", "score"))
    if action == "build":
        print(build(Path(args[0]) if args else WORKBOOK))
    elif action == "predict":
        print(predict())
    elif action == "score":
        print(score(Path(args[0])))
    else:
        print(run())


if __name__ == "__main__":
    main(sys.argv[1:])
