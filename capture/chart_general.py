"""What a chart's value axis writes under General, read from Excel's PDF export.

    uv run --group capture python -m capture.chart_general build PATH   # the workbook alone
    uv run --group capture python -m capture.chart_general run          # drives Excel for Mac

Each case of :func:`cases` is a value axis with fixed bounds and major unit, so its labels are
known numbers: ``low + k * unit`` for ``k`` from 0 to :data:`STEPS`. Each is drawn twice, in a
clustered column chart (a vertical value axis) and a clustered bar chart (a horizontal one), no
title or legend, the axis' number format ``General`` (not linked to the source), at
:data:`SIZE` points. The charts lie down one sheet, one a page by manual page breaks; the data
lie outside the print area. Excel exports the sheet as PDF; pdfminer.six gives each page's
characters, grouped into labels by their baseline and the gaps between them, read in the
axis' order (bottom to top, left to right).

Writes ``tests/captures/chart_general.layout.tsv`` (the Mac) and, through ``capture/
windows_layouts.py`` (group ``chart_general``), ``tests/captures/windows/chart_general.layout.tsv``:
per label the case, the chart kind, the axis, ``k``, the value's ``repr`` as Python computes
``low + k * unit`` and the text Excel wrote. The workbook is written inside Excel's container and
closed without saving; alerts are off while the script runs; the clipboard is not used.
CAPTURING.md section 2 item 162.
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
SIZE = (460.0, 300.0)  # each chart's width and height in points
ROWS = 25  # sheet rows a chart takes, a page each (15 points a row in the default font)
COLUMNS = "case\tkind\taxis\tk\tvalue\ttext"
KINDS = (("col", "vertical"), ("bar", "horizontal"))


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


def build(path: Path = WORKBOOK) -> Path:
    """The workbook: every case's two charts down one sheet, the data beyond the print area."""
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, Reference
    from openpyxl.chart.data_source import NumFmt
    from openpyxl.worksheet.pagebreak import Break, RowBreak

    wb = Workbook()
    ws = wb.active
    ws.title = "charts"
    breaks = RowBreak()
    page = 0
    for case in cases():
        for kind, _ in KINDS:
            top = page * ROWS + 1
            low, high = case.low, case.low + STEPS * case.unit
            for i, share in enumerate((0.2, 0.4, 0.6, 0.8)):
                ws.cell(row=top + i, column=30, value="abcd"[i])
                ws.cell(row=top + i, column=31, value=low + share * (high - low))
            chart = BarChart()
            chart.type = kind
            chart.grouping = "clustered"
            chart.legend = None
            chart.width, chart.height = SIZE[0] / 72 * 2.54, SIZE[1] / 72 * 2.54  # cm
            values = Reference(ws, min_col=31, min_row=top, max_row=top + 3)
            chart.add_data(values, titles_from_data=False)
            chart.set_categories(Reference(ws, min_col=30, min_row=top, max_row=top + 3))
            axis = chart.y_axis
            axis.scaling.min, axis.scaling.max, axis.majorUnit = low, high, case.unit
            axis.numFmt = NumFmt(formatCode="General", sourceLinked=False)
            chart.x_axis.delete = False
            axis.delete = False
            ws.add_chart(chart, f"A{top}")
            page += 1
            breaks.append(Break(id=page * ROWS))
    ws.row_breaks = breaks
    ws.print_area = f"A1:J{page * ROWS}"
    ws.page_setup.orientation = "portrait"
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def read(pdf: Path) -> list[str]:
    """The layout lines from an export: each page's labels, in the axis' order."""
    from pdfminer.high_level import extract_pages
    from pdfminer.layout import LAParams, LTChar, LTTextContainer

    def chars(box: object) -> list[LTChar]:
        if isinstance(box, LTChar):
            return [box]
        if isinstance(box, LTTextContainer) or hasattr(box, "__iter__"):
            return [c for child in box for c in chars(child)]  # type: ignore[attr-defined]
        return []

    labels_by_page = []
    for page in extract_pages(pdf, laparams=LAParams(char_margin=0.2, word_margin=0.05)):
        found = sorted(chars(page), key=lambda c: (round(c.y0, 1), c.x0))
        words: list[list[LTChar]] = []
        for c in found:
            last = words[-1][-1] if words else None
            if last is not None and abs(c.y0 - last.y0) < 0.5 and c.x0 - last.x1 < 0.3 * c.size:
                words[-1].append(c)
            else:
                words.append([c])
        texts = [("".join(c.get_text() for c in w).strip(), w[0].x0, w[0].y0) for w in words]
        labels_by_page.append([t for t in texts if t[0] and t[0] not in "abcd"])
    lines = []
    page = 0
    for case in cases():
        for kind, axis in KINDS:
            labels = labels_by_page[page]
            ordered = sorted(labels, key=lambda t: t[2] if axis == "vertical" else t[1])
            texts = [t[0] for t in ordered]
            if len(texts) != STEPS + 1:
                texts = (texts + ["?"] * (STEPS + 1))[: STEPS + 1]
                print(f"{case.name} {kind}: {len(ordered)} labels {[t[0] for t in ordered]}")
            for k, (value, text) in enumerate(zip(case.values(), texts, strict=True)):
                lines.append(f"{case.name}\t{kind}\t{axis}\t{k}\t{value!r}\t{text}")
            page += 1
    if page != len(labels_by_page):
        sys.exit(f"{len(labels_by_page)} pages in the PDF, {page} charts")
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


def main(argv: list[str]) -> None:
    action, *args = checked(argv, __doc__, ("build", "run"))
    if action == "build":
        print(build(Path(args[0]) if args else WORKBOOK))
    else:
        print(run())


if __name__ == "__main__":
    main(sys.argv[1:])
