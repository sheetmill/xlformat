"""What a chart's value axis writes under General, read from Excel's PDF export.

    uv run --group capture python -m capture.chart_general build PATH   # the workbook alone
    uv run --group capture python -m capture.chart_general run          # drives Excel for Mac

Each case of :func:`cases` is a value axis with fixed bounds and major unit, so its labels are
known numbers: ``low + k * unit`` for ``k`` from 0 to :data:`STEPS`. Each is drawn twice, in a
clustered column chart (a vertical value axis) and a clustered bar chart (a horizontal one), no
legend, the axis' number format ``General`` (not linked to the source), :data:`SIZE` points,
each on a sheet of its own inside the print area (a page), titled with its number. Excel
exports the workbook as PDF; pdfminer.six gives each page's characters, grouped into labels by
their baseline and the gaps between them, read in the axis' order (bottom to top, left to
right).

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
COLUMNS = "case\tkind\taxis\tk\tvalue\ttext"
KINDS = (("col", "vertical"), ("bar", "horizontal"))
SIZE = (460.0, 300.0)  # each chart's width and height in points
PART = 50  # charts a workbook of the Windows job
PARTS = 6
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
        for kind, _ in KINDS:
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
            axis.numFmt = NumFmt(formatCode="General", sourceLinked=False)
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


def read(*pdfs: Path) -> list[str]:
    """The layout lines from an export: each chart's labels, in the axis' order."""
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
    lines = []
    k = 0
    for case in cases():
        for kind, axis in KINDS:
            if k not in labels:
                sys.exit(f"chart {k} ({case.name} {kind}) not in the PDF")
            ordered = sorted(labels[k], key=lambda t: t[2] if axis == "vertical" else t[1])
            texts = [t[0] for t in ordered]
            if len(texts) != STEPS + 1:
                print(f"{case.name} {kind}: {len(ordered)} labels {texts}")
                texts = (texts + ["?"] * (STEPS + 1))[: STEPS + 1]
            for i, (value, text) in enumerate(zip(case.values(), texts, strict=True)):
                lines.append(f"{case.name}\t{kind}\t{axis}\t{i}\t{value!r}\t{text}")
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


def main(argv: list[str]) -> None:
    action, *args = checked(argv, __doc__, ("build", "run"))
    if action == "build":
        print(build(Path(args[0]) if args else WORKBOOK))
    else:
        print(run())


if __name__ == "__main__":
    main(sys.argv[1:])
