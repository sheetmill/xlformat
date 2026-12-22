"""Whether a chart's properties change the width its value axis writes General at (9 characters).

    uv run --group capture python -m capture.chart_factors build PATH   # the workbook alone
    uv run --group capture python -m capture.chart_factors run          # drives Excel for Mac
    uv run python -m capture.chart_factors predict    # capture/predictions/chart_factors.tsv
    uv run python -m capture.chart_factors score FILE # a layout file against the predictions

Each of :data:`DATA`'s two series is charted under every combination of :data:`FACTORS`: a
column chart (a vertical value axis) or a bar chart (a horizontal one); the axis' format
General of its own or linked to the source cells (``sourceLinked``); the scale automatic or
fixed (:data:`FIXED`); and the series' cached values with a cached ``formatCode`` of General, as
Insert > Chart writes them, or no cache. Each chart lies on a sheet of its own, titled with its
number, read from Excel's PDF export as ``capture/chart_general.py`` reads it (CAPTURING.md
section 2 item 163).

Writes ``tests/captures/chart_factors.layout.tsv`` (the Mac) and, through
``capture/windows_layouts.py`` (group ``chart_factors``),
``tests/captures/windows/chart_factors.layout.tsv``: per label the chart's factors and the text,
left to right or bottom to top. The workbook is written inside Excel's container and closed
without saving; alerts are off while the script runs; the clipboard is not used.
"""

from __future__ import annotations

import itertools
import shutil
import sys
from pathlib import Path

from capture.build import BUILD_DIR, WORKBOOK_DIR
from capture.chart_general import PRINT_AREA, SIZE, page_labels
from capture.cli import checked

ROOT = Path(__file__).resolve().parents[1]
OUTPUT = ROOT / "tests" / "captures" / "chart_factors.layout.tsv"
WORKBOOK = WORKBOOK_DIR / "chart_factors.xlsx"
EXPORT = WORKBOOK_DIR / "chart_factors.pdf"
SCRIPT = Path(__file__).with_name("pdf_export.applescript")
PREDICTIONS = ROOT / "capture" / "predictions" / "chart_factors.tsv"
DATA = {
    "large": (2.3e9, 4.1e9, 3.7e9, 1.2e9),
    "small": (2.3e-7, 4.1e-7, 3.7e-7, 1.2e-7),
}
"""Values whose axis labels General writes otherwise at 9 characters than at 11
(``1000000000`` or ``1E+09``, ``0.00000005`` or ``5E-08``)."""
FIXED = {"large": (0.0, 5e9, 1e9), "small": (0.0, 5e-7, 5e-8)}
FACTORS = ("kind", "linked", "scale", "cache")
COLUMNS = "data\tkind\taxis\tlinked\tscale\tcache\ti\ttext"


def charts() -> list[tuple[str, str, str, bool, str, bool]]:
    """(data, kind, axis, linked, scale, cache) of every chart, in its number's order."""
    return [
        (data, kind, axis, linked, scale, cache)
        for data in DATA
        for (kind, axis), linked, scale, cache in itertools.product(
            (("col", "vertical"), ("bar", "horizontal")), (False, True), ("auto", "fixed"),
            (False, True),
        )
    ]  # fmt: skip


def build(path: Path = WORKBOOK) -> Path:
    """The workbook: the data on its first sheet, then one sheet per chart, titled ``c<k>x``."""
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, Reference
    from openpyxl.chart.data_source import NumData, NumFmt, NumVal

    wb = Workbook()
    ws = wb.active
    ws.title = "data"
    for column, values in enumerate(DATA.values(), start=1):
        for row, value in enumerate(values, start=1):
            ws.cell(row=row, column=2 * column - 1, value="abcd"[row - 1])
            ws.cell(row=row, column=2 * column, value=value)
    names = list(DATA)
    for k, (data, kind, _, linked, scale, cache) in enumerate(charts()):
        column = 2 * names.index(data) + 2
        chart = BarChart()
        chart.type = kind
        chart.grouping = "clustered"
        chart.legend = None
        chart.title = f"c{k}x"
        chart.add_data(Reference(ws, min_col=column, min_row=1, max_row=4))
        chart.set_categories(Reference(ws, min_col=column - 1, min_row=1, max_row=4))
        if cache:
            points = [NumVal(idx=i, v=v) for i, v in enumerate(DATA[data])]
            chart.series[0].val.numRef.numCache = NumData(
                formatCode="General", ptCount=len(points), pt=points
            )
        axis = chart.y_axis
        if scale == "fixed":
            axis.scaling.min, axis.scaling.max, axis.majorUnit = FIXED[data]
        axis.numFmt = NumFmt(formatCode="General", sourceLinked=linked)
        chart.x_axis.delete = False
        axis.delete = False
        chart.width, chart.height = SIZE[0] / 72 * 2.54, SIZE[1] / 72 * 2.54  # in cm
        sheet = wb.create_sheet(f"c{k}")
        sheet.add_chart(chart, "A1")
        sheet.print_area = PRINT_AREA
        sheet.page_setup.fitToWidth, sheet.page_setup.fitToHeight = 1, 1
        sheet.sheet_properties.pageSetUpPr.fitToPage = True
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def read(*pdfs: Path) -> list[str]:
    """The layout lines: each chart's value labels in the axis' order."""
    labels = page_labels(*pdfs)
    lines = []
    for k, (data, kind, axis, linked, scale, cache) in enumerate(charts()):
        if k not in labels:
            sys.exit(f"chart {k} not in the PDF")
        ordered = sorted(labels[k], key=lambda t: t[2] if axis == "vertical" else t[1])
        head = f"{data}\t{kind}\t{axis}\t{int(linked)}\t{scale}\t{int(cache)}"
        lines += [f"{head}\t{i}\t{text}" for i, (text, _, _) in enumerate(ordered)]
    return lines


def form(text: str) -> str:
    """Which General a label is: ``9`` or ``11`` characters, ``both`` where they agree, else
    ``neither``."""
    import xlformat

    try:
        value = float(text)
    except ValueError:
        return "neither"
    nine, eleven = (xlformat.format_value(value, "General", width=w) for w in (9, 11))
    if text == nine == eleven:
        return "both"
    return "9" if text == nine else "11" if text == eleven else "neither"


def predicted(axis: str, linked: bool, cache: bool) -> str:
    """The prediction written before the run: 11 characters only on a horizontal axis linked to
    its source whose series caches the format General (as Insert > Chart writes it), else 9."""
    return "11" if axis == "horizontal" and linked and cache else "9"


def predict() -> Path:
    lines = ["# predictions for chart_factors, written before the run (capture/chart_factors.py)"]
    lines.append("data\tkind\taxis\tlinked\tscale\tcache\tpredicted")
    for data, kind, axis, linked, scale, cache in charts():
        want = predicted(axis, linked, cache)
        lines.append(f"{data}\t{kind}\t{axis}\t{int(linked)}\t{scale}\t{int(cache)}\t{want}")
    PREDICTIONS.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return PREDICTIONS


def score(path: Path) -> str:
    """Each chart's labels' forms against the prediction."""

    def rows(p: Path) -> list[list[str]]:
        body = [x.split("\t") for x in p.read_text(encoding="utf-8").splitlines()]
        return [x for x in body if not x[0].startswith("#")][1:]

    want = {tuple(r[:6]): r[6] for r in rows(PREDICTIONS)}
    forms: dict[tuple[str, ...], list[str]] = {}
    for r in rows(path):
        forms.setdefault(tuple(r[:6]), []).append(f"{r[7]}={form(r[7])}")
    out = []
    for key, prediction in want.items():
        shown = forms.get(key, [])
        decided = {f.split("=")[1] for f in shown} - {"both"}
        mark = "ok" if decided == {prediction} else "MISS"
        out.append(f"{mark} {' '.join(key)} predicted {prediction}: {' '.join(shown)}")
    return "\n".join(out)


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
        "# suite: chart_factors (capture/chart_factors.py run)",
        f"# excel_build: {excel_build()}",
        edition_line(),
        "# method: column and bar charts under each combination of factors, exported as PDF; "
        "pdfminer.six",
    ]
    OUTPUT.write_text("\n".join([*head, COLUMNS, *lines]) + "\n", encoding="utf-8")
    return OUTPUT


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
