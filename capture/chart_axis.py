"""Where a chart's plot starts beside the labels of its value axis, in three regions on the Mac.

    uv run python -m capture.chart_axis build PATH  # the workbook alone, without Excel
    uv run python -m capture.chart_axis run OUT     # drives Excel for Mac, once a region

One column chart whose value axis shows ``h:mm AM/PM`` in Calibri 10, from midnight to 9:36. Excel
sets the plot as far right as the widest label is wide, so a region's labels against the United
States' give the width of what they hold otherwise: a plain space in Mexico's ``12:00 a. m.``, a
narrow no-break space (U+202F) in Spain's. The plot area's inside box is read through AppleScript,
in a fresh Excel for each region, as ``capture/countries.py`` starts it, which quits and starts
Excel: ``CAPTURE_LOCALE`` must allow it (CAPTURING.md section 2). The clipboard is not used.
CAPTURING.md section 2 item 177.
"""

from __future__ import annotations

import datetime as dt
import json
import sys
from pathlib import Path
from typing import Any

from capture import countries
from capture.build import WORKBOOK_DIR
from capture.cli import checked
from capture.edition import edition_line, excel_build

SCRIPT = Path(__file__).with_name("chart_axis.applescript")
REGIONS = ("en-US", "es-MX", "es-ES")
VALUES = (0.25, 0.375, 0.125, 0.3)
FORMAT = "h:mm AM/PM"
FONT = ("Calibri", 10.0)
COLUMNS = "region\tlabel_am\tinside_left\tinside_top\tinside_width\tinside_height"


def build(path: Path) -> Path:
    """The chart beside its table, 15 by 7.5 cm, its axis from 0 to 0.4."""
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, Reference
    from openpyxl.chart.data_source import NumFmt

    from capture.chart_level import _font

    wb = Workbook()
    ws: Any = wb.active
    ws.append(["label", "share"])
    for name, value in zip(("North", "South", "East", "West"), VALUES, strict=True):
        ws.append([name, value])
    chart = BarChart()
    chart.type, chart.width, chart.height = "col", 15, 7.5
    chart.add_data(Reference(ws, min_col=2, min_row=1, max_row=5), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=5))
    chart.x_axis.delete = chart.y_axis.delete = False
    chart.y_axis.numFmt = NumFmt(formatCode=FORMAT, sourceLinked=False)
    chart.y_axis.scaling.min, chart.y_axis.scaling.max, chart.y_axis.majorUnit = 0, 0.4, 0.05
    chart.x_axis.txPr = chart.y_axis.txPr = _font(*FONT)
    ws.add_chart(chart, "E2")
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path


def run(out: Path) -> None:
    """Read the plot in each region in an Excel of its own; ``out`` is written at the end."""
    import os

    from capture.excel_watch import osascript

    if not os.environ.get("CAPTURE_LOCALE"):
        sys.exit("run quits Excel: set CAPTURE_LOCALE to allow it (CAPTURING.md section 2)")
    if countries._running() and countries._tell("count workbooks") != "0":
        sys.exit("a workbook is open in Excel: nothing run")
    path = build(WORKBOOK_DIR / "chart_axis.xlsx")
    head = [
        "# suite: chart_axis (capture/chart_axis.py)",
        "# platform: mac",
        f"# excel_build: {excel_build()}",
        edition_line(),
        f"# date: {dt.date.today()}",
        f"# axis: {FORMAT} in {FONT[0]} {FONT[1]:g}, 0 to 0.4 by 0.05",
        "# method: a fresh Excel in each region; label_am: the half day macOS states; then the "
        "plot area's inside box in points, by AppleScript",
    ]
    rows = [COLUMNS]
    for region in REGIONS:
        countries._quit()
        launch = countries.arguments(
            f"{region.replace('-', '_')}+AppleLanguages={json.dumps([region])}"
        )
        countries._start(launch)
        done = osascript(str(SCRIPT), str(path.resolve()), seconds=60.0)
        if done.returncode != 0:
            sys.exit(f"{region}: {done.stderr.strip()[-200:]}")
        box = done.stdout.split()
        rows.append("\t".join([region, repr(countries._system(launch)["am_pm"][0]), *box]))
        print(rows[-1], flush=True)
    countries._quit()
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text("\n".join([*head, *rows]) + "\n", encoding="utf-8")


def main(argv: list[str]) -> None:
    """Command-line entry point."""
    match argv:
        case ["build", path]:
            print(build(Path(path)))
        case ["run", out]:
            run(Path(out))
        case _:
            sys.exit(__doc__)


if __name__ == "__main__":
    main(checked(sys.argv[1:], __doc__, ("build", "run")))
