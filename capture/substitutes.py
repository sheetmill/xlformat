"""What Excel measures a face it may lack as, on each platform: substitution and fallback captures.

Usage: ``uv run python -m capture.substitutes count|run|report <group>`` (``--help`` for usage);
``run`` drives Excel for Mac (the Mac groups), ``count`` and ``report`` do not. On Windows the
groups are capture jobs (``capture/job.py write <group> ...``).

Groups:

- ``substitutes`` (Mac): :data:`CANDIDATES` as ``capture/faces.py``'s check workbooks at 10 and
  13 points (``subst_c<size>_<face>``; the face's regular style as the Normal font, its four
  styles as cell fonts; every glyph ten times, a digit five-run, mixed and long texts). MS Sans
  Serif's are ``faces_c10_ms_sans_serif`` and ``faces_c13_ms_sans_serif`` of the ``check`` group.
- ``substitutes_windows`` (Windows job): :data:`CANDIDATES` as ``capture/faces_windows.py``'s
  workbooks at :data:`WINDOWS_SIZES` (``substw_<face>_<size>``, cell fonts at the size and the
  half size above). The job's header lists the candidates the machine has no file for.
- ``fallback`` (Mac) and ``fallback_windows`` (Windows job): one workbook per Normal font of
  :data:`FALLBACK_NORMALS` at 11 points (``subst_fallback_<normal>``), whose cell fonts are each
  name of :data:`MADE_UP` and :data:`CANDIDATES` under every ``<family val>`` of
  :data:`FAMILY_VALUES`, regular and bold, and each made-up name under family 2 with every
  ``<charset val>`` of :data:`CHARSETS`, each with the :data:`FALLBACK_TEXTS`.

``report`` compares every captured cell font's widths with the widths ``xlformat.autofit_width``
gives each face the platform measures, and prints the faces that agree at every text (none: the
face is not one of them). The files are ``tests/captures/substitutes/`` (Mac) and
``tests/captures/windows/substitutes/``.
"""

from __future__ import annotations

import gzip
import sys
from pathlib import Path

from capture import cases as xc
from capture import faces, faces_windows
from capture.cli import checked

ROOT = Path(__file__).resolve().parents[1]
MAC_DIR = ROOT / "tests" / "captures" / "substitutes"
WINDOWS_DIR = ROOT / "tests" / "captures" / "windows" / "substitutes"

# legacy names in old files and LibreOffice's metric-compatible faces in modern ones
CANDIDATES = (
    "MS Sans Serif",
    "Helv",
    "P-TIMES",
    "Geneva",
    "Arial MT",
    "CG Times",
    "Carlito",
    "Liberation Sans",
)
MADE_UP = ("Qwzx Sans", "Vbnqel")  # names no system has a face for
FAMILY_VALUES = (0, 1, 2, 3, 4, 5)  # none, Roman, Swiss, Modern, Script, Decorative
CHARSETS = (0, 2, 128)  # ANSI, symbol, Shift-JIS
FALLBACK_NORMALS = ("Calibri", "Times New Roman")
FALLBACK_SIZE = 11
# runs that tell the measured faces apart at 11 points, below the autofit bonus
FALLBACK_TEXTS = (
    "0" * 5,
    "0" * 10,
    *(g * 5 for g in "iWm.AlMa"),
    "x     x",
    "The quick brown fox",
)
MAC_SIZES = faces.CHECK_SIZES
WINDOWS_SIZES = (9, 11, 16)
MAC_GROUPS = ("substitutes", "fallback")
JOB_GROUPS_NAMES = ("substitutes_windows", "fallback_windows")


def _key(name: str) -> str:
    return faces._key(name).replace("-", "_")


def check_name(face: str, size: int) -> str:
    """The Mac substitution workbook of a candidate; MS Sans Serif's is the ``check`` group's."""
    if face == "MS Sans Serif":
        return f"faces_c{size}_{_key(face)}"
    return f"subst_c{size}_{_key(face)}"


def mac_check_suite(face: str, size: int) -> xc.Suite:
    suite = faces.check_suite(face, size)
    return xc.Suite(
        check_name(face, size),
        tuple(xc.Case(check_name(face, size), c.tag, c.value, c.format, font=c.font)
              for c in suite.cases),
        widths=(),
        measure=True,
        font_size=size,
        font_name=face,
    )  # fmt: skip


def windows_name(face: str, size: int) -> str:
    return f"substw_{_key(face)}_{size}"


def windows_suite(face: str, size: int) -> xc.Suite:
    suite = faces_windows.suite(face, size)
    name = windows_name(face, size)
    cases = tuple(xc.Case(name, c.tag, c.value, c.format, font=c.font) for c in suite.cases)
    return xc.Suite(name, cases, widths=(), measure=True, font_size=size, font_name=face)


def fallback_fonts() -> tuple[xc.CellFont, ...]:
    fonts = [
        xc.CellFont(name, FALLBACK_SIZE, bold, False, family)
        for name in (*MADE_UP, *CANDIDATES)
        for family in FAMILY_VALUES
        for bold in (False, True)
    ]
    fonts += [
        xc.CellFont(name, FALLBACK_SIZE, bold, False, 2, charset)
        for name in MADE_UP
        for charset in CHARSETS
        for bold in (False, True)
    ]
    return tuple(fonts)


def fallback_name(normal: str) -> str:
    return f"subst_fallback_{_key(normal)}"


def fallback_suite(normal: str) -> xc.Suite:
    name = fallback_name(normal)
    cases = tuple(
        xc.Case(name, f"s{k} [{font.label}]", text, "@", font=font)
        for font in fallback_fonts()
        for k, text in enumerate(FALLBACK_TEXTS)
    )
    return xc.Suite(name, cases, widths=(), measure=True, font_size=FALLBACK_SIZE, font_name=normal)


def mac_suites(group: str) -> list[xc.Suite]:
    if group == "substitutes":
        return [
            mac_check_suite(face, size)
            for size in MAC_SIZES
            for face in CANDIDATES
            if face != "MS Sans Serif"
        ]
    if group == "fallback":
        return [fallback_suite(n) for n in FALLBACK_NORMALS]
    msg = f"unknown Mac group {group!r}: {', '.join(MAC_GROUPS)}"
    raise SystemExit(msg)


JOB_GROUPS: dict[str, tuple[str, ...]] = {
    "substitutes_windows": tuple(
        windows_name(face, size) for face in CANDIDATES for size in WINDOWS_SIZES
    ),
    "fallback_windows": tuple(fallback_name(n) for n in FALLBACK_NORMALS),
}


def register() -> dict[str, tuple[str, ...]]:
    """Add the Windows groups' suites to :data:`capture.cases.SUITES`; each group's names."""
    for face in CANDIDATES:
        for size in WINDOWS_SIZES:
            xc.SUITES[windows_name(face, size)] = lambda f=face, s=size: windows_suite(f, s)
    for normal in FALLBACK_NORMALS:
        xc.SUITES[fallback_name(normal)] = lambda n=normal: fallback_suite(n)
    return JOB_GROUPS


# --- reading and matching -------------------------------------------------------------------


def read_widths(path: Path) -> tuple[str, dict[tuple[str, str], float]]:
    """A measure file's Normal font (``Calibri 11``) and its points by (cell font label, text)."""
    opener = gzip.open if path.suffix == ".gz" else open
    with opener(path, "rt", encoding="utf-8") as f:
        lines = [line for line in f.read().split("\n") if line]
    normal = lines[0].split("font: ", 1)[1].split(";")[0].strip()
    body = [line for line in lines if not line.startswith("#")]
    header = body[0].split("\t")
    text_at, points_at, font_at = (
        header.index("value_repr"),
        header.index("autofit_points"),
        header.index("cell_font"),
    )
    out: dict[tuple[str, str], float] = {}
    for line in body[1:]:
        fields = line.split("\t")
        out[(fields[font_at], faces.eval_text(fields[text_at]))] = float(fields[points_at])
    return normal, out


def _parse_label(label: str) -> tuple[str, float, bool, bool]:
    """Name, size, bold, italic of a cell font label (its ``[family ...]`` part dropped)."""
    base = label.split(" [", 1)[0]
    words = base.split(" ")
    italic = words[-1] == "italic"
    if italic:
        words = words[:-1]
    bold = words[-1] == "bold"
    if bold:
        words = words[:-1]
    return " ".join(words[:-1]), float(words[-1]), bold, italic


def matches(
    widths: dict[tuple[str, str], float], normal: str, platform: str
) -> dict[str, tuple[str, ...]]:
    """Per cell font label, the measured faces whose autofit widths equal the captured ones."""
    import xlformat

    measured = tuple(xlformat.measured_fonts(platform=platform))
    normal_name, normal_size = normal.rsplit(" ", 1)
    normal_font = xlformat.Font(normal_name, float(normal_size))
    by_label: dict[str, list[tuple[str, float]]] = {}
    for (label, text), points in widths.items():
        if text.strip():  # autofit gives a run of spaces no glyph width (CAPTURING.md item 82)
            by_label.setdefault(label, []).append((text, points))
    out: dict[str, tuple[str, ...]] = {}
    for label, rows in sorted(by_label.items()):
        _, size, bold, italic = _parse_label(label)
        found = []
        for face in measured:
            font = xlformat.Font(face, size, bold, italic)
            try:
                same = all(
                    xlformat.autofit_width(text, font, normal_font=normal_font, platform=platform)
                    == points
                    for text, points in rows
                )
            except LookupError:
                continue
            if same:
                found.append(face)
        out[label] = tuple(found)
    return out


def report(group: str) -> None:
    platform = "windows" if group.endswith("_windows") else "mac"
    folder = WINDOWS_DIR if platform == "windows" else MAC_DIR
    if group == "substitutes":
        names = [check_name(f, s) for s in MAC_SIZES for f in CANDIDATES]
    elif group == "fallback":
        names = [fallback_name(n) for n in FALLBACK_NORMALS]
    else:
        names = list(JOB_GROUPS[group])
    for name in names:
        base = faces.FACES_DIR if name.startswith("faces_c") else folder
        path = base / f"{name}.measure.tsv"
        path = path if path.exists() else path.with_name(path.name + ".gz")
        normal, widths = read_widths(path)
        for label, found in matches(widths, normal, platform).items():
            print(f"{name}\t{label}\t{', '.join(found) or '-'}")


def main(argv: list[str]) -> None:
    action, group = checked(argv, __doc__, ("count", "run", "report"))[:2]
    if action == "report":
        report(group)
        return
    if group in JOB_GROUPS:
        register()
        built = [xc.SUITES[n]() for n in JOB_GROUPS[group]]
    else:
        built = mac_suites(group)
    if action == "count":
        columns = sum(len(s.cases) for s in built)
        fonts = max(len({c.font for c in s.cases}) for s in built)
        print(f"{len(built)} workbooks, {columns} columns, at most {fonts} cell fonts a workbook")
        return
    if group in JOB_GROUPS:
        sys.exit(f"{group} runs on Windows as a capture job (capture/job.py write {group} ...)")
    faces.run(built, MAC_DIR)


if __name__ == "__main__":
    main(sys.argv[1:])
