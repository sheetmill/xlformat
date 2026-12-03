"""What Excel measures a face it may lack as, on each platform: substitution and fallback captures.

Usage: ``uv run python -m capture.substitutes count|run|report <group> [suite ...]``, or ``... fit
tables [--check]`` (``--help`` for usage); ``run`` drives Excel for Mac (the Mac groups), the other
actions do not. On Windows the groups are capture jobs (``capture/job.py write <group> ...``).
``fit`` writes ``src/xlformat/_substitutes.py`` from the substitution captures (``--check``
compares instead): a candidate enters a platform's table when every cell font of its workbooks
and of the fallback workbooks (every family value) agrees with one measured face at every text,
the same face throughout.

Groups:

- ``substitutes`` (Mac): :data:`CANDIDATES` as ``capture/faces.py``'s check workbooks at 10 and
  13 points (``subst_c<size>_<face>``; the face's regular style as the Normal font, its four
  styles as cell fonts; every glyph ten times, a digit five-run, mixed and long texts).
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
    """The Mac substitution workbook of a candidate."""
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
        return [mac_check_suite(face, size) for size in MAC_SIZES for face in CANDIDATES]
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

    def faces_for(label: str, normal_as: object) -> tuple[str, ...]:
        _, size, bold, italic = _parse_label(label)
        found = []
        for face in measured:
            font = xlformat.Font(face, size, bold, italic)
            # a Normal font the platform lacks is measured as what its own regular cell font
            # matches (normal_as), or failing that as the face under test (it sets only the
            # autofit bonus here)
            if isinstance(normal_as, xlformat.Font):
                normal_used = normal_as
            else:
                try:
                    xlformat.digit_width(normal_font, platform=platform)
                    normal_used = normal_font
                except LookupError:
                    normal_used = xlformat.Font(face, normal_font.size)
            try:
                same = all(
                    xlformat.autofit_width(text, font, normal_font=normal_used, platform=platform)
                    == points
                    for text, points in by_label[label]
                )
            except LookupError:
                continue
            if same:
                found.append(face)
        return tuple(found)

    normal_as = None
    own = f"{normal_name} {normal_size}"
    if own in by_label:
        try:
            xlformat.digit_width(normal_font, platform=platform)
        except LookupError:
            first = faces_for(own, None)
            if len(first) == 1:
                normal_as = xlformat.Font(first[0], normal_font.size)
    return {label: faces_for(label, normal_as) for label in sorted(by_label)}


def _suite_names(group: str) -> list[str]:
    if group == "substitutes":
        return [check_name(f, s) for s in MAC_SIZES for f in CANDIDATES]
    if group == "fallback":
        return [fallback_name(n) for n in FALLBACK_NORMALS]
    return list(JOB_GROUPS[group])


def results(group: str) -> list[tuple[str, str, tuple[str, ...]]]:
    """(suite, cell font label, matching faces) for every cell font of a group's captures."""
    platform = "windows" if group.endswith("_windows") else "mac"
    folder = WINDOWS_DIR if platform == "windows" else MAC_DIR
    out = []
    for name in _suite_names(group):
        path = folder / f"{name}.measure.tsv"
        path = path if path.exists() else path.with_name(path.name + ".gz")
        normal, widths = read_widths(path)
        out += [(name, label, found) for label, found in matches(widths, normal, platform).items()]
    return out


def report(group: str) -> None:
    for name, label, found in results(group):
        print(f"{name}\t{label}\t{', '.join(found) or '-'}")


def _common(sets: set[tuple[str, ...]]) -> str | None:
    """The one face every match set holds (a tie between faces resolves where another set
    tells them apart), or ``None``."""
    common = set.intersection(*(set(f) for f in sets)) if sets else set()
    return next(iter(common)) if len(common) == 1 else None


def table(platform: str) -> tuple[dict[str, str], dict[str, str]]:
    """The candidates measured as one face throughout, and the others with what was found.

    Throughout: in every style and size of the substitution workbooks and under every family
    value and Normal font of the fallback workbooks, so that the name alone decides.
    """
    suffix = "_windows" if platform == "windows" else ""
    found: dict[str, set[tuple[str, ...]]] = {}
    styles: dict[str, set[tuple[str, tuple[str, ...]]]] = {}
    for group in (f"substitutes{suffix}", f"fallback{suffix}"):
        for _, label, faces_found in results(group):
            name, _, bold, italic = _parse_label(label)
            if name in CANDIDATES:
                found.setdefault(name, set()).add(faces_found)
                style = " ".join(x for x, on in (("bold", bold), ("italic", italic)) if on)
                styles.setdefault(name, set()).add((style or "regular", faces_found))
    measured_styles = _measured(platform)
    entries, findings = {}, {}
    for face in CANDIDATES:
        one = _common(found[face])
        if one is None and found[face] - {()}:
            # matched one face wherever that face is measured: the styles it lacks match nothing
            one = _common(found[face] - {()})
            unmatched = {style for style, f in styles[face] if not f}
            if one is not None and unmatched & set(measured_styles.get(one, {})):
                one = None
        if one is not None:
            entries[face] = one
        elif found[face] == {()}:
            # no measured face in any style, size or family: Excel draws a face of that name
            entries[face] = face
        else:
            findings[face] = "; ".join(sorted(", ".join(f) or "none" for f in found[face]))
    measured = set(measured_styles)
    # a candidate the platform measures as itself is no substitution
    return {k: v for k, v in entries.items() if not (k == v and k in measured)}, findings


def _measured(platform: str) -> dict[str, dict[str, tuple[int, ...]]]:
    import xlformat

    return xlformat.measured_fonts(platform=platform)


def _family(label: str) -> int:
    if "[family" not in label:
        return 2
    return int(label.split("[family ", 1)[1].split("]")[0].split(" ")[0])


def fallback_rule(platform: str) -> dict[int, str | None] | dict[str, str | None]:
    """The face a name in no table measures as: by family value on Windows, by style on the Mac.

    Windows: per ``<family val>``, what the made-up names measured as (charset absent) in both
    styles and Normal fonts. Mac: the family value and charset change nothing, so per style,
    what every name the Mac has no face for measured as (the made-up names, and the candidates
    in no table but Geneva, which macOS has). ``None`` where they disagree or match nothing.
    """
    if platform == "windows":
        by_family: dict[int, set[tuple[str, ...]]] = {f: set() for f in FAMILY_VALUES}
        for _, label, faces_found in results("fallback_windows"):
            if _parse_label(label)[0] in MADE_UP and "charset" not in label:
                by_family[_family(label)].add(faces_found)
        return {family: _common(sets) for family, sets in by_family.items()}
    unknown = {*MADE_UP, *mac_absent()}
    by_style: dict[str, set[tuple[str, ...]]] = {}
    for group in ("substitutes", "fallback"):
        for _, label, faces_found in results(group):
            name, _, bold, italic = _parse_label(label)
            if name in unknown:
                style = " ".join(x for x, on in (("bold", bold), ("italic", italic)) if on)
                by_style.setdefault(style or "regular", set()).add(faces_found)
    return {style: _common(by_style[style]) for style in faces.STYLES}


def mac_absent() -> tuple[str, ...]:
    """The candidates the Mac resolves by no name: in no table (Geneva is, as itself)."""
    named, _ = table("mac")
    return tuple(c for c in CANDIDATES if c not in named)


def windows_by_family() -> dict[tuple[str, int], str]:
    """(name, family value) the rule draws otherwise on Windows: the face that name took under
    that family value in every style and Normal font of the fallback workbooks."""
    rule = fallback_rule("windows")
    seen: dict[tuple[str, int], set[tuple[str, ...]]] = {}
    for _, label, faces_found in results("fallback_windows"):
        name = _parse_label(label)[0]
        if name in CANDIDATES and "charset" not in label:
            seen.setdefault((name, _family(label)), set()).add(faces_found)
    named, _ = table("windows")
    out = {}
    for (name, family), sets in sorted(seen.items()):
        one = _common(sets)
        if name not in named and one is not None and one != rule[family]:
            out[(name, family)] = one
    return out


TABLE_PATH = ROOT / "src" / "xlformat" / "_substitutes.py"


def _literal(value: object) -> str:
    """A ruff-formatted literal: strings in double quotes, one dict entry or item a line."""
    if value is None or isinstance(value, int):
        return repr(value)
    if isinstance(value, tuple) and len(value) == 2 and isinstance(value[1], int):
        return f"({_literal(value[0])}, {value[1]})"  # a (name, family) key
    if isinstance(value, str):
        return '"' + value.replace("\\", "\\\\").replace('"', '\\"') + '"'
    if isinstance(value, tuple):
        if not value:
            return "()"
        return "(\n" + "".join(f"    {_literal(v)},\n" for v in value) + ")"
    assert isinstance(value, dict)
    if not value:
        return "{}"
    lines = "".join(f"    {_literal(k)}: {_literal(v)},\n" for k, v in value.items())
    return "{\n" + lines + "}"


def render_table() -> str:
    mac, _ = table("mac")
    windows, _ = table("windows")
    blocks = [
        '"""Names Excel measures as another face, per platform (generated).',
        "",
        "Written by ``capture/substitutes.py fit`` from ``tests/captures/substitutes/`` and",
        "``tests/captures/windows/substitutes/``; do not edit by hand. ``MAC`` and ``WINDOWS``",
        "list the names Excel resolves by name: to the face whose autofit widths equal theirs",
        "at every captured text, style, size, family value and Normal font, or to themselves",
        "where they match no measured face anywhere (Excel draws a face of that name). A name",
        "in neither is drawn by the rule: on the Mac the style decides (``MAC_FALLBACK``; the",
        "family value and charset change nothing), on Windows the ``<family val>`` the file",
        "records (``WINDOWS_FALLBACK``: 1 Roman, 2 Swiss, 3 Modern, 4 Script, 5 Decorative,",
        "0 none). ``None``: the captures show no one measured face.",
        '"""',
        "",
        "from __future__ import annotations",
        "",
        f"MAC: dict[str, str] = {_literal(dict(sorted(mac.items())))}",
        f"WINDOWS: dict[str, str] = {_literal(dict(sorted(windows.items())))}",
        f"MAC_FALLBACK: dict[str, str | None] = {_literal(fallback_rule('mac'))}",
        f"WINDOWS_FALLBACK: dict[int, str | None] = {_literal(fallback_rule('windows'))}",
        "# a name the rule draws otherwise under one family value (captured)",
        f"WINDOWS_BY_FAMILY: dict[tuple[str, int], str] = {_literal(windows_by_family())}",
        "",
    ]
    return "\n".join(blocks)


def main(argv: list[str]) -> None:
    args = checked(argv, __doc__, ("count", "run", "report", "fit"), flags=("--check",))
    action, group = args[0], args[1]
    if action == "fit":
        text = render_table()
        if "--check" in args:
            if TABLE_PATH.read_text(encoding="utf-8") != text:
                sys.exit(f"{TABLE_PATH.name} differs from the captures")
            print(f"{TABLE_PATH.name} matches the captures")
            return
        TABLE_PATH.write_text(text, encoding="utf-8")
        for platform in ("mac", "windows"):
            for face, what in table(platform)[1].items():
                print(f"{platform}: {face} not listed: {what}")
        return
    if action == "report":
        report(group)
        return
    if group in JOB_GROUPS:
        register()
        built = [xc.SUITES[n]() for n in JOB_GROUPS[group]]
    else:
        built = mac_suites(group)
    only = [a for a in args[2:] if not a.startswith("--")]
    if only:  # the named suites of the group alone
        built = [b for b in built if b.name in only]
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
