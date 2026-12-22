"""Each face's ascent, descent and line gap as Excel lays out text in drawings.

    uv run python -m capture.face_metrics read     # tests/captures/face_metrics.layout.tsv
    uv run python -m capture.face_metrics write    # src/xlformat/_face_metrics.py
    uv run python -m capture.face_metrics check    # fail if that module differs

``read`` takes the font files Excel for Mac draws with (its bundled fonts, then those of
``/Library/Fonts`` and macOS's) for every family of the drawing tables, in each style the files
have (the first directory with a style's file giving it), and records their vertical numbers
with the standard library: ``head.unitsPerEm``, the ``hhea`` ascender, descender and line gap,
the ``OS/2`` typographic ones, ``usWinAscent`` and ``usWinDescent``, and whether ``fsSelection``
sets ``USE_TYPO_METRICS`` (bit 7). It drives no Excel; the header records the build of the Excel
whose fonts were read.

``write`` keeps, per family, the regular file's numbers by the rule Excel follows on both
platforms (CAPTURING.md section 2 item 160): the typographic ascender and descender when
``USE_TYPO_METRICS`` is set, else ``usWinAscent`` and ``usWinDescent``; the line gap is the
captured line pitch of the platform's text boxes (``_drawing_mac.LINES``,
``_drawing_windows.LINES``) in whole units less the two. It must equal the file's own, the
``hhea`` total less the two and at least 0, but where :data:`OWN_GAP` says the platform's file
differs. Courier is drawn as Courier New on both platforms, Helvetica as Arial on Windows, as the
drawing tables show; Helvetica on the Mac, macOS's own face, takes its ``hhea`` numbers.
"""

from __future__ import annotations

import plistlib
import struct
import sys
from pathlib import Path

from capture.cli import checked

ROOT = Path(__file__).resolve().parents[1]
EXCEL = Path("/Applications/Microsoft Excel.app")
DIRECTORIES = (
    EXCEL / "Contents" / "Resources" / "DFonts",
    Path("/Library/Fonts"),
    Path("/System/Library/Fonts/Supplemental"),
    Path("/System/Library/Fonts"),
)
OUT = ROOT / "tests" / "captures" / "face_metrics.layout.tsv"
MODULE = ROOT / "src" / "xlformat" / "_face_metrics.py"
COLUMNS = (
    "family\tstyle\tfile\tversion\tunits_per_em\thhea_ascender\thhea_descender\thhea_line_gap\t"
    "typo_ascender\ttypo_descender\ttypo_line_gap\twin_ascent\twin_descent\tuse_typo_metrics"
)
DRAWN_AS = {
    "mac": {"Courier": "Courier New"},
    "windows": {"Courier": "Courier New", "Helvetica": "Arial"},
}
"""Families each platform draws in another family's file (their drawing tables agree)."""
HHEA_FACES = {"mac": ("Helvetica",), "windows": ()}
"""Faces whose ``hhea`` numbers Excel takes: macOS's Helvetica, on the Mac."""
OWN_GAP = {("windows", "Times New Roman")}
"""Where the platform's own file has another line gap than the Mac's: Windows' Times New Roman,
87 units (its captured pitch and first baseline at zoom 100 both show it)."""
TOLERANCE = 0.6  # of a unit: the captured pitch's distance from a whole number of units


def _names(data: bytes, base: int, tables: dict[str, int]) -> dict[int, str]:
    name = tables["name"]
    count, strings = struct.unpack(">HH", data[name + 2 : name + 6])
    found: dict[int, str] = {}
    for i in range(count):
        pid, _eid, lang, nid, length, offset = struct.unpack(
            ">HHHHHH", data[name + 6 + 12 * i : name + 18 + 12 * i]
        )
        raw = data[name + strings + offset : name + strings + offset + length]
        if pid == 3 and lang == 0x409:
            found.setdefault(nid, raw.decode("utf-16-be", "replace"))
        elif pid == 1 and lang == 0:
            found.setdefault(nid, raw.decode("mac_roman"))
    del base
    return found


def faces(path: Path) -> list[dict[str, object]]:
    """The vertical numbers of each face in a font file (a ``.ttc`` holds several)."""
    data = path.read_bytes()
    bases = [0]
    if data[:4] == b"ttcf":
        (count,) = struct.unpack(">I", data[8:12])
        bases = list(struct.unpack(f">{count}I", data[12 : 12 + 4 * count]))
    out = []
    for base in bases:
        (count,) = struct.unpack(">H", data[base + 4 : base + 6])
        tables = {}
        for i in range(count):
            tag, _, offset, _ = struct.unpack(
                ">4sIII", data[base + 12 + 16 * i : base + 28 + 16 * i]
            )
            tables[tag.decode("latin-1")] = offset
        if not {"head", "hhea", "OS/2", "name"} <= tables.keys():
            continue
        names = _names(data, base, tables)
        hhea, os2 = tables["hhea"], tables["OS/2"]
        ascender, descender, gap = struct.unpack(">hhh", data[hhea + 4 : hhea + 10])
        (selection,) = struct.unpack(">H", data[os2 + 62 : os2 + 64])
        typo = struct.unpack(">hhh", data[os2 + 68 : os2 + 74])
        win = struct.unpack(">HH", data[os2 + 74 : os2 + 78])
        out.append(
            {
                "family": names.get(1, ""),
                "style": names.get(2, ""),
                "file": path.name,
                "version": names.get(5, "").split(";")[0].strip(),
                "units_per_em": struct.unpack(
                    ">H", data[tables["head"] + 18 : tables["head"] + 20]
                )[0],
                "hhea": (ascender, descender, gap),
                "typo": typo,
                "win": win,
                "use_typo_metrics": int(bool(selection & 0x80)),
            }
        )
    return out


def excel_version() -> str:
    """The version of the Excel whose fonts are read, from its bundle (Excel is not started)."""
    with (EXCEL / "Contents" / "Info.plist").open("rb") as f:
        info = plistlib.load(f)
    build = str(info["CFBundleVersion"]).rsplit(".", 1)[-1]  # 16.115.26110837: its last part
    return f"{info['CFBundleShortVersionString']} ({build})"


def read() -> Path:
    """Record every drawing family's files, the first directory holding a style winning."""
    from xlformat import _drawing_mac

    wanted = {family.lower(): family for family in _drawing_mac.LINES}
    found: dict[tuple[str, str], dict[str, object]] = {}
    for directory in DIRECTORIES:
        for path in sorted(directory.iterdir()):
            if path.suffix.lower() not in (".ttf", ".otf", ".ttc"):
                continue
            try:
                in_file = faces(path)
            except (OSError, struct.error):
                continue
            for face in in_file:
                family = wanted.get(str(face["family"]).lower())
                if family is None:
                    continue
                found.setdefault((family, str(face["style"])), face)
    lines = [
        "# suite: face_metrics (capture/face_metrics.py read)",
        f"# excel_build: {excel_version()}",
        "# method: the font files Excel for Mac draws with (its bundled fonts first, then "
        "/Library/Fonts and macOS's), read with the standard library; Excel not started",
        COLUMNS,
    ]
    for (family, style), face in sorted(found.items()):
        lines.append(
            "\t".join(
                str(v)
                for v in (
                    family,
                    style,
                    face["file"],
                    face["version"],
                    face["units_per_em"],
                    *face["hhea"],  # type: ignore[misc]
                    *face["typo"],  # type: ignore[misc]
                    *face["win"],  # type: ignore[misc]
                    face["use_typo_metrics"],
                )
            )
        )
    OUT.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return OUT


def _regular() -> dict[str, dict[str, int]]:
    """Each family's regular face from the capture, its numbers as integers."""
    rows = [line.split("\t") for line in OUT.read_text(encoding="utf-8").splitlines()]
    rows = [r for r in rows if not r[0].startswith("#")]
    columns = rows[0]
    out = {}
    for r in rows[1:]:
        row = dict(zip(columns, r, strict=True))
        if row["style"] in ("Regular", "Roman"):
            out[row["family"]] = {
                k: int(v) for k, v in row.items() if k not in ("family", "style", "file", "version")
            }
    return out


def metrics(platform: str) -> dict[str, tuple[int, int, int, int]]:
    """family -> (units per em, ascent, descent, line gap) in the face's units, by the rule."""
    from xlformat import _drawing_mac, _drawing_windows

    table = _drawing_mac.LINES if platform == "mac" else _drawing_windows.LINES
    regular = _regular()
    out = {}
    for family, (pitch, _, _) in table.items():
        face = regular[DRAWN_AS[platform].get(family, family)]
        e = face["units_per_em"]
        hhea_total = face["hhea_ascender"] - face["hhea_descender"] + face["hhea_line_gap"]
        if family in HHEA_FACES[platform]:
            ascent, descent = face["hhea_ascender"], -face["hhea_descender"]
        elif face["use_typo_metrics"]:
            ascent, descent = face["typo_ascender"], -face["typo_descender"]
        else:
            ascent, descent = face["win_ascent"], face["win_descent"]
        units = pitch * e
        if abs(units - round(units)) > TOLERANCE:
            sys.exit(f"{platform} {family}: pitch {units:.2f} units, not whole")
        gap = round(units) - ascent - descent
        own = max(0, hhea_total - ascent - descent)
        if gap < 0 or (gap != own and (platform, family) not in OWN_GAP):
            sys.exit(f"{platform} {family}: line gap {gap} from the pitch, {own} in the file")
        out[family] = (e, ascent, descent, gap)
    return out


def render() -> str:
    """The text of ``_face_metrics.py``."""
    lines = [
        '"""Each face\'s ascent, descent and line gap in drawings (generated).',
        "",
        "Written by ``capture/face_metrics.py`` from ``tests/captures/face_metrics.layout.tsv``",
        "and the line pitch of ``_drawing_mac`` and ``_drawing_windows`` (CAPTURING.md section 2",
        "item 160); do not edit by hand. Per platform, family -> (units per em, ascent, descent,",
        "line gap) in the face's units.",
        '"""',
        "",
        "from __future__ import annotations",
    ]
    for platform in ("mac", "windows"):
        lines += ["", f"{platform.upper()}: dict[str, tuple[int, int, int, int]] = {{"]
        lines += [f'    "{family}": {values!r},' for family, values in metrics(platform).items()]
        lines.append("}")
    return "\n".join(lines) + "\n"


def main(argv: list[str]) -> None:
    action = checked(argv, __doc__, ("read", "write", "check"))[0]
    if action == "read":
        print(read())
    elif action == "write":
        MODULE.write_text(render(), encoding="utf-8")
        print(MODULE)
    elif MODULE.read_text(encoding="utf-8") != render():
        sys.exit(f"{MODULE} differs from the capture: run write")


if __name__ == "__main__":
    main(sys.argv[1:])
