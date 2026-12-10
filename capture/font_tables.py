"""The few numbers of each face's font file that place its rules (underline, strikethrough).

    uv run python -m capture.font_tables          # print them, one line per face
    uv run python -m capture.font_tables write    # write src/xlformat/_hinted_windows.py
    uv run python -m capture.font_tables check    # fail if that module differs from the files

Reads the TrueType files Excel for Mac draws with (its bundled fonts, else macOS's) with the
standard library: ``head.unitsPerEm``, ``post.underlinePosition`` and ``underlineThickness``,
``OS/2.yStrikeoutPosition``, ``yStrikeoutSize`` and ``usWinDescent``. The package stores these
numbers, not the files (``xlformat._measure._RULE_TABLES``, ``_WINDOWS_ONLY_RULE_TABLES``).

``write`` stores the hinted descent Excel for Windows draws an accounting underline at for the
faces in ``HINTED``: ``-yMin`` of the ``VDMX`` group for a 1:1 aspect ratio and the Windows
character set (``bCharSet`` 1), by ppem (CAPTURING.md section 2 item 101). Tahoma's file has
only a group for ``bCharSet`` 0, which Excel's lines do not follow, so it is not written.
"""

from __future__ import annotations

import struct
import sys
from pathlib import Path

BUNDLED = Path("/Applications/Microsoft Excel.app/Contents/Resources/DFonts")
SYSTEM = Path("/System/Library/Fonts/Supplemental")
FILES = {
    "Calibri": BUNDLED / "Calibri.ttf",
    "Aptos Narrow": BUNDLED / "Aptos-Narrow.ttf",
    "Arial": BUNDLED / "arial.ttf",
    "Times New Roman": BUNDLED / "times.ttf",
    "Courier New": SYSTEM / "Courier New.ttf",
    "Georgia": SYSTEM / "Georgia.ttf",
    "Arial Narrow": SYSTEM / "Arial Narrow.ttf",
    "Tahoma": BUNDLED / "tahoma.ttf",
    "Verdana": BUNDLED / "Verdana.ttf",
}
# the styles' files, for Excel for Windows' lines in bold and italic (CAPTURING.md item 104)
STYLE_FILES = {
    "Calibri bold": BUNDLED / "Calibrib.ttf",
    "Calibri italic": BUNDLED / "Calibrii.ttf",
    "Calibri bold italic": BUNDLED / "Calibriz.ttf",
    "Aptos Narrow bold": BUNDLED / "Aptos-Narrow-Bold.ttf",
    "Aptos Narrow italic": BUNDLED / "Aptos-Narrow-Italic.ttf",
    "Aptos Narrow bold italic": BUNDLED / "Aptos-Narrow-Bold-Italic.ttf",
    "Arial bold": BUNDLED / "arialbd.ttf",
    "Arial italic": BUNDLED / "ariali.ttf",
    "Arial bold italic": BUNDLED / "arialbi.ttf",
    "Times New Roman bold": BUNDLED / "timesbd.ttf",
    "Times New Roman italic": BUNDLED / "timesi.ttf",
    "Times New Roman bold italic": BUNDLED / "timesbi.ttf",
    "Arial Narrow bold": SYSTEM / "Arial Narrow Bold.ttf",
    "Arial Narrow italic": SYSTEM / "Arial Narrow Italic.ttf",
    "Arial Narrow bold italic": SYSTEM / "Arial Narrow Bold Italic.ttf",
    "Tahoma bold": BUNDLED / "tahomabd.ttf",
    # Tahoma has no italic files (the Windows job's font list): its italics take the upright ones
    "Tahoma italic": BUNDLED / "tahoma.ttf",
    "Tahoma bold italic": BUNDLED / "tahomabd.ttf",
    "Verdana bold": BUNDLED / "Verdana Bold.ttf",
    "Verdana italic": BUNDLED / "Verdana Italic.ttf",
    "Verdana bold italic": BUNDLED / "Verdana Bold Italic.ttf",
}
# the faces and styles whose hinted descent (VDMX) the package stores for Excel for Windows
HINTED = (
    "Times New Roman",
    "Arial Narrow",
    "Verdana",
    "Georgia",
    "Courier New",
    "Arial bold",
    "Arial italic",
    "Arial bold italic",
    "Times New Roman bold",
    "Times New Roman italic",
    "Times New Roman bold italic",
    "Arial Narrow bold",
    "Arial Narrow italic",
    "Arial Narrow bold italic",
    "Verdana bold",
    "Verdana italic",
    "Verdana bold italic",
)
MODULE = Path(__file__).parents[1] / "src" / "xlformat" / "_hinted_windows.py"


def _offsets(data: bytes) -> dict[str, int]:
    count = struct.unpack(">H", data[4:6])[0]
    offsets = {}
    for i in range(count):
        tag, _, offset, _ = struct.unpack(">4sIII", data[12 + 16 * i : 28 + 16 * i])
        offsets[tag.decode("latin-1")] = offset
    return offsets


def tables(path: Path) -> dict[str, int]:
    data = path.read_bytes()
    offsets = _offsets(data)
    head, post, os2 = offsets["head"], offsets["post"], offsets["OS/2"]
    position, thickness = struct.unpack(">hh", data[post + 8 : post + 12])
    strike_size, strike_position = struct.unpack(">hh", data[os2 + 26 : os2 + 30])
    win_descent = struct.unpack(">H", data[os2 + 76 : os2 + 78])[0]
    return {
        "upem": struct.unpack(">H", data[head + 18 : head + 20])[0],
        "underline_position": position,
        "underline_thickness": thickness,
        "strikeout_position": strike_position,
        "strikeout_size": strike_size,
        "win_descent": win_descent,
    }


def hinted_descents(path: Path) -> tuple[int, list[int]] | None:
    """The first ppem and ``-yMin`` at each ppem from it of the file's ``VDMX`` group for a 1:1
    aspect ratio and ``bCharSet`` 1; None without one."""
    data = path.read_bytes()
    base = _offsets(data).get("VDMX")
    if base is None:
        return None
    _version, _records, ratios = struct.unpack(">HHH", data[base : base + 6])
    for i in range(ratios):
        charset, x, y_start, y_end = data[base + 6 + 4 * i : base + 10 + 4 * i]
        if (charset, x, y_start, y_end) != (1, 1, 1, 1):
            continue
        at = base + 6 + 4 * ratios + 2 * i
        group = base + struct.unpack(">H", data[at : at + 2])[0]
        count, first, last = struct.unpack(">HBB", data[group : group + 4])
        found = {}
        for k in range(count):
            ppem, _y_max, y_min = struct.unpack(
                ">Hhh", data[group + 4 + 6 * k : group + 10 + 6 * k]
            )
            found[ppem] = -y_min
        assert sorted(found) == list(range(first, last + 1)), path
        return first, [found[p] for p in range(first, last + 1)]
    return None


def render() -> str:
    """The text of ``_hinted_windows.py``."""
    lines = [
        '"""Font numbers of faces Excel for Windows draws rules in (generated; do not edit).',
        "",
        "Written by ``capture/font_tables.py write`` from the faces' ``VDMX`` tables (1:1",
        "aspect ratio, ``bCharSet`` 1; CAPTURING.md section 2 item 101): family (lower case) ->",
        "(the first ppem, the descent in pixels at each ppem from it); the bold and italic",
        "files' rule numbers (item 104).",
        '"""',
        "",
        "HINTED_DESCENT: dict[str, tuple[int, bytes]] = {",
    ]
    for face in HINTED:
        found = hinted_descents(FILES.get(face) or STYLE_FILES[face])
        assert found is not None, face
        first, values = found
        text = bytes(values).hex()
        lines.append(f'    "{face.lower()}": (')
        lines.append(f"        {first},")
        lines.append("        bytes.fromhex(")
        lines += [f'            "{text[k : k + 80]}"' for k in range(0, len(text), 80)]
        lines.append("        ),")
        lines.append("    ),")
    lines.append("}")
    lines += [
        "",
        "# family and style (lower case) -> (post.underlinePosition, underlineThickness,",
        "# OS/2.yStrikeoutPosition, yStrikeoutSize, usWinDescent) of the style's file, 2048 an em",
        "STYLE_RULE_TABLES: dict[str, tuple[int, int, int, int, int]] = {",
    ]
    for name, path in STYLE_FILES.items():
        t = tables(path)
        assert t["upem"] == 2048, name
        values = (
            t["underline_position"],
            t["underline_thickness"],
            t["strikeout_position"],
            t["strikeout_size"],
            t["win_descent"],
        )
        lines.append(f'    "{name.lower()}": {values!r},')
    lines.append("}")
    return "\n".join(lines) + "\n"


def main(argv: list[str]) -> None:
    """Command-line entry point."""
    if argv == ["write"]:
        MODULE.write_text(render(), encoding="utf-8")
        return
    if argv == ["check"]:
        if MODULE.read_text(encoding="utf-8") != render():
            sys.exit(f"{MODULE} differs from the font files: run write")
        return
    if argv:
        sys.exit(__doc__)
    for face, path in FILES.items():
        print(face, tables(path))


if __name__ == "__main__":
    main(sys.argv[1:])
