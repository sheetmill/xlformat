"""Names Excel measures as another face, per platform (generated).

Written by ``capture/substitutes.py fit`` from ``tests/captures/substitutes/`` and
``tests/captures/windows/substitutes/``; do not edit by hand. ``MAC`` and ``WINDOWS``
list the names Excel resolves by name: to the face whose autofit widths equal theirs
at every captured text, style, size, family value and Normal font, or to themselves
where they match no measured face anywhere (Excel draws a face of that name). A name
in neither is drawn by the rule: on the Mac the style decides (``MAC_FALLBACK``; the
family value and charset change nothing), on Windows the ``<family val>`` the file
records (``WINDOWS_FALLBACK``: 1 Roman, 2 Swiss, 3 Modern, 4 Script, 5 Decorative,
0 none). ``None``: the captures show no one measured face.
"""

from __future__ import annotations

MAC: dict[str, str] = {
    "Arial MT": "Arial",
    "Geneva": "Geneva",
    "Helv": "Helvetica",
}
WINDOWS: dict[str, str] = {
    "Helv": "MS Sans Serif",
}
MAC_FALLBACK: dict[str, str | None] = {
    "regular": "Times New Roman",
    "bold": "Helvetica",
    "italic": None,
    "bold italic": None,
}
WINDOWS_FALLBACK: dict[int, str | None] = {
    0: "Arial",
    1: "Times New Roman",
    2: "Arial",
    3: "Courier New",
    4: "Arial",
    5: "Arial",
}
# a name the rule draws otherwise under one family value (captured)
WINDOWS_BY_FAMILY: dict[tuple[str, int], str] = {
    ("CG Times", 0): "Times New Roman",
}
