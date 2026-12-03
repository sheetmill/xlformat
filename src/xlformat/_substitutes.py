"""Names Excel measures as another face, per platform (generated).

Written by ``capture/substitutes.py fit`` from ``tests/captures/substitutes/`` and
``tests/captures/windows/substitutes/``; do not edit by hand. ``MAC`` and ``WINDOWS``
list a name when every captured text in every style, size, family value and Normal
font autofits exactly as the face it maps to. A name in neither: on the Mac the family
value and charset change nothing and the style decides (``MAC_FALLBACK``; the names the
captures show the Mac lacks are ``MAC_ABSENT``), on Windows the ``<family val>`` the
file records decides (``WINDOWS_FALLBACK``: 1 Roman, 2 Swiss, 3 Modern, 4 Script,
5 Decorative, 0 none). ``None``: the captures show no one measured face.
"""

from __future__ import annotations

MAC: dict[str, str] = {
    "Arial MT": "Arial",
    "Helv": "Helvetica",
}
WINDOWS: dict[str, str] = {}
MAC_ABSENT: tuple[str, ...] = (
    "MS Sans Serif",
    "P-TIMES",
    "CG Times",
    "Carlito",
    "Liberation Sans",
)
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
