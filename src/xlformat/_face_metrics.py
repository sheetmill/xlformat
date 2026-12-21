"""Each face's ascent, descent and line gap in drawings and charts (generated).

Written by ``capture/face_metrics.py`` from ``tests/captures/face_metrics.layout.tsv``
and the line pitch of ``_drawing_mac`` and ``_drawing_windows`` (CAPTURING.md section 2
item 160); do not edit by hand. Per platform, family -> (units per em, ascent, descent,
line gap) in the face's units.
"""

from __future__ import annotations

MAC: dict[str, tuple[int, int, int, int]] = {
    "Aptos": (2048, 1923, 577, 0),
    "Aptos Narrow": (2048, 1923, 577, 0),
    "Arial": (2048, 1854, 434, 67),
    "Arial Black": (2048, 2254, 634, 0),
    "Arial Narrow": (2048, 1888, 431, 31),
    "Book Antiqua": (2048, 1967, 578, 0),
    "Bookman Old Style": (2048, 1831, 473, 100),
    "Calibri": (2048, 1950, 550, 0),
    "Calibri Light": (2048, 1950, 550, 0),
    "Cambria": (2048, 1946, 455, 0),
    "Candara": (2048, 1950, 550, 0),
    "Century Gothic": (2048, 1989, 451, 71),
    "Comic Sans MS": (2048, 2257, 597, 0),
    "Consolas": (2048, 1884, 514, 0),
    "Courier": (2048, 1705, 615, 0),
    "Courier New": (2048, 1705, 615, 0),
    "Garamond": (2048, 1765, 539, 0),
    "Georgia": (2048, 1878, 449, 0),
    "Haettenschweiler": (1000, 920, 120, 27),
    "Helvetica": (2048, 1577, 471, 0),
    "Impact": (2048, 2066, 432, 0),
    "Lucida Console": (2048, 1616, 432, 0),
    "Rockwell": (2048, 1937, 468, 0),
    "Tahoma": (2048, 2049, 423, 0),
    "Times New Roman": (2048, 1825, 443, 0),
    "Trebuchet MS": (2048, 1923, 455, 0),
    "Verdana": (2048, 2059, 430, 0),
}

WINDOWS: dict[str, tuple[int, int, int, int]] = {
    "Aptos": (2048, 1923, 577, 0),
    "Aptos Narrow": (2048, 1923, 577, 0),
    "Arial": (2048, 1854, 434, 67),
    "Arial Black": (2048, 2254, 634, 0),
    "Arial Narrow": (2048, 1888, 431, 31),
    "Book Antiqua": (2048, 1967, 578, 0),
    "Bookman Old Style": (2048, 1831, 473, 100),
    "Calibri": (2048, 1950, 550, 0),
    "Calibri Light": (2048, 1950, 550, 0),
    "Cambria": (2048, 1946, 455, 0),
    "Candara": (2048, 1950, 550, 0),
    "Century Gothic": (2048, 1989, 451, 71),
    "Comic Sans MS": (2048, 2257, 597, 0),
    "Consolas": (2048, 1884, 514, 0),
    "Courier": (2048, 1705, 615, 0),
    "Courier New": (2048, 1705, 615, 0),
    "Garamond": (2048, 1765, 539, 0),
    "Georgia": (2048, 1878, 449, 0),
    "Haettenschweiler": (1000, 920, 120, 27),
    "Helvetica": (2048, 1854, 434, 67),
    "Impact": (2048, 2066, 432, 0),
    "Lucida Console": (2048, 1616, 432, 0),
    "Rockwell": (2048, 1937, 468, 0),
    "Tahoma": (2048, 2049, 423, 0),
    "Times New Roman": (2048, 1825, 443, 87),
    "Trebuchet MS": (2048, 1923, 455, 0),
    "Verdana": (2048, 2059, 430, 0),
}
