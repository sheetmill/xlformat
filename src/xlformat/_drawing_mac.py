"""Where Excel for Mac puts the lines of a text box, per face (generated).

Written by ``capture/drawing_fit.py`` from the text boxes of CAPTURING.md section 2 items
145, 147 and 148; do not edit by hand. ``LINES`` holds per family the line height and the
first baseline below the box's top, each over the size.
"""

from __future__ import annotations

LINES: dict[str, tuple[float, float]] = {
    "Aptos": (1.2326, 0.9244),
    "Aptos Narrow": (1.2326, 0.9214),
    "Arial": (1.1612, 0.9244),
    "Arial Black": (1.4238, 1.083),
    "Arial Narrow": (1.1587, 0.9177),
    "Book Antiqua": (1.2549, 0.948),
    "Bookman Old Style": (1.1853, 0.9214),
    "Calibri": (1.2326, 0.9393),
    "Calibri Light": (1.2326, 0.9353),
    "Cambria": (1.1838, 0.9353),
    "Candara": (1.2326, 0.9353),
    "Century Gothic": (1.238, 0.985),
    "Comic Sans MS": (1.4072, 1.1329),
    "Consolas": (1.1823, 0.902),
    "Courier": (1.1438, 0.8243),
    "Courier New": (1.1438, 0.8172),
    "Garamond": (1.136, 0.8615),
    "Georgia": (1.1473, 0.901),
    "Haettenschweiler": (1.0774, 0.9353),
    "Helvetica": (1.0098, 0.7552),
    "Impact": (1.2317, 0.9933),
    "Lucida Console": (1.0098, 0.7745),
    "Rockwell": (1.1858, 0.9353),
    "Tahoma": (1.2188, 0.985),
    "Times New Roman": (1.1182, 0.8785),
    "Trebuchet MS": (1.1724, 0.9214),
    "Verdana": (1.2273, 0.9831),
}
