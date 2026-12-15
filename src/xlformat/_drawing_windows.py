"""Where Excel for Windows puts the lines of a text box, per face (generated).

Written by ``capture/drawing_fit.py`` from the text boxes of CAPTURING.md section 2
items 149 to 154 and 156; do not edit by hand.
``LINES`` holds per family, each over the size: the line pitch (a fitted box's line
height over 1.0097), the first baseline below the box's top as zoom 400 and 200 show
it, and the first baseline from which Excel places the lines at zoom 100
(``drawing_baselines``).
"""

from __future__ import annotations

LINES: dict[str, tuple[float, float, float]] = {
    "Aptos": (1.22077, 0.9219, 0.939),
    "Aptos Narrow": (1.22078, 0.9223, 0.939),
    "Arial": (1.15007, 0.9219, 0.9378),
    "Arial Black": (1.41009, 1.0862, 1.1007),
    "Arial Narrow": (1.14758, 0.9212, 0.937),
    "Book Antiqua": (1.2428, 0.9422, 0.9606),
    "Bookman Old Style": (1.17393, 0.9223, 0.9429),
    "Calibri": (1.22078, 0.9375, 0.9521),
    "Calibri Light": (1.22078, 0.9375, 0.9522),
    "Cambria": (1.1724, 0.9375, 0.9501),
    "Candara": (1.22078, 0.9375, 0.9522),
    "Century Gothic": (1.22612, 0.9899, 1.0059),
    "Comic Sans MS": (1.39365, 1.125, 1.13),
    "Consolas": (1.17098, 0.9049, 0.92),
    "Courier": (1.13285, 0.8193, 0.8325),
    "Courier New": (1.13285, 0.8125, 0.8325),
    "Garamond": (1.12507, 0.848, 0.8617),
    "Georgia": (1.13632, 0.9017, 0.9171),
    "Haettenschweiler": (1.06688, 0.9375, 0.9468),
    "Helvetica": (1.15007, 0.9223, 0.9378),
    "Impact": (1.21987, 0.9899, 1.0088),
    "Lucida Console": (1.00006, 0.7751, 0.7891),
    "Rockwell": (1.17442, 0.929, 0.9457),
    "Tahoma": (1.20709, 0.9899, 1.0004),
    "Times New Roman": (1.15007, 0.9212, 0.9333),
    "Trebuchet MS": (1.16119, 0.9223, 0.939),
    "Verdana": (1.2155, 0.9899, 1.0054),
}
