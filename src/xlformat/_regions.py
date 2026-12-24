"""Each region's settings as Excel shows them by default, per platform.

``REGIONS[region][platform]`` states every field of ``RegionalSettings`` but ``region``. en-US: the
short date is captured on both platforms (CAPTURING.md section 2 item 70), the Mac's ``m/d/yy`` and
Windows' ``m/d/yyyy``; the other fields are what the captured formats show there.
"""

from __future__ import annotations

from collections.abc import Mapping
from typing import Any

_EN_US: dict[str, Any] = {
    "decimal_separator": ".",
    "thousands_separator": ",",
    "long_date": "dddd, mmmm d, yyyy",
    "time": "h:mm:ss AM/PM",
    "am_pm": ("AM", "PM"),
    "month_names": (
        "January", "February", "March", "April", "May", "June", "July", "August", "September",
        "October", "November", "December",
    ),
    "day_names": (
        "Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday",
    ),
    "currency": "$",
}  # fmt: skip

REGIONS: Mapping[str, Mapping[str, Mapping[str, Any]]] = {
    "en-US": {
        "mac": {**_EN_US, "short_date": "m/d/yy"},
        "windows": {**_EN_US, "short_date": "m/d/yyyy"},
    },
}
