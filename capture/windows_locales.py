"""What Windows itself holds for each of its locales: patterns, names and country code.

    python windows_locales.py OUT  # on Windows, with Python alone; OUT is .json.gz, or - for JSON

Writes ``tests/captures/windows/windows_locales.json.gz``, which ``capture/country_fit.py``
reads. The locales are those ``EnumSystemLocalesEx`` gives that name a country by two letters
(``de-DE``, ``az-Cyrl-AZ``), so not a language alone nor ``es-419``, and without the variants that
differ by their sorting (``de-DE_phoneb``). Each value is ``GetLocaleInfoEx``'s, named as the
registry names it (``iso`` is the country's two letters). ``LOCALE_NOUSEROVERRIDE`` asks for
Windows' own value where the user has another, so nothing the user set is read. Excel is not used.
CAPTURING.md section 2 item 169.
"""

from __future__ import annotations

import ctypes
import gzip
import json
import sys
from pathlib import Path
from typing import Any

NO_USER_OVERRIDE = 0x80000000
# LCTYPE constants (winnls.h)
VALUES = {
    "iCountry": 0x5, "sLanguage": 0x3, "sList": 0xC, "sDecimal": 0xE, "sThousand": 0xF,
    "sCurrency": 0x14, "iCurrency": 0x1B, "iNegCurr": 0x1C, "sShortDate": 0x1F, "sLongDate": 0x20,
    "sTimeFormat": 0x1003, "s1159": 0x28, "s2359": 0x29, "iFirstDayOfWeek": 0x100C,
    "iCalendarType": 0x1009, "iso": 0x5A, "sShortTime": 0x79,
}  # fmt: skip
NAMES = {  # January to December, Sunday to Saturday (Windows' lists of days start on Monday)
    "month_names": range(0x38, 0x44),
    "short_month_names": range(0x44, 0x50),
    "day_names": (0x30, *range(0x2A, 0x30)),
    "short_day_names": (0x37, *range(0x31, 0x37)),
}


def locales() -> dict[str, dict[str, Any]]:
    """Each locale's values and names, in Windows' order."""
    kernel: Any = ctypes.WinDLL("kernel32")  # type: ignore[attr-defined,unused-ignore]
    callback: Any = ctypes.WINFUNCTYPE(  # type: ignore[attr-defined,unused-ignore]
        ctypes.c_int, ctypes.c_wchar_p, ctypes.c_uint32, ctypes.c_void_p
    )
    ask = kernel.GetLocaleInfoEx
    ask.argtypes = [ctypes.c_wchar_p, ctypes.c_uint32, ctypes.c_wchar_p, ctypes.c_int]
    names: list[str] = []

    def found(name: str, _flags: int, _parameter: object) -> int:
        names.append(name)
        return 1

    kernel.EnumSystemLocalesEx(callback(found), 0, None, None)

    def value(name: str, kind: int) -> str | None:
        buffer = ctypes.create_unicode_buffer(256)
        return buffer.value if ask(name, kind | NO_USER_OVERRIDE, buffer, len(buffer)) else None

    every = {
        name: {key: value(name, kind) for key, kind in VALUES.items()}
        | {key: [value(name, kind) for kind in kinds] for key, kinds in NAMES.items()}
        for name in names
        if "-" in name and "_" not in name
    }
    return {name: held for name, held in every.items() if len(held["iso"] or "") == 2}


def main(argv: list[str]) -> None:
    """Command-line entry point."""
    if len(argv) != 1 or argv[0] in ("-h", "--help"):
        sys.exit(__doc__)
    text = (json.dumps(locales(), ensure_ascii=False, indent=0) + "\n").encode("utf-8")
    if argv[0] == "-":
        sys.stdout.buffer.write(text)
    else:
        Path(argv[0]).write_bytes(gzip.compress(text, mtime=0))


if __name__ == "__main__":
    main(sys.argv[1:])
