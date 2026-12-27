"""Windows' language ids by region, from Microsoft's own list.

    uv run python -m capture.language_ids write PAGE  # src/xlformat/_language_ids.py from the page

PAGE is the saved HTML of the table in [MS-LCID], *Windows Language Code Identifier (LCID)
Reference*: https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-lcid/a9eac961-e77d-41a6-90a5-ce1a8b0cdb9c
Its rows give a language, a location, an id, a name and the first Windows that has it. Rows whose
id is 0x1000 have none of their own. Python's ``locale.windows_locale`` is no source: it differs
between patch releases, and older ones give India the id of Singapore.
"""

from __future__ import annotations

import html
import re
import sys
import textwrap
from pathlib import Path

from capture.cli import checked

OUTPUT = Path(__file__).resolve().parents[1] / "src" / "xlformat" / "_language_ids.py"
MARK = "# generated below\n"
NONE = 0x1000
ALSO = {"es-es": "es-es_tradnl"}
"""Spain has a second id, for its traditional sorting; the lower one stands first."""
WITHOUT_SCRIPT = {
    "az-az": "az-latn-az", "bs-ba": "bs-latn-ba", "tg-tj": "tg-cyrl-tj", "uz-uz": "uz-latn-uz",
}  # fmt: skip
"""macOS leaves out a language's usual script, where the list names a script alone."""


def listed(page: str) -> dict[str, int]:
    """The ids of the page's table by name, in lower case."""
    ids = {}
    for row in re.findall(r"<tr[^>]*>(.*?)</tr>", page, re.DOTALL):
        cells = [
            html.unescape(re.sub(r"<[^>]+>", "", cell)).strip()
            for cell in re.findall(r"<td[^>]*>(.*?)</td>", row, re.DOTALL)
        ]
        if len(cells) == 5 and re.fullmatch(r"0x[0-9A-Fa-f]{4,5}", cells[2]):
            ids[cells[3].lower()] = int(cells[2], 16)
    return {name: number for name, number in ids.items() if number != NONE}


def render(page: str) -> str:
    """The text of ``_language_ids.py``."""
    ids = listed(page)
    found = {name: [ids[name]] for name in ids if "-" in name and "_" not in name}
    for name, other in ALSO.items():
        found[name] = sorted([*found[name], ids[other]])
    found |= {name: [ids[other]] for name, other in WITHOUT_SCRIPT.items()}
    text = " ".join(
        f"{name}:{','.join(f'{n:x}' for n in numbers)}" for name, numbers in sorted(found.items())
    )
    lines = textwrap.wrap(text, 90, break_long_words=False, break_on_hyphens=False)
    body = [f'    "{line} "\n' for line in lines[:-1]] + [f'    "{lines[-1]}"\n']
    head = OUTPUT.read_text(encoding="utf-8").partition(MARK)[0]
    return "".join([head, MARK, "_IDS = (\n", *body, ")\n"])


def main(argv: list[str]) -> None:
    """Command-line entry point."""
    match argv:
        case ["write", page]:
            OUTPUT.write_text(render(Path(page).read_text(encoding="utf-8")), encoding="utf-8")
        case _:
            sys.exit(__doc__)


if __name__ == "__main__":
    main(checked(sys.argv[1:], __doc__, ("write",)))
