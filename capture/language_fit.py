"""Write ``src/xlformat/_languages.py`` from the captures of language tags.

    uv run python -m capture.language_fit write
    uv run python -m capture.language_fit check   # fails when the file is not what write makes

Reads ``language_names`` and ``language_tags`` of both platforms: every tag's months, days and half
days, the months again beside a day's number. No Excel. Tags of one language on a platform share an
entry, and the two platforms share a language they name alike.
"""

from __future__ import annotations

import sys
from pathlib import Path

from capture.cli import checked
from capture.regional_cases import MONTHS_2026, WEEK_2026
from capture.schema import read_rows

ROOT = Path(__file__).resolve().parents[1]
OUTPUT = ROOT / "src" / "xlformat" / "_languages.py"
CAPTURES = ROOT / "tests" / "captures"
HEADER = '''"""The names each language tag shows (generated).

Written by ``capture/language_fit.py`` from ``tests/captures/language_names.tsv.gz`` and its Windows
twin; do not edit by hand. ``LANGUAGES`` holds each language once: the months, the short
months, the days from Sunday, the short days and the half days' texts, each a text joined by ``|``.
``TAGS`` gives a tag's language on the Mac and on Windows, -1 where it is the viewer's: a language
id in hexadecimal or a name, in lower case.
"""

# fmt: off
LANGUAGES: tuple[tuple[str, ...], ...] = (
'''
Language = tuple[str, ...]


def languages(folder: Path) -> dict[str, Language | None]:
    """Each tag's names as one platform's capture gives them."""
    found: dict[str, dict[tuple[str, str], str]] = {}
    for row in read_rows(folder / "language_names.tsv.gz")[1]:
        tag, code = row.format_string[3:].split("]", 1)
        found.setdefault(tag, {})[code, row.tag] = row.expected_text
    return {tag: _language(tag, texts) for tag, texts in found.items()}


def _language(tag: str, texts: dict[tuple[str, str], str]) -> Language | None:
    if texts['AM/PM"|"A/P', "text:morning"] == "AM|A":
        return None  # a tag this platform does not know, whose A/P stays
    months, short = [], []
    for label, _ in MONTHS_2026:
        long, brief, first = texts['mmmm"|"mmm"|"mmmmm', f"text:{label}"].split("|")
        beside = texts['d mmmm"|"mmm', f"text:{label}"]
        if (beside, first) != (f"5 {long}|{brief}", long[:1]):
            sys.exit(f"[$-{tag}] {label}: {long!r} and {brief!r} alone, {beside!r} beside a day")
        months.append(long)
        short.append(brief)
    week = [texts['dddd"|"ddd', f"text:{label}"].split("|") for label, _ in WEEK_2026]
    halves = [texts['AM/PM"|"A/P', f"text:{h}"].split("|")[0] for h in ("morning", "afternoon")]
    return (
        "|".join(months),
        "|".join(short),
        "|".join(d for d, _ in week),
        "|".join(d for _, d in week),
        "|".join(halves),
    )


def render() -> str:
    """The module's text."""
    mac, windows = languages(CAPTURES), languages(CAPTURES / "windows")
    order: dict[Language, int] = {}
    tags: dict[str, tuple[int, int]] = {}
    for tag in mac:
        names = (mac[tag], windows[tag])
        pair = [-1 if n is None else order.setdefault(n, len(order)) for n in names]
        key = tag.lower().lstrip("0") if tag[:1].isdigit() else tag.lower()
        tags[key] = (pair[0], pair[1])
    lines = [HEADER.rstrip("\n")]
    for language in order:
        lines += ["    (", *(f"        {part!a}," for part in language), "    ),"]
    lines += [")", "TAGS: dict[str, tuple[int, int]] = {"]
    lines += [f"    {tag!r}: {pair}," for tag, pair in tags.items()]
    return "\n".join([*lines, "}", ""])


def main(argv: list[str]) -> None:
    """Command-line entry point."""
    text = render()
    if argv == ["write"]:
        OUTPUT.write_text(text, encoding="utf-8")
        print(f"wrote {OUTPUT}: {len(text)} characters")
    elif OUTPUT.read_text(encoding="utf-8") != text:
        sys.exit(f"{OUTPUT} is not what the captures give; run write")


if __name__ == "__main__":
    main(checked(sys.argv[1:], __doc__, ("write", "check")))
