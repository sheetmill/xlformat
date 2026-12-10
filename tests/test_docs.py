"""Guards on the published documents: figures that match the data, current rules, live labels."""

from __future__ import annotations

import re
from functools import lru_cache
from pathlib import Path

from capture.schema import read_rows

import xlformat

ROOT = Path(__file__).resolve().parents[1]
CAPTURES = ROOT / "tests" / "captures"
MARKDOWN = [
    ROOT / name
    for name in (
        "README.md",
        "ARCHITECTURE.md",
        "CAPTURING.md",
        "QUIRKS.md",
        "CHANGELOG.md",
        "CONTRIBUTING.md",
        "SECURITY.md",
    )
] + sorted((ROOT / "docs").glob("*.md"))
CURRENT_ONLY = [
    ROOT / "QUIRKS.md",
    ROOT / "README.md",
    *sorted((ROOT / "docs").glob("*.md")),
    *sorted((ROOT / "src" / "xlformat").glob("*.py")),
]


@lru_cache(maxsize=2)
def _suite_rows(folder: Path = CAPTURES) -> dict[str, int]:
    return {
        path.name: len(read_rows(path)[1])
        for path in folder.iterdir()
        if path.name.endswith((".tsv", ".tsv.gz"))
        and ".measure." not in path.name
        and ".layout." not in path.name
    }


def test_published_suite_totals_match_the_captures() -> None:
    mac, windows = _suite_rows(), _suite_rows(CAPTURES / "windows")
    page = " ".join((ROOT / "docs" / "testing.md").read_text().split())
    match = re.search(
        r"In all, the Mac's (\d+) suite files \((\d+) with rows.*?hold ([\d,]+) rows, "
        r"and Excel for Windows' (\d+) suite files .*?\((\d+) with rows\) hold ([\d,]+) rows",
        page,
    )
    assert match is not None
    for rows, (files, with_rows, total) in (
        (mac, match.groups()[:3]),
        (windows, match.groups()[3:]),
    ):
        assert (int(files), int(with_rows)) == (len(rows), sum(1 for n in rows.values() if n))
        assert int(total.replace(",", "")) == sum(rows.values())
    architecture = (ROOT / "ARCHITECTURE.md").read_text()
    assert (
        f"`pytest`: the Mac's {len(mac)} suite files, {sum(mac.values()):,} rows, and Windows' "
        f"{len(windows)}, {sum(windows.values()):,} rows" in architecture
    )


def test_every_public_name_is_in_the_public_api_section() -> None:
    architecture = (ROOT / "ARCHITECTURE.md").read_text()
    section = architecture[architecture.index("## 11. Public API") : architecture.index("## 12.")]
    missing = [
        name for name in xlformat.__all__ if not re.search(rf"\b{re.escape(name)}\b", section)
    ]
    assert not missing


def test_the_public_api_import_block_is_the_public_names() -> None:
    architecture = (ROOT / "ARCHITECTURE.md").read_text()
    block = re.search(r"from xlformat import \((.*?)\)", architecture, flags=re.S)
    assert block is not None
    names = [n.strip() for n in block[1].split(",") if n.strip()]
    assert sorted(names) == sorted(xlformat.__all__)
    assert len(names) == len(set(names))


def test_the_testing_page_table_accounts_for_every_row() -> None:
    table = 0
    for line in (ROOT / "docs" / "testing.md").read_text().splitlines():
        cells = [cell.strip() for cell in line.split("|")]
        if len(cells) == 5 and re.fullmatch(r"\d[\d,]*(, \d[\d,]*)*", cells[2]):
            table += sum(int(n.replace(",", "")) for n in re.findall(r"\d+(?:,\d{3})*", cells[2]))
    assert table == sum(_suite_rows().values())


def test_user_facing_pages_state_the_current_rule() -> None:
    # superseded values and dated remarks belong in CAPTURING.md and the changelog
    superseded = re.compile(
        r"earlier version|An earlier|were removed on|\(was |\(20\d\d-\d\d-\d\d\)"
        r"|advances, rounded down|hinted per size"
    )
    hits = [
        f"{path.relative_to(ROOT)}: {match[0]}"
        for path in CURRENT_ONLY
        for match in superseded.finditer(path.read_text())
    ]
    assert not hits


def test_no_labels_without_a_target() -> None:
    label = re.compile(r"\(point [a-z]\)")
    hits = [str(path.relative_to(ROOT)) for path in MARKDOWN if label.search(path.read_text())]
    assert not hits


def test_every_module_architecture_names_exists() -> None:
    # a backticked `_name.py` (or `_glob_*.py`) in ARCHITECTURE.md is a module of src/xlformat
    text = (ROOT / "ARCHITECTURE.md").read_text(encoding="utf-8")
    names = set(re.findall(r"`(_[\w*]+\.py)`", text))
    assert names
    src = ROOT / "src" / "xlformat"
    assert sorted(n for n in names if not list(src.glob(n))) == []


def test_the_module_layout_lists_every_module() -> None:
    # ARCHITECTURE.md section 12 names each module of src/xlformat with a line of its own
    text = (ROOT / "ARCHITECTURE.md").read_text(encoding="utf-8")
    section = text[text.index("## 12. Module layout") : text.index("## 13.")]
    listed = set(re.findall(r"^  (_?\w+\.py) ", section, flags=re.MULTILINE))
    modules = {p.name for p in (ROOT / "src" / "xlformat").glob("*.py")}
    assert listed == modules, (sorted(modules - listed), sorted(listed - modules))


def test_the_skipped_color_count_is_the_list_length() -> None:
    from tests.test_captures import DISPLAY_FORMAT_COLOR_MISREPORTS

    words = {"fifteen": 15, "sixteen": 16, "seventeen": 17, "eighteen": 18, "nineteen": 19}
    want = len(DISPLAY_FORMAT_COLOR_MISREPORTS)
    pages = ("README.md", "QUIRKS.md", "docs/testing.md", "CAPTURING.md")
    found = 0
    for name in pages:
        text = " ".join((ROOT / name).read_text(encoding="utf-8").split())
        for word in re.findall(r"\b(\w+) color (?:readings|rows)\b", text, flags=re.IGNORECASE):
            assert words.get(word.lower()) == want, (name, word, want)
            found += 1
    assert found == len(pages)


def test_the_mac_layout_file_count_is_the_files() -> None:
    words = {
        "eighteen": 18,
        "nineteen": 19,
        "twenty": 20,
        "twenty-one": 21,
        "twenty-two": 22,
        "twenty-three": 23,
        "twenty-four": 24,
        "twenty-five": 25,
        "twenty-six": 26,
        "twenty-seven": 27,
        "twenty-eight": 28,
        "twenty-nine": 29,
        "thirty": 30,
        "thirty-one": 31,
        "thirty-two": 32,
        "thirty-three": 33,
        "thirty-four": 34,
        "thirty-five": 35,
        "thirty-six": 36,
        "thirty-seven": 37,
        "thirty-eight": 38,
        "thirty-nine": 39,
        "forty": 40,
        "forty-one": 41,
        "forty-two": 42,
        "forty-three": 43,
        "forty-four": 44,
        "forty-five": 45,
        "forty-six": 46,
        "forty-seven": 47,
        "forty-eight": 48,
        "forty-nine": 49,
        "fifty": 50,
        "fifty-one": 51,
        "fifty-two": 52,
        "fifty-three": 53,
        "fifty-four": 54,
        "fifty-five": 55,
        "fifty-six": 56,
        "fifty-seven": 57,
        "fifty-eight": 58,
        "fifty-nine": 59,
        "sixty": 60,
        "sixty-one": 61,
        "sixty-two": 62,
        "sixty-three": 63,
        "sixty-four": 64,
        "sixty-five": 65,
        "sixty-six": 66,
        "sixty-seven": 67,
        "seventy": 70,
    }
    page = " ".join((ROOT / "docs" / "testing.md").read_text(encoding="utf-8").split())
    match = re.search(r"\b([\w-]+) further files are not suites of the common schema", page)
    assert match is not None
    layouts = [p for p in CAPTURES.iterdir() if ".layout.tsv" in p.name]
    assert words.get(match.group(1).lower()) == len(layouts), (match.group(1), len(layouts))


def test_the_color_cases_not_seen_on_screen_are_named_alike() -> None:
    from tests.test_captures import DISPLAY_FORMAT_COLOR_MISREPORTS, NOT_SEEN_ON_SCREEN

    assert set(DISPLAY_FORMAT_COLOR_MISREPORTS) >= NOT_SEEN_ON_SCREEN
    assert len(NOT_SEEN_ON_SCREEN) == 2
    for name in ("QUIRKS.md", "docs/testing.md", "CAPTURING.md"):
        text = " ".join((ROOT / name).read_text(encoding="utf-8").split())
        assert "`[Red]General` and text under a lone `[Red]`" in text, name
        unseen = r"Two cases have not been seen on screen|The screen has shown neither"
        assert re.search(unseen, text), name


def test_every_layout_file_is_on_the_testing_page() -> None:
    page = (ROOT / "docs" / "testing.md").read_text(encoding="utf-8")
    captures = ROOT / "tests" / "captures"
    names = [
        p.name for p in [*captures.glob("*.layout.tsv*"), *captures.glob("windows/*.layout.tsv*")]
    ]
    assert len(names) > 25
    assert [n for n in names if f"`{n}`" not in page] == []


def test_the_faces_groups_on_the_testing_page_count_the_files() -> None:
    page = " ".join((ROOT / "docs" / "testing.md").read_text(encoding="utf-8").split())
    faces = ROOT / "tests" / "captures" / "faces"
    listed = {
        m[2]: int(m[1]) for m in re.finditer(r"- (\d+) \w+ workbooks? \(`faces_(small|\w)", page)
    }
    found: dict[str, int] = {}
    for path in faces.iterdir():
        key = "small" if path.name.startswith("faces_small") else path.name[6]
        found[key] = found.get(key, 0) + 1
    assert listed == found


def _top_changelog_entry() -> str:
    """The first changelog section with content (Unreleased, or the latest release)."""
    text = (ROOT / "CHANGELOG.md").read_text(encoding="utf-8")
    sections = re.split(r"\n(?=## \[)", text)[1:]
    return next(s for s in sections if s.strip().count("\n") > 1)


def test_every_family_count_is_the_measured_fonts() -> None:
    families = len(xlformat.measured_fonts(platform="mac"))
    texts = {
        path.name: path.read_text(encoding="utf-8")
        for path in [
            ROOT / "README.md",
            ROOT / "ARCHITECTURE.md",
            ROOT / "CAPTURING.md",
            *sorted((ROOT / "docs").glob("*.md")),
        ]
    }
    texts["CHANGELOG.md (top entry)"] = _top_changelog_entry()
    found = [
        (name, int(m[1]))
        for name, text in texts.items()
        for m in re.finditer(r"\b(\d+) families\b", " ".join(text.split()))
    ]
    assert found
    # each count is one platform's: the Mac's families or Excel for Windows'
    counts = {families, len(xlformat.measured_fonts(platform="windows"))}
    assert [f for f in found if f[1] not in counts] == []
    # the README names some and counts the rest
    readme = " ".join(texts["README.md"].split())
    listed = re.search(r'`measured_fonts\(platform="mac"\)`: ([^)]*?) and (\d+) more\)', readme)
    assert listed
    names = [n.strip() for n in listed[1].split(",")]
    assert set(names) <= set(xlformat.measured_fonts(platform="mac"))
    assert len(names) + int(listed[2]) == families
