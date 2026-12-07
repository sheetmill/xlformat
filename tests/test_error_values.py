"""ExcelError: the pair of text and ERROR.TYPE number, its constants, identity and conversion."""

from __future__ import annotations

import copy
import pickle

import pytest

from xlformat import ExcelError, format_value, text_function

# Quoted from xlio's capture error_kinds, Mac and Windows, which agree:
# https://github.com/sheetmill/xlio/blob/00f5026d8171f38efea897f8ff4dba935a83985d/tests/captures/error_kinds.tsv
# https://github.com/sheetmill/xlio/blob/00f5026d8171f38efea897f8ff4dba935a83985d/tests/captures/windows/error_kinds.tsv
# What Excel showed and ERROR.TYPE gave for a CSV field holding the text (quoted and bare fields
# agree).
CSV_PAIRS = {
    "#DIV/0!": 2,
    "#N/A": 7,
    "#GETTING_DATA": 8,
    "#SPILL!": 9,
    "#CONNECT!": 10,
    "#BLOCKED!": 11,
    "#UNKNOWN!": 12,
    "#FIELD!": 13,
    "#CALC!": 14,
    "#BUSY!": 16,
    "#PYTHON!": 19,
    "#TIMEOUT!": 20,
}
# The same for a file storing the error as a plain error cell; the other texts were refused,
# apart from #BUSY!, which read 0 there.
STORED_PAIRS = {
    "#NULL!": 1,
    "#DIV/0!": 2,
    "#VALUE!": 3,
    "#REF!": 4,
    "#NAME?": 5,
    "#NUM!": 6,
    "#N/A": 7,
    "#GETTING_DATA": 8,
    "#BUSY!": 0,
}
# Pairs Excel gave that are not a text's usual pair (rich error cells and stored #BUSY!). A file
# cell holding #EXTERNAL! was refused, and a CSV field holding it stayed text.
OTHER_PAIRS = [("#VALUE!", 1), ("#VALUE!", 17), ("#CALC!", 15), ("#BUSY!", 0), ("#UNKNOWN!", 19)]

CONSTANTS = {
    "NULL": "#NULL!",
    "DIV0": "#DIV/0!",
    "VALUE": "#VALUE!",
    "REF": "#REF!",
    "NAME": "#NAME?",
    "NUM": "#NUM!",
    "NA": "#N/A",
    "GETTING_DATA": "#GETTING_DATA",
    "SPILL": "#SPILL!",
    "CONNECT": "#CONNECT!",
    "BLOCKED": "#BLOCKED!",
    "UNKNOWN": "#UNKNOWN!",
    "FIELD": "#FIELD!",
    "CALC": "#CALC!",
    "BUSY": "#BUSY!",
    "PYTHON": "#PYTHON!",
    "TIMEOUT": "#TIMEOUT!",
}


def _usual_pair(text: str) -> int:
    """The CSV field's number, else the stored file's: the usual pair of each constant."""
    return CSV_PAIRS[text] if text in CSV_PAIRS else STORED_PAIRS[text]


def test_constants_are_the_captured_usual_pairs() -> None:
    assert set(CONSTANTS.values()) == set(CSV_PAIRS) | (set(STORED_PAIRS) - {"#BUSY!"})
    for name, text in CONSTANTS.items():
        error = getattr(ExcelError, name)
        assert isinstance(error, ExcelError)
        assert (error.text, error.error_type) == (text, _usual_pair(text)), name
    # where both forms read a pair, they agree, but for #BUSY!
    for text in set(CSV_PAIRS) & set(STORED_PAIRS) - {"#BUSY!"}:
        assert CSV_PAIRS[text] == STORED_PAIRS[text]
    assert not hasattr(ExcelError, "EXTERNAL")


@pytest.mark.parametrize("name", list(CONSTANTS))
def test_text_alone_gives_the_constant(name: str) -> None:
    # how a caller holding only the text (a reader of t="e" cells, as sheetmosaic was at 0.7,
    # then named sheetpeek) makes an error
    constant = getattr(ExcelError, name)
    assert ExcelError(CONSTANTS[name]) is constant
    assert ExcelError(CONSTANTS[name], constant.error_type) is constant
    assert ExcelError(text=CONSTANTS[name]) is constant
    # None is the default: given explicitly, it too means the usual pair
    assert ExcelError(CONSTANTS[name], None) is constant
    assert ExcelError(CONSTANTS[name], error_type=None) is constant
    assert repr(ExcelError(CONSTANTS[name], None)) == f"ExcelError.{name}"


@pytest.mark.parametrize(("text", "number"), OTHER_PAIRS)
def test_other_pairs_by_the_constructor(text: str, number: int) -> None:
    error = ExcelError(text, number)
    assert (error.text, error.error_type) == (text, number)
    assert error is ExcelError(text, error_type=number)
    assert error != ExcelError(text)
    assert hash(error) == hash((text, number))
    assert str(error) == text
    assert repr(error) == f"ExcelError({text!r}, {number})"
    assert format_value(error, "0.00") == text


def test_unlisted_text() -> None:
    error = ExcelError("#EXTERNAL!")
    assert (error.text, error.error_type) == ("#EXTERNAL!", None)
    assert error is ExcelError("#EXTERNAL!", None)
    assert error != ExcelError("#EXTERNAL!", 0)
    assert repr(error) == "ExcelError('#EXTERNAL!', None)"
    assert format_value(error, "0", column_width=12) == "#EXTERNAL!"
    assert ExcelError("#NEWERROR?", 31).error_type == 31


@pytest.mark.parametrize(
    "text", ["hello", "", "#", "#n/a", " #N/A", "#N/A ", "N/A", 7, None, b"#N/A", ["#N/A"]]
)
def test_text_not_a_code_raises(text: object) -> None:
    with pytest.raises(ValueError, match="not an error code"):
        ExcelError(text)  # type: ignore[arg-type]


@pytest.mark.parametrize("number", [True, False, -1, 1.0, 7.0, "7", [7]])
def test_error_type_not_an_int_raises(number: object) -> None:
    # a bool or a float would otherwise hash as an interned pair (True == 1, 7.0 == 7)
    with pytest.raises(ValueError, match="error_type"):
        ExcelError("#N/A", number)  # type: ignore[arg-type]


def test_repr_evaluates_back() -> None:
    errors = [
        *(getattr(ExcelError, name) for name in CONSTANTS),
        *(ExcelError(t, n) for t, n in OTHER_PAIRS),
        ExcelError("#FOO!"),
    ]
    assert repr(ExcelError.NA) == "ExcelError.NA"
    assert repr(ExcelError.CALC) == "ExcelError.CALC"
    for error in errors:
        assert eval(repr(error), {"ExcelError": ExcelError}) is error


def test_equality_and_hash_by_the_pair() -> None:
    na, calc, text = ExcelError.NA, ExcelError.CALC, "#N/A"
    assert na != text
    assert text != na
    assert len({na, text}) == 2
    assert calc != ExcelError("#CALC!", 15)
    assert len({ExcelError.CALC, ExcelError("#CALC!", 15), ExcelError("#CALC!")}) == 2
    assert {ExcelError("#NEWERROR!"): 1}[ExcelError("#NEWERROR!")] == 1
    assert ExcelError.VALUE != 3
    assert ExcelError.NA != ("#N/A", 7)

    class Foreign:  # another package's error value with the same attributes
        text, error_type = "#N/A", 7

        def __eq__(self, other: object) -> bool:
            return NotImplemented

        __hash__ = object.__hash__

    assert na != Foreign()
    converted = ExcelError(Foreign.text, Foreign.error_type)
    assert converted is ExcelError.NA


def test_one_object_per_pair() -> None:
    assert ExcelError("#NEWERROR!") is ExcelError("#NEWERROR!")
    assert ExcelError("#CALC!", 15) is ExcelError("#CALC!", 15)
    assert ExcelError.NA is ExcelError("#N/A", 7)


def test_pickling_and_copying_keep_the_object() -> None:
    for error in (ExcelError.NA, ExcelError("#CALC!", 15), ExcelError("#FOO!")):
        for protocol in range(pickle.HIGHEST_PROTOCOL + 1):
            assert pickle.loads(pickle.dumps(error, protocol)) is error
        assert copy.copy(error) is error
        assert copy.deepcopy([error])[0] is error


def test_immutable_and_final() -> None:
    with pytest.raises(AttributeError):
        ExcelError.NA.text = "#VALUE!"
    with pytest.raises(AttributeError):
        ExcelError.NA.error_type = 3
    with pytest.raises(AttributeError):
        del ExcelError.NA.text
    with pytest.raises(AttributeError):
        ExcelError.NA.other = 1
    with pytest.raises(TypeError):

        class Sub(ExcelError):  # type: ignore[misc]  # noqa: N818
            pass


def test_not_a_str() -> None:
    assert not isinstance(ExcelError.NA, str)
    assert str(ExcelError.NA) == "#N/A"
    assert f"{ExcelError.DIV0}" == "#DIV/0!"


def test_a_str_subclass_keeps_its_text() -> None:
    class Text(str):
        pass

    error = ExcelError(Text("#N/A"))
    assert error is ExcelError.NA
    assert type(ExcelError(Text("#NEWERROR!")).text) is str


def test_text_function_passes_any_pair_through() -> None:
    error = ExcelError("#CALC!", 15)
    assert text_function(error, "0.00") is error
    assert text_function(ExcelError("#FOO!"), "") is ExcelError("#FOO!")
