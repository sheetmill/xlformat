"""Excel's error values (``#DIV/0!``, ``#N/A``, ...) as a value type. See ``ARCHITECTURE.md`` §11.

An error is a pair: the text the cell shows and Excel's ``ERROR.TYPE`` number. One text can come
with more than one number (``#CALC!`` is 14 or 15), so the type is a plain class, not a ``str``
or an ``Enum``.
"""

from __future__ import annotations

import re
from typing import ClassVar, Final, final

_CODE: Final = re.compile(r"#[A-Z0-9_/]+[!?]?")

# The constants: name, text and the number Excel reads from a CSV field holding the text (from
# a file storing the error for #NULL!, #VALUE!, #REF!, #NAME? and #NUM!).
_CONSTANTS: Final = (
    ("NULL", "#NULL!", 1),
    ("DIV0", "#DIV/0!", 2),
    ("VALUE", "#VALUE!", 3),
    ("REF", "#REF!", 4),
    ("NAME", "#NAME?", 5),
    ("NUM", "#NUM!", 6),
    ("NA", "#N/A", 7),
    ("GETTING_DATA", "#GETTING_DATA", 8),
    ("SPILL", "#SPILL!", 9),
    ("CONNECT", "#CONNECT!", 10),
    ("BLOCKED", "#BLOCKED!", 11),
    ("UNKNOWN", "#UNKNOWN!", 12),
    ("FIELD", "#FIELD!", 13),
    ("CALC", "#CALC!", 14),
    ("BUSY", "#BUSY!", 16),
    ("PYTHON", "#PYTHON!", 19),
    ("TIMEOUT", "#TIMEOUT!", 20),
)
_NAMES: Final[dict[tuple[str, int | None], str]] = {(t, n): name for name, t, n in _CONSTANTS}
_USUAL: Final[dict[str, ExcelError]] = {}  # text -> its constant, filled below


@final
class ExcelError:
    """An error value, which a cell shows as its text whatever its number format.

    An error is the pair of :attr:`text` and :attr:`error_type`, Excel's ``ERROR.TYPE`` number. The
    constants are the pair Excel reads from a CSV field holding the text (for ``#NULL!``,
    ``#VALUE!``, ``#REF!``, ``#NAME?`` and ``#NUM!``, from a file storing the error):
    ``ExcelError.CALC`` is ``#CALC!`` with 14. ``ExcelError(text)``, or ``error_type`` ``None``,
    gives that pair, so ``ExcelError("#DIV/0!")`` is :attr:`DIV0`; ``ExcelError(text, error_type)``
    gives any other pair (``ExcelError("#CALC!", 15)``). A text shaped like an error code that is
    not listed (``#`` and capitals, digits, ``_`` or ``/``, optionally ending in ``!`` or ``?``) has
    no usual number: ``ExcelError("#EXTERNAL!")`` keeps ``error_type`` ``None`` and renders like any
    other error, so a code from a newer Excel still renders. Other text, and an ``error_type`` that
    is not ``None`` or an ``int`` of at least 0 (``bool`` excluded), raise ``ValueError``. The
    pairs are from xlio's capture ``error_kinds``
    (`Mac <https://github.com/sheetmill/xlio/blob/00f5026d8171f38efea897f8ff4dba935a83985d/tests/captures/error_kinds.tsv>`__,
    `Windows <https://github.com/sheetmill/xlio/blob/00f5026d8171f38efea897f8ff4dba935a83985d/tests/captures/windows/error_kinds.tsv>`__),
    where ``#CALC!`` is 14 or 15 and ``#VALUE!`` 3, 1 or 17.

    Each pair is one object, so ``is`` and ``==`` agree. Errors are equal, and hash equal, only
    when both members of the pair are; an error never equals its text
    (``ExcelError.NA == "#N/A"`` is false) or another package's error value: convert one with
    ``ExcelError(e.text, e.error_type)``. Test for an error with ``isinstance(v, ExcelError)``.
    ``str(e)`` is the text; ``repr(e)`` evaluates back to ``e`` with the class in scope.
    """

    __slots__ = ("_hash", "error_type", "text")

    text: str
    """What the cell shows, such as ``"#CALC!"``."""
    error_type: int | None
    """Excel's ``ERROR.TYPE`` number, such as 14; ``None`` for an unlisted text given none."""
    _hash: int

    _interned: ClassVar[dict[tuple[str, int | None], ExcelError]] = {}

    NULL: ClassVar[ExcelError]
    """``#NULL!``, 1."""
    DIV0: ClassVar[ExcelError]
    """``#DIV/0!``, 2."""
    VALUE: ClassVar[ExcelError]
    """``#VALUE!``, 3."""
    REF: ClassVar[ExcelError]
    """``#REF!``, 4."""
    NAME: ClassVar[ExcelError]
    """``#NAME?``, 5."""
    NUM: ClassVar[ExcelError]
    """``#NUM!``, 6."""
    NA: ClassVar[ExcelError]
    """``#N/A``, 7."""
    GETTING_DATA: ClassVar[ExcelError]
    """``#GETTING_DATA``, 8."""
    SPILL: ClassVar[ExcelError]
    """``#SPILL!``, 9."""
    CONNECT: ClassVar[ExcelError]
    """``#CONNECT!``, 10."""
    BLOCKED: ClassVar[ExcelError]
    """``#BLOCKED!``, 11."""
    UNKNOWN: ClassVar[ExcelError]
    """``#UNKNOWN!``, 12."""
    FIELD: ClassVar[ExcelError]
    """``#FIELD!``, 13."""
    CALC: ClassVar[ExcelError]
    """``#CALC!``, 14."""
    BUSY: ClassVar[ExcelError]
    """``#BUSY!``, 16."""
    PYTHON: ClassVar[ExcelError]
    """``#PYTHON!``, 19."""
    TIMEOUT: ClassVar[ExcelError]
    """``#TIMEOUT!``, 20."""

    def __new__(cls, text: str, error_type: int | None = None) -> ExcelError:
        if type(text) is not str:
            if not isinstance(text, str):
                raise ValueError(f"{text!r} is not an error code")
            text = str(text)  # a str subclass keeps only its text
        if error_type is None:  # a listed text's usual pair; an unlisted text keeps None
            usual = _USUAL.get(text)
            if usual is not None:
                return usual
        elif type(error_type) is bool or not isinstance(error_type, int) or error_type < 0:
            raise ValueError(f"error_type must be an int of at least 0 or None, not {error_type!r}")
        else:
            error_type = int(error_type)
        key = (text, error_type)
        error = cls._interned.get(key)
        if error is not None:
            return error
        if not _CODE.fullmatch(text):
            raise ValueError(f"{text!r} is not an error code")
        error = object.__new__(cls)
        object.__setattr__(error, "text", text)
        object.__setattr__(error, "error_type", error_type)
        object.__setattr__(error, "_hash", hash(key))
        return cls._interned.setdefault(key, error)

    def __init_subclass__(cls, **kwargs: object) -> None:
        raise TypeError("ExcelError cannot be subclassed")

    def __setattr__(self, name: str, value: object) -> None:
        raise AttributeError(f"ExcelError is immutable; cannot set {name!r}")

    def __delattr__(self, name: str) -> None:
        raise AttributeError(f"ExcelError is immutable; cannot delete {name!r}")

    def __eq__(self, other: object) -> bool:
        if not isinstance(other, ExcelError):
            return NotImplemented
        return self is other or (self.text == other.text and self.error_type == other.error_type)

    def __hash__(self) -> int:
        return self._hash

    def __str__(self) -> str:
        return self.text

    def __repr__(self) -> str:
        name = _NAMES.get((self.text, self.error_type))
        if name is not None:
            return f"ExcelError.{name}"
        return f"ExcelError({self.text!r}, {self.error_type!r})"

    def __reduce__(self) -> tuple[type[ExcelError], tuple[str, int | None]]:
        return ExcelError, (self.text, self.error_type)

    def __copy__(self) -> ExcelError:
        return self

    def __deepcopy__(self, memo: object) -> ExcelError:
        return self


for _name, _text, _number in _CONSTANTS:
    _USUAL[_text] = ExcelError(_text, _number)
    setattr(ExcelError, _name, _USUAL[_text])
del _name, _text, _number
