"""The command line of the scripts that drive Excel: an explicit action, parsed by argparse.

A script that drives Excel never does so by default: its first argument names the action, and
``--help`` prints its usage and exits; no action, an unknown action or an unknown option is an
error (argparse's exit status 2). Each script then reads its own further arguments.
"""

from __future__ import annotations

import argparse
import sys
from collections.abc import Sequence


def checked(
    argv: Sequence[str],
    doc: str | None,
    actions: Sequence[str],
    options: Sequence[str] = (),
    flags: Sequence[str] = (),
) -> list[str]:
    """``argv`` unchanged once its first argument is one of ``actions`` and no option is unknown.

    ``options`` take a value each (``--out DIR``); ``flags`` take none.
    """
    module = sys.modules["__main__"].__spec__
    prog = f"python -m {module.name}" if module is not None else None
    parser = argparse.ArgumentParser(
        prog=prog, description=doc, formatter_class=argparse.RawDescriptionHelpFormatter
    )
    parser.add_argument("action", choices=actions)
    parser.add_argument("args", nargs="*", help="the action's own arguments")
    for option in options:
        parser.add_argument(option)
    for flag in flags:
        parser.add_argument(flag, action="store_true")
    parser.parse_args(argv)
    return list(argv)
