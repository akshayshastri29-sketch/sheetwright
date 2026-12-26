"""Entry point for the packaged Sheetwright app.

With no arguments it opens the desktop window. With arguments it behaves like
the ``sheetwright`` command-line tool, so ``--version`` and scripted workbook
commands work from the same executable.
"""

from __future__ import annotations

import sys


def main(argv: list[str] | None = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    if not args:
        from sheetwright.app import run_app

        return run_app()
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except (AttributeError, ValueError):
            pass
    from sheetwright.cli import main as cli_main

    return cli_main(args)


if __name__ == "__main__":
    raise SystemExit(main())
