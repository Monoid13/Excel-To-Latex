"""Entry point for the standalone executable.

Double-clicked (no arguments): start the web app on a free port and open it in
the browser. With arguments: behave exactly like the ``excel2latex`` command.
"""

from __future__ import annotations

import sys


def main() -> None:
    if len(sys.argv) > 1:
        from .cli import main as cli_main

        sys.exit(cli_main())

    from .web import main as web_main

    print("Close this window to quit.")
    web_main(["--open", "--port", "0"])


if __name__ == "__main__":
    main()
