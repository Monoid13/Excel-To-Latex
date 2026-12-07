"""Entry point for the app launchers.

With no arguments: start the editor and open it in its own window; the app quits
when the window is closed. With arguments: behave exactly like the ``excel2latex``
command.
"""

from __future__ import annotations

import sys


def main() -> None:
    if len(sys.argv) > 1:
        from .cli import main as cli_main

        sys.exit(cli_main())

    from .web import data_dir, main as web_main

    windowless = sys.stdout is None or sys.stderr is None  # started without a console (pythonw)
    log = data_dir() / "app.log"
    if windowless:
        log.parent.mkdir(parents=True, exist_ok=True)
        sys.stdout = sys.stderr = open(log, "w", encoding="utf-8", buffering=1)
    else:
        print("The app quits when its window is closed (or close this window).")
    try:
        web_main(["--open", "--quit-when-closed"])
    except Exception as exc:
        if not (windowless and sys.platform == "win32"):
            raise
        import ctypes
        import traceback

        traceback.print_exc()
        ctypes.windll.user32.MessageBoxW(None, f"Excel to LaTeX could not start:\n\n{exc}\n\nDetails: {log}",
                                         "Excel to LaTeX", 0x10)
        sys.exit(1)


if __name__ == "__main__":
    main()
