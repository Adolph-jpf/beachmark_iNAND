"""项目根目录的方便入口.

* ``uv run python main.py``        -> 走 CLI
* ``uv run python main.py --gui``  -> 起 GUI
"""

from __future__ import annotations

import os
import sys
from pathlib import Path

_SRC = Path(__file__).resolve().parent / "src"
if str(_SRC) not in sys.path:
    sys.path.insert(0, str(_SRC))


def main() -> int:
    frozen = getattr(sys, "frozen", False)
    if "--gui" in sys.argv or (frozen and len(sys.argv) == 1):
        if "--gui" in sys.argv:
            sys.argv.remove("--gui")
        if frozen and not Path("Rule_list.xlsx").is_file():
            directory = Path(sys.executable).parent
            if directory.name.lower() == "dist" and not (directory / "Rule_list.xlsx").is_file():
                directory = directory.parent
            os.chdir(directory)
        from benchmark.gui import main as gui_main

        return gui_main()
    from benchmark.cli import main as cli_main

    return cli_main()


if __name__ == "__main__":
    raise SystemExit(main())
