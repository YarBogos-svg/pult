# -*- coding: utf-8 -*-
"""Запуск окна пульта. Совместим со старым ярлыком pythonw pult_gui.pyw."""

from pathlib import Path
import os
import sys

for _name, _fd in (("stdout", 1), ("stderr", 2)):
    if getattr(sys, _name, None) is None:
        try:
            setattr(sys, _name, os.fdopen(os.dup(_fd), "w", encoding="utf-8", closefd=True))
        except Exception:
            setattr(sys, _name, open(os.devnull, "w", encoding="utf-8"))

ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from pult_app import main

if __name__ == "__main__":
    raise SystemExit(main())
