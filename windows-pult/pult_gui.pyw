# -*- coding: utf-8 -*-
"""Запуск окна пульта. Совместим со старым ярлыком pythonw pult_gui.pyw."""

from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from pult_app import main

if __name__ == "__main__":
    raise SystemExit(main())
