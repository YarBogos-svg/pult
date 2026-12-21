# -*- coding: utf-8 -*-
import ast
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
FILES = [
    ROOT / "windows-pult" / "pult_runtime.py",
    ROOT / "windows-pult" / "pult_app.py",
    ROOT / "windows-pult" / "pult_gui.py",
    ROOT / "windows-pult" / "pult_gui.pyw",
    ROOT / "windows-pult" / "pult_queue.py",
    ROOT / "windows-pult" / "pult_alert.py",
    ROOT / "windows-pult" / "parsers" / "__init__.py",
    ROOT / "windows-pult" / "parsers" / "_common.py",
    ROOT / "windows-pult" / "parsers" / "gng.py",
    ROOT / "windows-pult" / "parsers" / "partsagro.py",
    ROOT / "windows-pult" / "parsers" / "partsmanager.py",
    ROOT / "windows-pult" / "parsers" / "agriparts.py",
    ROOT / "windows-pult" / "parsers" / "grenar.py",
]


def test_python_files_parse():
    for path in FILES:
        ast.parse(path.read_text(encoding="utf-8"), filename=str(path))
