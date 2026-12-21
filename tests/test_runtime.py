# -*- coding: utf-8 -*-
import importlib
import os
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
APP = ROOT / "windows-pult"
if str(APP) not in sys.path:
    sys.path.insert(0, str(APP))

import pult_runtime as runtime


@pytest.fixture
def data_home(tmp_path, monkeypatch):
    monkeypatch.setenv("PULT_DATA_DIR", str(tmp_path / "data"))
    monkeypatch.delenv("PULT_ARTICLES", raising=False)
    return tmp_path / "data"


def test_source_data_dir_defaults_to_app(monkeypatch):
    monkeypatch.delenv("PULT_DATA_DIR", raising=False)
    monkeypatch.setattr(runtime, "is_frozen", lambda: False)
    assert runtime.data_dir() == APP


def test_frozen_windows_data_dir(monkeypatch, tmp_path):
    monkeypatch.delenv("PULT_DATA_DIR", raising=False)
    monkeypatch.setattr(runtime, "is_frozen", lambda: True)
    monkeypatch.setattr(runtime, "is_windows", lambda: True)
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "Local"))
    assert runtime.data_dir() == tmp_path / "Local" / "Pult"


def test_prepare_user_data_copies_articles(data_home):
    runtime.prepare_user_data()
    copied = data_home / "articles.xlsx"
    assert copied.is_file()
    assert runtime.articles_path() == copied
    assert (data_home / "results").is_dir()
    assert (data_home / "logs").is_dir()


def test_playwright_path_ignores_frozen_zero(monkeypatch, tmp_path):
    monkeypatch.setenv("PLAYWRIGHT_BROWSERS_PATH", "0")
    monkeypatch.setattr(runtime, "is_windows", lambda: True)
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "Local"))
    path = runtime.configure_playwright()
    assert path == tmp_path / "Local" / "ms-playwright"
    assert os.environ["PLAYWRIGHT_BROWSERS_PATH"] == str(path)


def test_parser_command_source_uses_dispatch(data_home):
    command = runtime.parser_command("gng", 3, data_home / "gng.xlsx", show=True)
    assert command[0] == sys.executable
    assert command[1:4] == ["-u", str(APP / "pult_app.py"), "--run-parser"]
    assert "gng" in command
    assert "--out" in command
    assert "--show" in command


def test_parser_command_frozen_relaunches_exe(monkeypatch, data_home):
    monkeypatch.setattr(runtime, "is_frozen", lambda: True)
    monkeypatch.setattr(runtime.sys, "executable", r"C:\Users\me\AppData\Local\Programs\Pult\Pult.exe")
    command = runtime.parser_command("partsagro", 0, data_home / "partsagro.xlsx", show=True)
    assert command[0].endswith("Pult.exe")
    assert command[1] == "--run-parser"
    assert command[2] == "partsagro"
    assert "-u" not in command
    assert not any(str(item).endswith(".py") for item in command)


@pytest.mark.parametrize(
    "name,module",
    [
        ("gng", "parsers.gng"),
        ("parts", "parsers.partsagro"),
        ("pm", "parsers.partsmanager"),
        ("agri", "parsers.agriparts"),
        ("grenar", "parsers.grenar"),
        ("partsmanager.py", "parsers.partsmanager"),
    ],
)
def test_parser_modules_import(name, module):
    assert runtime.parser_module_name(name) == module
    imported = importlib.import_module(module)
    assert hasattr(imported, "main")


def test_unknown_parser_rejected():
    with pytest.raises(ValueError):
        runtime.resolve_parser("unknown")


def test_smoke_test_writes_report(data_home):
    code = runtime.smoke_test()
    report = data_home / "logs" / "smoke-test.json"
    assert report.is_file()
    assert code == 0


def test_version_compare_only_updates_forward():
    assert runtime.is_newer_version("20261221.2", "20261221.1")
    assert runtime.is_newer_version("20261222.1", "20261221.9")
    assert not runtime.is_newer_version("20261123.4", "20261221.1")
    assert not runtime.is_newer_version("20261221.1", "20261221.1")


def test_source_update_file_list_includes_runtime():
    assert "pult_runtime.py" in runtime.SOURCE_UPDATE_FILES
    assert "pult_app.py" in runtime.SOURCE_UPDATE_FILES
    assert "pult_gui.py" in runtime.SOURCE_UPDATE_FILES
    assert "parsers/_common.py" in runtime.SOURCE_UPDATE_FILES
    assert "pult_queue.py" in runtime.SOURCE_UPDATE_FILES
    assert "pult_alert.py" in runtime.SOURCE_UPDATE_FILES


def test_relaunch_source_uses_gui_entry(monkeypatch):
    monkeypatch.setattr(runtime, "is_frozen", lambda: False)
    command = runtime.relaunch_command()
    assert command[0] == sys.executable
    assert command[1].endswith("pult_gui.pyw") or command[1].endswith("pult_app.py")


def test_gui_module_imports():
    import pult_gui

    assert hasattr(pult_gui, "Desk")
    assert "gng" in pult_gui.JOBS
