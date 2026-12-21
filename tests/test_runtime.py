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


@pytest.fixture
def browsers_home(tmp_path, monkeypatch):
    browsers = tmp_path / "ms-playwright"
    browsers.mkdir()
    monkeypatch.setenv("PLAYWRIGHT_BROWSERS_PATH", str(browsers))
    runtime.reset_chromium_cache()
    yield browsers
    runtime.reset_chromium_cache()


def _write_browser(path: Path) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(b"browser")
    return path


def test_required_chromium_matches_playwright_revision(browsers_home):
    revision = runtime.playwright_chromium_revision()
    required = runtime.required_chromium_executable()
    assert revision
    assert required is not None
    assert required.is_relative_to(browsers_home)
    assert f"chromium-{revision}" in required.parts
    assert "chromium-1234" not in required.parts


def test_stale_chromium_revision_is_not_ready(browsers_home):
    required = runtime.required_chromium_executable()
    headless = runtime.required_headless_shell_executable()
    assert required is not None
    stale = browsers_home / "chromium-1234" / required.parent.name / required.name
    _write_browser(stale)
    if headless is not None:
        _write_browser(browsers_home / "chromium_headless_shell-1234" / headless.parent.name / headless.name)
    runtime.reset_chromium_cache()
    assert stale.is_file()
    assert runtime.stale_chromium_executable() == stale
    assert runtime.chromium_executable() is None
    assert runtime.chromium_installed() is False


def test_required_chromium_revision_is_ready(browsers_home):
    required = runtime.required_chromium_executable()
    headless = runtime.required_headless_shell_executable()
    assert required is not None
    assert headless is not None
    _write_browser(required)
    _write_browser(headless)
    runtime.reset_chromium_cache()
    assert runtime.chromium_executable() == required
    assert runtime.headless_shell_executable() == headless
    assert runtime.chromium_installed() is True
    assert runtime.stale_chromium_executable() is None


def test_stale_revision_does_not_satisfy_required_even_with_chrome_exe(browsers_home, monkeypatch):
    monkeypatch.setattr(runtime, "is_windows", lambda: True)
    runtime.reset_chromium_cache()
    stale = browsers_home / "chromium-1234" / "chrome-win64" / "chrome.exe"
    _write_browser(stale)
    required = runtime.required_chromium_executable()
    assert required is not None
    assert required != stale
    assert "chromium-1234" not in required.parts
    assert runtime.chromium_installed() is False
    assert runtime.chromium_executable() is None


def test_install_chromium_downloads_when_revision_is_stale(browsers_home, monkeypatch, data_home):
    required = runtime.required_chromium_executable()
    headless = runtime.required_headless_shell_executable()
    assert required is not None and headless is not None
    stale = browsers_home / "chromium-1234" / required.parent.name / required.name
    _write_browser(stale)
    calls = []

    def fake_cli(args, timeout=None):
        calls.append(list(args))
        _write_browser(required)
        _write_browser(headless)
        return __import__("subprocess").CompletedProcess(args, 0, "installed", "")

    monkeypatch.setattr(runtime, "_playwright_cli", fake_cli)
    messages = []
    runtime.install_chromium(log=messages.append)
    assert calls == [["install", "chromium"]]
    assert runtime.chromium_installed() is True
    joined = "\n".join(messages)
    assert "Найден Chromium другой версии" in joined
    assert str(required) in joined
    assert "Chromium готов" in joined


def test_install_chromium_skips_download_when_required_revision_present(browsers_home, monkeypatch, data_home):
    required = runtime.required_chromium_executable()
    headless = runtime.required_headless_shell_executable()
    _write_browser(required)
    _write_browser(headless)

    def fail_cli(args, timeout=None):
        raise AssertionError("Playwright install не должен запускаться, если нужная ревизия уже есть")

    monkeypatch.setattr(runtime, "_playwright_cli", fail_cli)
    messages = []
    runtime.install_chromium(log=messages.append)
    assert any("уже установлен" in message for message in messages)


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
