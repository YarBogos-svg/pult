# -*- coding: utf-8 -*-
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
APP = ROOT / "windows-pult"
PYTHON = sys.executable


def run_app(args, data_dir):
    env = dict(**{k: v for k, v in __import__("os").environ.items()})
    env["PULT_DATA_DIR"] = str(data_dir)
    env["PYTHONUTF8"] = "1"
    return subprocess.run(
        [PYTHON, str(APP / "pult_app.py"), *args],
        cwd=str(APP),
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=60,
    )


def test_smoke_cli(tmp_path):
    result = run_app(["--smoke-test"], tmp_path / "data")
    assert result.returncode == 0, result.stdout + result.stderr
    assert "parsers" in result.stdout


def test_all_parsers_help_via_dispatch(tmp_path):
    for name in ("gng", "parts", "pm", "agri", "grenar"):
        result = run_app(["--run-parser", name, "--help"], tmp_path / "data")
        assert result.returncode == 0, f"{name}: {result.stdout}\n{result.stderr}"
        assert "--pages" in result.stdout
        assert "--out" in result.stdout
        if name == "agri":
            assert "--concurrency" in result.stdout


def _run_with_none_stdio(args, data_dir):
    env = dict(**{k: v for k, v in __import__("os").environ.items()})
    env["PULT_DATA_DIR"] = str(data_dir)
    env["PYTHONUTF8"] = "1"
    code = (
        "import sys\n"
        "sys.stdout = None\n"
        "sys.stderr = None\n"
        f"sys.path.insert(0, {str(APP)!r})\n"
        "import pult_app\n"
        f"raise SystemExit(pult_app.main({args!r}))\n"
    )
    return subprocess.run(
        [PYTHON, "-c", code],
        cwd=str(APP),
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=60,
    )


def test_smoke_and_help_with_none_stdio(tmp_path):
    smoke = _run_with_none_stdio(["--smoke-test"], tmp_path / "data")
    assert smoke.returncode == 0, smoke.stdout + smoke.stderr
    report = tmp_path / "data" / "logs" / "smoke-test.json"
    assert report.is_file()
    for name in ("gng", "parts", "pm", "agri", "grenar"):
        result = _run_with_none_stdio(["--run-parser", name, "--help"], tmp_path / "data")
        assert result.returncode == 0, f"{name}: {result.stdout}\n{result.stderr}"
