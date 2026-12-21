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
