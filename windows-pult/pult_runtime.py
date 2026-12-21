# -*- coding: utf-8 -*-
"""Пути, запуск парсеров, Playwright и логи для исходников и frozen .exe."""

from __future__ import annotations

import importlib
import io
import json
import os
import re
import shutil
import subprocess
import sys
import traceback
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime
from pathlib import Path

APP_NAME = "Pult"
GITHUB_REPO = "YarBogos-svg/pult"
UPDATE_BASE = f"https://raw.githubusercontent.com/{GITHUB_REPO}/main"
RELEASES_API = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
RELEASES_PAGE = f"https://github.com/{GITHUB_REPO}/releases/latest"
WINDOWS_ASSET = "Pult-Windows.zip"

PARSER_MODULES = {
    "gng": "parsers.gng",
    "parts": "parsers.partsagro",
    "partsagro": "parsers.partsagro",
    "pm": "parsers.partsmanager",
    "partsmanager": "parsers.partsmanager",
    "agri": "parsers.agriparts",
    "agriparts": "parsers.agriparts",
    "grenar": "parsers.grenar",
}

PARSER_SCRIPTS = {
    "gng": "gng.py",
    "parts": "partsagro.py",
    "partsagro": "partsagro.py",
    "pm": "partsmanager.py",
    "partsmanager": "partsmanager.py",
    "agri": "agriparts.py",
    "agriparts": "agriparts.py",
    "grenar": "grenar.py",
}

SOURCE_UPDATE_FILES = (
    "pult_gui.pyw",
    "pult_gui.py",
    "pult_app.py",
    "pult_runtime.py",
    "pult_queue.py",
    "pult_alert.py",
    "parsers/__init__.py",
    "parsers/_common.py",
    "parsers/gng.py",
    "parsers/partsagro.py",
    "parsers/partsmanager.py",
    "parsers/agriparts.py",
    "parsers/grenar.py",
    "parsers/articles.xlsx",
    "requirements.txt",
    "version.txt",
)

_STDIO_READY = False
_CRASH_HOOK_READY = False


def is_frozen() -> bool:
    return bool(getattr(sys, "frozen", False) or globals().get("__compiled__"))


def is_windows() -> bool:
    return os.name == "nt"


def bundle_dir() -> Path:
    if is_frozen():
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass:
            return Path(meipass)
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def install_dir() -> Path:
    if is_frozen():
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def data_dir() -> Path:
    override = os.environ.get("PULT_DATA_DIR", "").strip()
    if override:
        return Path(override)
    if is_frozen():
        if is_windows():
            base = os.environ.get("LOCALAPPDATA") or str(Path.home() / "AppData" / "Local")
            return Path(base) / APP_NAME
        return Path.home() / f".{APP_NAME.lower()}"
    return Path(__file__).resolve().parent


def results_dir() -> Path:
    return data_dir() / "results"


def logs_dir() -> Path:
    return data_dir() / "logs"


def articles_path() -> Path:
    env_path = os.environ.get("PULT_ARTICLES", "").strip()
    if env_path:
        return Path(env_path)
    user_file = data_dir() / "articles.xlsx"
    if user_file.is_file():
        return user_file
    bundled = bundle_dir() / "parsers" / "articles.xlsx"
    if bundled.is_file():
        return bundled
    fallback = bundle_dir() / "parsers" / "Книга3.xlsx"
    if fallback.is_file():
        return fallback
    return user_file


def version_path() -> Path:
    for candidate in (bundle_dir() / "version.txt", install_dir() / "version.txt", data_dir() / "version.txt"):
        if candidate.is_file():
            return candidate
    return bundle_dir() / "version.txt"


def local_version() -> str:
    path = version_path()
    if path.is_file():
        return path.read_text(encoding="utf-8").strip() or "0"
    return "0"


def version_tuple(value: str) -> tuple[int, ...]:
    parts = [int(part) for part in re.findall(r"\d+", value or "")]
    return tuple(parts) if parts else (0,)


def is_newer_version(remote: str, local: str) -> bool:
    return version_tuple(remote) > version_tuple(local)


def icon_path() -> Path:
    for candidate in (bundle_dir() / "pult.ico", install_dir() / "pult.ico", data_dir() / "pult.ico"):
        if candidate.is_file():
            return candidate
    return bundle_dir() / "pult.ico"


def crash_log_path() -> Path:
    return logs_dir() / "pult-crash.log"


def app_log_path() -> Path:
    return logs_dir() / "pult.log"


def playwright_browsers_dir() -> Path:
    current = os.environ.get("PLAYWRIGHT_BROWSERS_PATH", "").strip()
    if current and current != "0":
        return Path(current)
    linux = Path("/opt/pw-browsers")
    if not is_windows() and linux.is_dir():
        return linux
    if is_windows():
        base = os.environ.get("LOCALAPPDATA") or str(Path.home() / "AppData" / "Local")
        return Path(base) / "ms-playwright"
    return Path.home() / ".cache" / "ms-playwright"


def configure_playwright() -> Path:
    browsers = playwright_browsers_dir()
    os.environ["PLAYWRIGHT_BROWSERS_PATH"] = str(browsers)
    return browsers


def chromium_executable() -> Path | None:
    root = playwright_browsers_dir()
    if not root.is_dir():
        return None
    names = ("chrome.exe", "chrome", "chromium", "headless_shell", "chrome-headless-shell")
    try:
        for name in names:
            for match in root.rglob(name):
                if match.is_file():
                    return match
    except OSError:
        return None
    return None


def chromium_installed() -> bool:
    return chromium_executable() is not None


class _SafeStream(io.TextIOBase):
    def __init__(self, raw: io.BufferedIOBase | None, fallback: io.TextIOBase):
        self._raw = raw
        self._fallback = fallback
        self._encoding = "utf-8"

    @property
    def encoding(self) -> str:
        return self._encoding

    @property
    def buffer(self):
        if self._raw is not None:
            return self._raw
        return self._fallback.buffer

    def write(self, data):
        text = data if isinstance(data, str) else str(data)
        try:
            if self._raw is not None:
                self._raw.write(text.encode("utf-8", "replace"))
                self._raw.flush()
                return len(text)
        except Exception:
            pass
        return self._fallback.write(text)

    def flush(self):
        try:
            if self._raw is not None:
                self._raw.flush()
        except Exception:
            pass
        try:
            self._fallback.flush()
        except Exception:
            pass

    def isatty(self) -> bool:
        return False


def _usable_stream(stream) -> bool:
    return stream is not None and callable(getattr(stream, "write", None))


def _fallback_stream():
    try:
        logs_dir().mkdir(parents=True, exist_ok=True)
        return open(app_log_path(), "a", encoding="utf-8", buffering=1)
    except Exception:
        return open(os.devnull, "w", encoding="utf-8")


def _inherit_fd(fd: int):
    try:
        return os.fdopen(os.dup(fd), "w", encoding="utf-8", closefd=True)
    except Exception:
        return None


def ensure_stdio() -> None:
    global _STDIO_READY
    fallback = None
    for name, fd in (("stdout", 1), ("stderr", 2)):
        stream = getattr(sys, name, None)
        if _usable_stream(stream) and getattr(stream, "buffer", None) is not None:
            continue
        inherited = _inherit_fd(fd)
        if inherited is not None:
            setattr(sys, name, inherited)
            continue
        if fallback is None:
            fallback = _fallback_stream()
        raw = getattr(stream, "buffer", None) if stream is not None else None
        setattr(sys, name, _SafeStream(raw, fallback))
    if not _usable_stream(getattr(sys, "__stdout__", None)):
        sys.__stdout__ = sys.stdout
    if not _usable_stream(getattr(sys, "__stderr__", None)):
        sys.__stderr__ = sys.stderr
    _STDIO_READY = True


def write_log(message: str) -> None:
    try:
        logs_dir().mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with app_log_path().open("a", encoding="utf-8") as handle:
            handle.write(f"{stamp} {message}\n")
    except OSError:
        pass


def install_crash_logging() -> None:
    global _CRASH_HOOK_READY
    if _CRASH_HOOK_READY:
        return

    def _hook(exc_type, exc, tb):
        text = "".join(traceback.format_exception(exc_type, exc, tb))
        try:
            logs_dir().mkdir(parents=True, exist_ok=True)
            with crash_log_path().open("a", encoding="utf-8") as handle:
                handle.write(f"\n=== {datetime.now().isoformat(timespec='seconds')} ===\n{text}\n")
        except OSError:
            pass
        write_log(f"CRASH {exc_type.__name__}: {exc}")
        try:
            sys.__stderr__.write(text)
        except Exception:
            pass

    sys.excepthook = _hook
    _CRASH_HOOK_READY = True


def prepare_user_data() -> Path:
    root = data_dir()
    root.mkdir(parents=True, exist_ok=True)
    results_dir().mkdir(parents=True, exist_ok=True)
    logs_dir().mkdir(parents=True, exist_ok=True)
    dest = root / "articles.xlsx"
    if not dest.is_file():
        for source in (
            bundle_dir() / "parsers" / "articles.xlsx",
            bundle_dir() / "parsers" / "Книга3.xlsx",
            bundle_dir() / "articles.xlsx",
        ):
            if source.is_file():
                shutil.copy2(source, dest)
                break
    os.environ.setdefault("PULT_DATA_DIR", str(root))
    os.environ.setdefault("PULT_ARTICLES", str(dest if dest.is_file() else articles_path()))
    configure_playwright()
    return root


def parser_boot() -> None:
    ensure_stdio()
    prepare_user_data()
    configure_playwright()


def resolve_parser(name: str) -> str:
    key = (name or "").strip().lower().removesuffix(".py")
    if key not in PARSER_MODULES:
        raise ValueError(f"неизвестный парсер: {name}")
    return key


def parser_module_name(name: str) -> str:
    return PARSER_MODULES[resolve_parser(name)]


def parser_script_path(name: str) -> Path:
    key = resolve_parser(name)
    return bundle_dir() / "parsers" / PARSER_SCRIPTS[key]


def parser_command(name: str, pages: int, out_file: Path, show: bool = True) -> list[str]:
    key = resolve_parser(name)
    args = ["--run-parser", key, "--pages", str(pages), "--out", str(out_file)]
    if show:
        args.append("--show")
    if is_frozen():
        return [sys.executable, *args]
    entry = bundle_dir() / "pult_app.py"
    return [sys.executable, "-u", str(entry), *args]


def relaunch_command() -> list[str]:
    if is_frozen():
        return [sys.executable]
    pyw = bundle_dir() / "pult_gui.pyw"
    app = bundle_dir() / "pult_app.py"
    target = pyw if pyw.is_file() else app
    return [sys.executable, str(target)]


def child_env(extra: dict[str, str] | None = None) -> dict[str, str]:
    env = os.environ.copy()
    env["PYTHONUNBUFFERED"] = "1"
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONUTF8"] = "1"
    env["PULT_DATA_DIR"] = str(data_dir())
    env["PULT_ARTICLES"] = str(articles_path())
    env["PLAYWRIGHT_BROWSERS_PATH"] = str(configure_playwright())
    if extra:
        env.update(extra)
    return env


def _playwright_cli(args: list[str], timeout: int | None = None) -> subprocess.CompletedProcess:
    configure_playwright()
    env = os.environ.copy()
    env["PLAYWRIGHT_BROWSERS_PATH"] = str(playwright_browsers_dir())
    if is_frozen():
        from playwright._impl._driver import compute_driver_executable, get_driver_env

        driver_env = get_driver_env()
        driver_env["PLAYWRIGHT_BROWSERS_PATH"] = env["PLAYWRIGHT_BROWSERS_PATH"]
        node, cli = compute_driver_executable()
        cmd = [node, cli, *args]
        env = driver_env
    else:
        cmd = [sys.executable, "-m", "playwright", *args]
    flags = 0
    if is_windows():
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    return subprocess.run(
        cmd,
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=timeout,
        creationflags=flags,
    )


def install_chromium(log=None) -> None:
    def note(message: str) -> None:
        write_log(message)
        if log:
            log(message)

    configure_playwright()
    browsers = playwright_browsers_dir()
    browsers.mkdir(parents=True, exist_ok=True)
    if chromium_installed():
        note(f"Chromium уже установлен: {chromium_executable()}")
        return
    note(f"Скачиваю Chromium в {browsers}")
    result = _playwright_cli(["install", "chromium"], timeout=600)
    output = ((result.stdout or "") + "\n" + (result.stderr or "")).strip()
    if output:
        note(output[-2000:])
    if result.returncode != 0 or not chromium_installed():
        raise RuntimeError(
            "Не удалось установить Chromium для Playwright. "
            f"Код {result.returncode}. Папка: {browsers}"
        )
    note(f"Chromium готов: {chromium_executable()}")


def ensure_chromium(install: bool = True, log=None) -> bool:
    configure_playwright()
    if chromium_installed():
        return True
    if not install:
        return False
    install_chromium(log=log)
    return chromium_installed()


def run_parser(name: str, parser_args: list[str]) -> int:
    parser_boot()
    key = resolve_parser(name)
    module = importlib.import_module(parser_module_name(key))
    sys.argv = [PARSER_SCRIPTS[key], *parser_args]
    wants_help = any(arg in {"-h", "--help"} for arg in parser_args)
    if not wants_help:
        try:
            ensure_chromium(install=True, log=lambda message: print(message, flush=True))
        except Exception as error:
            print(f"ОШИБКА Chromium: {error}", flush=True)
            return 1
    try:
        import asyncio

        asyncio.run(module.main())
        return 0
    except SystemExit as exit_info:
        code = exit_info.code
        return int(code) if isinstance(code, int) else (0 if code is None else 1)
    except Exception as error:
        log_error = getattr(module, "log_error", None)
        if callable(log_error):
            log_error(f"Парсер остановился: {error}")
        else:
            print(f"ОШИБКА Парсер остановился: {error}", flush=True)
        write_log(traceback.format_exc())
        return 1


def smoke_test() -> int:
    ensure_stdio()
    install_crash_logging()
    prepare_user_data()
    report = {
        "frozen": is_frozen(),
        "bundle_dir": str(bundle_dir()),
        "install_dir": str(install_dir()),
        "data_dir": str(data_dir()),
        "articles": str(articles_path()),
        "version": local_version(),
        "playwright_browsers": str(playwright_browsers_dir()),
        "chromium_installed": chromium_installed(),
        "parsers": {},
    }
    failures = []
    if not articles_path().is_file():
        failures.append("articles.xlsx не найден")
    for key in ("gng", "parts", "pm", "agri", "grenar"):
        try:
            module = importlib.import_module(parser_module_name(key))
            command = parser_command(key, 1, results_dir() / f"{key}.xlsx", show=True)
            report["parsers"][key] = {
                "module": module.__name__,
                "command": command,
                "has_main": hasattr(module, "main"),
            }
            if not hasattr(module, "main"):
                failures.append(f"{key}: нет main()")
            if is_frozen() and command[0] != sys.executable:
                failures.append(f"{key}: frozen command должен запускать {sys.executable}")
            if "--run-parser" not in command:
                failures.append(f"{key}: нет --run-parser")
        except Exception as error:
            failures.append(f"{key}: {error}")
            report["parsers"][key] = {"error": str(error)}
    try:
        import playwright  # noqa: F401
        from playwright._impl._driver import compute_driver_executable

        node, cli = compute_driver_executable()
        report["playwright_driver"] = {"node": node, "cli": cli, "node_exists": Path(node).is_file()}
        if is_frozen() and not Path(node).is_file():
            failures.append("драйвер Playwright не найден в сборке")
    except Exception as error:
        failures.append(f"playwright: {error}")
    report["failures"] = failures
    logs_dir().mkdir(parents=True, exist_ok=True)
    smoke_path = logs_dir() / "smoke-test.json"
    smoke_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(report, ensure_ascii=False, indent=2), flush=True)
    return 1 if failures else 0


def _http_get(url: str, timeout: int = 20) -> bytes:
    request = urllib.request.Request(url, headers={"User-Agent": "pult", "Accept": "application/vnd.github+json"})
    with urllib.request.urlopen(request, timeout=timeout) as response:
        return response.read()


def latest_release() -> dict:
    payload = json.loads(_http_get(RELEASES_API, timeout=20).decode("utf-8"))
    tag = str(payload.get("tag_name") or "").lstrip("v")
    assets = payload.get("assets") or []
    zip_url = ""
    for asset in assets:
        if asset.get("name") == WINDOWS_ASSET:
            zip_url = asset.get("browser_download_url") or ""
            break
    return {
        "version": tag,
        "html_url": payload.get("html_url") or RELEASES_PAGE,
        "zip_url": zip_url,
        "name": payload.get("name") or tag,
    }


def download_file(url: str, dest: Path, timeout: int = 120) -> Path:
    dest.parent.mkdir(parents=True, exist_ok=True)
    request = urllib.request.Request(url, headers={"User-Agent": "pult"})
    with urllib.request.urlopen(request, timeout=timeout) as response, dest.open("wb") as handle:
        shutil.copyfileobj(response, handle)
    return dest


def apply_frozen_update(zip_path: Path) -> Path:
    helper = data_dir() / "apply_update.ps1"
    helper.write_text(
        "\n".join(
            [
                "param(",
                "  [Parameter(Mandatory=$true)][int]$ProcessId,",
                "  [Parameter(Mandatory=$true)][string]$ZipPath,",
                "  [Parameter(Mandatory=$true)][string]$InstallDir,",
                "  [Parameter(Mandatory=$true)][string]$ExePath",
                ")",
                "$ErrorActionPreference = 'Stop'",
                "try { Wait-Process -Id $ProcessId -Timeout 60 } catch {}",
                "$stage = Join-Path $env:TEMP ('PultUpdate-' + [guid]::NewGuid().ToString())",
                "New-Item -ItemType Directory -Path $stage | Out-Null",
                "Expand-Archive -LiteralPath $ZipPath -DestinationPath $stage -Force",
                "$payload = Get-ChildItem -Path $stage -Directory | Select-Object -First 1",
                "if (-not $payload) { $payload = Get-Item $stage }",
                "if (Test-Path (Join-Path $payload.FullName 'Pult.exe')) { $source = $payload.FullName }",
                "elseif (Test-Path (Join-Path $stage 'Pult\\Pult.exe')) { $source = Join-Path $stage 'Pult' }",
                "else { $source = $payload.FullName }",
                "Copy-Item -Path (Join-Path $source '*') -Destination $InstallDir -Recurse -Force",
                "Start-Process -FilePath $ExePath -WorkingDirectory $InstallDir",
                "Remove-Item -LiteralPath $stage -Recurse -Force -ErrorAction SilentlyContinue",
                "",
            ]
        ),
        encoding="utf-8",
    )
    return helper


def launch_frozen_update(zip_path: Path) -> None:
    if not is_windows():
        raise RuntimeError("Автоустановка обновления доступна только на Windows.")
    helper = apply_frozen_update(zip_path)
    exe = Path(sys.executable).resolve()
    subprocess.Popen(
        [
            "powershell",
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(helper),
            "-ProcessId",
            str(os.getpid()),
            "-ZipPath",
            str(zip_path),
            "-InstallDir",
            str(exe.parent),
            "-ExePath",
            str(exe),
        ],
        cwd=str(data_dir()),
        close_fds=True,
    )


def bootstrap_source_files() -> None:
    if is_frozen():
        return
    root = bundle_dir()
    missing = [name for name in SOURCE_UPDATE_FILES if not (root / name).is_file()]
    if not missing:
        return
    write_log("Докачиваю недостающие файлы: " + ", ".join(missing))
    for name in missing:
        quoted = urllib.parse.quote(f"windows-pult/{name}", safe="/")
        url = f"{UPDATE_BASE}/{quoted}"
        try:
            data = _http_get(url, timeout=20)
        except (urllib.error.URLError, TimeoutError, OSError) as error:
            write_log(f"Не удалось скачать {name}: {error}")
            continue
        target = root / name
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(data)
