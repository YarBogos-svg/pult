# -*- coding: utf-8 -*-
"""Точка входа: GUI, парсеры внутри frozen .exe и служебные команды."""

from __future__ import annotations

import argparse
import os
import sys
from pathlib import Path


def _boot_stdio() -> None:
    """Windowed PyInstaller на Windows ставит stdout/stderr в None."""
    for name, fd in (("stdout", 1), ("stderr", 2), ("__stdout__", 1), ("__stderr__", 2)):
        stream = getattr(sys, name, None)
        if stream is not None and callable(getattr(stream, "write", None)):
            continue
        replacement = None
        try:
            replacement = os.fdopen(os.dup(fd), "w", encoding="utf-8", closefd=True)
        except Exception:
            replacement = None
        if replacement is None:
            replacement = open(os.devnull, "w", encoding="utf-8")
        setattr(sys, name, replacement)


_boot_stdio()

ROOT = Path(__file__).resolve().parent
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

import pult_runtime as runtime


def _parser_args(raw: list[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(prog="Pult")
    parser.add_argument("--run-parser", dest="run_parser")
    parser.add_argument("--smoke-test", action="store_true")
    parser.add_argument("--install-chromium", action="store_true")
    parser.add_argument("--pages", type=int, default=0)
    parser.add_argument("--out")
    parser.add_argument("--show", action="store_true")
    parser.add_argument("parser_args", nargs=argparse.REMAINDER)
    return parser.parse_args(raw)


def _cli_mode(raw: list[str]) -> bool:
    flags = {"--run-parser", "--smoke-test", "--install-chromium", "--help", "-h"}
    return any(item in flags for item in raw)


def main(argv: list[str] | None = None) -> int:
    _boot_stdio()
    runtime.ensure_stdio()
    runtime.install_crash_logging()
    raw = list(sys.argv[1:] if argv is None else argv)
    cli = _cli_mode(raw)

    try:
        if raw[:1] == ["--run-parser"]:
            if len(raw) < 2:
                print("ОШИБКА Нужно имя парсера после --run-parser", flush=True)
                return 2
            return runtime.run_parser(raw[1], raw[2:])

        args = _parser_args(raw)
        if args.smoke_test:
            return runtime.smoke_test()
        if args.install_chromium:
            runtime.prepare_user_data()
            try:
                runtime.install_chromium(log=lambda message: print(message, flush=True))
                return 0
            except Exception as error:
                print(f"ОШИБКА {error}", flush=True)
                return 1
        if args.run_parser:
            forwarded = ["--pages", str(args.pages)]
            if args.out:
                forwarded.extend(["--out", args.out])
            if args.show:
                forwarded.append("--show")
            forwarded.extend([item for item in args.parser_args if item != "--"])
            return runtime.run_parser(args.run_parser, forwarded)

        runtime.bootstrap_source_files()
        runtime.prepare_user_data()
        import pult_gui

        app = pult_gui.Desk()
        try:
            app.report_callback_exception = lambda exc, val, tb: sys.excepthook(exc, val, tb)
        except Exception:
            pass
        app.mainloop()
        return 0
    except SystemExit as exit_info:
        code = exit_info.code
        return int(code) if isinstance(code, int) else (0 if code is None else 1)
    except Exception as error:
        runtime.write_log(f"CLI/GUI crash: {error}")
        try:
            print(f"ОШИБКА {error}", flush=True)
        except Exception:
            pass
        if cli:
            return 1
        raise


if __name__ == "__main__":
    raise SystemExit(main())
