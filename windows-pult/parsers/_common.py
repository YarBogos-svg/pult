# -*- coding: utf-8 -*-
"""Общие помощники парсеров: сессии, ресурсы, атомарная запись, ретраи."""

from __future__ import annotations

import asyncio
import json
import os
import random
import re
import time
from pathlib import Path
from typing import Any, Callable
from urllib.parse import urlparse

BLOCKED_RESOURCE_TYPES = {"image", "font", "media"}
ALLOWED_RESOURCE_TYPES = {"document", "script", "xhr", "fetch", "stylesheet"}
BLOCKED_HOST_MARKERS = (
    "mc.yandex.ru",
    "google-analytics.com",
    "googletagmanager.com",
    "doubleclick.net",
)
CAPTCHA_HOST_MARKERS = (
    "recaptcha",
    "hcaptcha",
    "challenges.cloudflare.com",
    "cdn-cgi/challenge",
    "challenge-platform",
    "turnstile",
    "smartcaptcha",
    "captcha.yandex",
    "google.com/recaptcha",
    "gstatic.com/recaptcha",
    "captcha",
)
LOGGED_IN_MARKERS = ("выйти", "выход", "logout", "мой профиль", "личный кабинет")
CHALLENGE_TEXT_MARKERS = (
    "я не робот",
    "подтвердите, что вы не робот",
    "проверка безопасности",
    "access restricted",
    "security check",
    "pass browser security",
)
TRANSIENT_MARKERS = (
    "timeout",
    "timed out",
    "net::",
    "ns_error",
    "connection",
    "temporarily",
    "econnreset",
    "econnrefused",
    "502",
    "503",
    "504",
    "429",
    "target closed",
    "has been closed",
    "too many requests",
    "rate limit",
)
RATE_LIMIT_STATUSES = {429, 503}
RATE_LIMIT_TEXT_MARKERS = (
    "service temporarily unavailable",
    "too many requests per second",
    "too many requests",
    "429 too many",
    "rate limit",
    "слишком много запросов",
    "превышен лимит запросов",
    "превышен лимит",
)


class RateLimitedError(RuntimeError):
    """Сайт ответил 503/429 или текстом про лимит запросов."""


def data_root() -> Path:
    override = os.environ.get("PULT_DATA_DIR", "").strip()
    if override:
        return Path(override)
    try:
        import pult_runtime

        return pult_runtime.data_dir()
    except Exception:
        return Path(__file__).resolve().parent.parent


def sessions_dir() -> Path:
    path = data_root() / "sessions"
    path.mkdir(parents=True, exist_ok=True)
    return path


def session_path(parser_name: str) -> Path:
    safe = re.sub(r"[^a-z0-9_-]+", "", (parser_name or "parser").lower()) or "parser"
    return sessions_dir() / f"{safe}.json"


def atomic_write_bytes(path: Path, data: bytes) -> None:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_bytes(data)
    os.replace(tmp, path)


def atomic_write_text(path: Path, text: str, encoding: str = "utf-8") -> None:
    atomic_write_bytes(Path(path), text.encode(encoding))


def atomic_write_json(path: Path, payload: Any) -> None:
    atomic_write_text(Path(path), json.dumps(payload, ensure_ascii=False))


def atomic_replace(tmp: Path, dest: Path) -> None:
    dest = Path(dest)
    dest.parent.mkdir(parents=True, exist_ok=True)
    os.replace(tmp, dest)


def save_workbook(book, path: Path) -> None:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.stem + ".tmp.xlsx")
    book.save(tmp)
    atomic_replace(tmp, path)


def load_json(path: Path, default: Any = None) -> Any:
    path = Path(path)
    if not path.is_file():
        return default
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return default


def load_storage_state(parser_name: str) -> dict | None:
    payload = load_json(session_path(parser_name), None)
    if not isinstance(payload, dict):
        return None
    if "cookies" not in payload and "origins" not in payload:
        return None
    cookies = payload.get("cookies", [])
    origins = payload.get("origins", [])
    if not isinstance(cookies, list) or not isinstance(origins, list):
        return None
    return payload


async def save_storage_state(context, parser_name: str) -> Path | None:
    path = session_path(parser_name)
    tmp = path.with_name(path.name + ".tmp")
    try:
        await context.storage_state(path=str(tmp))
        atomic_replace(tmp, path)
        return path
    except Exception:
        try:
            if tmp.exists():
                tmp.unlink()
        except OSError:
            pass
        return None


def host_of(url: str) -> str:
    try:
        return (urlparse(url).hostname or "").lower()
    except Exception:
        return ""


def is_captcha_url(url: str) -> bool:
    low = (url or "").lower()
    return any(marker in low for marker in CAPTCHA_HOST_MARKERS)


def should_block_request(url: str, resource_type: str, block_heavy: bool = True) -> bool:
    if is_captcha_url(url):
        return False
    kind = (resource_type or "").lower()
    if kind in ALLOWED_RESOURCE_TYPES:
        host = host_of(url)
        if any(marker in host or marker in (url or "").lower() for marker in BLOCKED_HOST_MARKERS):
            return kind not in {"document", "stylesheet"}
        return False
    if not block_heavy and kind == "image":
        return False
    if kind in BLOCKED_RESOURCE_TYPES:
        return True
    host = host_of(url)
    low = (url or "").lower()
    return any(marker in host or marker in low for marker in BLOCKED_HOST_MARKERS)


class ResourceGuard:
    def __init__(self) -> None:
        self.block_heavy = True

    def allow_images(self) -> None:
        self.block_heavy = False

    def restore(self) -> None:
        self.block_heavy = True

    def should_block(self, url: str, resource_type: str) -> bool:
        return should_block_request(url, resource_type, block_heavy=self.block_heavy)


def guard_for(context) -> ResourceGuard:
    guard = getattr(context, "_pult_guard", None)
    if guard is None:
        guard = ResourceGuard()
        setattr(context, "_pult_guard", guard)
    return guard


async def install_resource_block(context) -> ResourceGuard:
    guard = guard_for(context)

    async def _handler(route):
        request = route.request
        try:
            if guard.should_block(request.url, request.resource_type):
                await route.abort()
                return
        except Exception:
            pass
        await route.continue_()

    await context.route("**/*", _handler)
    return guard


async def prepare_challenge(page, log: Callable[[str], None] | None = None) -> None:
    context = page.context
    guard = guard_for(context)
    guard.allow_images()
    if log:
        log("[КАПЧА] КАПЧА Нужно пройти капчу. Картинки капчи включены, реши её в окне браузера и нажми «Продолжить».")
    try:
        await page.bring_to_front()
    except Exception:
        pass
    try:
        if await visible_challenge_widget(page) or html_has_challenge_text(await page.content()):
            await page.reload(wait_until="domcontentloaded", timeout=30000)
            await page.bring_to_front()
    except Exception:
        pass


async def finish_challenge(page, parser_name: str, log: Callable[[str], None] | None = None) -> None:
    context = page.context
    await save_storage_state(context, parser_name)
    guard_for(context).restore()
    if log:
        log("Продолжаю")


def strip_scripts(html: str) -> str:
    text = re.sub(r"<script\b[^>]*>.*?</script>", " ", html or "", flags=re.I | re.S)
    text = re.sub(r"<style\b[^>]*>.*?</style>", " ", text, flags=re.I | re.S)
    return text


def html_has_challenge_text(html: str) -> bool:
    visible = strip_scripts(html).lower()
    return any(marker in visible for marker in CHALLENGE_TEXT_MARKERS)


VISIBLE_CHALLENGE_JS = """() => {
    if (!document || typeof document.querySelectorAll !== "function") return false;
    const selectors = [
        "#captcha", ".captcha", "img[src*='captcha']", "input[name*='captcha']",
        "iframe[src*='recaptcha']", "iframe[src*='hcaptcha']",
        "iframe[src*='turnstile']", "iframe[src*='captcha']",
        "iframe[src*='smartcaptcha']", ".cf-turnstile", "#challenge-form"
    ];
    return selectors.some((selector) => Array.from(document.querySelectorAll(selector) || []).some((node) => {
        if (!node || typeof node.getBoundingClientRect !== "function") return false;
        const style = getComputedStyle(node);
        const box = node.getBoundingClientRect();
        return style.display !== "none" && style.visibility !== "hidden" && box.width > 20 && box.height > 20;
    }));
}"""


async def visible_challenge_widget(page) -> bool:
    try:
        return bool(await page.evaluate(VISIBLE_CHALLENGE_JS))
    except Exception:
        return False


async def maybe_skip_login(page, session_loaded: bool, log: Callable[[str], None] | None = None) -> bool:
    if not session_loaded:
        return False
    if await visible_challenge_widget(page):
        return False
    if await page_looks_logged_in(page):
        if log:
            log("Сессия уже авторизована, повторный вход и пауза не нужны")
        return True
    return False


async def page_looks_logged_in(page) -> bool:
    try:
        text = (await page.inner_text("body")).lower()
    except Exception:
        try:
            text = (await page.content()).lower()
        except Exception:
            return False
    return any(marker in text for marker in LOGGED_IN_MARKERS)


def is_rate_limited_status(status) -> bool:
    try:
        return int(status) in RATE_LIMIT_STATUSES
    except (TypeError, ValueError):
        return False


def is_rate_limited_text(text: str) -> bool:
    low = (text or "").lower()
    return any(marker in low for marker in RATE_LIMIT_TEXT_MARKERS)


def is_rate_limited(status=None, text: str = "") -> bool:
    return is_rate_limited_status(status) or is_rate_limited_text(text)


def rate_limit_delay(attempt: int, *, base: float = 5.0, cap: float = 60.0, jitter: float = 0.8) -> float:
    step = max(1, int(attempt or 1))
    delay = min(float(cap), float(base) * (2 ** (step - 1)))
    if jitter and jitter > 0:
        delay += random.uniform(0.1, float(jitter))
    return delay


class RequestPacer:
    """Держит минимальный интервал между запросами к одному сайту."""

    def __init__(self, min_interval: float) -> None:
        self.min_interval = max(0.0, float(min_interval))
        self._lock = asyncio.Lock()
        self._last = 0.0

    async def wait(self) -> None:
        async with self._lock:
            now = time.monotonic()
            pause = self.min_interval - (now - self._last)
            if pause > 0:
                await asyncio.sleep(pause)
            self._last = time.monotonic()


async def page_visible_text(page) -> str:
    chunks: list[str] = []
    try:
        chunks.append(await page.title())
    except Exception:
        pass
    try:
        chunks.append(await page.inner_text("body"))
    except Exception:
        try:
            chunks.append(await page.content())
        except Exception:
            pass
    return "\n".join(chunk for chunk in chunks if chunk)


async def navigation_is_rate_limited(page, response=None) -> bool:
    status = getattr(response, "status", None) if response is not None else None
    if is_rate_limited_status(status):
        return True
    return is_rate_limited_text(await page_visible_text(page))


async def raise_if_rate_limited(page, response=None, *, what: str = "страница") -> None:
    if await navigation_is_rate_limited(page, response):
        status = getattr(response, "status", None) if response is not None else None
        detail = f"HTTP {status}" if status else "ответ сайта"
        raise RateLimitedError(f"503/429 {what}: {detail}, too many requests")


def is_transient_error(error: BaseException | str) -> bool:
    if isinstance(error, RateLimitedError):
        return True
    text = str(error).lower()
    return any(marker in text for marker in TRANSIENT_MARKERS)


async def retry_async(
    factory: Callable,
    *,
    attempts: int = 3,
    base_delay: float = 1.0,
    log: Callable[[str], None] | None = None,
    what: str = "запрос",
):
    last_error: BaseException | None = None
    total = max(1, attempts)
    for attempt in range(1, total + 1):
        try:
            return await factory()
        except Exception as error:
            last_error = error
            if attempt >= total or not is_transient_error(error):
                raise
            delay = base_delay * (2 ** (attempt - 1)) + random.uniform(0.05, 0.35)
            if log:
                log(f"{what}: попытка {attempt} не удалась ({error}), жду {delay:.1f} с")
            await asyncio.sleep(delay)
    raise last_error  # pragma: no cover


def retry_sync(
    factory: Callable,
    *,
    attempts: int = 3,
    base_delay: float = 0.6,
    log: Callable[[str], None] | None = None,
    what: str = "запрос",
):
    last_error: BaseException | None = None
    total = max(1, attempts)
    for attempt in range(1, total + 1):
        try:
            return factory()
        except Exception as error:
            last_error = error
            if attempt >= total or not is_transient_error(error):
                raise
            delay = base_delay * (2 ** (attempt - 1)) + random.uniform(0.05, 0.25)
            if log:
                log(f"{what}: попытка {attempt} не удалась ({error}), жду {delay:.1f} с")
            time.sleep(delay)
    raise last_error  # pragma: no cover


def launch_kwargs(show: bool, slow_mo: int = 150) -> dict:
    launch = {
        "headless": not show,
        "slow_mo": slow_mo if show else 0,
        "args": ["--disable-blink-features=AutomationControlled", "--no-sandbox", "--disable-dev-shm-usage"],
    }
    chrome = os.environ.get("GNG_CHROME", "").strip()
    if not show and chrome and Path(chrome).is_file():
        launch["executable_path"] = chrome
    return launch


async def open_parser_context(browser, parser_name: str):
    kwargs = {
        "locale": "ru-RU",
        "viewport": {"width": 1400, "height": 900},
    }
    state = load_storage_state(parser_name)
    if state is not None:
        kwargs["storage_state"] = state
    context = await browser.new_context(**kwargs)
    await install_resource_block(context)
    setattr(context, "_pult_parser", parser_name)
    setattr(context, "_pult_session", state is not None)
    return context, state is not None


def boot_parser() -> None:
    try:
        import pult_runtime

        pult_runtime.parser_boot()
    except Exception:
        browsers = Path("/opt/pw-browsers")
        if browsers.is_dir() and os.environ.get("PLAYWRIGHT_BROWSERS_PATH", "") in {"", "0"}:
            os.environ["PLAYWRIGHT_BROWSERS_PATH"] = str(browsers)


def parse_price_number(value) -> float | None:
    if isinstance(value, (int, float)):
        return float(value)
    if not value:
        return None
    cleaned = re.sub(r"[^\d.,]", "", str(value).replace(" ", "").replace("\xa0", "")).replace(",", ".")
    try:
        return float(cleaned) if cleaned else None
    except ValueError:
        return None
