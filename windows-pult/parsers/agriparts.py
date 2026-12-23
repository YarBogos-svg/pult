#!/usr/bin/env python3
"""AgriParts: ищет артикулы из Книга3.xlsx на agriparts.su."""

import argparse
import asyncio
import json
import os
import random
import re
import signal
import sys
import traceback
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from playwright.async_api import async_playwright

_APP_ROOT = Path(__file__).resolve().parent.parent
PARSER_NAME = "agriparts"
if str(_APP_ROOT) not in sys.path:
    sys.path.insert(0, str(_APP_ROOT))

HOME = "https://agriparts.su"
DEFAULT_CONCURRENCY = 1
MAX_CONCURRENCY = 1
MIN_SEARCH_INTERVAL = 2.0
SEARCH_SETTLE = (1.6, 2.4)
WORKER_PAUSE = (0.4, 0.8)
RATE_LIMIT_ATTEMPTS = 8
NETWORK_ATTEMPTS = 3
COLUMNS = [
    "Артикул_запроса", "Статус", "Найденный_оригинал", "Найденный_аналог",
    "Бренд", "Название", "Цена", "Наличие", "Акция", "Все_аналоги", "Все_оригиналы",
]
LOG_FILE: Path | None = None
CONTINUE: Path | None = None
PAUSE: Path | None = None


def resolve_concurrency(requested: int | None) -> int:
    try:
        value = int(requested) if requested else DEFAULT_CONCURRENCY
    except (TypeError, ValueError):
        value = DEFAULT_CONCURRENCY
    return max(1, min(value, MAX_CONCURRENCY))


def search_pause_seconds() -> float:
    return random.uniform(*SEARCH_SETTLE)


def looks_like_rate_limit(error: BaseException | str) -> bool:
    from parsers._common import RateLimitedError, is_rate_limited_text

    if isinstance(error, RateLimitedError):
        return True
    text = str(error).lower()
    return is_rate_limited_text(text) or "http 503" in text or "http 429" in text


def log(message: str) -> None:
    stream = getattr(sys.stdout, "buffer", None)
    if stream is not None:
        stream.write((message + "\n").encode("utf-8", "replace"))
        stream.flush()
    elif sys.stdout is not None:
        sys.stdout.write(message + "\n")
        sys.stdout.flush()
    if LOG_FILE is None:
        return
    try:
        with LOG_FILE.open("a", encoding="utf-8") as handle:
            handle.write(f"{datetime.now():%H:%M:%S} {message}\n")
    except OSError:
        pass


def log_error(message: str) -> None:
    log(f"ОШИБКА {message}")
    if LOG_FILE is None:
        return
    trace = traceback.format_exc().rstrip()
    if trace and trace != "NoneType: None":
        try:
            with LOG_FILE.open("a", encoding="utf-8") as handle:
                handle.write(trace + "\n")
        except OSError:
            pass


def load_articles(path: Path) -> list[str]:
    book = load_workbook(path, read_only=True, data_only=True)
    sheet = book.active
    seen, articles = set(), []
    for row in sheet.iter_rows(values_only=True):
        value = "" if row[0] is None else str(row[0]).strip()
        if not value or value.lower() in {"nan", "артикул", "артикул_запроса"}:
            continue
        if value not in seen:
            seen.add(value)
            articles.append(value)
    return articles


async def page_text(page) -> str:
    try:
        return (await page.content()).lower()
    except Exception:
        return ""


async def is_challenge(page) -> bool:
    try:
        visible = await page.evaluate(
            """() => {
                const selectors = ["#captcha", ".captcha", "img[src*='captcha']", "input[name*='captcha']", "iframe[src*='recaptcha']", "iframe[src*='hcaptcha']"];
                return selectors.some((selector) => Array.from(document.querySelectorAll(selector)).some((node) => {
                    const style = getComputedStyle(node);
                    const box = node.getBoundingClientRect();
                    return style.display !== "none" && style.visibility !== "hidden" && box.width > 20 && box.height > 20;
                }));
            }"""
        )
    except Exception:
        visible = False
    return bool(visible)


async def wait_user(page, stop, reason: str) -> bool:
    try:
        from parsers._common import finish_challenge, prepare_challenge
        await prepare_challenge(page, log)
        log(f"ПАУЗА {reason} Реши это в окне браузера и нажми «Продолжить».")
    except Exception:
        log(f"ПАУЗА {reason} Реши это в окне браузера и нажми «Продолжить».")
        try:
            await page.bring_to_front()
        except Exception:
            pass
    while not stop.is_set():
        if CONTINUE is not None and CONTINUE.exists():
            CONTINUE.unlink(missing_ok=True)
            try:
                from parsers._common import finish_challenge
                await finish_challenge(page, PARSER_NAME, log)
            except Exception:
                log("Продолжаю")
            return True
        await asyncio.sleep(0.4)
    try:
        from parsers._common import guard_for
        guard_for(page.context).restore()
    except Exception:
        pass
    return False


async def honor_pause(page, stop) -> bool:
    if PAUSE is None or not PAUSE.exists():
        return not stop.is_set()
    PAUSE.unlink(missing_ok=True)
    return await wait_user(page, stop, "Пауза по кнопке.")


async def try_login(page, login: str, password: str, stop) -> None:
    try:
        log("Открываю AgriParts")
        from parsers._common import RateLimitedError, raise_if_rate_limited, rate_limit_delay
        opened = False
        for attempt in range(1, RATE_LIMIT_ATTEMPTS + 1):
            response = await page.goto(HOME, timeout=90000, wait_until="domcontentloaded")
            await page.bring_to_front()
            await asyncio.sleep(1.5)
            try:
                await raise_if_rate_limited(page, response, what="главная AgriParts")
                opened = True
                break
            except RateLimitedError:
                delay = rate_limit_delay(attempt)
                log(
                    f"Сайт agriparts.su ограничил частоту запросов при открытии. "
                    f"Жду {delay:.0f} с и повторю (попытка {attempt}/{RATE_LIMIT_ATTEMPTS})."
                )
                await asyncio.sleep(delay)
        if not opened:
            log_error("Сайт agriparts.su так и не пустил из-за лимита запросов.")
            await wait_user(page, stop, "Сайт ограничил частоту запросов. Подожди и нажми «Продолжить».")
            return
        if await is_challenge(page):
            if not await wait_user(page, stop, "Сайт просит проверку перед входом."):
                return
        from parsers._common import maybe_skip_login
        if await maybe_skip_login(page, getattr(page.context, "_pult_session", False), log):
            return
        if login and password:
            for selector in ("text=Вход", "text=Войти", "a[href*='login']"):
                locator = page.locator(selector).first
                if await locator.count() and await locator.is_visible():
                    await locator.click()
                    await page.wait_for_timeout(800)
                    break
            secret = page.locator("input[type='password']").first
            if await secret.count():
                form = page.locator("form").filter(has=page.locator("input[type='password']")).first
                scope = form if await form.count() else page
                user = scope.locator("input[type='email'], input[name*='mail'], input[name*='login'], input[type='text']").first
                if await user.count():
                    await user.fill(login)
                    await secret.fill(password)
                    submit = scope.locator("button[type='submit'], button:has-text('Войти')").first
                    if await submit.count():
                        await submit.click()
                    else:
                        await secret.press("Enter")
                    await page.wait_for_timeout(2500)
        if stop.is_set():
            return
        if await is_challenge(page):
            if not await wait_user(page, stop, "После входа сайт просит проверку."):
                return
        if not await wait_user(page, stop, "Пауза после входа. Войди в AgriParts, если ещё не вошёл."):
            return
    except Exception as error:
        if stop.is_set() or "has been closed" in str(error):
            stop.set()
            return
        log_error(f"Вход не удался: {error}")
        await wait_user(page, stop, "Вход не прошёл. Войди вручную.")


async def search_article(page, article: str) -> dict:
    from parsers._common import RateLimitedError, navigation_is_rate_limited
    if await navigation_is_rate_limited(page):
        raise RateLimitedError("503/429 поиск: too many requests per second")
    data = await page.evaluate(
        """() => {
            if (!document || typeof document.querySelectorAll !== "function") return [];
            return Array.from(document.querySelectorAll(".r-product-card") || []).map((card) => {
                if (!card || typeof card.querySelector !== "function") {
                    return { type: "", brand: "", article: "", title: "", price: "", stock: "", sale: "" };
                }
                const text = (selector) => {
                    const node = card.querySelector(selector);
                    return node ? String(node.innerText || node.textContent || "").trim() : "";
                };
                return {
                    type: text(".r-product-card__badges .r-badge span"),
                    brand: text(".r-product-card__brand .r-badge span"),
                    article: text(".r-product-card__article"),
                    title: text(".r-product-card__title"),
                    price: text(".r-product-card__price .price span").replace(/\\u00a0/g, " "),
                    stock: text(".r-product-card__availability button").split("\\n")[0],
                    sale: card.querySelector(".r-product-card__sale") ? "Да" : ""
                };
            });
        }"""
    )
    found = []
    analog = original = ""
    for card in data or []:
        if not card.get("article"):
            continue
        item = {
            "Тип": card.get("type") or "",
            "Бренд": card.get("brand") or "",
            "Артикул": card.get("article") or "",
            "Название": card.get("title") or "",
            "Цена": card.get("price") or "",
            "Наличие": card.get("stock") or "",
            "Акция": card.get("sale") or "",
        }
        found.append(item)
        kind = item["Тип"].lower()
        if "аналог" in kind and not analog:
            analog = item["Артикул"]
        elif "оригинал" in kind and not original:
            original = item["Артикул"]
    return {"query": article, "found": found, "analog_article": analog, "original_article": original, "found_count": len(found)}


async def fetch_article(
    tab,
    article: str,
    *,
    stop=None,
    pacer=None,
    sleep=None,
    log_fn=None,
    settle: bool = True,
    rate_attempts: int = RATE_LIMIT_ATTEMPTS,
    network_attempts: int = NETWORK_ATTEMPTS,
    delay_fn=None,
):
    from parsers._common import navigation_is_rate_limited, raise_if_rate_limited, rate_limit_delay

    sleeper = sleep or asyncio.sleep
    logger = log_fn or log
    delay_for = delay_fn or rate_limit_delay
    rate_hits = 0
    network_hits = 0
    while True:
        if stop is not None and stop.is_set():
            return None
        try:
            if pacer is not None:
                await pacer.wait()
            response = await tab.goto(
                f"{HOME}/search/?q={article}", timeout=90000, wait_until="domcontentloaded"
            )
            if settle:
                await sleeper(search_pause_seconds())
            if await is_challenge(tab):
                raise RuntimeError("challenge")
            await raise_if_rate_limited(tab, response, what=f"поиск {article}")
            return await search_article(tab, article)
        except Exception as error:
            if stop is not None and stop.is_set():
                return None
            if "challenge" in str(error).lower() or await is_challenge(tab):
                raise
            rate_limited = looks_like_rate_limit(error)
            if not rate_limited:
                try:
                    rate_limited = await navigation_is_rate_limited(tab)
                except Exception:
                    rate_limited = False
            if rate_limited:
                rate_hits += 1
                if rate_hits >= rate_attempts:
                    logger(
                        f"Артикул {article} не проверен: agriparts.su продолжил отвечать 503/429 "
                        f"после {rate_hits} попыток. Это не «не найдено», при следующем запуске повторю."
                    )
                    return None
                delay = delay_for(rate_hits)
                logger(
                    f"Сайт agriparts.su ограничил частоту запросов на артикуле {article} "
                    f"(503/429). Это не «не найдено». Жду {delay:.0f} с и повторю "
                    f"(попытка {rate_hits}/{rate_attempts})."
                )
                await sleeper(delay)
                continue
            network_hits += 1
            logger(f"Ошибка {article}, попытка {network_hits}: {error}")
            if network_hits >= network_attempts:
                return None
            await sleeper(1.0 * network_hits)


def _price_value(value):
    from parsers._common import parse_price_number
    number = parse_price_number(value)
    return number if number is not None else (value or "")


def in_stock(offer: dict) -> bool:
    stock = (offer.get("Наличие") or "").strip().lower()
    if not stock or "под заказ" in stock:
        return False
    match = re.search(r":\s*(\d+)", stock)
    return not (match and int(match.group(1)) == 0)


def best_offer(offers: list[dict]):
    available = [offer for offer in offers if in_stock(offer)]
    return available[0] if available else (offers[0] if offers else None)


def format_offers(offers: list[dict]) -> str:
    parts = []
    for offer in offers:
        parts.append(f"{offer.get('Артикул', '')} ({offer.get('Бренд', '')}) — {offer.get('Цена', '')} / {offer.get('Наличие', '')}")
    return "; ".join(parts)


def to_row(item: dict) -> dict:
    found = item.get("found", [])
    analogs = [offer for offer in found if "аналог" in (offer.get("Тип") or "").lower()]
    originals = [offer for offer in found if "оригинал" in (offer.get("Тип") or "").lower()]
    analog = best_offer(analogs)
    original = best_offer(originals)
    if analog and in_stock(analog):
        main, status = analog, "В наличии (аналог)"
    elif original and in_stock(original):
        main, status = original, "В наличии (оригинал)"
    elif analog:
        main, status = analog, "Нет в наличии"
    elif original:
        main, status = original, "Нет в наличии"
    else:
        main, status = None, "Не найдено"
    return {
        "Артикул_запроса": item["query"],
        "Статус": status,
        "Найденный_оригинал": originals[0]["Артикул"] if originals else "",
        "Найденный_аналог": analogs[0]["Артикул"] if analogs else "",
        "Бренд": (main or {}).get("Бренд", ""),
        "Название": (main or {}).get("Название", ""),
        "Цена": _price_value((main or {}).get("Цена", "")),
        "Наличие": (main or {}).get("Наличие", ""),
        "Акция": (main or {}).get("Акция", ""),
        "Все_аналоги": format_offers(analogs),
        "Все_оригиналы": format_offers(originals),
    }


def write_xlsx(path: Path, items: list[dict]) -> None:
    book = Workbook()
    sheet = book.active
    sheet.title = "AGRIPARTS"
    header_fill = PatternFill("solid", fgColor="1E40AF")
    header_font = Font(bold=True, color="FFFFFF")
    fills = {
        "В наличии": PatternFill("solid", fgColor="C6EFCE"),
        "Нет в наличии": PatternFill("solid", fgColor="FFC7CE"),
        "Не найдено": PatternFill("solid", fgColor="E7E6E6"),
    }
    thin = Border(
        left=Side(style="thin", color="D0D0D0"),
        right=Side(style="thin", color="D0D0D0"),
        top=Side(style="thin", color="D0D0D0"),
        bottom=Side(style="thin", color="D0D0D0"),
    )
    sheet.append(COLUMNS)
    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
    sheet.row_dimensions[1].height = 32
    for item in items:
        row = to_row(item)
        sheet.append([row.get(column) for column in COLUMNS])
        fill = next((value for key, value in fills.items() if key in row["Статус"]), None)
        price_cell = sheet.cell(sheet.max_row, COLUMNS.index("Цена") + 1)
        if isinstance(price_cell.value, float):
            price_cell.number_format = '#,##0.00'
        for cell in sheet[sheet.max_row]:
            cell.border = thin
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if fill:
                cell.fill = fill
    for column in range(1, len(COLUMNS) + 1):
        sheet.column_dimensions[get_column_letter(column)].width = 60 if COLUMNS[column - 1].startswith("Все_") else 24
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    from parsers._common import save_workbook
    save_workbook(book, path)


async def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--pages", type=int, default=0)
    parser.add_argument("--out", required=True)
    parser.add_argument("--show", action="store_true")
    parser.add_argument("--concurrency", type=int, default=DEFAULT_CONCURRENCY)
    args = parser.parse_args()
    limit = args.pages if args.pages > 0 else None
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    global LOG_FILE, CONTINUE, PAUSE
    LOG_FILE = out.with_name("agriparts.log")
    CONTINUE = out.with_name("continue.flag")
    PAUSE = out.with_name("pause.flag")
    for flag in (CONTINUE, PAUSE):
        if flag.exists():
            flag.unlink()
    source = Path(os.environ.get("PULT_ARTICLES", "")).expanduser() if os.environ.get("PULT_ARTICLES") else Path()
    if not source.is_file():
        try:
            import pult_runtime
            source = pult_runtime.articles_path()
        except Exception:
            source = Path(__file__).with_name("articles.xlsx")
    if not source.is_file():
        source = Path(__file__).with_name("articles.xlsx")
    if not source.is_file():
        source = Path(__file__).with_name("Книга3.xlsx")
    if not source.is_file():
        log_error("Нет файла articles.xlsx. Положи его в папку данных пульта.")
        return
    articles = load_articles(source)
    if limit:
        articles = articles[:limit]
    progress_path = out.with_name("progress.json")
    from parsers._common import RequestPacer, atomic_write_json, load_json
    saved = load_json(progress_path, {}) or {}
    results = saved.get("results", [])
    failed = set(saved.get("failed", []))
    done = {item["query"] for item in results}
    log(f"Артикулов: {len(articles)}. Уже проверено: {len(done)}. Ранее упало: {len(failed)}")

    stop = asyncio.Event()
    loop = asyncio.get_running_loop()
    try:
        loop.add_signal_handler(signal.SIGINT, stop.set)
        loop.add_signal_handler(signal.SIGTERM, stop.set)
    except NotImplementedError:
        signal.signal(signal.SIGINT, lambda *_: loop.call_soon_threadsafe(stop.set))

    try:
        import pult_runtime
        pult_runtime.parser_boot()
    except Exception:
        browsers = Path("/opt/pw-browsers")
        if browsers.is_dir() and os.environ.get("PLAYWRIGHT_BROWSERS_PATH", "") in {"", "0"}:
            os.environ["PLAYWRIGHT_BROWSERS_PATH"] = str(browsers)
    from parsers._common import boot_parser, launch_kwargs, open_parser_context, save_storage_state
    boot_parser()
    launch = launch_kwargs(args.show, 150)
    if args.show:
        log("Браузер откроется отдельным окном")

    async with async_playwright() as pw:
        browser = await pw.chromium.launch(**launch)
        context, session_loaded = await open_parser_context(browser, PARSER_NAME)
        page = await context.new_page()
        await try_login(page, os.environ.get("PULT_LOGIN", "").strip(), os.environ.get("PULT_PASSWORD", ""), stop)
        requested = args.concurrency
        workers = resolve_concurrency(requested)
        pending = [article for article in articles if article not in done]
        if requested and int(requested) > MAX_CONCURRENCY:
            log(
                f"Сайт agriparts.su ограничивает частоту запросов, "
                f"запрошено вкладок {requested}, оставляю {workers}"
            )
        log(f"Параллельных вкладок: {workers}. Пауза между поисками не меньше {MIN_SEARCH_INTERVAL:.1f} с")
        lock = asyncio.Lock()
        challenge_lock = asyncio.Lock()
        processed = {"count": 0}
        pacer = RequestPacer(MIN_SEARCH_INTERVAL)

        async def persist():
            atomic_write_json(progress_path, {"results": results, "failed": sorted(failed)})
            write_xlsx(out, results)
            log(f"ROWS {len(results)}")

        async def handle_article(tab, article: str, index: int) -> None:
            nonlocal workers
            if stop.is_set() or not await honor_pause(tab, stop):
                return
            log(f"[{index}/{len(articles)}] {article}")

            parsed = None
            while parsed is None and not stop.is_set():
                try:
                    parsed = await fetch_article(tab, article, stop=stop, pacer=pacer)
                    break
                except Exception as error:
                    if "challenge" in str(error).lower() or await is_challenge(tab):
                        workers = 1
                        async with challenge_lock:
                            if not await wait_user(tab, stop, f"Капча на {article}."):
                                return
                        continue
                    log(f"Ошибка {article}: {error}")
                    break
            async with lock:
                processed["count"] += 1
                if parsed is None:
                    failed.add(article)
                    log(f"Артикул {article} не проверен, при следующем запуске повторю")
                else:
                    failed.discard(article)
                    results.append(parsed)
                    done.add(article)
                    status = to_row(parsed)["Статус"]
                    log(f"{status}, карточек {parsed['found_count']}")
                if processed["count"] % 10 == 0:
                    await persist()

        queue: asyncio.Queue[tuple[int, str]] = asyncio.Queue()
        for index, article in enumerate(pending, start=1):
            queue.put_nowait((index, article))

        async def worker(tab):
            while not stop.is_set():
                try:
                    index, article = queue.get_nowait()
                except asyncio.QueueEmpty:
                    return
                if workers == 1 and tab is not page:
                    queue.put_nowait((index, article))
                    return
                await handle_article(tab, article, index)
                await asyncio.sleep(random.uniform(*WORKER_PAUSE))

        tabs = [page]
        for _ in range(workers - 1):
            tabs.append(await context.new_page())
        await asyncio.gather(*(worker(tab) for tab in tabs))
        await persist()
        await save_storage_state(context, PARSER_NAME)
        await browser.close()
    write_xlsx(out, results)
    atomic_write_json(progress_path, {"results": results, "failed": sorted(failed)})
    if failed:
        log(f"Непроверенных артикулов: {len(failed)}")
    log(f"ROWS {len(results)}")
    log("DONE")


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except Exception as error:
        log_error(f"Парсер остановился: {error}")
        sys.exit(1)
