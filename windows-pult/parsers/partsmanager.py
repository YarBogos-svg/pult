#!/usr/bin/env python3
"""PartsManager: John Deere, бренды ALLBEST и PM PRO, предложения пронумерованы."""

import argparse
import asyncio
import json
import os
import random
import re
import signal
import sys
import traceback
import urllib.parse
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from playwright.async_api import TimeoutError as PlaywrightTimeout
from playwright.async_api import async_playwright

_APP_ROOT = Path(__file__).resolve().parent.parent
PARSER_NAME = "partsmanager"
if str(_APP_ROOT) not in sys.path:
    sys.path.insert(0, str(_APP_ROOT))

HOME = "https://partsmanager.ru/"
STEP = 100
COLUMNS = ["Артикул", "Номер", "Бренд", "Код_детали", "Описание", "Наличие", "Цена", "URL"]
KNOWN = [
    {"name": "ALLBEST", "url": "https://partsmanager.ru/mycatalog/john-deere-allbest/john-deere-allbest?start={}"},
    {"name": "PMPRO", "url": "https://partsmanager.ru/mycatalog/john-deere-pmpro/john-deere-pmpro?start={}"},
]
LOG_FILE: Path | None = None
CONTINUE: Path | None = None
PAUSE: Path | None = None

PAGE_READY_JS = """() => !!(document && (document.body || document.documentElement))"""

LINKS_JS = """() => {
    if (!document || typeof document.querySelectorAll !== "function") return [];
    return Array.from(document.querySelectorAll("a[href]") || []).map((link) => ({
        href: (link && (link.href || (link.getAttribute && link.getAttribute("href")))) || "",
        text: ((link && link.textContent) || "").replace(/\\s+/g, " ").trim()
    }));
}"""

CATALOG_ITEMS_JS = """() => {
    const query = (node, selector) => {
        if (!node || typeof node.querySelector !== "function") return null;
        try { return node.querySelector(selector); } catch (error) { return null; }
    };
    const queryAll = (node, selector) => {
        if (!node || typeof node.querySelectorAll !== "function") return [];
        try { return Array.from(node.querySelectorAll(selector) || []); } catch (error) { return []; }
    };
    const textOf = (node) => {
        if (!node) return "";
        const raw = (node.value != null && node.value !== "")
            ? node.value
            : (node.innerText != null && node.innerText !== "" ? node.innerText : (node.textContent || ""));
        return String(raw || "").replace(/\\s+/g, " ").trim();
    };
    if (!document) return [];
    const cards = queryAll(document, "li.item, .catalog-item, .product-item, .product-card, [class*='product'], [class*='item']");
    const buttons = queryAll(document, "a").filter((link) =>
        /цены и аналоги|посмотреть/i.test((link && link.textContent) || "")
    );
    const sources = buttons.length ? buttons.map((button) => {
        if (!button) return null;
        const closest = typeof button.closest === "function"
            ? button.closest("li, .product-card, [class*='product'], [class*='item']")
            : null;
        return closest || button.parentElement || button;
    }) : cards;
    return sources.filter(Boolean).map((card) => {
        const value = (selector) => textOf(query(card, selector));
        const link = query(card, "a[href*='/parts/']") || query(card, "a");
        const article = queryAll(card, "a").map((node) => textOf(node)).find((text) => /[A-Z0-9]{4,}/.test(text)) || "";
        const fallbackName = String((card && (card.innerText || card.textContent)) || "").split("\\n").slice(0, 3).join(" ");
        return {
            sku: value("input[name='number']") || article,
            brand: value("input[name='brand']"),
            name: value(".articleDesc a, .articleDesc") || fallbackName,
            text: textOf(card),
            href: link ? (link.href || (link.getAttribute && link.getAttribute("href")) || "") : ""
        };
    });
}"""

CARDS_JS = """() => {
    if (!document || typeof document.querySelectorAll !== "function") return [];
    return Array.from(document.querySelectorAll("a") || []).filter((link) =>
        /цены и аналоги|посмотреть/i.test((link && link.textContent) || "") || ((link && link.href) || "").includes("/parts/")
    ).map((link) => ({
        href: (link && (link.href || (link.getAttribute && link.getAttribute("href")))) || "",
        text: ((link && link.textContent) || "").replace(/\\s+/g, " ").trim()
    }));
}"""

OFFERS_JS = """() => {
    const query = (node, selector) => {
        if (!node || typeof node.querySelector !== "function") return null;
        try { return node.querySelector(selector); } catch (error) { return null; }
    };
    const queryAll = (node, selector) => {
        if (!node || typeof node.querySelectorAll !== "function") return [];
        try { return Array.from(node.querySelectorAll(selector) || []); } catch (error) { return []; }
    };
    const textOf = (node) => {
        if (!node) return "";
        const raw = (node.innerText != null && node.innerText !== "")
            ? node.innerText
            : (node.textContent != null ? node.textContent : (node.value != null ? node.value : ""));
        return String(raw || "").replace(/\\s+/g, " ").trim();
    };
    if (!document) return [];
    const root = document.body || document.documentElement || null;
    if (!root) return [];
    const main = {
        brand: textOf(query(document, "h1, .product-title, .article-title")),
        code: "",
        name: "",
        stock: "",
        price: ""
    };
    const header = query(document, ".product-info, .article-info, .product-card") || document.body || root;
    const stockEl = query(header, "[class*='availability'], [class*='stock'], [class*='nalich']");
    const priceEl = query(header, "[class*='price']");
    if (stockEl) main.stock = textOf(stockEl);
    if (priceEl) main.price = textOf(priceEl);
    const rows = queryAll(document, "tr.resultTr2, table tr").filter((row) =>
        query(row, ".resultBrand, .resultPartCode, td")
    );
    const table = rows.map((row) => {
        const text = (selector) => textOf(query(row, selector));
        const cells = queryAll(row, "td").map((cell) => textOf(cell));
        const priced = row && typeof row.getAttribute === "function" ? (row.getAttribute("data-output-price") || "") : "";
        return {
            brand: text(".resultBrand .favorite-brand, .resultBrand") || cells[1] || "",
            code: text(".resultPartCode a, .resultPartCode") || cells[2] || "",
            name: text(".resultDescription") || cells[3] || "",
            stock: text(".resultAvailability span, .resultAvailability") || cells[4] || "",
            price: priced || text(".resultPrice") || cells[cells.length - 2] || ""
        };
    }).filter((row) => row.brand || row.code || row.price);
    if (!table.length && main.brand) table.unshift(main);
    return table;
}"""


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


def parse_price(value):
    if isinstance(value, (int, float)):
        return float(value)
    if not value:
        return None
    cleaned = re.sub(r"[^\d.,]", "", str(value).replace(" ", "").replace("\xa0", "")).replace(",", ".")
    try:
        return float(cleaned) if cleaned else None
    except ValueError:
        return None


def brand_key(value: str) -> str:
    text = urllib.parse.unquote((value or "").lower())
    text = re.sub(r"[^a-z0-9]+", "", text)
    if "allbest" in text:
        return "ALLBEST"
    if "pmpro" in text or text == "pm":
        return "PMPRO"
    return ""


async def is_challenge(page) -> bool:
    try:
        return bool(await page.evaluate(
            """() => {
                const text = (document.body && document.body.innerText || "").toLowerCase();
                if (text.includes("access restricted") || text.includes("security check") || text.includes("проверка безопасности")) return true;
                const selectors = ["#captcha", ".captcha", "img[src*='captcha']", "input[name*='captcha']", "iframe[src*='recaptcha']", "iframe[src*='hcaptcha']", "iframe[src*='turnstile']"];
                return selectors.some((selector) => Array.from(document.querySelectorAll(selector)).some((node) => {
                    const style = getComputedStyle(node);
                    const box = node.getBoundingClientRect();
                    return style.display !== "none" && style.visibility !== "hidden" && box.width > 20 && box.height > 20;
                }));
            }"""
        ))
    except Exception:
        return False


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


async def open_url(page, url: str, stop, what: str) -> bool:
    for attempt in range(3):
        if stop.is_set():
            return False
        try:
            response = await page.goto(url, timeout=90000, wait_until="domcontentloaded")
            from parsers._common import navigation_is_rate_limited
            if await navigation_is_rate_limited(page, response):
                log(f"{what}: сайт ограничил частоту запросов (503/429), попытка {attempt + 1}")
                await asyncio.sleep(2 + attempt * 2)
                continue
            return True
        except Exception as error:
            log(f"{what} не открылась, попытка {attempt + 1}: {str(error)[:80]}")
            await asyncio.sleep(2 + attempt)
    log(f"Пропускаю {what}: сайт не ответил")
    return False


async def try_login(page, login: str, password: str, stop) -> None:
    try:
        log("Открываю PartsManager")
        await page.goto(HOME, timeout=90000, wait_until="domcontentloaded")
        await page.bring_to_front()
        await asyncio.sleep(1.5)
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
        if not await wait_user(page, stop, "Пауза после входа. Войди в PartsManager, если ещё не вошёл."):
            return
    except Exception as error:
        if stop.is_set() or "has been closed" in str(error):
            stop.set()
            return
        log_error(f"Вход не удался: {error}")
        await wait_user(page, stop, "Вход не прошёл. Войди вручную.")


async def page_has_body(page) -> bool:
    try:
        return bool(await page.evaluate(PAGE_READY_JS))
    except Exception:
        return False


async def wait_for_offers_dom(page, attempts: int = 6, delay: float = 0.35) -> bool:
    """Ждём, пока после клика снова появится body и страница перестанет перестраиваться."""
    total = max(1, attempts)
    for attempt in range(total):
        if await page_has_body(page):
            return True
        try:
            await page.wait_for_load_state("domcontentloaded", timeout=1500)
        except Exception:
            pass
        await asyncio.sleep(delay + attempt * 0.1)
    return await page_has_body(page)


async def open_offers(page) -> None:
    for text in ("Посмотреть другие предложения", "Показать ещё", "Показать все", "Показать больше"):
        button = page.locator(f"text={text}").first
        try:
            if await button.count() and await button.is_visible():
                await button.click()
                log(f"Нажал «{text}»")
                try:
                    await page.wait_for_timeout(400)
                except Exception:
                    pass
                await wait_for_offers_dom(page)
                return
        except Exception:
            continue
    await wait_for_offers_dom(page, attempts=3)


async def guard(page, stop, reason: str) -> bool:
    if await is_challenge(page):
        return await wait_user(page, stop, reason)
    return not stop.is_set()


async def discover_catalogs(page) -> list[dict]:
    found = list(KNOWN)
    await page.goto(HOME, timeout=90000, wait_until="domcontentloaded")
    await asyncio.sleep(1.5)
    for label in ("JOHN DEERE", "PM PRO", "PMPRO", "ALLBEST"):
        locator = page.locator(f"text={label}").first
        try:
            if await locator.count() and await locator.is_visible():
                await locator.hover()
                await asyncio.sleep(0.4)
        except Exception:
            pass
    try:
        links = await page.evaluate(LINKS_JS)
    except Exception as error:
        log(f"ПРЕДУПРЕЖДЕНИЕ Не удалось прочитать ссылки каталогов: {error}")
        links = []
    for link in links or []:
        href = (link.get("href") or "").split("?")[0].rstrip("/")
        text = link.get("text") or ""
        key = brand_key(href + " " + text)
        low = href.lower()
        if not key or "mycatalog" not in low:
            continue
        found.append({"name": key, "url": href + "?start={}"})
        log(f"Нашёл каталог {key}: {href}")
    unique, seen = [], set()
    for item in found:
        if item["url"] in seen:
            continue
        seen.add(item["url"])
        unique.append(item)
    return unique


async def catalog_items(page, catalog_name: str) -> list[dict]:
    try:
        raw = await page.evaluate(CATALOG_ITEMS_JS)
    except Exception as error:
        log(f"ПРЕДУПРЕЖДЕНИЕ {catalog_name}: не удалось разобрать карточки каталога ({error})")
        raw = []
    items = []
    seen = set()
    for card in raw or []:
        href = card.get("href") or ""
        if href.startswith("/"):
            href = "https://partsmanager.ru" + href
        if not href or href in seen:
            continue
        if "/parts/" not in href and "mycatalog" in href:
            continue
        seen.add(href)
        brand = brand_key(" ".join([card.get("brand") or "", href, card.get("name") or "", card.get("text") or ""])) or catalog_name
        sku = card.get("sku") or href.rstrip("/").split("/")[-1]
        items.append({"sku": sku, "brand": brand, "name": re.sub(r"\s+", " ", card.get("name") or "").strip(), "url": href})
    return items


def offers_from_raw(raw, article: str, url: str) -> list[dict]:
    offers = []
    for number, row in enumerate(raw or [], start=1):
        if not isinstance(row, dict):
            continue
        code = re.sub(r"\s+", " ", row.get("code") or "").strip()
        brand = re.sub(r"\s+", " ", row.get("brand") or "").strip()
        if not code and not brand:
            continue
        offers.append({
            "Артикул": article,
            "Номер": number,
            "Бренд": brand,
            "Код_детали": code,
            "Описание": re.sub(r"\s+", " ", row.get("name") or "").strip(),
            "Наличие": re.sub(r"\s+", " ", row.get("stock") or "").strip(),
            "Цена": parse_price(row.get("price")),
            "URL": url,
        })
    return offers


async def offers_from_page(page, article: str, url: str) -> list[dict]:
    last_error: Exception | None = None
    raw = []
    for attempt in range(4):
        ready = await wait_for_offers_dom(page, attempts=3 if attempt == 0 else 2)
        try:
            raw = await page.evaluate(OFFERS_JS)
            last_error = None
            offers = offers_from_raw(raw, article, url)
            if offers:
                return offers
            if ready and attempt >= 2:
                return []
            log(f"Карточка {article}: предложения ещё не появились, повтор {attempt + 1}")
        except Exception as error:
            last_error = error
            log(f"Карточка {article}: разбор DOM не удался, повтор {attempt + 1}: {error}")
        await asyncio.sleep(0.35 + attempt * 0.2)
    if last_error:
        raise last_error
    return offers_from_raw(raw, article, url)


def write_xlsx(path: Path, by_brand: dict[str, list[dict]]) -> None:
    book = Workbook()
    summary = book.active
    summary.title = "Сводка"
    header_fill = PatternFill("solid", fgColor="1E40AF")
    header_font = Font(bold=True, color="FFFFFF")
    group_fill = PatternFill("solid", fgColor="F2F6FC")
    used = {"Сводка"}
    summary.append(["Бренд", "Строк", "Артикулов"])
    for cell in summary[1]:
        cell.fill, cell.font = header_fill, header_font
    for name in ("ALLBEST", "PMPRO"):
        rows = by_brand.get(name, [])
        if not rows:
            continue
        title = name if name not in used else f"{name} 2"
        used.add(title)
        sheet = book.create_sheet(title)
        sheet.append(COLUMNS)
        for cell in sheet[1]:
            cell.fill, cell.font = header_fill, header_font
            cell.alignment = Alignment(horizontal="center", wrap_text=True)
        previous = None
        for row in rows:
            sheet.append([row.get(column) for column in COLUMNS])
            if row.get("Артикул") != previous:
                previous = row.get("Артикул")
            if row.get("Номер", 1) > 1:
                for cell in sheet[sheet.max_row]:
                    cell.fill = group_fill
        for column in range(1, len(COLUMNS) + 1):
            sheet.column_dimensions[get_column_letter(column)].width = 28
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        summary.append([name, len(rows), len({row.get("Артикул") for row in rows})])
    for column in range(1, 4):
        summary.column_dimensions[get_column_letter(column)].width = 22
    from parsers._common import save_workbook
    save_workbook(book, path)


async def scrape_catalog(page, catalog: dict, limit: int | None, seen: set[str], stop, save, rows: list[dict]) -> list[dict]:
    for page_num in range(limit or 500):
        if stop.is_set() or not await honor_pause(page, stop):
            break
        url = catalog["url"].format(page_num * STEP)
        log(f"{catalog['name']} страница {page_num + 1}")
        if not await open_url(page, url, stop, f"{catalog['name']} страница {page_num + 1}"):
            break
        await asyncio.sleep(random.uniform(1.0, 1.6))
        if not await guard(page, stop, f"Капча в каталоге {catalog['name']}."):
            break
        try:
            await page.wait_for_selector("a:has-text('Цены и аналоги'), a[href*='/parts/']", timeout=12000)
        except PlaywrightTimeout:
            log(f"{catalog['name']}: карточек больше нет")
            break
        try:
            cards = await page.evaluate(CARDS_JS)
        except Exception as error:
            log(f"ПРЕДУПРЕЖДЕНИЕ {catalog['name']}: не удалось прочитать список карточек ({error})")
            cards = []
        hrefs = []
        seen_hrefs = set()
        for card in cards or []:
            href = card.get("href") or ""
            if href.startswith("/"):
                href = "https://partsmanager.ru" + href
            if not href or href in seen_hrefs:
                continue
            if "/parts/" not in href and "mycatalog" in href:
                continue
            seen_hrefs.add(href)
            hrefs.append(href)
        log(f"{catalog['name']}: карточек {len(hrefs)}")
        if not hrefs:
            items = await catalog_items(page, catalog["name"])
            hrefs = [item["url"] for item in items if item.get("url")]
            log(f"{catalog['name']}: карточек по ссылкам {len(hrefs)}")
            if not hrefs:
                break
        for href in hrefs:
            if stop.is_set() or not await honor_pause(page, stop):
                save(catalog["name"], rows, seen, force=True)
                return rows
            sku = href.rstrip("/").split("/")[-1] or "card"
            if href in seen:
                continue
            log(f"Открываю карточку {sku}")
            try:
                if not await open_url(page, href, stop, f"карточка {sku}"):
                    continue
                await asyncio.sleep(random.uniform(0.8, 1.4))
                if not await guard(page, stop, f"Капча на {sku}."):
                    save(catalog["name"], rows, seen, force=True)
                    return rows
                await open_offers(page)
                offers = await offers_from_page(page, sku, href)
                if not offers:
                    offers = [{
                        "Артикул": sku, "Номер": 1, "Бренд": catalog["name"], "Код_детали": sku,
                        "Описание": "", "Наличие": "", "Цена": None, "URL": href,
                    }]
                rows.extend(offers)
                seen.add(href)
                log(f"предложений {len(offers)}")
                save(catalog["name"], rows, seen)
            except Exception as error:
                if stop.is_set() or "has been closed" in str(error):
                    save(catalog["name"], rows, seen, force=True)
                    return rows
                log(
                    f"ПРЕДУПРЕЖДЕНИЕ Карточка {sku}: не удалось разобрать предложения ({error}). "
                    "Прогресс сохранён, перехожу к следующей."
                )
                save(catalog["name"], rows, seen, force=True)
                continue
        await asyncio.sleep(random.uniform(0.4, 0.8))
    save(catalog["name"], rows, seen, force=True)
    return rows


async def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--pages", type=int, default=0)
    parser.add_argument("--out", required=True)
    parser.add_argument("--show", action="store_true")
    args = parser.parse_args()
    limit = args.pages if args.pages > 0 else None
    out = Path(args.out)
    out.parent.mkdir(parents=True, exist_ok=True)
    global LOG_FILE, CONTINUE, PAUSE
    LOG_FILE = out.with_name("partsmanager.log")
    CONTINUE = out.with_name("continue.flag")
    PAUSE = out.with_name("pause.flag")
    for flag in (CONTINUE, PAUSE):
        if flag.exists():
            flag.unlink()
    progress_path = out.with_name("progress.json")
    saved = json.loads(progress_path.read_text(encoding="utf-8")) if progress_path.is_file() else {}
    by_brand = saved.get("rows", {})
    seen = set(saved.get("seen", []))
    if seen:
        log(f"Продолжаю с сохранения: уже {sum(len(items) for items in by_brand.values())} строк")

    saved_cards = {"count": 0}

    def save(name: str, rows: list[dict], done: set[str], force: bool = False) -> None:
        by_brand[name] = rows
        from parsers._common import atomic_write_json
        atomic_write_json(progress_path, {"rows": by_brand, "seen": list(done)})
        saved_cards["count"] += 1
        if force or saved_cards["count"] % 30 == 0:
            write_xlsx(out, by_brand)
            log(f"Сохранено {sum(len(items) for items in by_brand.values())} строк")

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

    async with async_playwright() as pw:
        browser = await pw.chromium.launch(**launch)
        context, session_loaded = await open_parser_context(browser, PARSER_NAME)
        page = await context.new_page()
        await try_login(page, os.environ.get("PULT_LOGIN", "").strip(), os.environ.get("PULT_PASSWORD", ""), stop)
        if stop.is_set():
            await browser.close()
            return
        catalogs = await discover_catalogs(page)
        log("Каталоги: " + ", ".join(item["name"] for item in catalogs))
        for catalog in catalogs:
            if stop.is_set():
                break
            rows = list(by_brand.get(catalog["name"], []))
            await scrape_catalog(page, catalog, limit, seen, stop, save, rows)
            save(catalog["name"], rows, seen, force=True)
        await save_storage_state(context, PARSER_NAME)
        await browser.close()
    write_xlsx(out, by_brand)
    log(f"ROWS {sum(len(items) for items in by_brand.values())}")
    log("DONE")


if __name__ == "__main__":
    try:
        asyncio.run(main())
    except Exception as error:
        log_error(f"Парсер остановился: {error}")
        sys.exit(1)
