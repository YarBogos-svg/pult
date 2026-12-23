# -*- coding: utf-8 -*-
import asyncio
import json
import shutil
import subprocess
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
APP = ROOT / "windows-pult"
if str(APP) not in sys.path:
    sys.path.insert(0, str(APP))

from parsers import partsagro, partsmanager
from parsers._common import VISIBLE_CHALLENGE_JS

NODE = shutil.which("node")
pytestmark = pytest.mark.skipif(NODE is None, reason="node is required to execute parser DOM scripts")

NULL_DOCUMENT_JS = """
global.window = global.window || { scrollTo() {}, angular: null };
global.getComputedStyle = global.getComputedStyle || (() => ({ display: "block", visibility: "visible" }));
global.document = {
  body: null,
  documentElement: null,
  querySelector() { return null; },
  querySelectorAll() { return []; },
};
"""

BODY_WITHOUT_HEADER_JS = """
global.window = global.window || { scrollTo() {}, angular: null };
global.getComputedStyle = global.getComputedStyle || (() => ({ display: "block", visibility: "visible" }));
const body = {
  innerText: "",
  textContent: "",
  querySelector() { return null; },
  querySelectorAll() { return []; },
};
global.document = {
  body,
  documentElement: body,
  querySelector() { return null; },
  querySelectorAll() { return []; },
};
"""


def run_parser_js(script: str, setup: str, arg=None):
    payload = {
        "script": script,
        "setup": setup,
        "arg": arg,
    }
    runner = r"""
const fs = require("fs");
const payload = JSON.parse(fs.readFileSync(0, "utf8"));
eval(payload.setup);
const fn = eval(payload.script);
const result = payload.arg === null ? fn() : fn(payload.arg);
process.stdout.write(JSON.stringify(result === undefined ? null : result));
"""
    completed = subprocess.run(
        [NODE, "-e", runner],
        input=json.dumps(payload),
        capture_output=True,
        text=True,
        encoding="utf-8",
        timeout=10,
    )
    if completed.returncode != 0:
        raise AssertionError(completed.stderr or completed.stdout)
    return json.loads(completed.stdout)


def test_offers_js_null_body_does_not_throw():
    result = run_parser_js(partsmanager.OFFERS_JS, NULL_DOCUMENT_JS)
    assert result == []


def test_offers_js_missing_header_does_not_throw():
    result = run_parser_js(partsmanager.OFFERS_JS, BODY_WITHOUT_HEADER_JS)
    assert result == []


def test_offers_js_reads_result_table():
    setup = """
    const brand = { innerText: "ALLBEST", textContent: "ALLBEST", querySelector() { return null; }, querySelectorAll() { return []; } };
    const code = { innerText: "AXE17227AB", textContent: "AXE17227AB", querySelector() { return null; }, querySelectorAll() { return []; } };
    const name = { innerText: "Датчик", textContent: "Датчик", querySelector() { return null; }, querySelectorAll() { return []; } };
    const stock = { innerText: "2", textContent: "2", querySelector() { return null; }, querySelectorAll() { return []; } };
    const price = { innerText: "1 250,50", textContent: "1 250,50", querySelector() { return null; }, querySelectorAll() { return []; } };
    const cells = [brand, code, name, stock, price].map((node, index) => ({
      innerText: node.innerText,
      textContent: node.textContent,
      querySelector() { return null; },
      querySelectorAll() { return []; },
    }));
    const row = {
      innerText: "",
      getAttribute(name) { return name === "data-output-price" ? "1250.50" : null; },
      querySelector(selector) {
        if (selector.includes("resultBrand")) return brand;
        if (selector.includes("resultPartCode")) return code;
        if (selector.includes("resultDescription")) return name;
        if (selector.includes("resultAvailability")) return stock;
        if (selector.includes("resultPrice")) return price;
        if (selector.includes("td")) return cells[0];
        return null;
      },
      querySelectorAll(selector) { return selector === "td" ? cells : []; },
    };
    const body = {
      innerText: "AXE17227AB",
      textContent: "AXE17227AB",
      querySelector() { return null; },
      querySelectorAll() { return []; },
    };
    global.document = {
      body,
      documentElement: body,
      querySelector(selector) {
        if (selector.includes("h1")) return { innerText: "ALLBEST AXE17227AB", textContent: "ALLBEST AXE17227AB" };
        return null;
      },
      querySelectorAll(selector) {
        if (selector.includes("tr")) return [row];
        return [];
      },
    };
    """
    result = run_parser_js(partsmanager.OFFERS_JS, setup)
    assert result[0]["brand"] == "ALLBEST"
    assert result[0]["code"] == "AXE17227AB"
    assert result[0]["price"] == "1250.50"


def test_catalog_and_card_scripts_survive_null_dom():
    assert run_parser_js(partsmanager.CATALOG_ITEMS_JS, NULL_DOCUMENT_JS) == []
    assert run_parser_js(partsmanager.CARDS_JS, NULL_DOCUMENT_JS) == []
    assert run_parser_js(partsmanager.LINKS_JS, NULL_DOCUMENT_JS) == []
    assert run_parser_js(partsmanager.PAGE_READY_JS, NULL_DOCUMENT_JS) is False


def test_other_parser_evaluate_scripts_survive_null_dom():
    agri_js = """() => {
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
    source = (APP / "parsers" / "agriparts.py").read_text(encoding="utf-8")
    assert "if (!card || typeof card.querySelector" in source
    assert run_parser_js(agri_js, NULL_DOCUMENT_JS) == []
    assert run_parser_js(partsagro.TABLE_ROWS_JS, NULL_DOCUMENT_JS) == []
    grenar_src = (APP / "parsers" / "grenar.py").read_text(encoding="utf-8")
    assert "if (!card || typeof card.querySelector" in grenar_src
    gng_src = (APP / "parsers" / "gng.py").read_text(encoding="utf-8")
    assert "typeof document.querySelectorAll" in gng_src
    assert run_parser_js(VISIBLE_CHALLENGE_JS, NULL_DOCUMENT_JS) is False
    partsagro_src = (APP / "parsers" / "partsagro.py").read_text(encoding="utf-8")
    assert "document.body.scrollHeight" not in partsagro_src
    agriparts_src = (APP / "parsers" / "agriparts.py").read_text(encoding="utf-8")
    assert "node.innerText.trim()" not in agriparts_src


class FakeLocator:
    def __init__(self, count=0, visible=False):
        self._count = count
        self._visible = visible

    @property
    def first(self):
        return self

    async def count(self):
        return self._count

    async def is_visible(self):
        return self._visible

    async def click(self):
        return None


class FakePage:
    def __init__(self, cards, offers_by_sku, fail_skus=None, ready_states=None):
        self.cards = cards
        self.offers_by_sku = offers_by_sku
        self.fail_skus = set(fail_skus or [])
        self.ready_states = list(ready_states or [])
        self.url = ""
        self.evaluate_calls = []

    async def goto(self, url, **_kwargs):
        self.url = url
        return type("Resp", (), {"status": 200})()

    async def title(self):
        return "PartsManager"

    async def inner_text(self, _selector):
        return "каталог"

    async def content(self):
        return "<html><body>каталог</body></html>"

    async def wait_for_selector(self, *_args, **_kwargs):
        return None

    async def wait_for_load_state(self, *_args, **_kwargs):
        return None

    async def wait_for_timeout(self, *_args, **_kwargs):
        return None

    def locator(self, _selector):
        return FakeLocator()

    def _sku(self):
        return self.url.rstrip("/").split("/")[-1]

    async def evaluate(self, script, *_args):
        self.evaluate_calls.append(script)
        if script == partsmanager.PAGE_READY_JS:
            if self.ready_states:
                return self.ready_states.pop(0)
            return True
        if "access restricted" in script or "captcha" in script:
            return False
        if script == partsmanager.CARDS_JS:
            return self.cards
        if script == partsmanager.CATALOG_ITEMS_JS:
            return []
        if script == partsmanager.OFFERS_JS:
            sku = self._sku()
            if sku in self.fail_skus:
                raise TypeError("Cannot read properties of null (reading 'querySelector')")
            return self.offers_by_sku.get(sku, [])
        return False


async def _no_sleep(*_args, **_kwargs):
    return None


def test_wait_for_offers_dom_retries_until_body_exists(monkeypatch):
    monkeypatch.setattr(partsmanager.asyncio, "sleep", _no_sleep)
    page = FakePage(cards=[], offers_by_sku={}, ready_states=[False, False, True])
    assert asyncio.run(partsmanager.wait_for_offers_dom(page, attempts=4, delay=0)) is True
    assert page.evaluate_calls.count(partsmanager.PAGE_READY_JS) >= 3


def test_offers_from_page_retries_transient_null_dom(monkeypatch):
    monkeypatch.setattr(partsmanager.asyncio, "sleep", _no_sleep)
    page = FakePage(
        cards=[],
        offers_by_sku={"AXE17227AB?source=mycatalog": [
            {"brand": "ALLBEST", "code": "AXE17227AB", "name": "Датчик", "stock": "1", "price": "100"}
        ]},
        fail_skus={"AXE17227AB?source=mycatalog"},
    )
    page.url = "https://partsmanager.ru/parts/AXE17227AB?source=mycatalog"

    calls = {"n": 0}
    original = page.evaluate

    async def flaky(script, *args):
        if script == partsmanager.OFFERS_JS:
            calls["n"] += 1
            if calls["n"] == 1:
                raise TypeError("Cannot read properties of null (reading 'querySelector')")
            page.fail_skus.clear()
        return await original(script, *args)

    page.evaluate = flaky
    offers = asyncio.run(
        partsmanager.offers_from_page(page, "AXE17227AB?source=mycatalog", page.url)
    )
    assert calls["n"] >= 2
    assert offers[0]["Код_детали"] == "AXE17227AB"
    assert offers[0]["Цена"] == 100.0


def test_scrape_catalog_continues_after_card_dom_crash(monkeypatch):
    monkeypatch.setattr(partsmanager.asyncio, "sleep", _no_sleep)
    monkeypatch.setattr(partsmanager.random, "uniform", lambda *_args, **_kwargs: 0)
    logs = []
    monkeypatch.setattr(partsmanager, "log", logs.append)

    bad = "https://partsmanager.ru/parts/AXE17227AB?source=mycatalog"
    good = "https://partsmanager.ru/parts/AN281598AB?source=mycatalog"
    page = FakePage(
        cards=[{"href": bad, "text": "Цены и аналоги"}, {"href": good, "text": "Цены и аналоги"}],
        offers_by_sku={
            "AN281598AB?source=mycatalog": [
                {"brand": "ALLBEST", "code": "AN281598AB", "name": "Колесо", "stock": "3", "price": "500"}
            ]
        },
        fail_skus={"AXE17227AB?source=mycatalog"},
    )
    saved = []

    def save(name, rows, seen, force=False):
        saved.append({"name": name, "rows": list(rows), "seen": set(seen), "force": force})

    stop = asyncio.Event()
    seen = set()
    rows = []
    catalog = {"name": "ALLBEST", "url": "https://partsmanager.ru/mycatalog/john-deere-allbest/john-deere-allbest?start={}"}
    result = asyncio.run(partsmanager.scrape_catalog(page, catalog, 1, seen, stop, save, rows))

    assert any(row.get("Код_детали") == "AN281598AB" for row in result)
    assert good in seen
    assert bad not in seen
    assert any(item["force"] for item in saved)
    warning = "\n".join(logs)
    assert "ПРЕДУПРЕЖДЕНИЕ" in warning
    assert "AXE17227AB?source=mycatalog" in warning
    assert "querySelector" in warning
    assert "перехожу к следующей" in warning
