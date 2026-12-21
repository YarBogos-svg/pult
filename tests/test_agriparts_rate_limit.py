# -*- coding: utf-8 -*-
import asyncio
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
APP = ROOT / "windows-pult"
if str(APP) not in sys.path:
    sys.path.insert(0, str(APP))

from parsers import agriparts
from parsers._common import RateLimitedError


RATE_LIMIT_HTML = (
    "503 Service Temporarily Unavailable\n"
    "Service Temporarily Unavailable\n"
    "You have made too many requests per second."
)


class FakeResponse:
    def __init__(self, status: int) -> None:
        self.status = status


class FakePage:
    def __init__(self, snapshots: list[dict]) -> None:
        self.snapshots = list(snapshots)
        self.current = snapshots[0]
        self.gotos: list[str] = []

    async def goto(self, url, **_kwargs):
        self.gotos.append(url)
        if not self.snapshots:
            raise AssertionError("unexpected extra navigation")
        self.current = self.snapshots.pop(0)
        return FakeResponse(int(self.current.get("status", 200)))

    async def title(self):
        return self.current.get("title", "")

    async def inner_text(self, _selector):
        return self.current.get("body", "")

    async def content(self):
        return self.current.get("body", "")

    async def evaluate(self, script):
        if "r-product-card" in script:
            return list(self.current.get("cards") or [])
        return bool(self.current.get("challenge"))


def _ok_card(article: str = "AH217634") -> dict:
    return {
        "status": 200,
        "title": "Поиск",
        "body": "Результаты поиска",
        "cards": [
            {
                "type": "оригинал",
                "brand": "JD",
                "article": article,
                "title": "Фильтр",
                "price": "100",
                "stock": "В наличии: 2",
                "sale": "",
            }
        ],
    }


def _rate_limited() -> dict:
    return {
        "status": 503,
        "title": "503 Service Temporarily Unavailable",
        "body": RATE_LIMIT_HTML,
        "cards": [],
    }


def test_agriparts_defaults_to_one_tab_and_safe_pacing():
    assert agriparts.DEFAULT_CONCURRENCY == 1
    assert agriparts.MAX_CONCURRENCY == 1
    assert agriparts.resolve_concurrency(None) == 1
    assert agriparts.resolve_concurrency(0) == 1
    assert agriparts.resolve_concurrency(1) == 1
    assert agriparts.resolve_concurrency(3) == 1
    assert agriparts.MIN_SEARCH_INTERVAL >= 2.0
    source = Path(agriparts.__file__).read_text(encoding="utf-8")
    assert 'parser.add_argument("--concurrency", type=int, default=DEFAULT_CONCURRENCY)' in source
    assert "default=3" not in source


def test_rate_limited_search_page_is_not_treated_as_missing_article():
    page = FakePage([_rate_limited()])
    page.current = page.snapshots[0]

    async def run():
        with pytest.raises(RateLimitedError):
            await agriparts.search_article(page, "AH217634")

    asyncio.run(run())
    empty = agriparts.to_row(
        {"query": "AH217634", "found": [], "analog_article": "", "original_article": "", "found_count": 0}
    )
    assert empty["Статус"] == "Не найдено"


def test_fetch_article_retries_after_503_and_recovers():
    page = FakePage([_rate_limited(), _rate_limited(), _ok_card()])
    logs: list[str] = []
    sleeps: list[float] = []

    async def fake_sleep(delay):
        sleeps.append(delay)

    parsed = asyncio.run(
        agriparts.fetch_article(
            page,
            "AH217634",
            sleep=fake_sleep,
            log_fn=logs.append,
            settle=False,
            delay_fn=lambda attempt: 4.0 * attempt,
        )
    )
    assert parsed is not None
    assert parsed["found_count"] == 1
    assert parsed["original_article"] == "AH217634"
    assert agriparts.to_row(parsed)["Статус"].startswith("В наличии")
    assert len(page.gotos) == 3
    assert sleeps == [4.0, 8.0]
    assert any("ограничил частоту запросов" in message for message in logs)
    assert any("не «не найдено»" in message for message in logs)
    assert all("Не найдено" not in message for message in logs)


def test_fetch_article_does_not_record_persistent_503_as_not_found():
    page = FakePage([_rate_limited(), _rate_limited(), _rate_limited()])
    logs: list[str] = []

    async def fake_sleep(_delay):
        return None

    parsed = asyncio.run(
        agriparts.fetch_article(
            page,
            "AH217634",
            sleep=fake_sleep,
            log_fn=logs.append,
            settle=False,
            rate_attempts=3,
            delay_fn=lambda _attempt: 0.0,
        )
    )
    assert parsed is None
    assert len(page.gotos) == 3
    assert any("Это не «не найдено»" in message for message in logs)


def test_genuine_empty_search_is_still_not_found():
    page = FakePage(
        [{"status": 200, "title": "Поиск", "body": "По вашему запросу ничего не найдено", "cards": []}]
    )
    parsed = asyncio.run(
        agriparts.fetch_article(
            page,
            "NO-SUCH-ARTICLE",
            sleep=lambda _delay: asyncio.sleep(0),
            log_fn=lambda _message: None,
            settle=False,
        )
    )
    assert parsed["found_count"] == 0
    assert agriparts.to_row(parsed)["Статус"] == "Не найдено"


def test_body_only_rate_limit_without_status_still_retries():
    limited = {
        "status": 200,
        "title": "503 Service Temporarily Unavailable",
        "body": RATE_LIMIT_HTML,
        "cards": [],
    }
    page = FakePage([limited, _ok_card("RE504836")])
    parsed = asyncio.run(
        agriparts.fetch_article(
            page,
            "RE504836",
            sleep=lambda _delay: asyncio.sleep(0),
            log_fn=lambda _message: None,
            settle=False,
            delay_fn=lambda _attempt: 0.0,
        )
    )
    assert parsed["found_count"] == 1
    assert parsed["query"] == "RE504836"
