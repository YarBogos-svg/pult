# -*- coding: utf-8 -*-
import json
import os
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
APP = ROOT / "windows-pult"
if str(APP) not in sys.path:
    sys.path.insert(0, str(APP))

from parsers import _common as common


@pytest.fixture
def data_home(tmp_path, monkeypatch):
    monkeypatch.setenv("PULT_DATA_DIR", str(tmp_path / "data"))
    return tmp_path / "data"


def test_atomic_write_json_replaces_file(data_home):
    path = data_home / "progress.json"
    common.atomic_write_json(path, {"page": 1})
    common.atomic_write_json(path, {"page": 2, "done": False})
    assert json.loads(path.read_text(encoding="utf-8"))["page"] == 2
    assert not path.with_name(path.name + ".tmp").exists()


def test_storage_state_roundtrip_and_broken_json(data_home):
    path = common.session_path("gng")
    assert common.load_storage_state("gng") is None
    common.atomic_write_json(path, {"cookies": [{"name": "sid", "value": "1"}], "origins": []})
    loaded = common.load_storage_state("gng")
    assert loaded["cookies"][0]["name"] == "sid"
    path.write_text("{broken", encoding="utf-8")
    assert common.load_storage_state("gng") is None
    path.write_text(json.dumps({"foo": 1}), encoding="utf-8")
    assert common.load_storage_state("gng") is None


def test_resource_filter_blocks_heavy_and_trackers_but_not_app_assets():
    assert common.should_block_request("https://cdn.example/a.png", "image")
    assert common.should_block_request("https://cdn.example/a.woff", "font")
    assert common.should_block_request("https://cdn.example/a.mp4", "media")
    assert common.should_block_request("https://mc.yandex.ru/watch/1", "script")
    assert common.should_block_request("https://www.google-analytics.com/g/collect", "xhr")
    assert not common.should_block_request("https://shop.example/app.js", "script")
    assert not common.should_block_request("https://shop.example/app.css", "stylesheet")
    assert not common.should_block_request("https://shop.example/api", "xhr")
    assert not common.should_block_request("https://shop.example/api", "fetch")
    assert not common.should_block_request("https://shop.example/", "document")


@pytest.mark.parametrize(
    "url,kind",
    [
        ("https://www.google.com/recaptcha/api2/anchor", "document"),
        ("https://www.gstatic.com/recaptcha/releases/x/recaptcha.js", "script"),
        ("https://www.gstatic.com/recaptcha/api2/logo.png", "image"),
        ("https://challenges.cloudflare.com/turnstile/v0/api.js", "script"),
        ("https://challenges.cloudflare.com/cdn-cgi/challenge-platform/h/b/orchestrate/chl_page/v1", "script"),
        ("https://smartcaptcha.yandexcloud.net/captcha.js", "script"),
        ("https://newassets.hcaptcha.com/captcha/v1/checkbox", "image"),
        ("https://site.example/captcha/image.png", "image"),
        ("https://site.example/static/captcha.css", "stylesheet"),
    ],
)
def test_captcha_urls_are_never_blocked(url, kind):
    assert common.is_captcha_url(url)
    assert not common.should_block_request(url, kind)
    guard = common.ResourceGuard()
    assert not guard.should_block(url, kind)
    guard.allow_images()
    assert not guard.should_block(url, kind)


def test_resource_guard_temporarily_allows_images():
    guard = common.ResourceGuard()
    image = "https://cdn.example/product.jpg"
    assert guard.should_block(image, "image")
    guard.allow_images()
    assert guard.block_heavy is False
    assert not guard.should_block(image, "image")
    assert guard.should_block("https://cdn.example/font.woff", "font")
    guard.restore()
    assert guard.block_heavy is True
    assert guard.should_block(image, "image")


def test_challenge_text_ignores_captcha_word_inside_scripts():
    html = """
    <html><head><script>window.captchaEnabled = true; var recaptcha = 1;</script></head>
    <body><table id="table"><tr><td>Фильтр</td></tr></table></body></html>
    """
    assert not common.html_has_challenge_text(html)
    challenged = "<html><body>Подтвердите, что вы не робот</body></html>"
    assert common.html_has_challenge_text(challenged)


def test_retry_async_retries_transient_errors():
    calls = {"n": 0}

    async def flaky():
        calls["n"] += 1
        if calls["n"] < 3:
            raise TimeoutError("timed out")
        return "ok"

    import asyncio

    assert asyncio.run(common.retry_async(flaky, attempts=3, base_delay=0.01)) == "ok"
    assert calls["n"] == 3


def test_retry_sync_stops_on_permanent_error():
    def boom():
        raise ValueError("bad data")

    with pytest.raises(ValueError):
        common.retry_sync(boom, attempts=3, base_delay=0.01)


def test_rate_limit_detects_http_status_and_agriparts_body():
    assert common.is_rate_limited_status(503)
    assert common.is_rate_limited_status(429)
    assert not common.is_rate_limited_status(200)
    assert not common.is_rate_limited_status(None)
    body = "Service Temporarily Unavailable\nYou have made too many requests per second."
    assert common.is_rate_limited_text(body)
    assert common.is_rate_limited(503, "")
    assert common.is_rate_limited(200, body)
    assert not common.is_rate_limited(200, "Найден фильтр AH217634")
    assert common.is_transient_error(common.RateLimitedError("503 too many requests"))
    assert common.is_transient_error("HTTP Error 429: Too Many Requests")


def test_rate_limit_delay_grows_and_caps():
    assert common.rate_limit_delay(1, jitter=0) == 5.0
    assert common.rate_limit_delay(2, jitter=0) == 10.0
    assert common.rate_limit_delay(3, jitter=0) == 20.0
    assert common.rate_limit_delay(5, jitter=0) == 60.0
    delayed = common.rate_limit_delay(1, jitter=0.8)
    assert 5.1 <= delayed <= 5.8


def test_request_pacer_enforces_minimum_interval():
    import asyncio
    import time

    pacer = common.RequestPacer(0.05)

    async def run():
        started = time.monotonic()
        await pacer.wait()
        await pacer.wait()
        return time.monotonic() - started

    elapsed = asyncio.run(run())
    assert elapsed >= 0.05
