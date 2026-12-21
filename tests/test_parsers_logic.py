# -*- coding: utf-8 -*-
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
APP = ROOT / "windows-pult"
if str(APP) not in sys.path:
    sys.path.insert(0, str(APP))

from parsers import agriparts, gng, grenar, partsagro, partsmanager
from parsers._common import atomic_write_json, load_json


def test_partsmanager_known_urls_are_unique():
    urls = [item["url"] for item in partsmanager.KNOWN]
    assert len(urls) == len(set(urls))
    assert any(item["name"] == "ALLBEST" for item in partsmanager.KNOWN)
    assert any(item["name"] == "PMPRO" for item in partsmanager.KNOWN)


def test_partsagro_row_normalization_keeps_excel_fields():
    item = partsagro.normalize_row(
        {"name": " Фильтр ", "article": "RE123 BrandX", "price": "1 200 ₽", "availability": "2 / 5"},
        "BrandX",
    )
    assert item == {"Название": "Фильтр", "Артикул": "RE123", "Цена": "1 200 ₽", "Наличие": "2 / 5"}
    assert partsagro.COLUMNS == ["Название", "Артикул", "Бренд", "Цена", "Наличие", "OEM-номер", "Бренд OEM"]


def test_excel_headers_are_unchanged():
    assert gng.HEADERS == ["Название", "Артикул", "Бренд", "Тип", "№ предложения", "Цена", "Наличие", "Срок"]
    assert partsmanager.COLUMNS == ["Артикул", "Номер", "Бренд", "Код_детали", "Описание", "Наличие", "Цена", "URL"]
    assert agriparts.COLUMNS[0] == "Артикул_запроса"
    assert grenar.HEADERS == ["Артикул", "Название", "Бренд", "Цена", "Цена_старая", "Скидка", "Количество", "Отгрузка"]


def test_agriparts_failed_articles_are_not_treated_as_done(tmp_path):
    progress = tmp_path / "progress.json"
    atomic_write_json(
        progress,
        {
            "results": [{"query": "AAA", "found": [], "analog_article": "", "original_article": "", "found_count": 0}],
            "failed": ["BBB"],
        },
    )
    saved = load_json(progress, {})
    done = {item["query"] for item in saved.get("results", [])}
    failed = set(saved.get("failed", []))
    assert "AAA" in done
    assert "BBB" not in done
    assert "BBB" in failed


def test_agriparts_price_becomes_number_when_possible():
    row = agriparts.to_row(
        {
            "query": "X",
            "found": [
                {
                    "Тип": "аналог",
                    "Бренд": "A",
                    "Артикул": "X1",
                    "Название": "n",
                    "Цена": "1 250,50",
                    "Наличие": "В наличии: 2",
                    "Акция": "",
                }
            ],
            "analog_article": "X1",
            "original_article": "",
            "found_count": 1,
        }
    )
    assert row["Цена"] == 1250.50
    assert row["Статус"].startswith("В наличии")


def test_gng_progress_resume_payload(tmp_path):
    path = tmp_path / "progress.json"
    atomic_write_json(path, {"page": 4, "rows": [{"Артикул": "A"}], "seen": ["A"], "known": 10, "done": False})
    saved = load_json(path, {})
    assert saved["done"] is False
    assert saved["page"] == 4
    atomic_write_json(path, {"page": 1, "rows": [], "seen": [], "known": None, "done": True})
    finished = load_json(path, {})
    assert finished["done"] is True


def test_grenar_progress_keeps_internal_code_until_finish(tmp_path):
    path = tmp_path / "progress.json"
    rows = [{"Артикул": "A", "_code": "123"}]
    atomic_write_json(path, {"page": 2, "rows": rows, "seen": ["A"], "done": False})
    saved = load_json(path, {})
    assert saved["rows"][0]["_code"] == "123"
