# -*- coding: utf-8 -*-
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
APP = ROOT / "windows-pult"
if str(APP) not in sys.path:
    sys.path.insert(0, str(APP))

import pult_alert
import pult_queue


def test_queue_runs_strictly_one_job_at_a_time():
    state = pult_queue.QueueState()
    first = state.start()
    assert first == "gng"
    assert state.current == "gng"
    assert state.pending == ["parts", "pm", "agri", "grenar"]
    nxt = state.finish_current("gng", 0)
    assert nxt == "parts"
    assert state.current == "parts"
    assert state.results["gng"] == pult_queue.RESULT_OK


def test_queue_error_does_not_break_remaining_jobs():
    state = pult_queue.QueueState()
    state.start(["gng", "parts", "pm"])
    nxt = state.finish_current("gng", 1)
    assert nxt == "parts"
    assert state.results["gng"] == pult_queue.RESULT_ERROR
    nxt = state.skip("parts", pult_queue.RESULT_SKIP)
    assert nxt == "pm"
    assert state.results["parts"] == pult_queue.RESULT_SKIP
    assert state.finish_current("pm", 0) is None
    assert state.active is False
    assert state.results["pm"] == pult_queue.RESULT_OK


def test_queue_stop_cancels_remaining_jobs():
    state = pult_queue.QueueState()
    state.start()
    state.cancel()
    assert state.active is False
    assert state.current is None
    assert state.pending == []
    assert state.results["gng"] == pult_queue.RESULT_STOP
    assert state.results["grenar"] == pult_queue.RESULT_SKIP
    assert state.next_job() is None


def test_queue_status_and_summary():
    labels = {"gng": "G&G", "parts": "PartsAgro", "pm": "PartsManager", "agri": "AgriParts", "grenar": "Grenar"}
    state = pult_queue.QueueState()
    state.start()
    assert state.status_text(labels) == "Очередь: 1/5 — G&G"
    state.finish_current("gng", 0)
    assert state.status_text(labels) == "Очередь: 2/5 — PartsAgro"
    lines = state.summary_lines(labels)
    assert lines[0] == "Сводка очереди:"
    assert "G&G: успешно" in lines


def test_captcha_marker_detection():
    assert pult_alert.is_captcha_line("[КАПЧА] КАПЧА Нужно пройти капчу.")
    assert pult_alert.is_captcha_line("ПАУЗА Капча на странице 2.")
    assert not pult_alert.is_captcha_line("Страница 2: карточек 40")
    assert not pult_alert.is_captcha_line("ROWS 12")


def test_captcha_alerter_plays_once_and_respects_cooldown():
    played = []
    clock = {"now": 100.0}
    alerter = pult_alert.CaptchaAlerter(
        cooldown=12,
        player=lambda: played.append("beep"),
        clock=lambda: clock["now"],
    )
    assert alerter.notify("обычная строка") is False
    assert alerter.notify("[КАПЧА] КАПЧА Нужно пройти капчу.") is True
    time.sleep(0.05)
    assert played == ["beep"]
    assert alerter.notify("[КАПЧА] ещё раз") is False
    clock["now"] = 113.0
    assert alerter.notify("КАПЧА снова") is True
    time.sleep(0.05)
    assert played == ["beep", "beep"]
    assert alerter.play_count == 2


def test_play_alert_uses_injected_player():
    played = []
    pult_alert.play_alert(player=lambda: played.append(1))
    time.sleep(0.05)
    assert played == [1]
