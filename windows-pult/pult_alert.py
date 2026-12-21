# -*- coding: utf-8 -*-
"""Звуковой сигнал капчи и ручной паузы."""

from __future__ import annotations

import threading
import time
from typing import Callable

CAPTCHA_MARKERS = ("[КАПЧА]", "КАПЧА", "Нужно пройти капчу")
DEFAULT_COOLDOWN = 12.0


def is_captcha_line(line: str) -> bool:
    text = line or ""
    if any(marker in text for marker in CAPTCHA_MARKERS):
        return True
    low = text.lower()
    return "капч" in low or "captcha" in low


def play_alert(root=None, player: Callable[[], None] | None = None) -> None:
    def _run() -> None:
        if player is not None:
            player()
            return
        try:
            import winsound

            try:
                winsound.Beep(880, 180)
                winsound.Beep(1175, 240)
                return
            except Exception:
                winsound.MessageBeep(getattr(winsound, "MB_ICONEXCLAMATION", -1))
                return
        except Exception:
            pass
        if root is not None:
            try:
                root.bell()
            except Exception:
                pass

    threading.Thread(target=_run, daemon=True).start()


class CaptchaAlerter:
    def __init__(
        self,
        cooldown: float = DEFAULT_COOLDOWN,
        player: Callable[[], None] | None = None,
        clock: Callable[[], float] | None = None,
        root=None,
    ) -> None:
        self.cooldown = cooldown
        self.player = player
        self.clock = clock or time.monotonic
        self.root = root
        self.last_played = 0.0
        self.play_count = 0

    def notify(self, line: str) -> bool:
        if not is_captcha_line(line):
            return False
        now = self.clock()
        if self.last_played and now - self.last_played < self.cooldown:
            return False
        self.last_played = now
        self.play_count += 1
        play_alert(self.root, self.player)
        return True
