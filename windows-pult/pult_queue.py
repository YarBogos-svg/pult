# -*- coding: utf-8 -*-
"""Последовательная очередь парсеров: строго один процесс за раз."""

from __future__ import annotations

from dataclasses import dataclass, field


QUEUE_ORDER = ("gng", "parts", "pm", "agri", "grenar")
RESULT_OK = "успешно"
RESULT_ERROR = "ошибка"
RESULT_SKIP = "пропущен"
RESULT_STOP = "остановлен"


@dataclass
class QueueState:
    pending: list[str] = field(default_factory=list)
    current: str | None = None
    results: dict[str, str] = field(default_factory=dict)
    cancelled: bool = False
    active: bool = False
    total: int = 0

    def start(self, jobs: list[str] | tuple[str, ...] | None = None) -> str | None:
        order = list(jobs or QUEUE_ORDER)
        self.pending = order[:]
        self.current = None
        self.results = {}
        self.cancelled = False
        self.active = True
        self.total = len(order)
        return self.next_job()

    def next_job(self) -> str | None:
        if self.cancelled or not self.active:
            self.current = None
            self.active = False
            return None
        if not self.pending:
            self.current = None
            self.active = False
            return None
        self.current = self.pending.pop(0)
        return self.current

    def skip(self, job_id: str, reason: str = RESULT_SKIP) -> str | None:
        self.results[job_id] = reason
        if self.current == job_id:
            self.current = None
        return self.next_job()

    def finish_current(self, job_id: str, code: int) -> str | None:
        if self.cancelled:
            self.results[job_id] = RESULT_STOP
            self.current = None
            self.active = False
            return None
        self.results[job_id] = RESULT_OK if code == 0 else RESULT_ERROR
        self.current = None
        return self.next_job()

    def cancel(self) -> None:
        self.cancelled = True
        if self.current:
            self.results.setdefault(self.current, RESULT_STOP)
        for job_id in self.pending:
            self.results.setdefault(job_id, RESULT_SKIP)
        self.pending = []
        self.current = None
        self.active = False

    def status_text(self, labels: dict[str, str]) -> str:
        if not self.active or not self.current:
            return ""
        index = self.total - len(self.pending)
        label = labels.get(self.current, self.current)
        return f"Очередь: {index}/{self.total} — {label}"

    def summary_lines(self, labels: dict[str, str]) -> list[str]:
        lines = ["Сводка очереди:"]
        for job_id in QUEUE_ORDER:
            if job_id not in self.results:
                continue
            lines.append(f"{labels.get(job_id, job_id)}: {self.results[job_id]}")
        return lines
