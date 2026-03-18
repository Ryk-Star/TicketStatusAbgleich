# scheduler.py
from __future__ import annotations
import threading
import time
from typing import Callable, Optional


class RepeatingJob:
    """Startet eine Funktion periodisch in einem Hintergrund-Thread, ohne Laufzeit-Überlappung."""
    def __init__(self, fn: Callable[[], None], interval_seconds: int, name: str = "job", log: Callable[[str], None] = print):
        self.fn = fn
        self.interval = max(1, int(interval_seconds))
        self.name = name
        self.log = log
        self._stop_event = threading.Event()
        self._running_lock = threading.Lock()
        self._thread: Optional[threading.Thread] = None

    def _runloop(self):
        # initialer sofort-Lauf
        self._safe_run()
        # danach periodisch
        while not self._stop_event.wait(self.interval):
            self._safe_run()

    def _safe_run(self):
        if not self._running_lock.acquire(blocking=False):
            self.log(f"[Info] {self.name}: voriger Lauf noch aktiv → übersprungen")
            return
        try:
            self.log(f"[Info] {self.name}: starte")
            self.fn()
            self.log(f"[OK]   {self.name}: fertig")
        except Exception as e:
            self.log(f"[Fehler] {self.name}: {e}")
        finally:
            self._running_lock.release()

    def start(self):
        if self._thread and self._thread.is_alive():
            return
        self._stop_event.clear()
        self._thread = threading.Thread(target=self._runloop, name=f"{self.name}-thread", daemon=True)
        self._thread.start()

    def stop(self, timeout: Optional[float] = 5.0):
        self._stop_event.set()
        if self._thread:
            self._thread.join(timeout=timeout)


class Scheduler:
    """Verwaltet mehrere RepeatingJobs und stoppt sie gesammelt."""
    def __init__(self, log: Callable[[str], None] = print):
        self.jobs: list[RepeatingJob] = []
        self.log = log

    def add_job(self, fn: Callable[[], None], every_seconds: int, name: str):
        job = RepeatingJob(fn, every_seconds, name=name, log=self.log)
        self.jobs.append(job)
        return job

    def start_all(self):
        for j in self.jobs:
            j.start()

    def stop_all(self):
        for j in self.jobs:
            j.stop()
