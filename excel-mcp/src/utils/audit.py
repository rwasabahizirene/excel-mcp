from __future__ import annotations

import json
import os
import time
from collections import deque
from pathlib import Path
from typing import Deque, Optional

try:
    from rich.console import Console
    from rich.table import Table
except Exception:  # pragma: no cover
    Console = None  # type: ignore
    Table = None  # type: ignore

from models.common import AuditEvent

console = Console() if Console else None

_audit_singleton: AuditLog | None = None


class AuditLog:
    def __init__(self, path: str | os.PathLike, capacity: int = 500):
        self.path = Path(path)
        self.capacity = capacity
        self._events: Deque[AuditEvent] = deque(maxlen=capacity)
        self._load()

    def _load(self) -> None:
        if not self.path.exists():
            return
        try:
            with self.path.open("r", encoding="utf-8") as f:
                for line in f:
                    obj = json.loads(line)
                    self._events.append(AuditEvent(**obj))
        except Exception:
            # best effort; start fresh if corrupt
            self._events.clear()

    def _persist(self, ev: AuditEvent) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        with self.path.open("a", encoding="utf-8") as f:
            f.write(ev.model_dump_json() + "\n")

    def add(self, action: str, *, file: Optional[str] = None, sheet: Optional[str] = None,
            row_count: Optional[int] = None, user: Optional[str] = None,
            correlation_id: Optional[str] = None, meta: Optional[dict] = None) -> AuditEvent:
        ev = AuditEvent(
            ts=time.time(), action=action, file=file, sheet=sheet,
            row_count=row_count, user=user, correlation_id=correlation_id,
            meta=meta or {},
        )
        self._events.append(ev)
        self._persist(ev)
        return ev

    def recent(self, n: int = 100):
        return list(self._events)[-n:]

    def show(self, n: int = 20) -> None:  # pragma: no cover
        if not console:
            print("Audit console unavailable")
            return
        table = Table(title="Recent Audit Events")
        table.add_column("ts")
        table.add_column("action")
        table.add_column("file")
        table.add_column("sheet")
        table.add_column("rows")
        for ev in self.recent(n):
            table.add_row(
                time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(ev.ts)),
                ev.action,
                ev.file or "",
                ev.sheet or "",
                str(ev.row_count or 0),
            )
        console.print(table)


def get_audit_log() -> AuditLog:
    global _audit_singleton
    if _audit_singleton is None:
        base = Path('.mcp')
        base.mkdir(parents=True, exist_ok=True)
        _audit_singleton = AuditLog(base / 'audit.log')
    return _audit_singleton
