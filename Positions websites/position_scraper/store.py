"""Remember ads across runs (SQLite) so the workbook can mark what is new."""
from __future__ import annotations

import hashlib
import sqlite3
from datetime import date
from pathlib import Path

from .models import Position


def url_key(url: str) -> str:
    u = (url or "").strip().lower().split("#")[0].rstrip("/")
    for prefix in ("https://", "http://", "www."):
        if u.startswith(prefix):
            u = u[len(prefix):]
    return hashlib.sha1(u.encode("utf-8")).hexdigest()


class Store:
    def __init__(self, path: Path):
        path = Path(path)
        path.parent.mkdir(parents=True, exist_ok=True)
        self.db = sqlite3.connect(str(path))
        self.db.execute("CREATE TABLE IF NOT EXISTS seen (key TEXT PRIMARY KEY, first_seen TEXT, "
                        "last_seen TEXT, title TEXT, source TEXT, url TEXT)")
        self.db.execute("CREATE TABLE IF NOT EXISTS runs (day TEXT, positions INTEGER)")
        self.db.commit()

    def previous_runs(self) -> int:
        return self.db.execute("SELECT COUNT(*) FROM runs").fetchone()[0]

    def mark(self, positions: list[Position]):
        today = date.today().isoformat()
        had_runs = self.previous_runs() > 0
        for p in positions:
            k = url_key(p.url)
            row = self.db.execute("SELECT first_seen FROM seen WHERE key=?", (k,)).fetchone()
            if row:
                p.first_seen = row[0]
                p.is_new = had_runs and row[0] == today
                self.db.execute("UPDATE seen SET last_seen=? WHERE key=?", (today, k))
            else:
                p.first_seen = today
                p.is_new = had_runs
                self.db.execute("INSERT INTO seen VALUES (?,?,?,?,?,?)",
                                (k, today, today, p.title[:300], p.source_id, p.url))
        self.db.execute("INSERT INTO runs VALUES (?,?)", (today, len(positions)))
        self.db.commit()

    def close(self):
        self.db.close()
