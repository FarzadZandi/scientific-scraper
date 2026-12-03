"""Run every enabled source, score the ads, merge duplicates, remember what is new."""
from __future__ import annotations

import time
from pathlib import Path

from .adapters import ADAPTERS
from .dedup import dedupe
from .geo import EUROPEAN_COUNTRIES
from .http import Blocked, Http
from .profile import Profile
from .registry import normalize_country
from .store import Store


def run(sources: list[dict], profile: Profile, settings: dict, base: Path, only: list[str] | None = None,
        log=print):
    scope = settings.get("country_scope", "all")
    if scope not in ("europe", "all"):
        raise ValueError("Set country_scope to europe or all in settings.yaml.")
    email = (settings.get("contact_email") or "").strip()
    ua = "PhDPositionScraper/1.0 (personal academic job search" + (f"; {email}" if email else "") + ")"
    http = Http(base / settings.get("cache_dir", "cache") / "http", ua,
                default_delay=float(settings.get("request_delay_seconds", 2.0)),
                respect_robots=bool(settings.get("respect_robots_txt", True)), log=log)
    kept_all, status = [], []
    # boards that repost other sites' ads (aggregator: true) rank last when the same ad is found twice
    kinds = {s["id"]: ("aggregator" if s.get("aggregator") else s.get("adapter", "")) for s in sources}
    for s in sources:
        if only and s["id"] not in only:
            continue
        a = s.get("adapter", "link_only")
        if not s.get("enabled", True) or a == "link_only":
            continue
        cls = ADAPTERS.get(a)
        if not cls:
            status.append({"source": s["name"], "country": s.get("country", ""), "adapter": a,
                           "status": "unknown adapter", "read": 0, "kept": 0, "seconds": 0, "note": ""})
            continue
        t0 = time.time()
        log(f"Reading {s['name']} ...")
        note = ""
        blocked_before = http.stats["blocked"]
        try:
            adapter = cls(s, http, profile, settings, log=log)
            items = adapter.fetch()
            st = "ok"
            fs = getattr(adapter, "feed_status", None)
            if fs:
                bad = [(u, v) for u, v in fs.items() if not v.startswith("ok")]
                note = f"{len(fs) - len(bad)}/{len(fs)} feeds ok"
                if bad:
                    note += "; failing: " + ", ".join(f"{u} ({v})" for u, v in bad[:12])
                    if len(bad) == len(fs):
                        st = "error"
            if http.stats["blocked"] > blocked_before:
                st = "partly blocked" if items else "blocked"
                note = (note + "; " if note else "") + http.last_block
        except Blocked as exc:
            items, st, note = [], "blocked", str(exc)
        except Exception as exc:  # one broken site must not stop the run
            items, st, note = [], "error", f"{exc.__class__.__name__}: {exc}"[:300]
        kept = []
        for p in items:
            if not p.country:
                p.country = s.get("country_name", "")
            p.country = normalize_country(p.country)
            if scope == "europe" and p.country not in EUROPEAN_COUNTRIES | {"Europe (country not stated)", "Europe"}:
                continue
            profile.evaluate(p)
            if profile.keep(p):
                kept.append(p)
        kept_all.extend(kept)
        secs = round(time.time() - t0, 1)
        status.append({"source": s["name"], "country": s.get("country", ""), "adapter": a, "status": st,
                       "read": len(items), "kept": len(kept), "seconds": secs, "note": note})
        log(f"  {st}: {len(items)} ads read, {len(kept)} relevant ({secs}s){' | ' + note if note else ''}")
    problems = [x for x in status if x["status"] != "ok"]
    if problems:
        log("Sources that need a look: " + "; ".join(f"{x['source']} ({x['status']})" for x in problems))
    merged = dedupe(sorted(kept_all, key=lambda p: -p.score), kinds)
    store = Store(base / settings.get("cache_dir", "cache") / "seen_positions.sqlite")
    try:
        store.mark(merged)
    finally:
        store.close()
    return merged, status, http.stats
