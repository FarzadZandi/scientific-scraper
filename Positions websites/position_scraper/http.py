"""Polite HTTP client for job sites: robots.txt, per-host delay, retries, small disk cache."""
from __future__ import annotations

import hashlib
import json
import os
import shutil
import time
from pathlib import Path
from urllib.parse import urlencode, urlsplit

import requests

from .robots import Robots


def resolve_cache_dir(value, base: Path, tool: str) -> tuple[Path, str]:
    """Where the cache lives. "auto" (the default) means %USERPROFILE%\\.scientific_scraper\\cache\\<tool>, outside
    OneDrive, so thousands of small cache files are not synced. A cache folder from an older version next to
    the tool is moved there once. Any other value is a folder (relative to the tool folder, or absolute)."""
    v = str(value or "auto").strip()
    if v.lower() != "auto":
        p = Path(os.path.expandvars(os.path.expanduser(v)))
        return (p if p.is_absolute() else Path(base) / p), ""
    new = Path.home() / ".scientific_scraper" / "cache" / tool
    old = Path(base) / "cache"
    note = ""
    if old.is_dir() and not new.exists():
        try:
            new.parent.mkdir(parents=True, exist_ok=True)
            shutil.move(str(old), str(new))
            note = f"Moved the cache to {new} (outside OneDrive)."
        except OSError as exc:
            return old, f"Could not move the cache ({exc.__class__.__name__}); still using {old}."
    new.mkdir(parents=True, exist_ok=True)
    return new, note


class Blocked(RuntimeError):
    """The URL is disallowed by robots.txt or the site refuses automated access."""


class Http:
    def __init__(self, cache_dir: Path, user_agent: str, default_delay: float = 2.0,
                 respect_robots: bool = True, log=print):
        self.cache_dir = Path(cache_dir)
        self.cache_dir.mkdir(parents=True, exist_ok=True)
        self.ua = user_agent
        self.default_delay = default_delay
        self.respect_robots = respect_robots
        self.log = log
        self.s = requests.Session()
        self.s.headers.update({"User-Agent": user_agent,
                               "Accept-Language": "en,de;q=0.8,*;q=0.5"})
        self._robots: dict[str, Robots | None] = {}
        self._last: dict[str, float] = {}
        self.host_delay: dict[str, float] = {}
        self.stats = {"requests": 0, "cache_hits": 0, "errors": 0, "blocked": 0}
        self.last_block = ""      # why the last request was refused (robots.txt or bot protection)

    # ---------- robots ----------
    def robots(self, base: str) -> Robots | None:
        if base in self._robots:
            return self._robots[base]
        rb = None
        try:
            r = self.s.get(base + "/robots.txt", timeout=20)
            self.stats["requests"] += 1
            if r.status_code == 200 and "text" in r.headers.get("Content-Type", "text"):
                rb = Robots(r.text)
            elif r.status_code in (401, 403):
                rb = Robots("User-agent: *\nDisallow: /")
        except requests.RequestException:
            rb = None
        self._robots[base] = rb
        return rb

    def allowed(self, url: str) -> bool:
        if not self.respect_robots:
            return True
        p = urlsplit(url)
        rb = self.robots(f"{p.scheme}://{p.netloc}")
        return True if rb is None else rb.allowed(url, self.ua)

    # ---------- cache ----------
    def _path(self, key: str) -> Path:
        h = hashlib.sha1(key.encode("utf-8")).hexdigest()
        return self.cache_dir / h[:2] / f"{h}.json"

    def _cached(self, key: str, max_age_hours: float):
        p = self._path(key)
        if max_age_hours <= 0 or not p.exists():
            return None
        try:
            rec = json.loads(p.read_text(encoding="utf-8"))
        except Exception:
            return None
        if (time.time() - rec["t"]) / 3600 <= max_age_hours:
            return rec
        return None

    def _store(self, key: str, status: int, body: str, final_url: str):
        p = self._path(key)
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(json.dumps({"t": time.time(), "status": status, "body": body, "url": final_url},
                                ensure_ascii=False), encoding="utf-8")

    # ---------- fetch ----------
    def _throttle(self, host: str):
        rb = self._robots.get(f"https://{host}") or self._robots.get(f"http://{host}")
        delay = self.host_delay.get(host) or (rb.delay(self.ua) if rb else None) or self.default_delay
        wait = delay - (time.time() - self._last.get(host, 0))
        if wait > 0:
            time.sleep(wait)
        self._last[host] = time.time()

    def get(self, url: str, params: dict | None = None, headers: dict | None = None,
            max_age_hours: float = 12, check_robots: bool = True, retries: int = 3) -> tuple[int, str, str]:
        """Return (status, text, final_url). Raises Blocked if robots.txt disallows the URL."""
        if params:
            url = url + ("&" if "?" in url else "?") + urlencode(params, doseq=True)
        key = url + ("#" + json.dumps(headers, sort_keys=True) if headers else "")
        rec = self._cached(key, max_age_hours)
        if rec:
            self.stats["cache_hits"] += 1
            return rec["status"], rec["body"], rec.get("url", url)
        if check_robots and not self.allowed(url):
            self.stats["blocked"] += 1
            self.last_block = f"robots.txt disallows {url}"
            raise Blocked(self.last_block)
        host = urlsplit(url).netloc
        backoff = 3.0
        for attempt in range(retries + 1):
            self._throttle(host)
            try:
                r = self.s.get(url, headers=headers, timeout=45)
            except requests.RequestException as exc:
                if attempt >= retries:
                    self.stats["errors"] += 1
                    raise
                time.sleep(backoff)
                backoff *= 2
                continue
            self.stats["requests"] += 1
            if r.status_code in (429, 502, 503, 504) and attempt < retries:
                ra = r.headers.get("Retry-After")
                time.sleep(float(ra) if ra and ra.isdigit() else backoff)
                backoff *= 2
                continue
            if r.status_code == 403 and ("cf-ray" in r.headers or "Just a moment" in r.text[:2000]):
                self.stats["blocked"] += 1
                self.last_block = f"{host} refuses automated access (bot protection, HTTP 403)"
                raise Blocked(self.last_block)
            text = r.text
            if r.status_code == 200:
                self._store(key, r.status_code, text, r.url)
            else:
                self.stats["errors"] += 1
            return r.status_code, text, r.url
        return 0, "", url

    def get_json(self, url: str, params: dict | None = None, headers: dict | None = None,
                 max_age_hours: float = 12, check_robots: bool = True):
        status, text, _ = self.get(url, params=params, headers=headers, max_age_hours=max_age_hours,
                                   check_robots=check_robots)
        if status != 200:
            return None
        try:
            return json.loads(text)
        except ValueError:
            return None
