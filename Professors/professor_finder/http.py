"""Polite HTTP client: disk cache, per-host throttling, retries, OpenAlex budget tracking."""
from __future__ import annotations

import hashlib
import json
import time
from pathlib import Path
from urllib.parse import urlencode, urlsplit

import requests


class BudgetExhausted(RuntimeError):
    """Raised when the OpenAlex daily budget is used up (HTTP 429 with no budget left)."""


class Http:
    def __init__(self, cache_dir: Path, user_agent: str, cache_days: float = 30,
                 min_interval: dict | None = None, offline: bool = False, log=print):
        self.cache_dir = Path(cache_dir)
        self.cache_dir.mkdir(parents=True, exist_ok=True)
        self.cache_days = cache_days
        self.offline = offline
        self.log = log
        self.session = requests.Session()
        self.session.headers.update({"User-Agent": user_agent})
        # seconds between requests, per host suffix
        self.min_interval = {"api.openalex.org": 0.11, "pub.orcid.org": 0.2,
                             "query.wikidata.org": 1.0, "default": 0.5}
        if min_interval:
            self.min_interval.update(min_interval)
        self._last_call: dict[str, float] = {}
        self.stats = {"requests": 0, "cache_hits": 0, "errors": 0, "openalex_cost_usd": 0.0}
        self.openalex_remaining_usd: float | None = None

    # ---------- cache ----------
    @classmethod
    def _cache_key(cls, url: str) -> str:
        # api_key is stripped so keyless and keyed runs share the same cache
        return hashlib.sha1(cls._strip_key(url).encode("utf-8")).hexdigest()

    def _cache_path(self, url: str) -> Path:
        k = self._cache_key(url)
        return self.cache_dir / k[:2] / f"{k}.json"

    def _read_cache(self, url: str, max_age_days: float):
        p = self._cache_path(url)
        if not p.exists():
            return None
        try:
            rec = json.loads(p.read_text(encoding="utf-8"))
        except Exception:
            return None
        if self.offline or (time.time() - rec.get("fetched", 0)) / 86400 <= max_age_days:
            return rec
        return None

    def _write_cache(self, url: str, status: int, data):
        p = self._cache_path(url)
        p.parent.mkdir(parents=True, exist_ok=True)
        clean_url = self._strip_key(url)
        p.write_text(json.dumps({"url": clean_url, "fetched": time.time(), "status": status,
                                 "data": data}, ensure_ascii=False), encoding="utf-8")

    @staticmethod
    def _strip_key(url: str) -> str:
        if "api_key=" not in url:
            return url
        base, _, query = url.partition("?")
        q = "&".join(p for p in query.split("&") if not p.startswith("api_key="))
        return base + ("?" + q if q else "")

    def store(self, url: str, data, status: int = 200):
        """Put a response into the cache (used to import responses fetched elsewhere)."""
        self._write_cache(url, status, data)

    # ---------- throttle ----------
    def _throttle(self, host: str):
        interval = self.min_interval.get(host, self.min_interval["default"])
        last = self._last_call.get(host, 0.0)
        wait = interval - (time.time() - last)
        if wait > 0:
            time.sleep(wait)
        self._last_call[host] = time.time()

    # ---------- main ----------
    @staticmethod
    def build_url(url: str, params: dict | None = None) -> str:
        if not params:
            return url
        clean = {k: v for k, v in params.items() if v is not None and v != ""}
        return url + ("&" if "?" in url else "?") + urlencode(clean, safe=":|,*")

    def post_json(self, url: str, body: dict, headers: dict | None = None,
                  max_age_days: float | None = None):
        """POST with JSON body, cached by URL + body (used for the optional Serper search)."""
        cache_url = url + "#" + json.dumps(body, sort_keys=True)
        age = self.cache_days if max_age_days is None else max_age_days
        rec = self._read_cache(cache_url, age)
        if rec is not None:
            self.stats["cache_hits"] += 1
            return rec.get("data")
        if self.offline:
            return None
        host = urlsplit(url).netloc
        self._throttle(host)
        try:
            r = self.session.post(url, json=body, headers=headers, timeout=60)
            self.stats["requests"] += 1
            if r.status_code >= 400:
                self.stats["errors"] += 1
                self.log(f"  ! HTTP {r.status_code} from {host}")
                return None
            data = r.json()
        except (requests.RequestException, ValueError) as exc:
            self.stats["errors"] += 1
            self.log(f"  ! error from {host}: {exc}")
            return None
        self._write_cache(cache_url, 200, data)
        return data

    def get_json(self, url: str, params: dict | None = None, headers: dict | None = None,
                 max_age_days: float | None = None, retries: int = 4):
        """Return parsed JSON, or None for 404/410. Raises BudgetExhausted for OpenAlex 429."""
        full = self.build_url(url, params)
        age = self.cache_days if max_age_days is None else max_age_days
        rec = self._read_cache(full, age)
        if rec is not None:
            self.stats["cache_hits"] += 1
            return rec.get("data")
        if self.offline:
            return None
        host = urlsplit(full).netloc
        delay = 2.0
        for attempt in range(retries + 1):
            self._throttle(host)
            try:
                r = self.session.get(full, headers=headers, timeout=60)
            except requests.RequestException as exc:
                if attempt >= retries:
                    self.stats["errors"] += 1
                    self.log(f"  ! network error for {self._strip_key(full)[:120]}: {exc}")
                    return None
                time.sleep(delay)
                delay *= 2
                continue
            self.stats["requests"] += 1
            if host == "api.openalex.org":
                cost = r.headers.get("X-RateLimit-Cost-USD")
                rem = r.headers.get("X-RateLimit-Remaining-USD")
                try:
                    self.stats["openalex_cost_usd"] += float(cost or 0)
                    if rem is not None:
                        self.openalex_remaining_usd = float(rem)
                except ValueError:
                    pass
            if r.status_code in (404, 410):
                self._write_cache(full, r.status_code, None)
                return None
            if r.status_code == 429:
                if host == "api.openalex.org" and (self.openalex_remaining_usd or 0) <= 0.0001:
                    raise BudgetExhausted("OpenAlex daily budget used up")
                retry_after = r.headers.get("Retry-After")
                time.sleep(float(retry_after) if retry_after and retry_after.isdigit() else delay)
                delay *= 2
                continue
            if r.status_code >= 500:
                time.sleep(delay)
                delay *= 2
                continue
            if r.status_code >= 400:
                self.stats["errors"] += 1
                self.log(f"  ! HTTP {r.status_code} for {self._strip_key(full)[:120]}")
                return None
            try:
                data = r.json()
            except ValueError:
                self.stats["errors"] += 1
                return None
            self._write_cache(full, r.status_code, data)
            return data
        self.stats["errors"] += 1
        return None
