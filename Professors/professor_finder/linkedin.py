"""LinkedIn and Google Scholar links.

LinkedIn is never fetched. Profile URLs come from (in order of trust):
  1. ORCID researcher URLs (self-declared by the researcher)
  2. Wikidata property P6634
  3. Optional web search API (Brave or Serper), name and institution checked in the result title
Otherwise the workbook gets a LinkedIn people-search link the user clicks while signed in.
"""
from __future__ import annotations

import re
import unicodedata
from urllib.parse import quote_plus

from .http import Http


def fold(s: str) -> str:
    s = unicodedata.normalize("NFKD", s or "")
    return "".join(c for c in s if not unicodedata.combining(c)).lower()


def name_tokens(name: str) -> list[str]:
    toks = re.findall(r"[a-z]+", fold(name))
    return [t for t in toks if len(t) > 1]


def short_institution(inst: str) -> str:
    """'WHU – Otto Beisheim School of Management' -> 'WHU Otto Beisheim'"""
    s = re.sub(r"[–\-,()]", " ", inst or "")
    stop = {"of", "the", "and", "for", "at", "in", "de", "der", "die", "und", "la", "le", "di", "del"}
    words = [w for w in s.split() if w.lower() not in stop]
    return " ".join(words[:3])


def linkedin_search_url(name: str, institution: str) -> str:
    q = f"{name} {short_institution(institution)}".strip()
    return "https://www.linkedin.com/search/results/people/?keywords=" + quote_plus(q)


def google_linkedin_url(name: str, institution: str) -> str:
    q = f'site:linkedin.com/in "{name}" {short_institution(institution)}'.strip()
    return "https://www.google.com/search?q=" + quote_plus(q)


def scholar_search_url(name: str, institution: str) -> str:
    q = f"{name} {short_institution(institution)}".strip()
    return "https://scholar.google.com/citations?view_op=search_authors&mauthors=" + quote_plus(q)


class LinkedInSearch:
    """Optional lookup through a web search API. provider: 'brave' or 'serper'."""

    def __init__(self, http: Http, provider: str, api_key: str, max_queries: int = 200, log=print):
        self.http = http
        self.provider = (provider or "none").lower()
        self.api_key = (api_key or "").strip()
        self.max_queries = max_queries
        self.used = 0
        self.log = log

    @property
    def enabled(self) -> bool:
        return self.provider in ("brave", "serper") and bool(self.api_key)

    def _results(self, query: str) -> list[dict]:
        if self.provider == "brave":
            data = self.http.get_json("https://api.search.brave.com/res/v1/web/search",
                                      params={"q": query, "count": 5},
                                      headers={"X-Subscription-Token": self.api_key,
                                               "Accept": "application/json"}, max_age_days=120)
            return [{"url": r.get("url", ""), "title": r.get("title", ""),
                     "snippet": r.get("description", "")}
                    for r in ((data or {}).get("web") or {}).get("results", [])]
        if self.provider == "serper":
            data = self.http.post_json("https://google.serper.dev/search", {"q": query, "num": 5},
                                       headers={"X-API-KEY": self.api_key}, max_age_days=120)
            return [{"url": r.get("link", ""), "title": r.get("title", ""),
                     "snippet": r.get("snippet", "")} for r in (data or {}).get("organic", [])]
        return []

    def find(self, name: str, institution: str) -> tuple[str, str]:
        """Return (url, confidence) or ('', '')."""
        if not self.enabled or self.used >= self.max_queries:
            return "", ""
        self.used += 1
        query = f'site:linkedin.com/in "{name}" {short_institution(institution)}'
        toks = name_tokens(name)
        if not toks:
            return "", ""
        last, first = toks[-1], toks[0]
        inst_toks = [t for t in name_tokens(short_institution(institution)) if len(t) > 3]
        for r in self._results(query):
            url = r["url"].split("?")[0]
            if "linkedin.com/in/" not in url.lower():
                continue
            title = fold(r["title"])
            text = title + " " + fold(r["snippet"])
            if last not in title:
                continue
            first_ok = first in title or (len(first) > 0 and re.search(rf"\b{first[0]}\.", title))
            inst_ok = any(t in text for t in inst_toks)
            if first_ok and inst_ok:
                return url, "high"
            if first_ok:
                return url, "medium"
        return "", ""
