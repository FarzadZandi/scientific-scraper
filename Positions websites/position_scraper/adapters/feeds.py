"""RSS/Atom feeds (Varbi university job sites, University of Copenhagen, any site with a feed),
plus a generic CSS-selector adapter for plain HTML listings."""
from __future__ import annotations

import re
from datetime import date
from urllib.parse import quote_plus, urljoin

import feedparser
from bs4 import BeautifulSoup

from ..http import Blocked
from ..jsonld import html_to_text
from ..profile import parse_date
from .base import Adapter


class Rss(Adapter):
    kind = "rss"

    def _feeds(self) -> list[tuple[str, str]]:
        feeds = [(u, "") for u in self.params.get("feeds", [])]
        tpl = self.params.get("feed_template")
        for sub, employer in (self.params.get("subdomains") or {}).items():
            feeds.append((tpl.replace("{sub}", sub), employer))
        return feeds

    def fetch(self):
        out = []
        self.feed_status = {}
        for url, employer in self._feeds():
            try:
                status, text, _ = self.http.get(url, max_age_hours=8)
            except Blocked as exc:
                self.feed_status[url] = "blocked"
                self.log(f"  {self.sname}: {exc}")
                continue
            except Exception as exc:  # network error on one feed must not stop the others
                self.feed_status[url] = f"error: {exc.__class__.__name__}"
                continue
            if status != 200:
                self.feed_status[url] = f"HTTP {status}"
                continue
            feed = feedparser.parse(text)
            chan = (feed.feed or {}).get("title", "")
            emp = employer or re.sub(r"^(nya lediga jobb hos|lediga jobb (vid|hos)|vacancies at|jobs at)\s+", "",
                                     chan, flags=re.I).strip()
            self.feed_status[url] = f"ok ({len(feed.entries)} items)"
            for e in feed.entries:
                posted = None
                if getattr(e, "published_parsed", None):
                    posted = date(*e.published_parsed[:3])
                desc = html_to_text(e.get("summary") or e.get("description") or "")
                out.append(self.pos(title=(e.get("title") or "").strip(), url=e.get("link") or "",
                                    employer=emp, country=self.source.get("country_name", ""),
                                    posted=posted, description=desc))
        return out


class HtmlCss(Adapter):
    """Listing pages parsed with CSS selectors given in sources.yaml (no code needed per site).

    params: listing_urls (with optional {page}/{query}), pages, item, title, link, employer,
            location, date, deadline (CSS selectors, relative to item)."""
    kind = "html_css"

    def fetch(self):
        p = self.params
        out = []
        queries = p.get("queries") or self.profile.queries
        for tpl in p.get("listing_urls", []):
            for q in (queries if "{query}" in tpl else [None]):
                for page in range(int(p.get("first_page", 1)), int(p.get("first_page", 1)) + int(p.get("pages", 1))):
                    u = tpl.replace("{page}", str(page))
                    if q:
                        u = u.replace("{query}", quote_plus(q))
                    try:
                        status, html, final = self.http.get(u, max_age_hours=10)
                    except Blocked as exc:
                        self.log(f"  {self.sname}: {exc}")
                        return out
                    if status != 200:
                        break
                    soup = BeautifulSoup(html, "html.parser")
                    items = soup.select(p["item"])
                    if not items:
                        break
                    for it in items:
                        t = it.select_one(p.get("title", "a"))
                        a = it.select_one(p.get("link", "a[href]"))
                        if not t or not a:
                            continue

                        def sel(key):
                            el = it.select_one(p[key]) if p.get(key) else None
                            return " ".join(el.get_text(" ").split()) if el else ""
                        out.append(self.pos(title=" ".join(t.get_text(" ").split()),
                                            url=urljoin(final, a.get("href")), employer=sel("employer"),
                                            city=sel("location"), country=self.source.get("country_name", ""),
                                            posted=parse_date(sel("date")), deadline=parse_date(sel("deadline")),
                                            description=" ".join(it.get_text(" ").split())[:1500]))
                    if "{page}" not in tpl:
                        break
        return out


class LinkOnly(Adapter):
    """Sites whose terms forbid automated access or that block bots: no fetching.
    The workbook gets ready-made search links for them instead."""
    kind = "link_only"

    def fetch(self):
        return []
