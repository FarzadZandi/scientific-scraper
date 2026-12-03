"""RSS/Atom feeds (Varbi university job sites, University of Copenhagen, any site with a feed),
plus a generic CSS-selector adapter for plain HTML listings."""
from __future__ import annotations

import re
from datetime import date
from urllib.parse import quote_plus, urljoin

import feedparser
from bs4 import BeautifulSoup

from ..geo import infer_country
from ..http import Blocked
from ..jsonld import html_to_text
from ..profile import parse_date
from .base import Adapter


class Rss(Adapter):
    """RSS or Atom feeds. params:
      feeds:         list of URLs, or of {url, employer, country} entries (several employers in one source)
      feed_template + subdomains: {sub: employer} (Varbi)
      employer:      fixed employer for every item (otherwise taken from the feed title)
      link_rewrite:  [regex, replacement] applied to item links (sites whose feed writes broken links)
      title_pattern: regex with named groups title, city, region, site_type, employer, to split titles such as
                     "Offre d'emploi CDD Doctorant : <title> (<city> - <region>) Ref:..." (CNRS)
      region_country: {region: country} for regions that name a country (CNRS "Etranger" = abroad)
      infer_country: true = read the country from employer, city and text (boards that cover many countries)
    Item categories become the site's own position type (used when the title names none)."""
    kind = "rss"

    def _feeds(self) -> list[tuple[str, dict]]:
        feeds = []
        for f in self.params.get("feeds", []):
            feeds.append((f, {}) if isinstance(f, str) else (f["url"], f))
        tpl = self.params.get("feed_template")
        for sub, employer in (self.params.get("subdomains") or {}).items():
            feeds.append((tpl.replace("{sub}", sub), {"employer": employer}))
        return feeds

    def fetch(self):
        out = []
        self.feed_status = {}
        rewrite = self.params.get("link_rewrite")
        title_rx = re.compile(self.params["title_pattern"], re.S) if self.params.get("title_pattern") else None
        region_country = self.params.get("region_country") or {}
        for url, extra in self._feeds():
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
            if not feed.entries and not (feed.feed or {}).get("title"):
                self.feed_status[url] = "not a feed"
                continue
            chan = (feed.feed or {}).get("title", "")
            emp = extra.get("employer") or self.params.get("employer") or re.sub(
                r"^(nya lediga jobb hos|lediga jobb (vid|hos)|vacancies at|jobs at)\s+", "", chan, flags=re.I).strip()
            country = extra.get("country") or self.source.get("country_name", "")
            self.feed_status[url] = f"ok ({len(feed.entries)} items)"
            for e in feed.entries:
                posted = None
                if getattr(e, "published_parsed", None):
                    posted = date(*e.published_parsed[:3])
                elif getattr(e, "updated_parsed", None):
                    posted = date(*e.updated_parsed[:3])
                desc = html_to_text(e.get("summary") or e.get("description") or "")
                link = (e.get("link") or "").strip()
                if rewrite and len(rewrite) == 2:
                    link = re.sub(rewrite[0], rewrite[1], link)
                tags = ", ".join(t.get("term", "") for t in (e.get("tags") or []) if t.get("term"))
                title, city, item_country, item_emp = html_to_text(e.get("title") or "", 300), "", country, emp
                m = title_rx.match(title) if title_rx else None
                if m:
                    g = {k: (v or "").strip() for k, v in m.groupdict().items()}
                    title = g.get("title") or title
                    city = g.get("city", "")
                    tags = ", ".join(x for x in (g.get("site_type", ""), tags) if x)
                    item_emp = g.get("employer") or emp
                    region = g.get("region", "")
                    if region and region in region_country:
                        item_country = region_country[region]
                if self.params.get("infer_country"):
                    item_country = infer_country(item_emp, city, title, desc[:3000]) or item_country
                out.append(self.pos(title=title, url=link, employer=item_emp, country=item_country, city=city,
                                    posted=posted, description=desc, site_type=tags[:200]))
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
