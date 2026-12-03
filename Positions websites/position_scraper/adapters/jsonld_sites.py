"""Generic adapters for sites that publish schema.org JobPosting data on job pages.

jsonld_listing : listing/search pages -> job links (regex) -> detail pages -> JobPosting
sitemap_jsonld : sitemap.xml -> job URLs (regex, slug pre-filter) -> detail pages -> JobPosting

Configuration lives in sources.yaml, so new sites need no code.
"""
from __future__ import annotations

import re
from urllib.parse import quote_plus, unquote, urljoin, urlsplit

from bs4 import BeautifulSoup

from ..http import Blocked
from ..jsonld import job_postings, normalize
from ..geo import infer_country, normalize_country
from ..profile import classify, find_deadline
from .base import Adapter

# jobs.ac.uk gives addressCountry "United Kingdom" for every ad and puts "Europe" in addressRegion for
# ads elsewhere in Europe; with params.infer_country the country is then read from employer and text.
UK_REGION_WORDS = ("england", "london", "wales", "scotland", "northern ireland", "channel islands",
                   "isle of man", "home counties", "midlands", "yorkshire")


class JsonLdListing(Adapter):
    """List or search pages -> job links -> job pages with JobPosting data (JSON-LD or microdata).
    params.employer is used when a job page names none."""
    kind = "jsonld_listing"

    def _listing_urls(self) -> list[tuple[str, str]]:
        urls = []
        pages = int(self.params.get("pages", 1))
        first = int(self.params.get("first_page", 1))
        queries = self.params.get("queries") or self.profile.queries
        for tpl in self.params.get("listing_urls", []):
            qs = queries if "{query}" in tpl else [None]
            for q in qs:
                key = tpl if q is None else f"{tpl}|{q}"
                for page in range(first, first + pages):
                    u = tpl.replace("{page}", str(page))
                    if q is not None:
                        u = u.replace("{query}", quote_plus(q))
                    urls.append((key if "{page}" in tpl else tpl, u))
                    if "{page}" not in tpl:
                        break
        seen, out = set(), []
        for k, u in urls:
            if u not in seen:
                seen.add(u)
                out.append((k, u))
        return out

    def fetch(self):
        link_rx = re.compile(self.params["link_regex"])
        base = self.params.get("base_url") or "{0.scheme}://{0.netloc}".format(urlsplit(self.source["url"]))
        found: dict[str, str] = {}
        dead_templates: set[str] = set()
        for tpl, u in self._listing_urls():
            if tpl in dead_templates:
                continue
            try:
                status, html, _ = self.http.get(u, max_age_hours=10)
            except Blocked as exc:
                self.log(f"  {self.sname}: {exc}")
                break
            if status != 200:
                continue
            soup = BeautifulSoup(html, "html.parser")
            new = 0
            for a in soup.find_all("a", href=True):
                href = a["href"].split("#")[0]
                if self.params.get("link_regex_on") == "url":      # sites whose job links differ only in the query
                    path = urljoin(base, href)
                else:
                    path = urlsplit(href).path if href.startswith("http") else href.split("?")[0]
                if link_rx.search(path):
                    full = urljoin(base, href)
                    text = " ".join(a.get_text(" ").split())
                    if full not in found:
                        new += 1
                    if full not in found or (text and not found[full]):
                        found[full] = text
            if new == 0 and "{page}" in tpl:
                dead_templates.add(tpl)      # paging ran past the last page
        return self._details(found)

    def _details(self, found: dict[str, str]):
        out = []
        prefilter = self.params.get("prefilter", True)
        need_type = bool(self.params.get("prefilter_needs_type", False))
        candidates = [(u, t) for u, t in found.items()
                      if not prefilter or self.looks_relevant(f"{t} {urlsplit(u).path}", need_type=need_type)]
        spare = min(int(self.params.get("generic_detail_limit", 0)), self.max_details - len(candidates))
        if prefilter and spare > 0:
            primary = {u for u, _ in candidates}
            generic_types = set(self.params.get("generic_detail_types") or ("PhD", "Predoc"))
            fallback = []
            for url, title in found.items():
                if url in primary:
                    continue
                parts = [x for x in urlsplit(url).path.split("/") if x]
                slug = unquote(max(parts, key=len) if parts else "").replace("-", " ")
                if classify(self.pos(title=title or slug, url=url)) in generic_types:
                    fallback.append((url, title))
                    if len(fallback) == spare:
                        break
            if fallback:
                self.log(f"  {self.sname}: checking {len(fallback)} more doctoral or research ads for keywords in the description")
                candidates.extend(fallback)
        if len(candidates) > self.max_details:
            self.log(f"  {self.sname}: {len(candidates)} candidate ads, reading the first {self.max_details}")
        for u, anchor in candidates[: self.max_details]:
            try:
                status, html, final = self.http.get(u, max_age_hours=24 * 14)
            except Blocked:
                continue
            if status != 200:
                continue
            jobs = job_postings(html)
            if jobs:
                j = normalize(jobs[0])
                country = j["country"]
                region = j["region"].strip()
                if self.params.get("infer_country") and normalize_country(country) in ("", "United Kingdom") and region and \
                        not any(w in region.lower() for w in UK_REGION_WORDS):
                    if "ireland" in region.lower():
                        country = "Ireland"
                    else:
                        country = infer_country(j["employer"], j["city"], j["title"], j["description"]) or \
                            f"{region} (country not stated)"
                out.append(self.pos(title=j["title"] or anchor, url=u,
                                    employer=j["employer"] or self.params.get("employer", ""),
                                    country=country, city=j["city"], posted=j["posted"],
                                    deadline=j["deadline"], description=j["description"],
                                    site_type=j["employment_type"]))
            elif anchor:
                soup = BeautifulSoup(html, "html.parser")
                main = soup.find("main") or soup.body or soup
                text = " ".join(main.get_text(" ").split())
                # detail_fields: {field: regex with one group} for job pages without JobPosting data
                found_fields = {}
                for key, rx in (self.params.get("detail_fields") or {}).items():
                    m = re.search(rx, text, re.S)
                    if m:
                        found_fields[key] = " ".join(m.group(1).split())
                out.append(self.pos(title=found_fields.get("title") or anchor, url=u, description=text[:6000],
                                    employer=found_fields.get("employer") or self.params.get("employer", ""),
                                    city=found_fields.get("city", ""), deadline=find_deadline(text),
                                    country=self.source.get("country_name", "")))
        return out


class SitemapJsonLd(JsonLdListing):
    """sitemap.xml -> job URLs -> job pages. params: sitemaps, sitemap_include, url_regex, plus the
    jsonld_listing settings. When none of the listed sitemaps answers, the sitemaps named in the site's
    robots.txt are tried once (sites move their sitemaps; jobs.ac.uk did in 2026)."""
    kind = "sitemap_jsonld"

    def fetch(self):
        url_rx = re.compile(self.params["url_regex"])
        sitemaps = list(self.params.get("sitemaps") or [self.source["url"].rstrip("/") + "/sitemap.xml"])
        found: dict[str, str] = {}
        seen_maps: set[str] = set()
        read, blocked = self._walk(sitemaps, url_rx, found, seen_maps)
        if not read and not blocked and self.params.get("robots_sitemaps", True):
            base = "{0.scheme}://{0.netloc}".format(urlsplit(self.source["url"]))
            try:
                rb = self.http.robots(base)
            except Exception:  # robots.txt not reachable: nothing more to try
                rb = None
            extra = [u for u in (rb.sitemaps if rb else []) if u not in seen_maps]
            if extra:
                self.log(f"  {self.sname}: the listed sitemap did not answer; trying the {len(extra)} sitemap(s) "
                         f"named in robots.txt")
                self._walk(extra, url_rx, found, seen_maps)
        return self._details(found)

    def _walk(self, sitemaps: list[str], url_rx, found: dict[str, str], seen_maps: set[str]) -> tuple[bool, bool]:
        """Read sitemaps (following sitemap indexes) and collect job URLs. Returns (any read, blocked)."""
        read = False
        while sitemaps and len(seen_maps) < 30:
            sm = sitemaps.pop(0)
            if sm in seen_maps:
                continue
            seen_maps.add(sm)
            try:
                status, xml, _ = self.http.get(sm, max_age_hours=10)
            except Blocked as exc:
                self.log(f"  {self.sname}: {exc}")
                return read, True
            if status != 200:
                continue
            read = True
            locs = re.findall(r"<loc>\s*([^<\s]+)\s*</loc>", xml)
            if "<sitemapindex" in xml[:500]:
                inc = self.params.get("sitemap_include")
                sitemaps.extend(l for l in locs if not inc or re.search(inc, l))
                continue
            for loc in locs:
                loc = loc.replace("&amp;", "&")
                if url_rx.search(loc):
                    # the longest path segment holds the title (jobs.ac.uk ends with it, SuccessFactors puts an id after it)
                    parts = [x for x in urlsplit(loc).path.split("/") if x]
                    slug = max(parts, key=len) if parts else ""
                    found[loc] = unquote(slug).replace("-", " ").replace("_", " ")
        return read, False
