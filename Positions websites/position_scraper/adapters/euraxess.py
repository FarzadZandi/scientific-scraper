"""EURAXESS (European Commission) job search: HTML list pages, newest first, plus detail pages
for relevant offers (structured languages, full description). Covers every EURAXESS country."""
from __future__ import annotations

import re
from urllib.parse import quote, urljoin

from bs4 import BeautifulSoup

from ..http import Blocked
from ..profile import parse_date
from .base import Adapter

BASE = "https://euraxess.ec.europa.eu"
# job_country facet ids (read from the EURAXESS search form, Nov 2026)
COUNTRY_IDS = {
    "Austria": 791, "Belgium": 792, "Bosnia and Herzegovina": 775, "Bulgaria": 746, "Croatia": 776,
    "Cyprus": 777, "Czech Republic": 747, "Czechia": 747, "Denmark": 757, "Estonia": 758, "Finland": 760,
    "France": 793, "Georgia": 728, "Germany": 794, "Greece": 779, "Hungary": 748, "Iceland": 762,
    "Ireland": 763, "Israel": 730, "Italy": 781, "Latvia": 766, "Lithuania": 767, "Luxembourg": 796,
    "Malta": 782, "Netherlands": 798, "Norway": 768, "Poland": 749, "Portugal": 784, "Romania": 751,
    "Slovakia": 753, "Slovenia": 787, "Spain": 788, "Sweden": 770, "Switzerland": 799, "Turkiye": 739,
    "Türkiye": 739, "United Kingdom": 771,
}


def _facets(params: dict) -> list[str]:
    f = [f"positions:{params.get('positions', 'php_positions')}"]
    for c in params.get("countries") or []:
        if c in COUNTRY_IDS:
            f.append(f"job_country:{COUNTRY_IDS[c]}")
    for fid in params.get("research_field_ids") or []:
        f.append(f"job_research_field:{fid}")
    return f


def list_url(params: dict, page: int) -> str:
    if params.get("plain_pages"):
        # since Dec 2026 robots.txt allows /jobs/search?page=N (no other query) and the job pages under /jobs
        return f"{BASE}/jobs/search" + (f"?page={page}" if page else "")
    q = "&".join(f"f%5B{i}%5D={quote(v, safe='')}" for i, v in enumerate(_facets(params)))
    q += "&sort%5Bname%5D=created&sort%5Bdirection%5D=DESC"
    if page:
        q += f"&page={page}"
    return f"{BASE}/jobs/search?{q}"


def _meta(art, cls: str) -> str:
    el = art.select_one(f".{cls}")
    if not el:
        return ""
    txt = " ".join(el.get_text(" ").split())
    return txt.split(":", 1)[1].strip() if ":" in txt else txt


def parse_list(html: str) -> list[dict]:
    soup = BeautifulSoup(html, "html.parser")
    out = []
    for art in soup.select("article.ecl-content-item"):
        a = art.select_one("h3 a[href*='/jobs/']")
        if not a:
            continue
        prim = [" ".join(li.get_text(" ").split()) for li in art.select(".ecl-content-block__primary-meta-item")]
        posted = ""
        org = ""
        for t in prim:
            if t.lower().startswith("posted on"):
                posted = t.split(":", 1)[1].strip()
            elif not org:
                org = t
        loc = _meta(art, "id-Work-Locations")
        m = re.match(r"Number of offers:\s*\d+,\s*([^,]+),?\s*(.*)", loc)
        country = m.group(1).strip() if m else ""
        rest = [x.strip() for x in (m.group(2) if m else loc).split(",") if x.strip()]
        city = ""
        for i, tok in enumerate(rest):
            if i > 0 and re.fullmatch(r"[A-Z]{0,3}[- ]?\d[\d\s-]{2,8}", tok):
                city = rest[i - 1]
                break
        if not city and len(rest) >= 2 and not re.search(r"\d", rest[-1]):
            city = rest[-1]
        dl = _meta(art, "id-Application-Deadline")
        desc = art.select_one(".ecl-content-block__description")
        out.append({
            "title": " ".join(a.get_text(" ").split()),
            "url": urljoin(BASE, a.get("href")),
            "employer": re.sub(r"\s+via\s+\w+$", "", org),
            "posted": parse_date(posted),
            "deadline": parse_date(dl.split(" - ")[0]) if dl else None,
            "country": country, "city": city,
            "fields": _meta(art, "id-Research-Field"),
            "profile": _meta(art, "id-Researcher-Profile"),
            "description": " ".join(desc.get_text(" ").split()) if desc else "",
        })
    return out


def parse_detail(html: str) -> dict:
    soup = BeautifulSoup(html, "html.parser")
    langs, website = [], ""
    dts = soup.find_all("dt")
    for i, dt in enumerate(dts):
        label = " ".join(dt.get_text(" ").split())
        dd = dt.find_next_sibling("dd")
        val = " ".join(dd.get_text(" ").split()) if dd else ""
        if label == "Languages" and val:
            level = ""
            if i + 1 < len(dts) and " ".join(dts[i + 1].get_text().split()) == "Level":
                nd = dts[i + 1].find_next_sibling("dd")
                level = " ".join(nd.get_text().split()) if nd else ""
            langs.append(f"{val.title()}: {level}" if level else val.title())
        elif label.startswith("Website for additional job details") and not website:
            a = dd.find("a") if dd else None
            website = a.get("href") if a else val
    main = soup.find("main") or soup
    text = " ".join(main.get_text(" ").split())
    i = text.find("Offer Description")
    body = text[i:i + 6000] if i >= 0 else text[:6000]
    return {"languages": "; ".join(dict.fromkeys(langs)), "website": website, "description": body}


class Euraxess(Adapter):
    kind = "euraxess"

    def fetch(self):
        max_pages = int(self.params.get("max_pages", 110))
        items = []
        for page in range(max_pages):
            try:
                status, html, _ = self.http.get(list_url(self.params, page), max_age_hours=10)
            except Blocked as exc:
                self.log(f"  {self.sname}: {exc}")
                break
            if status != 200:
                break
            rows = parse_list(html)
            if not rows:
                break
            items.extend(rows)
        positions = []
        for r in items:
            p = self.pos(title=r["title"], url=r["url"], employer=r["employer"], country=r["country"],
                         city=r["city"], posted=r["posted"], deadline=r["deadline"],
                         description=r["description"],
                         site_type=r["profile"] if self.params.get("plain_pages") else r["profile"] + " PhD Positions",
                         site_fields=r["fields"])
            positions.append(p)
        # detail pages for the promising ones
        details = 0
        for p in sorted(positions, key=lambda x: -self.profile.evaluate(x).score):
            if details >= self.max_details or p.score < self.profile.min_score:
                break
            try:
                status, html, _ = self.http.get(p.url, max_age_hours=24 * 14)
            except Blocked:
                continue
            details += 1
            if status == 200:
                d = parse_detail(html)
                p.languages_required = d["languages"]
                if d["description"]:
                    p.description = d["description"]
                if d["website"]:
                    p.extra["apply_url"] = d["website"]
        return positions
