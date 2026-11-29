"""Extract schema.org JobPosting objects (JSON-LD) from job pages."""
from __future__ import annotations

import html as htmlmod
import json
import re

from bs4 import BeautifulSoup

from .profile import parse_date


def html_to_text(s: str, limit: int = 6000) -> str:
    if not s:
        return ""
    if "<" in s and ">" in s:
        s = BeautifulSoup(s, "html.parser").get_text(" ")
    s = htmlmod.unescape(s)
    s = re.sub(r"[ \t\r\f\v]+", " ", s)
    s = re.sub(r"\n\s*\n+", "\n", s)
    return s.strip()[:limit]


def _walk(obj):
    if isinstance(obj, dict):
        yield obj
        for v in obj.values():
            yield from _walk(v)
    elif isinstance(obj, list):
        for v in obj:
            yield from _walk(v)


def _is_job(d: dict) -> bool:
    t = d.get("@type")
    if isinstance(t, list):
        return any(str(x).lower() == "jobposting" for x in t)
    return str(t).lower() == "jobposting"


def job_postings(page_html: str) -> list[dict]:
    soup = BeautifulSoup(page_html, "html.parser")
    out = []
    for tag in soup.find_all("script", attrs={"type": re.compile("ld\\+json", re.I)}):
        raw = tag.string or tag.get_text() or ""
        raw = raw.strip()
        if not raw:
            continue
        try:
            data = json.loads(raw)
        except ValueError:
            try:
                data = json.loads(re.sub(r"[\x00-\x1f]", " ", raw))
            except ValueError:
                continue
        for d in _walk(data):
            if _is_job(d):
                out.append(d)
    return out


def _name(x) -> str:
    if isinstance(x, dict):
        return str(x.get("name") or "")
    if isinstance(x, list) and x:
        return _name(x[0])
    return str(x or "")


def normalize(job: dict) -> dict:
    loc = job.get("jobLocation")
    if isinstance(loc, list):
        loc = loc[0] if loc else {}
    addr = (loc or {}).get("address") if isinstance(loc, dict) else {}
    if isinstance(addr, str):
        addr = {"addressLocality": addr}
    addr = addr or {}
    country = addr.get("addressCountry")
    return {
        "title": html_to_text(str(job.get("title") or ""), 300),
        "description": html_to_text(str(job.get("description") or "")),
        "employer": _name(job.get("hiringOrganization")),
        "city": str(addr.get("addressLocality") or ""),
        "country": _name(country) if isinstance(country, (dict, list)) else str(country or ""),
        "region": str(addr.get("addressRegion") or ""),
        "posted": parse_date(str(job.get("datePosted") or "")[:10]),
        "deadline": parse_date(str(job.get("validThrough") or "")[:10]),
        "employment_type": ", ".join(job["employmentType"]) if isinstance(job.get("employmentType"), list)
        else str(job.get("employmentType") or ""),
        "url": str(job.get("url") or ""),
    }
