"""ORCID public API: current employment (role, department) and self-declared links."""
from __future__ import annotations

from .http import Http

BASE = "https://pub.orcid.org/v3.0"


def orcid_id(value: str | None) -> str:
    if not value:
        return ""
    return value.rstrip("/").split("/")[-1]


def _val(d, *path):
    for p in path:
        if not isinstance(d, dict):
            return None
        d = d.get(p)
    return d


class Orcid:
    def __init__(self, http: Http):
        self.http = http

    def record(self, oid: str) -> dict | None:
        if not oid:
            return None
        return self.http.get_json(f"{BASE}/{oid}/record", headers={"Accept": "application/json"},
                                  max_age_days=60)

    def summary(self, oid: str) -> dict:
        """Compact summary: links, current employment, keywords."""
        rec = self.record(oid)
        out = {"orcid": oid, "links": [], "employments": [], "current": None, "keywords": []}
        if not rec:
            return out
        person = rec.get("person") or {}
        for u in (_val(person, "researcher-urls", "researcher-url") or []):
            url = _val(u, "url", "value")
            if url:
                out["links"].append({"name": u.get("url-name") or "", "url": url.strip()})
        for k in (_val(person, "keywords", "keyword") or []):
            if k.get("content"):
                out["keywords"].append(k["content"])
        groups = _val(rec, "activities-summary", "employments", "affiliation-group") or []
        for g in groups:
            for s in g.get("summaries") or []:
                e = s.get("employment-summary") or {}
                out["employments"].append({
                    "role": (e.get("role-title") or "").strip(),
                    "department": (e.get("department-name") or "").strip(),
                    "organization": (_val(e, "organization", "name") or "").strip(),
                    "country": (_val(e, "organization", "address", "country") or "").strip(),
                    "start": _val(e, "start-date", "year", "value"),
                    "end": _val(e, "end-date", "year", "value"),
                })
        current = [e for e in out["employments"] if not e["end"]]
        if current:
            # latest start year first; entries without start year last
            current.sort(key=lambda e: int(e["start"] or 0), reverse=True)
            out["current"] = current[0]
        return out


def linkedin_from_links(links: list[dict]) -> str:
    for l in links:
        url = l.get("url", "")
        if "linkedin.com/in/" in url.lower():
            if not url.lower().startswith("http"):
                url = "https://" + url.lstrip("/")
            return url.split("?")[0]
    return ""


def homepage_from_links(links: list[dict]) -> str:
    skip = ("linkedin.", "twitter.", "x.com", "researchgate.", "scholar.google", "facebook.",
            "orcid.org", "scopus.", "publons", "webofscience", "github.", "youtube.", "instagram.")
    for l in links:
        url = l.get("url", "")
        if url and not any(s in url.lower() for s in skip):
            return url
    return ""
