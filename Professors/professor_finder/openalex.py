"""OpenAlex queries used by the professor finder.

Costs (Nov 2026 pricing): singleton GET = free, list/filter/group_by = $0.0001,
search = $0.001. Free key: $1/day. No key: $0.10/day shared per IP and no cursor paging.
This module only uses first pages, filters and singletons, so it also runs without a key.
"""
from __future__ import annotations

from .http import Http

BASE = "https://api.openalex.org"


def short_id(url_or_id: str | None) -> str:
    if not url_or_id:
        return ""
    return url_or_id.rstrip("/").split("/")[-1]


class OpenAlex:
    PAPER_FIELDS = ("id,doi,display_name,publication_year,cited_by_count,"
                    "primary_location,primary_topic")

    def __init__(self, http: Http, api_key: str | None = None):
        self.http = http
        self.api_key = (api_key or "").strip() or None

    def _get(self, path: str, **params):
        if self.api_key:
            params["api_key"] = self.api_key
        return self.http.get_json(BASE + path, params=params)

    # ---------- topics ----------
    def search_topics(self, query: str) -> list[dict]:
        data = self._get("/topics", search=query, **{"per-page": 25},
                         select="id,display_name,subfield,field,works_count")
        return (data or {}).get("results", [])

    def topics(self, topic_ids: list[str]) -> list[dict]:
        out = []
        for chunk in _chunks(topic_ids, 50):
            data = self._get("/topics", filter="openalex:" + "|".join(chunk), **{"per-page": 50},
                             select="id,display_name,subfield,field,works_count")
            out.extend((data or {}).get("results", []))
        return out

    # ---------- works filters ----------
    @staticmethod
    def works_filter(topic_ids, from_year, to_year, core_only, country=None, author=None):
        parts = ["primary_topic.id:" + "|".join(topic_ids)] if topic_ids else []
        parts.append(f"publication_year:{from_year}-{to_year}")
        if core_only:
            parts.append("primary_location.source.is_core:true")
        if country:
            parts.append(f"authorships.institutions.country_code:{country.lower()}")
        if author:
            parts.append(f"author.id:{author}")
        return ",".join(parts)

    # OpenAlex limits OR-lists of more than 10 primary_topic.id values to 1 request/second, so the
    # topic list is split into chunks of 10 and the counts are added (each work has one primary topic,
    # so the chunks never double-count).
    TOPIC_CHUNK = 10

    def _grouped(self, topic_ids, from_year, to_year, core_only, group_by, country=None) -> dict:
        totals: dict[str, list] = {}
        for chunk in _chunks(topic_ids, self.TOPIC_CHUNK):
            flt = self.works_filter(chunk, from_year, to_year, core_only, country=country)
            data = self._get("/works", filter=flt, group_by=group_by, **{"per-page": 200})
            for g in (data or {}).get("group_by", []):
                key = short_id(g.get("key"))
                if not key:
                    continue
                rec = totals.setdefault(key, [g.get("key_display_name") or "", 0])
                rec[1] += int(g.get("count", 0))
        return totals

    def country_counts(self, topic_ids, from_year, to_year, core_only) -> list[tuple[str, int]]:
        totals = self._grouped(topic_ids, from_year, to_year, core_only, "authorships.countries")
        out = [(k.upper(), v[1]) for k, v in totals.items() if k.upper() != "UNKNOWN"]
        return sorted(out, key=lambda x: -x[1])

    def top_authors(self, topic_ids, country, from_year, to_year, core_only) -> list[tuple[str, str, int]]:
        """Authors with the most field works linked to institutions in `country` (top 200 per topic chunk)."""
        totals = self._grouped(topic_ids, from_year, to_year, core_only, "authorships.author.id", country=country)
        out = [(k, v[0], v[1]) for k, v in totals.items() if k.startswith("A")]
        return sorted(out, key=lambda x: -x[2])

    # ---------- entities ----------
    AUTHOR_FIELDS = ("id,display_name,display_name_alternatives,orcid,works_count,cited_by_count,"
                     "summary_stats,last_known_institutions,affiliations,topics,counts_by_year")

    def authors(self, ids: list[str]) -> dict[str, dict]:
        out: dict[str, dict] = {}
        for chunk in _chunks(ids, 50):
            data = self._get("/authors", filter="openalex:" + "|".join(chunk),
                             **{"per-page": 50}, select=self.AUTHOR_FIELDS)
            for a in (data or {}).get("results", []):
                out[short_id(a.get("id"))] = a
        return out

    def institutions(self, ids: list[str]) -> dict[str, dict]:
        out: dict[str, dict] = {}
        for chunk in _chunks([i for i in ids if i], 50):
            data = self._get("/institutions", filter="openalex:" + "|".join(chunk), **{"per-page": 50},
                             select="id,display_name,type,homepage_url,geo,country_code,ror")
            for i in (data or {}).get("results", []):
                out[short_id(i.get("id"))] = i
        return out

    def author_field_works(self, author_id, topic_ids, from_year, to_year, core_only, per_page=50) -> list[dict]:
        """The author's most-cited papers in the window, kept only when the primary topic is a field topic.
        (No topic OR-list in the query, which keeps it fast and cheap.)"""
        flt = self.works_filter([], from_year, to_year, core_only, author=author_id)
        data = self._get("/works", filter=flt, sort="cited_by_count:desc", **{"per-page": per_page},
                         select=self.PAPER_FIELDS)
        keep = set(topic_ids)
        return [w for w in (data or {}).get("results", [])
                if short_id((w.get("primary_topic") or {}).get("id")) in keep]

    def author_latest_field_work(self, author_id, topic_ids, from_year, to_year, core_only) -> dict:
        """Read the newest result from each topic batch, within the same year and journal filters."""
        newest = []
        for chunk in _chunks(topic_ids, self.TOPIC_CHUNK):
            flt = self.works_filter(chunk, from_year, to_year, core_only, author=author_id)
            data = self._get("/works", filter=flt, sort="publication_date:desc,cited_by_count:desc",
                             **{"per-page": 1}, select=self.PAPER_FIELDS + ",publication_date")
            newest.extend((data or {}).get("results") or [])
        return max(newest, key=publication_order, default={})


def publication_order(work: dict) -> tuple:
    return (work.get("publication_year") or 0, work.get("publication_date") or "",
            work.get("cited_by_count") or 0)


def _chunks(seq, n):
    seq = list(seq)
    for i in range(0, len(seq), n):
        yield seq[i:i + n]
