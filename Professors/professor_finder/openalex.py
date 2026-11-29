"""OpenAlex queries used by the professor finder.

Costs (Nov 2026 pricing): singleton GET = free, list/filter/group_by = $0.0001 (one credit per page),
search = $0.001. Free key: $1/day. No key: $0.10/day shared per IP, and cursor paging stops after the
first page (HTTP 401).

Discovery reads, per topic batch (at most 10 topics, see TOPIC_CHUNK):
- group_by=authorships.author.id over the field works with an author in a country (or at given
  institutions). With a key every page is read with cursor paging. Cursor pages come sorted by author
  ID, not by count, so all pages are collected and the caller sorts them. Without a key only the first
  page is read: the 200 most active authors of the batch.
- /authors whose main topics (the five in each OpenAlex profile) include a field topic and whose last
  known institution is in the country.
"""
from __future__ import annotations

from .http import BudgetExhausted, Http

BASE = "https://api.openalex.org"
GROUP_PAGE = 200        # most groups per group_by page
LIST_PAGE = 100         # most entities per list page (200 still works but is deprecated)
LOOKUP_BATCH = 100      # IDs per look-up (openalex:A1|A2|...)


def short_id(url_or_id: str | None) -> str:
    if not url_or_id:
        return ""
    return url_or_id.rstrip("/").split("/")[-1]


class RunBudgetReached(BudgetExhausted):
    """This run has spent max_run_cost_usd on OpenAlex (cached answers stay free)."""


def topic_batches(topic_ids, weights: dict | None = None, size: int = 10) -> list[tuple[list[str], float]]:
    """Topic batches of at most `size` topics, with a weight per batch. With weights the topics are sorted
    by weight first, so each batch holds similar weights and its weight is their mean. Each work has one
    primary topic, so counts from different batches never overlap."""
    ids = list(dict.fromkeys(topic_ids))
    if not weights:
        return [(chunk, 1.0) for chunk in _chunks(ids, size)]
    order = sorted(ids, key=lambda t: -float(weights.get(t, 1.0)))
    out = []
    for chunk in _chunks(order, size):
        w = sum(float(weights.get(t, 1.0)) for t in chunk) / len(chunk)
        out.append((chunk, round(w, 4)))
    return out


class OpenAlex:
    PAPER_FIELDS = ("id,doi,display_name,publication_year,cited_by_count,"
                    "primary_location,primary_topic")
    WORK_FIELDS = PAPER_FIELDS + ",publication_date,authorships"

    def __init__(self, http: Http, api_key: str | None = None, max_run_cost: float = 0.0):
        self.http = http
        self.api_key = (api_key or "").strip() or None
        self.max_run_cost = float(max_run_cost or 0)

    def _get(self, path: str, **params):
        if self.max_run_cost and float(self.http.stats.get("openalex_cost_usd", 0) or 0) >= self.max_run_cost:
            limit = f"{self.max_run_cost:.2f}" if self.max_run_cost >= 0.01 else f"{self.max_run_cost:.4f}"
            raise RunBudgetReached(f"this run reached its OpenAlex limit of ${limit} (max_run_cost_usd)")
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
    def works_filter(topic_ids, from_year, to_year, core_only, country=None, author=None, institutions=None):
        parts = ["primary_topic.id:" + "|".join(topic_ids)] if topic_ids else []
        parts.append(f"publication_year:{from_year}-{to_year}")
        if core_only:
            parts.append("primary_location.source.is_core:true")
        if country:
            parts.append(f"authorships.institutions.country_code:{country.lower()}")
        if institutions:
            parts.append("authorships.institutions.id:" + "|".join(institutions))
        if author:
            parts.append(f"author.id:{author}")
        return ",".join(parts)

    # OpenAlex limits OR-lists of more than 10 primary_topic.id values to 1 request/second, so the
    # topic list is split into chunks of 10 and the counts are added (each work has one primary topic,
    # so the chunks never double-count).
    TOPIC_CHUNK = 10

    def group_pages(self, flt: str, group_by: str, max_pages: int = 0) -> tuple[list[dict], bool, int, int]:
        """All groups of a works query: (groups, complete, pages read, works matching the filter).
        With a key: cursor paging until the end (or max_pages, then complete=False). Without a key:
        the first page, which holds the 200 largest groups."""
        if not self.api_key:
            data = self._get("/works", filter=flt, group_by=group_by, **{"per-page": GROUP_PAGE})
            groups = (data or {}).get("group_by") or []
            works = int(((data or {}).get("meta") or {}).get("count") or 0)
            return groups, data is not None and len(groups) < GROUP_PAGE, 1, works
        groups, pages, works, complete, cursor = [], 0, 0, True, "*"
        while cursor:
            data = self._get("/works", filter=flt, group_by=group_by, cursor=cursor, **{"per-page": GROUP_PAGE})
            pages += 1
            if data is None:
                complete = False
                break
            meta = data.get("meta") or {}
            if pages == 1:
                works = int(meta.get("count") or 0)
            page = data.get("group_by") or []
            groups.extend(page)
            cursor = meta.get("next_cursor")
            if not page:
                break
            if cursor and max_pages and pages >= max_pages:
                complete = False
                break
        return groups, complete, pages, works

    def author_groups(self, topic_ids, from_year, to_year, core_only, country=None, institutions=None,
                      max_pages: int = 0) -> tuple[dict[str, tuple[str, int]], bool, int]:
        """Field works per author ID ({id: (name, works)}), whether every page was read, pages read."""
        flt = self.works_filter(topic_ids, from_year, to_year, core_only, country=country, institutions=institutions)
        groups, complete, pages, _works = self.group_pages(flt, "authorships.author.id", max_pages)
        out: dict[str, tuple[str, int]] = {}
        for g in groups:
            k = short_id(g.get("key"))
            if k.startswith("A"):
                name, n = out.get(k, (g.get("key_display_name") or "", 0))
                out[k] = (name, n + int(g.get("count") or 0))
        return out, complete, pages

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

    def country_work_counts(self, batches, from_year, to_year, core_only) -> dict[str, list[int]]:
        """Field works per country and topic batch ({"DE": [works in batch 1, ...]}), one request per batch
        for all countries (works with an author in the country)."""
        out: dict[str, list[int]] = {}
        for b, (chunk, _w) in enumerate(batches):
            flt = self.works_filter(chunk, from_year, to_year, core_only)
            data = self._get("/works", filter=flt, group_by="authorships.countries", **{"per-page": GROUP_PAGE})
            for g in (data or {}).get("group_by") or []:
                cc = short_id(g.get("key")).upper()
                if not cc or cc == "UNKNOWN":
                    continue
                out.setdefault(cc, [0] * len(batches))[b] += int(g.get("count") or 0)
        return out

    def top_authors(self, topic_ids, country, from_year, to_year, core_only) -> list[tuple[str, str, int]]:
        """Authors with the most field works linked to institutions in `country` (first page, top 200 per
        topic chunk). Kept for older scripts; the finder reads every page with author_groups."""
        totals = self._grouped(topic_ids, from_year, to_year, core_only, "authorships.author.id", country=country)
        out = [(k, v[0], v[1]) for k, v in totals.items() if k.startswith("A")]
        return sorted(out, key=lambda x: -x[2])

    # ---------- entities ----------
    AUTHOR_FIELDS = ("id,display_name,display_name_alternatives,orcid,works_count,cited_by_count,"
                     "summary_stats,last_known_institutions,affiliations,topics,counts_by_year")

    def authors(self, ids: list[str], batch: int = 50) -> dict[str, dict]:
        """Author records by ID, `batch` per request (the finder uses LOOKUP_BATCH = 100)."""
        return {short_id(a.get("id")): a for a in self.iter_authors(ids, batch)}

    def iter_authors(self, ids: list[str], batch: int = 50):
        """The same records one by one, a request at a time (keeps memory small in big runs)."""
        batch = max(1, min(int(batch), LOOKUP_BATCH))
        for chunk in _chunks(list(dict.fromkeys(ids)), batch):
            data = self._get("/authors", filter="openalex:" + "|".join(chunk),
                             **{"per-page": batch}, select=self.AUTHOR_FIELDS)
            yield from (data or {}).get("results", [])

    def profile_authors(self, topic_ids, country, min_works: int = 0, max_pages: int = 0) -> tuple[list[dict], bool, int]:
        """Authors whose last known institution is in `country` and whose main topics include one of
        `topic_ids`: (records, complete, pages). Without a key: the first page, most works first."""
        parts = [f"last_known_institutions.country_code:{country.lower()}", "topics.id:" + "|".join(topic_ids)]
        if min_works > 1:
            parts.append(f"works_count:>{int(min_works) - 1}")
        flt = ",".join(parts)
        if not self.api_key:
            data = self._get("/authors", filter=flt, sort="works_count:desc", select=self.AUTHOR_FIELDS,
                             **{"per-page": LIST_PAGE})
            res = (data or {}).get("results") or []
            return res, data is not None and len(res) < LIST_PAGE, 1
        out, pages, complete, cursor = [], 0, True, "*"
        while cursor:
            data = self._get("/authors", filter=flt, select=self.AUTHOR_FIELDS, cursor=cursor,
                             **{"per-page": LIST_PAGE})
            pages += 1
            if data is None:
                complete = False
                break
            res = data.get("results") or []
            out.extend(res)
            cursor = (data.get("meta") or {}).get("next_cursor")
            if not res:
                break
            if cursor and max_pages and pages >= max_pages:
                complete = False
                break
        return out, complete, pages

    def institutions(self, ids: list[str]) -> dict[str, dict]:
        out: dict[str, dict] = {}
        for chunk in _chunks([i for i in dict.fromkeys(ids) if i], LOOKUP_BATCH):
            data = self._get("/institutions", filter="openalex:" + "|".join(chunk), **{"per-page": LOOKUP_BATCH},
                             select="id,display_name,type,homepage_url,geo,country_code,ror")
            for i in (data or {}).get("results", []):
                out[short_id(i.get("id"))] = i
        return out

    def works_of_authors(self, author_ids, from_year, to_year, core_only, max_pages: int = 15,
                         max_authors_per_work: float = 0) -> tuple[list[dict], bool, bool]:
        """Every work of a group of authors in the window (newest first): (works, complete, heavy). One
        query for a group of authors (the finder uses up to 10); the caller splits the works by author and
        keeps the field papers.
        heavy=True: the first page averaged more than max_authors_per_work authors per paper (large
        collaborations make these pages very big); the caller then reads papers one person at a time."""
        flt = self.works_filter([], from_year, to_year, core_only, author="|".join(author_ids))
        base = {"filter": flt, "sort": "publication_date:desc", "select": self.WORK_FIELDS, "per-page": LIST_PAGE}
        works, seen, complete = [], set(), True
        cursor, page = ("*" if self.api_key else None), 1
        while True:
            params = dict(base, **({"cursor": cursor} if self.api_key else {"page": page}))
            data = self._get("/works", **params)
            if data is None:            # no answer: works stays empty after a failed first page
                complete = False
                break
            res = data.get("results") or []
            if page == 1 and max_authors_per_work and res:
                mean = sum(len(w.get("authorships") or []) for w in res) / len(res)
                if mean > max_authors_per_work:
                    return [], False, True
            for w in res:
                wid = w.get("id")
                if wid not in seen:
                    seen.add(wid)
                    works.append(w)
            if self.api_key:
                cursor = (data.get("meta") or {}).get("next_cursor")
                more = bool(cursor) and bool(res)
            else:
                more = len(res) >= LIST_PAGE
            if not more:
                break
            if page >= max_pages:
                complete = False
                break
            page += 1
        return works, complete, False

    def works_of_author(self, author_id, from_year, to_year, core_only, pages: int = 2) -> tuple[list[dict], bool]:
        """One person's works in the window, newest first, without the author lists (light pages):
        (works, answered). answered=False when OpenAlex gave no answer for the first page."""
        flt = self.works_filter([], from_year, to_year, core_only, author=author_id)
        out = []
        for page in range(1, max(1, pages) + 1):
            data = self._get("/works", filter=flt, sort="publication_date:desc", page=page,
                             select=self.PAPER_FIELDS + ",publication_date", **{"per-page": LIST_PAGE})
            if data is None:
                return out, page > 1
            res = data.get("results") or []
            out.extend(res)
            if len(res) < LIST_PAGE or int((data.get("meta") or {}).get("count") or 0) <= page * LIST_PAGE:
                break
        return out, True

    def author_field_works(self, author_id, topic_ids, from_year, to_year, core_only, per_page=50) -> list[dict]:
        """The author's most-cited papers in the window, kept only when the primary topic is a field topic.
        Kept for older scripts; the finder reads papers in groups with works_of_authors."""
        flt = self.works_filter([], from_year, to_year, core_only, author=author_id)
        data = self._get("/works", filter=flt, sort="cited_by_count:desc", **{"per-page": per_page},
                         select=self.PAPER_FIELDS)
        keep = set(topic_ids)
        return [w for w in (data or {}).get("results", [])
                if short_id((w.get("primary_topic") or {}).get("id")) in keep]


def publication_order(work: dict) -> tuple:
    return (work.get("publication_year") or 0, work.get("publication_date") or "",
            work.get("cited_by_count") or 0)


def _chunks(seq, n):
    seq = list(seq)
    for i in range(0, len(seq), n):
        yield seq[i:i + n]
