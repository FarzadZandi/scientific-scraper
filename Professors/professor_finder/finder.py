"""Pipeline: collect wide, score, rank. Field topics -> every author of the field's works per country ->
Supervisor score -> details for each country's best-scored people -> cap per country -> rows.

1. Journals and volumes. Per topic batch, one group_by over all countries counts the field's works.
   core_journals_only: true (core journals), false (all journals) or auto: per country, all journals
   when core journals hold less than auto_core_min_share of the field's works there. These counts also
   give the cost estimate that is logged before the run starts.
2. Discovery per country, merged by OpenAlex author ID (column "Found by"):
   - country list: every author of the field works with an author in the country. With an OpenAlex key
     every page is read (cursor paging); without one only the first page (200 per topic batch);
   - institution list: authors at the country's most active institutions from the institution database
     (build_institution_db.bat), when the country list could not be read in full (setting: auto, always,
     never);
   - author profiles: OpenAlex authors whose main topics include a field topic and whose last known
     institution is in the country. This finds people whose papers carry no affiliation.
3. Placement: the last known institution in the country (the doctorate-awarding and most recent one when
   there are several). People whose main last known institution is in a country scanned later are left
   to that country. Without a last known institution in a scanned country, an institution in the country
   on 2025-26 papers places the person there ("Institution from recent papers").
4. Hard floors (floor_field_works, floor_field_share, floor_h_index; defaults 1, 0, 0), then the
   Supervisor score (scoring.py). min_field_works, min_field_share and min_h_index are targets: missing
   one costs points. Topic weights (topic_weights) count in the score; floors and targets use plain counts.
5. Details for each country's best-scored candidates (enrich_per_country): their papers in the window,
   read with one date-sorted query per group of up to 10 authors and filtered locally (exact field-paper
   count, key paper, latest field paper, fit), and ORCID (role title, links). A rank removes a person only
   when ORCID states it and it is in exclude_ranks; an estimated rank in that list lowers the score instead.
6. Final score, sort, cap per country after scoring (max_per_country, 0 = no cap), then institution
   details, Wikidata and links for the rows shown.
"""
from __future__ import annotations

import csv
import json
import math
import sqlite3
from collections import defaultdict
from dataclasses import dataclass, field, asdict
from datetime import date
from pathlib import Path

from . import countries, scoring
from .http import Http, BudgetExhausted
from .linkedin import (LinkedInSearch, fold, google_linkedin_url, linkedin_search_url,
                       name_tokens, scholar_search_url)
from .openalex import LOOKUP_BATCH, OpenAlex, RunBudgetReached, publication_order, short_id, topic_batches
from .orcid import Orcid, homepage_from_links, linkedin_from_links, orcid_id
from .scoring import career_start_year, classify_role, compile_fit, fit_score, seniority
from .wikidata import Wikidata

TYPE_LABELS = {"education": "University", "facility": "Research institute",
               "nonprofit": "Research institute / non-profit", "government": "Government",
               "company": "Company", "healthcare": "Healthcare", "archive": "Archive",
               "other": "Other", "funder": "Funder"}
RAW_TYPE = {v: k for k, v in TYPE_LABELS.items()}
REGION_ORDER = ["Europe", "North America", "Oceania", "Asia", "Middle East and North Africa",
                "Latin America", "Sub-Saharan Africa", "Other"]
DEFAULT_CAP = 300
FOUND_ORDER = ("country list", "institution list", "author profiles")
DISCOVERY_DEFAULTS = {"max_pages_per_batch": 0, "author_profiles": True, "author_profiles_min_works": 3,
                      "institution_lists": "auto", "institutions_per_country": 20, "lookup_min_field_works": 1}
RECENT_PLACEMENT = "Institution from recent papers"
# Cost estimate (requests before cached answers): rough ratios, compared with the real cost at the end.
EST_AUTHORS_PER_WORK = 1.7      # author groups per field work in a country's list
EST_PLACED_SHARE = 0.35         # share of the listed authors placed in the country
EST_PROFILE_SHARE = 0.35        # author-profile records per listed author
EST_WORKS_PER_PERSON = {True: 8, False: 20}   # papers in the window per person: core / all journals
PRICE_USD = 0.0001              # one list, filter or group_by page
PAPER_GROUP_AUTHORS = 10        # authors per paper query: OpenAlex slows OR-lists of more than 10 values
PAPER_GROUP_WORKS = 1200        # expected papers per paper query (12 pages of 100)
PAPER_MAX_AUTHORS = 25          # mean authors per paper above which papers are read one person at a time


@dataclass
class Professor:
    openalex_id: str
    name: str
    group: str
    country_code: str
    country: str = ""
    region: str = ""
    orcid: str = ""
    institution: str = ""
    institution_id: str = ""
    institution_type: str = ""
    city: str = ""
    institution_homepage: str = ""
    field_works: int = 0
    works_count: int = 0
    cited_by: int = 0
    h_index: int = 0
    first_year: int | None = None
    field_share: float = 0.0
    field_themes: str = ""
    top_topics: list = field(default_factory=list)
    rank: str = ""
    rank_source: str = ""
    role_title: str = ""
    department: str = ""
    role_org: str = ""
    linkedin_url: str = ""
    linkedin_source: str = ""
    linkedin_search: str = ""
    google_linkedin: str = ""
    scholar_url: str = ""
    scholar_source: str = ""
    website: str = ""
    key_paper: dict = field(default_factory=dict)
    latest_paper: dict = field(default_factory=dict)
    fit: int = 0
    fit_themes: str = ""
    known: str = ""
    new: str = ""
    supervisor_score: int = 0
    why_listed: str = ""
    found_by: str = ""
    field_works_weighted: float = 0.0
    field_works_estimated: bool = False
    field_share_weighted: float = 0.0
    institution_source: str = ""
    recent_works: int = 0
    details_read: bool = False
    score_parts: dict = field(default_factory=dict)


def score_order(p: Professor) -> tuple:
    return (-p.supervisor_score, -p.field_works, -p.h_index, p.openalex_id)


def order_people(people: list[Professor]) -> list[Professor]:
    """Region, country, then Supervisor score (best first): the order of the workbook and the JSON."""
    def key(p):
        r = REGION_ORDER.index(p.region) if p.region in REGION_ORDER else len(REGION_ORDER)
        return (r, p.country, p.country_code) + score_order(p)
    return sorted(people, key=key)


def _mode(value, default="auto") -> str:
    if value is True:
        return "always"
    if value is False or value is None:
        return "never"
    v = str(value).strip().lower()
    return {"on": "always", "yes": "always", "true": "always", "off": "never", "no": "never",
            "false": "never", "none": "never"}.get(v, v if v in ("auto", "always", "never") else default)


class Finder:
    def __init__(self, cfg: dict, log=print):
        self.cfg = cfg
        self.log = log
        email = (cfg.get("contact_email") or "").strip()
        ua = "ProfessorFinder/1.0 (academic job search tool" + (f"; mailto:{email}" if email else "") + ")"
        self.http = Http(cfg["cache_dir"], ua, cache_days=float(cfg.get("cache_days", 30)), log=log)
        self.oa = OpenAlex(self.http, cfg.get("openalex_api_key"),
                           max_run_cost=float(cfg.get("max_run_cost_usd") or 0))
        self.orcid = Orcid(self.http)
        self.wikidata = Wikidata(self.http)
        s = cfg.get("search_api") or {}
        self.search = LinkedInSearch(self.http, s.get("provider", "none"), s.get("api_key", ""),
                                     int(s.get("max_queries_per_run", 200)), log=log)
        self.topic_ids = cfg["topic_ids"]
        self.topic_set = set(self.topic_ids)
        self.weight = {t: float(w) for t, w in (cfg.get("topic_weight") or {}).items() if t in self.topic_set}
        self.weighted = bool(self.weight)
        self.batches = topic_batches(self.topic_ids, self.weight or None, OpenAlex.TOPIC_CHUNK)
        self.fit_compiled = compile_fit(cfg.get("fit_terms") or {})
        self.score_cfg = scoring.score_settings(cfg)
        self.targets = {k: float(cfg.get(k) or 0) for k in ("min_field_works", "min_field_share", "min_h_index")}
        self.floors = {"field_works": float(cfg.get("floor_field_works", 1) or 0),
                       "field_share": float(cfg.get("floor_field_share", 0) or 0),
                       "h_index": float(cfg.get("floor_h_index", 0) or 0)}
        self.excluded = set(cfg.get("exclude_ranks") or [])
        disc = {**DISCOVERY_DEFAULTS, **(cfg.get("discovery") or {})}
        self.max_pages = max(0, int(disc.get("max_pages_per_batch") or 0))
        self.profiles_on = bool(disc.get("author_profiles", True))
        self.profile_min_works = max(0, int(disc.get("author_profiles_min_works") or 0))
        self.inst_mode = _mode(disc.get("institution_lists", "auto"))
        self.inst_per_country = max(1, int(disc.get("institutions_per_country") or 20))
        self.lookup_min = max(1, int(disc.get("lookup_min_field_works") or 1))
        y1 = int(cfg.get("to_year") or date.today().year)
        self.recent_label = f"{y1 - 2}-{y1}"
        self.budget_hit = False
        self.notes: list[str] = []
        self.country_stats: dict[str, dict] = {}
        self.cost_estimate: dict = {}
        self.journals: dict[str, bool] = {}
        self.core_share: dict[str, float] = {}
        self.records: dict[str, dict] = {}
        self.placed: set[str] = set()
        self.planned: set[str] = set()
        self.pending: set[str] = set()
        self._inst_note_done = False
        # optional: follow what happens to some OpenAlex IDs (benchmark runs); written to watch_file
        self.watch = {str(x).strip() for x in (cfg.get("watch_ids") or []) if str(x).strip()}
        self.watch_log: dict[str, list[str]] = defaultdict(list)

    # ------------------------------------------------------------------ plan
    def country_plan(self, only: list[str] | None = None) -> list[tuple[str, str, int]]:
        cfg = self.cfg
        groups = cfg.get("country_groups") or []
        explicit = set()
        for g in groups:
            if isinstance(g.get("countries"), list):
                explicit.update(c.upper() for c in g["countries"])
        plan, seen = [], set()
        for g in groups:
            cap = max(0, int(g.get("max_per_country", DEFAULT_CAP) or 0))
            name = g.get("name", "Countries")
            if g.get("countries") == "auto":
                if only:
                    continue
                try:
                    counts = self.oa.country_counts(self.topic_ids, cfg["from_year"], cfg["to_year"],
                                                    cfg["core_journals_only"] is not False)
                except BudgetExhausted:
                    self.budget_hit = True
                    counts = []
                minw = int(g.get("min_country_works", 100))
                for cc, n in counts:
                    if cc not in explicit and cc not in seen and n >= minw:
                        plan.append((name, cc, cap))
                        seen.add(cc)
            else:
                for cc in g.get("countries") or []:
                    cc = cc.upper()
                    if cc not in seen and (not only or cc in only):
                        plan.append((name, cc, cap))
                        seen.add(cc)
        return plan

    def enrich_count(self, cap: int) -> int:
        """How many of a country's best-scored candidates get papers and ORCID read."""
        v = self.cfg.get("enrich_per_country", "auto")
        if str(v).strip().lower() in ("auto", "", "none"):
            return int(math.ceil(cap * 1.2)) + 10 if cap > 0 else 300
        return max(0, int(v))

    # ------------------------------------------------------------------ helpers
    def _field_share(self, author: dict) -> float:
        total = hit = 0
        for t in author.get("topics") or []:
            c = int(t.get("count") or 0)
            total += c
            if short_id(t.get("id")) in self.topic_set:
                hit += c
        return hit / total if total else 0.0

    def _field_share_weighted(self, author: dict) -> float:
        total = hit = 0.0
        for t in author.get("topics") or []:
            c = int(t.get("count") or 0)
            total += c
            tid = short_id(t.get("id"))
            if tid in self.topic_set:
                hit += c * self.weight.get(tid, 1.0)
        return hit / total if total else 0.0

    def _field_themes(self, author: dict) -> str:
        groups = []
        for t in author.get("topics") or []:
            g = (self.cfg.get("topic_groups") or {}).get(short_id(t.get("id")))
            if g and g not in groups:
                groups.append(g)
        return "; ".join(groups)

    @staticmethod
    def _pick_institution(author: dict, cc: str):
        """The first last known institution in `cc` (universities first). Kept for older scripts."""
        insts = [i for i in author.get("last_known_institutions") or []
                 if (i.get("country_code") or "").upper() == cc]
        if not insts:
            return None
        insts.sort(key=lambda i: 0 if i.get("type") == "education" else 1)
        return insts[0]

    def _slim(self, a: dict) -> dict:
        """The parts of an author record the finder needs (keeps memory small in big runs)."""
        if "_first_year" in a:
            return a
        y1 = int(self.cfg["to_year"])

        def inst(i):
            return {"id": short_id(i.get("id")), "display_name": i.get("display_name") or "",
                    "country_code": (i.get("country_code") or "").upper(), "type": i.get("type") or ""}

        affs = []
        for af in a.get("affiliations") or []:
            years = [y for y in af.get("years") or [] if isinstance(y, int) and y >= y1 - 2]
            if years and af.get("institution"):
                affs.append({"institution": inst(af["institution"]), "years": years})
        return {"id": short_id(a.get("id")), "display_name": a.get("display_name") or "",
                "orcid": a.get("orcid"), "works_count": int(a.get("works_count") or 0),
                "cited_by_count": int(a.get("cited_by_count") or 0),
                "summary_stats": {"h_index": int((a.get("summary_stats") or {}).get("h_index") or 0)},
                "last_known_institutions": [inst(i) for i in a.get("last_known_institutions") or []],
                "affiliations": affs,
                "topics": [{"id": short_id(t.get("id")), "display_name": t.get("display_name") or "",
                            "count": int(t.get("count") or 0)} for t in a.get("topics") or []],
                "counts_by_year": [{"year": int(c.get("year") or 0), "works_count": int(c.get("works_count") or 0)}
                                   for c in a.get("counts_by_year") or []],
                "_first_year": career_start_year(a)}

    def _inst_key(self, inst: dict, a: dict, index: int) -> tuple:
        y1 = int(self.cfg["to_year"])
        years = [y for af in a.get("affiliations") or [] if (af.get("institution") or {}).get("id") == inst.get("id")
                 for y in af.get("years") or []]
        doctoral = inst.get("type") == "education" and not scoring.is_applied_sciences(inst.get("display_name", ""))
        return (doctoral, sum(1 for y in years if y >= y1 - 2), inst.get("type") == "education", -index)

    def _best(self, insts: list[dict], a: dict) -> dict:
        return max(enumerate(insts), key=lambda e: self._inst_key(e[1], a, e[0]))[1]

    def _place(self, a: dict, cc: str) -> tuple[dict | None, str]:
        """(institution, note): where the person is listed when scanning `cc`, or (None, "")."""
        lki = [i for i in a.get("last_known_institutions") or [] if i.get("country_code")]
        here = [i for i in lki if i["country_code"] == cc]
        if here:
            primary = self._best(lki, a)
            if primary["country_code"] != cc and primary["country_code"] in self.pending:
                return None, ""
            return self._best(here, a), ""
        if any(i["country_code"] in self.planned for i in lki):
            return None, ""
        y1 = int(self.cfg["to_year"])
        recent = [af["institution"] for af in a.get("affiliations") or []
                  if (af.get("institution") or {}).get("country_code") == cc
                  and any(y >= y1 - 1 for y in af.get("years") or [])]
        if not recent:
            return None, ""
        last = "; ".join(f"{i['display_name']} ({i['country_code']})" for i in lki[:2]) or "none"
        return self._best(recent, a), f"{RECENT_PLACEMENT} (last known: {last})"

    def _window_works(self, a: dict) -> int:
        y0, y1 = int(self.cfg["from_year"]), int(self.cfg["to_year"])
        return sum(c["works_count"] for c in a.get("counts_by_year") or [] if y0 <= c["year"] <= y1)

    def _recent_works(self, a: dict) -> int:
        y1 = int(self.cfg["to_year"])
        return sum(c["works_count"] for c in a.get("counts_by_year") or [] if y1 - 2 <= c["year"] <= y1)

    def _profile_estimate(self, a: dict, core: bool, cc: str) -> tuple[int, float]:
        """Field papers in the window for a person found only through the author profile: the profile's
        field-topic counts (all years, all journals) scaled to the window. The count passes the floor when
        the profile shows field work in the window; the weighted value for the score is also scaled, with
        core journals, to the country's share of field works in core journals. Reading the person's papers
        replaces both with exact counts."""
        fw = wfw = 0.0
        for t in a.get("topics") or []:
            tid = short_id(t.get("id"))
            if tid in self.topic_set:
                fw += int(t.get("count") or 0)
                wfw += int(t.get("count") or 0) * self.weight.get(tid, 1.0)
        works = int(a.get("works_count") or 0)
        f = min(1.0, self._window_works(a) / works) if works else 0.0
        fw, wfw = fw * f, wfw * f
        if core:
            wfw *= self.core_share.get(cc, 1.0)
        return (max(1, int(fw + 0.5)) if fw >= 0.5 else 0), wfw

    def _score(self, p: Professor):
        x = {"wfw": p.field_works_weighted, "fw": p.field_works, "estimated": p.field_works_estimated,
             "weighted": self.weighted, "share": p.field_share, "share_w": p.field_share_weighted,
             "fit": p.fit, "has_fit": bool(self.fit_compiled), "rank": p.rank, "rank_source": p.rank_source,
             "role_class": classify_role(p.role_title) if p.role_title else "",
             "inst_type": RAW_TYPE.get(p.institution_type, p.institution_type), "inst_name": p.institution,
             "h": p.h_index, "recent": p.recent_works, "recent_years": self.recent_label,
             "targets": self.targets, "excluded": self.excluded, "institution_note": p.institution_source}
        p.supervisor_score, p.score_parts, penalties = scoring.supervisor_score(x, self.score_cfg)
        p.why_listed = scoring.why_listed(x, penalties)

    def _w(self, aid: str, msg: str):
        if aid in self.watch:
            self.watch_log[aid].append(msg)

    def _why_not_placed(self, a: dict, cc: str) -> str:
        lki = [f"{i.get('display_name')} ({i.get('country_code') or '?'})" for i in a.get("last_known_institutions") or []]
        return f"not placed in {cc}: last known {'; '.join(lki) or 'none'}"

    def _stopped(self, exc: Exception):
        if self.budget_hit:
            return
        self.budget_hit = True
        if isinstance(exc, RunBudgetReached):
            self.log(f"Stopped: {exc}. Run again to continue: answers already fetched are cached and free.")
        else:
            self.log("Stopped: the OpenAlex daily budget is used up. Run again tomorrow: answers already "
                     "fetched are cached and free.")

    # ------------------------------------------------------------------ 1. journals and cost estimate
    def _prepare(self, plan):
        cfg = self.cfg
        mode = cfg.get("core_journals_only", True)
        y0, y1 = int(cfg["from_year"]), int(cfg["to_year"])
        nb = len(self.batches)
        core_counts: dict = {}
        all_counts: dict = {}
        try:
            if mode is not False:
                core_counts = self.oa.country_work_counts(self.batches, y0, y1, True)
            if mode is not True or self.profiles_on:
                all_counts = self.oa.country_work_counts(self.batches, y0, y1, False)
        except BudgetExhausted as exc:
            self._stopped(exc)
        thr = float(cfg.get("auto_core_min_share", 0.15) or 0)
        volumes = {}
        for _g, cc, _cap in plan:
            c = sum(core_counts.get(cc) or [0] * nb)
            a = sum(all_counts.get(cc) or [0] * nb)
            share = c / a if a else None
            if mode == "auto":
                use_core = share is None or share >= thr
            else:
                use_core = bool(mode)
            self.journals[cc] = use_core
            self.core_share[cc] = share if share is not None else 1.0
            volumes[cc] = (core_counts if use_core else all_counts).get(cc) or [0] * nb
            st = self.country_stats.setdefault(cc, {"country": countries.name(cc)})
            st.update(journals="core" if use_core else "all", core_share=share, field_works=sum(volumes[cc]))
        if mode == "auto":
            picks = ", ".join(f"{cc} {'core' if self.journals[cc] else 'all'}"
                              + (f" ({100 * self.core_share[cc]:.0f}% core)" if all_counts.get(cc) else "")
                              for _g, cc, _c in plan)
            self.log(f"Journals (auto, core journals when they hold at least {100 * thr:.0f}% of the field's "
                     f"works): {picks}")
        self.cost_estimate = self._estimate(plan, volumes)
        e = self.cost_estimate["usd"]
        left = self.http.openalex_remaining_usd
        self.log(f"Estimated OpenAlex cost of this run: up to about ${e['total']:.2f} before cached answers "
                 f"(author lists ${e['lists']:.2f}, author records ${e['records']:.2f}, author profiles "
                 f"${e['profiles']:.2f}, papers ${e['papers']:.2f}, other ${e['other']:.2f})"
                 + (f"; budget left today ${left:.2f}" if left is not None else ""))
        if left is not None and e["total"] > left:
            self.log("This may be more than today's budget. The run stops cleanly when the budget runs out; "
                     "run it again tomorrow to finish from the cache.")

    def _estimate(self, plan, volumes) -> dict:
        key = bool(self.oa.api_key)
        req = {"lists": 2 * len(self.batches), "records": 0, "profiles": 0, "papers": 0, "other": 0}
        for _g, cc, cap in plan:
            w = volumes.get(cc) or []
            groups = [EST_AUTHORS_PER_WORK * x for x in w]
            if key:
                req["lists"] += sum(max(1, math.ceil(g / 200)) for g in groups)
            else:
                req["lists"] += len(groups)
                groups = [min(g, 200) for g in groups]
            distinct = sum(groups) * (0.8 if len(groups) > 1 else 1.0)
            req["records"] += math.ceil(distinct * (0.4 if self.lookup_min > 1 else 1.0) / 100)
            if self.profiles_on:
                req["profiles"] += (sum(max(1, math.ceil(EST_PROFILE_SHARE * g / 100)) for g in groups) if key
                                    else len(groups))
            cands = EST_PLACED_SHARE * distinct
            e = min(cands, self.enrich_count(cap))
            per_group = math.ceil(PAPER_GROUP_AUTHORS * EST_WORKS_PER_PERSON[self.journals.get(cc, True)] / 100)
            req["papers"] += math.ceil(e / PAPER_GROUP_AUTHORS) * max(1, per_group)
            req["other"] += math.ceil(min(cands, cap or cands) / 100)
        usd = {k: v * PRICE_USD for k, v in req.items()}
        usd["total"] = sum(usd.values())
        return {"requests": req, "usd": usd}

    # ------------------------------------------------------------------ 2-4. discovery and score
    def _use_institutions(self, complete: bool) -> bool:
        return self.inst_mode == "always" or (self.inst_mode == "auto" and not complete)

    def _field_institutions(self, cc: str, core: bool) -> list[tuple[str, list[str]]]:
        """The country's most active institutions in the field, from the institution database."""
        try:
            from . import institution_db
            res = institution_db.ranked({**self.cfg, "core_journals_only": core}, cc)
        except (sqlite3.Error, OSError, ImportError) as exc:
            self.log(f"  institution lists skipped: the institution database could not be read ({exc})")
            return []
        if not res:
            if not self._inst_note_done:
                self.log("  institution lists skipped: the institution database has no counts for these topics "
                         "(run build_institution_db.bat with the same topics, years and journals)")
                self._inst_note_done = True
            return []
        out = []
        for r in res["rows"]:
            ids = [i for i in str(r.get("openalex_ids") or "").split(",") if i]
            if int(r.get("works") or 0) > 0 and ids:
                out.append((r.get("name") or "", ids))
            if len(out) >= self.inst_per_country:
                break
        return out

    def _make(self, aid, a, inst, note, group, cc, fw, wfw, est, share, share_w, found) -> Professor:
        p = Professor(openalex_id=aid, name=a.get("display_name") or "", group=group,
                      country_code=cc, country=countries.name(cc), region=countries.region(cc),
                      orcid=orcid_id(a.get("orcid")), institution=inst.get("display_name") or "",
                      institution_id=short_id(inst.get("id")),
                      institution_type=TYPE_LABELS.get(inst.get("type") or "", inst.get("type") or ""),
                      field_works=int(fw), works_count=int(a.get("works_count") or 0),
                      cited_by=int(a.get("cited_by_count") or 0),
                      h_index=int((a.get("summary_stats") or {}).get("h_index") or 0),
                      first_year=a.get("_first_year", career_start_year(a)), field_share=round(share, 2),
                      field_themes=self._field_themes(a),
                      top_topics=[t.get("display_name") for t in (a.get("topics") or [])[:5]])
        p.field_works_weighted = round(float(wfw), 2)
        p.field_works_estimated = bool(est)
        p.field_share_weighted = round(share_w, 3)
        p.institution_source = note
        p.recent_works = self._recent_works(a)
        p.found_by = " + ".join(k for k in FOUND_ORDER if k in found)
        p.rank, p.rank_source = seniority("", p.h_index, p.first_year, p.works_count)
        p.fit, themes = fit_score(p.top_topics, self.fit_compiled)
        p.fit_themes = "; ".join(themes[:4])
        core = self.journals.get(cc, True)
        p._window_works = int(self._window_works(a) * (self.core_share.get(cc, 1.0) if core else 1.0))
        return p

    def _discover(self, i: int, n: int, group: str, cc: str, cap: int) -> list[Professor]:
        cfg = self.cfg
        y0, y1 = int(cfg["from_year"]), int(cfg["to_year"])
        core = self.journals.get(cc, cfg.get("core_journals_only", True) is not False)
        nb = len(self.batches)
        counts: dict[str, list[int]] = {}
        found: dict[str, set] = defaultdict(set)
        st = self.country_stats.setdefault(cc, {"country": countries.name(cc)})
        st.update(cap=cap, complete=True, pages=0, institution_lists=0, profiles=0, group=group,
                  journals="core" if core else "all")
        for b, (tids, _w) in enumerate(self.batches):
            groups, ok, pages = self.oa.author_groups(tids, y0, y1, core, country=cc, max_pages=self.max_pages)
            st["pages"] += pages
            st["complete"] = st["complete"] and ok
            for aid, (_name, c) in groups.items():
                counts.setdefault(aid, [0] * nb)[b] += c
                found[aid].add("country list")
        if self._use_institutions(st["complete"]):
            insts = self._field_institutions(cc, core)
            for _name, ids in insts:
                for b, (tids, _w) in enumerate(self.batches):
                    groups, _ok, pages = self.oa.author_groups(tids, y0, y1, core, institutions=ids,
                                                               max_pages=self.max_pages)
                    st["pages"] += pages
                    for aid, (_n, c) in groups.items():
                        row = counts.setdefault(aid, [0] * nb)
                        row[b] = max(row[b], c)
                        found[aid].add("institution list")
            st["institution_lists"] = len(insts)
        profile_ids: set[str] = set()
        if self.profiles_on:
            for tids, _w in self.batches:
                recs, _ok, pages = self.oa.profile_authors(tids, cc, self.profile_min_works, self.max_pages)
                st["pages"] += pages
                for a in recs:
                    aid = short_id(a.get("id"))
                    if aid and aid not in self.placed:
                        self.records.setdefault(aid, self._slim(a))
                        found[aid].add("author profiles")
                        profile_ids.add(aid)
            st["profiles"] = len(profile_ids)
        floor_fw = self.floors["field_works"]
        min_lookup = max(floor_fw, self.lookup_min)
        need = [aid for aid, row in counts.items()
                if aid not in self.placed and aid not in self.records and sum(row) >= min_lookup]
        for a in self.oa.iter_authors(need, batch=LOOKUP_BATCH):
            self.records[short_id(a.get("id"))] = self._slim(a)

        for aid in self.watch & (set(counts) | profile_ids):
            self._w(aid, f"{cc}: in the lists with {sum(counts.get(aid) or [0])} field works by country "
                         f"({', '.join(sorted(found[aid]))})")
        cands: list[Professor] = []
        placed = 0
        for aid in sorted(set(counts) | profile_ids):
            if aid in self.placed:
                self._w(aid, f"{cc}: already placed in an earlier country")
                continue
            a = self.records.get(aid)
            if not a:
                self._w(aid, f"{cc}: no author record" + (f" (not looked up: fewer than {min_lookup:g} field papers "
                                                         "and no author profile)" if min_lookup > 1 else ""))
                continue
            inst, note = self._place(a, cc)
            if not inst:
                if aid in self.watch:
                    self._w(aid, self._why_not_placed(a, cc))
                continue
            self.placed.add(aid)
            placed += 1
            row = counts.get(aid)
            if row and sum(row):
                fw = sum(row)
                wfw = sum(c * w for c, (_t, w) in zip(row, self.batches))
                est = False
            else:
                fw, wfw = self._profile_estimate(a, core, cc)
                est = True
            share = self._field_share(a)
            h = int((a.get("summary_stats") or {}).get("h_index") or 0)
            if fw < floor_fw or share < self.floors["field_share"] or h < self.floors["h_index"]:
                self._w(aid, f"{cc}: below a floor (field works {fw}, share {share:.2f}, h-index {h})")
                continue
            p = self._make(aid, a, inst, note, group, cc, fw, wfw, est, share, self._field_share_weighted(a),
                           found[aid])
            self._score(p)
            cands.append(p)
        self._prune_records()
        cands.sort(key=score_order)
        keep = cands if cap <= 0 else cands[: max(self.enrich_count(cap), int(math.ceil(cap * 1.5)))]
        for pos, p in enumerate(cands, 1):
            if p.openalex_id in self.watch:
                self._w(p.openalex_id, f"{cc}: placed at {p.institution}, first score {p.supervisor_score} "
                                       f"(#{pos} of {len(cands)}){'' if pos <= len(keep) else ', not kept'}")
        st.update(authors_in_lists=len(set(counts) | profile_ids), placed=placed, passed=len(cands), kept=len(keep))
        by = defaultdict(int)
        for p in cands:
            for k in p.found_by.split(" + "):
                by[k] += 1
        st["found_by"] = dict(by)
        self.log(f"[{i}/{n}] {countries.name(cc)}: {st['authors_in_lists']:,} authors in the lists"
                 + ("" if st["complete"] else " (not every page read)")
                 + f", {placed:,} placed here, {len(cands):,} pass the floors"
                 + (f", best {len(keep):,} kept" if len(keep) < len(cands) else "")
                 + f"; journals: {st['journals']}"
                 + (f"; {st['institution_lists']} institution lists" if st["institution_lists"] else ""))
        return keep

    def _prune_records(self):
        """Keep only author records that a country scanned later can still use."""
        if not self.pending:
            self.records.clear()
            return
        y1 = int(self.cfg["to_year"])
        keep = {}
        for aid, a in self.records.items():
            if aid in self.placed:
                continue
            lki = {i.get("country_code") for i in a.get("last_known_institutions") or []}
            if lki & self.pending:
                keep[aid] = a
            elif not (lki & self.planned) and any(
                    (af.get("institution") or {}).get("country_code") in self.pending
                    and any(y >= y1 - 1 for y in af.get("years") or []) for af in a.get("affiliations") or []):
                keep[aid] = a
        self.records = keep

    # ------------------------------------------------------------------ 5. details
    def _paper_groups(self, todo: list[Professor]) -> list[list[Professor]]:
        groups, cur, load = [], [], 0
        for p in sorted(todo, key=lambda p: getattr(p, "_window_works", 0)):
            n = max(1, getattr(p, "_window_works", 0))
            if cur and (len(cur) >= PAPER_GROUP_AUTHORS or load + n > PAPER_GROUP_WORKS):
                groups.append(cur)
                cur, load = [], 0
            cur.append(p)
            load += n
        if cur:
            groups.append(cur)
        return groups

    def _apply_papers(self, p: Professor, works: list[dict]):
        fieldw = [w for w in works if short_id((w.get("primary_topic") or {}).get("id")) in self.topic_set]
        fw = len(fieldw)
        wfw = sum(self.weight.get(short_id((w.get("primary_topic") or {}).get("id")), 1.0) for w in fieldw)
        if p.field_works_estimated or fw >= p.field_works:
            p.field_works, p.field_works_weighted = fw, round(wfw, 2)
            p.field_works_estimated = False
        if fieldw:
            p.key_paper = _paper(max(fieldw, key=lambda w: (w.get("cited_by_count") or 0, publication_order(w))))
            if (self.cfg.get("enrich") or {}).get("latest_paper", True):
                p.latest_paper = _paper(max(fieldw, key=publication_order))
        titles = [w.get("display_name") or "" for w in fieldw] or p.top_topics
        p.fit, themes = fit_score(titles, self.fit_compiled)
        p.fit_themes = "; ".join(themes[:4])
        p._papers_read = True

    def _enrich(self, kept: dict[str, list[Professor]]):
        cfg = self.cfg
        en = cfg.get("enrich") or {}
        y0, y1 = int(cfg["from_year"]), int(cfg["to_year"])
        todo = {cc: lst[: self.enrich_count(self.country_stats[cc]["cap"])] for cc, lst in kept.items()}
        total = sum(len(v) for v in todo.values())
        if en.get("key_papers", True) and not self.budget_hit and total:
            groups = sum(len(self._paper_groups(v)) for v in todo.values())
            self.log(f"Reading the field papers of {total:,} researchers (each country's best-scored), "
                     f"{groups:,} queries")
            one_by_one = False
            try:
                for cc, lst in todo.items():
                    core = self.journals.get(cc, True)
                    for grp in self._paper_groups(lst):
                        ids = [p.openalex_id for p in grp]
                        heavy, ok, works = False, True, []
                        if not one_by_one:
                            pages = math.ceil(sum(max(1, getattr(p, "_window_works", 0)) for p in grp) / 100) + 3
                            works, ok, heavy = self.oa.works_of_authors(ids, y0, y1, core,
                                                                        max_pages=min(20, max(5, pages)),
                                                                        max_authors_per_work=PAPER_MAX_AUTHORS)
                        if heavy and not one_by_one:
                            one_by_one = True
                            self.log("  papers in this field have many authors each: reading papers one person "
                                     "at a time from here on (one request per person)")
                        if one_by_one:
                            for p in grp:
                                mine, answered = self.oa.works_of_author(p.openalex_id, y0, y1, core)
                                if answered:
                                    self._apply_papers(p, mine)
                            continue
                        if not works and not ok:
                            continue            # OpenAlex gave no answer: keep the counts from the lists
                        mine = defaultdict(list)
                        wanted = set(ids)
                        for w in works:
                            for aid in {short_id((au.get("author") or {}).get("id")) for au in w.get("authorships") or []}:
                                if aid in wanted:
                                    mine[aid].append(w)
                        for p in grp:
                            self._apply_papers(p, mine.get(p.openalex_id, []))
            except BudgetExhausted as exc:
                self._stopped(exc)
        if en.get("orcid", True):
            people = [p for lst in todo.values() for p in lst if p.orcid]
            self.log(f"ORCID records to read: {len(people):,}")
            for k, p in enumerate(people, 1):
                s = self.orcid.summary(p.orcid)
                cur = s.get("current") or {}
                p.role_title = cur.get("role", "")
                p.department = cur.get("department", "")
                p.role_org = cur.get("organization", "")
                li = linkedin_from_links(s.get("links", []))
                if li:
                    p.linkedin_url, p.linkedin_source = li, "ORCID (self-declared)"
                hp = homepage_from_links(s.get("links", []))
                if hp:
                    p.website = hp
                if k % 200 == 0:
                    self.log(f"  ORCID {k:,}/{len(people):,}")
        for lst in todo.values():
            for p in lst:
                p.details_read = bool(getattr(p, "_papers_read", False) or en.get("orcid", True))

    # ------------------------------------------------------------------ 6. final list
    def _finalise(self, kept: dict[str, list[Professor]]) -> list[Professor]:
        shown_all = []
        for cc, lst in kept.items():
            st = self.country_stats[cc]
            cap = st["cap"]
            final, excluded, dropped = [], 0, 0
            for p in lst:
                p.rank, p.rank_source = seniority(p.role_title, p.h_index, p.first_year, p.works_count)
                if p.rank_source == "ORCID role title" and p.rank in self.excluded:
                    excluded += 1
                    self._w(p.openalex_id, f"{cc}: removed, ORCID rank {p.rank}")
                    continue
                if getattr(p, "_papers_read", False) and p.field_works < self.floors["field_works"]:
                    dropped += 1
                    self._w(p.openalex_id, f"{cc}: removed, no field papers once the papers were read")
                    continue
                self._score(p)
                final.append(p)
            final.sort(key=score_order)
            if cap > 0:
                read = [p for p in final if p.details_read]
                final = sorted((read + [p for p in final if not p.details_read])[:cap], key=score_order)
            for pos, p in enumerate(final, 1):
                self._w(p.openalex_id, f"{cc}: listed #{pos} of {len(final)}, score {p.supervisor_score}")
            st.update(excluded=excluded, dropped_after_papers=dropped, shown=len(final),
                      passed_final=st.get("passed", 0) - excluded - dropped)
            self.log(f"{countries.name(cc)}: {len(final):,} listed"
                     + (f" (cap {cap})" if cap > 0 else " (no cap)")
                     + f" of {st.get('passed', 0):,} who passed the floors"
                     + (f"; {excluded} removed by an ORCID rank in exclude_ranks" if excluded else "")
                     + (f"; {dropped} without field papers once their papers were read" if dropped else ""))
            shown_all.extend(final)
        return shown_all

    def _decorate(self, people: list[Professor]):
        cfg = self.cfg
        try:
            insts = self.oa.institutions(sorted({p.institution_id for p in people}))
        except BudgetExhausted as exc:
            self._stopped(exc)
            insts = {}
        for p in people:
            inst = insts.get(p.institution_id) or {}
            p.city = ((inst.get("geo") or {}).get("city")) or ""
            p.institution_homepage = inst.get("homepage_url") or ""

        detailed = [p for p in people if p.details_read]
        if (cfg.get("enrich") or {}).get("wikidata", True) and detailed:
            wd = self.wikidata.lookup([p.orcid for p in detailed], [p.openalex_id for p in detailed])
            for p in detailed:
                rec = wd.get(p.orcid) or wd.get(p.openalex_id) or {}
                if rec.get("linkedin") and not p.linkedin_url:
                    p.linkedin_url, p.linkedin_source = rec["linkedin"], "Wikidata"
                if rec.get("scholar"):
                    p.scholar_url, p.scholar_source = rec["scholar"], "Wikidata"
                if rec.get("website") and not p.website:
                    p.website = rec["website"]

        if self.search.enabled:
            order = sorted([p for p in detailed if not p.linkedin_url], key=score_order)
            for p in order:
                url, conf = self.search.find(p.name, p.institution)
                if url:
                    p.linkedin_url = url
                    p.linkedin_source = f"Web search match ({conf}), please check"
                if self.search.used >= self.search.max_queries:
                    break

        known = load_known(cfg["known_contacts_file"])
        track = bool(cfg.get("track_new", True))
        seen_path = Path(cfg["cache_dir"]) / "seen_professors.json"
        seen = json.loads(seen_path.read_text(encoding="utf-8")) if track and seen_path.exists() else {}
        today = date.today().isoformat()
        for p in people:
            p.linkedin_search = linkedin_search_url(p.name, p.institution)
            p.google_linkedin = google_linkedin_url(p.name, p.institution)
            if not p.linkedin_url:
                p.linkedin_source = "Search link (not verified)"
            if not p.scholar_url:
                p.scholar_url, p.scholar_source = scholar_search_url(p.name, p.institution), "Search link"
            if not p.website:
                p.website = p.institution_homepage
            p.known = "Yes" if is_known(p, known) else ""
            if track:
                first = seen.get(p.openalex_id)
                if not first:
                    seen[p.openalex_id] = today
                    p.new = "Yes" if seen_path.exists() else ""
                elif first == today:
                    p.new = "Yes"
        if track:
            seen_path.parent.mkdir(parents=True, exist_ok=True)
            seen_path.write_text(json.dumps(seen), encoding="utf-8")

    # ------------------------------------------------------------------ main
    def estimate(self, only_countries: list[str] | None = None) -> dict:
        """The cost estimate alone (the journal counts it needs cost a few cents of a cent)."""
        plan = self.country_plan(only_countries)
        self.planned = {cc for _g, cc, _c in plan}
        if plan:
            self._prepare(plan)
        return {**self.cost_estimate, "countries": len(plan),
                "budget_left": self.http.openalex_remaining_usd,
                "journals": {cc: ("core" if v else "all") for cc, v in self.journals.items()}}

    def run(self, only_countries: list[str] | None = None) -> list[Professor]:
        plan = self.country_plan(only_countries)
        self.log(f"Countries to scan: {len(plan)}; topics: {len(self.topic_ids)} in {len(self.batches)} batches"
                 + (" (weighted)" if self.weighted else ""))
        if not self.oa.api_key:
            self.log("No OpenAlex key: each topic batch gives only its first page (the 200 most active authors "
                     "per country). With a free key every page is read.")
        if not plan:
            return []
        self.planned = {cc for _g, cc, _c in plan}
        try:
            return self._run(plan)
        finally:
            if self.watch and self.cfg.get("watch_file"):
                Path(self.cfg["watch_file"]).write_text(
                    json.dumps({a: self.watch_log.get(a, []) for a in sorted(self.watch)}, ensure_ascii=False,
                               indent=1), encoding="utf-8")

    def _run(self, plan) -> list[Professor]:
        self._prepare(plan)
        kept: dict[str, list[Professor]] = {}
        for i, (group, cc, cap) in enumerate(plan, 1):
            if self.budget_hit:
                break
            self.pending = {c for _g, c, _cap in plan[i:]}
            try:
                kept[cc] = self._discover(i, len(plan), group, cc, cap)
            except BudgetExhausted as exc:
                self._stopped(exc)
                break
        self.records.clear()
        if not any(kept.values()):
            return []
        self._enrich(kept)
        people = self._finalise(kept)
        self._decorate(people)
        spent = float(self.http.stats.get("openalex_cost_usd", 0) or 0)
        est = (self.cost_estimate.get("usd") or {}).get("total")
        if est is not None:
            self.log(f"OpenAlex cost so far ${spent:.4f} (estimated up to ${est:.2f} before cached answers)")
        if self.budget_hit:
            self.notes.append("The OpenAlex budget ran out during this run, so some countries or papers are "
                              "missing. Run again (tomorrow for the daily budget): everything already fetched is "
                              "cached and costs nothing the second time.")
        return order_people(people)


def _paper(w: dict) -> dict:
    src = ((w.get("primary_location") or {}).get("source") or {}).get("display_name") or ""
    return {"title": w.get("display_name") or "", "year": w.get("publication_year"),
            "cites": w.get("cited_by_count") or 0, "venue": src,
            "url": w.get("doi") or w.get("id") or ""}


def load_known(path) -> dict:
    out = {"names": set(), "ids": set()}
    path = Path(path)
    if not path.exists():
        return out
    with path.open(encoding="utf-8-sig", newline="") as fh:
        for row in csv.DictReader(fh):
            for k, v in row.items():
                v = (v or "").strip()
                if not v:
                    continue
                if (k or "").lower() in ("orcid", "openalex_id", "id"):
                    out["ids"].add(v.rstrip("/").split("/")[-1])
                elif (k or "").lower() == "name":
                    toks = name_tokens(v)
                    if toks:
                        out["names"].add((toks[0], toks[-1]))
    return out


def is_known(p: Professor, known: dict) -> bool:
    if p.openalex_id in known["ids"] or (p.orcid and p.orcid in known["ids"]):
        return True
    toks = name_tokens(p.name)
    return bool(toks) and (toks[0], toks[-1]) in known["names"]


def to_dicts(people: list[Professor]) -> list[dict]:
    return [asdict(p) for p in people]
