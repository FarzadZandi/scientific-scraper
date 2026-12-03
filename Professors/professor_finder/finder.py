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
   one costs points. Topic weights and tiers (topic_weights) count in the score (core topics in full,
   adjacent and subfield topics little); floors and targets use plain counts.
5. Details for each country's best-scored candidates (enrich_per_country): their papers in the window,
   read with one date-sorted query per group of up to 10 authors and filtered locally (exact field-paper
   count, key paper, latest field paper, fit), and ORCID (role title, links). A rank removes a person only
   when ORCID states it and it is in exclude_ranks; an estimated rank in that list lowers the score instead.
   In fields where papers have many authors (median of at least lead_author.min_mean_authors authors per paper among
   the people read in a country), the last author is usually the head of the group: an estimated rank becomes
   "Likely professor (est.)" when the person is last author on at least lead_author.min_last_share of at least
   lead_author.min_papers papers (with their author lists). An ORCID role title such as "group leader", "head of
   department" or "director" counts as a leadership role.
6. Final score, sort; the main list per country (score >= min_supervisor_score, at most max_per_country,
   0 = no cap), the next band for the sheet "More candidates" (more_candidates), then institution
   details, Wikidata and links for the rows shown.
   Broad fields: when even the 90th percentile of a country's candidates has less than broad_field_share.below of
   their topics in the field (lab sciences spread over many topics), full marks for field share start at that
   percentile (never below broad_field_share.floor) instead of supervisor_score.field_share_full.
Placement never uses an international federation, society or association (for example the International
Pharmaceutical Federation): a person's country comes from their own institutions.
Also at: every other institution in the same country on the person's papers of the last three years (OpenAlex
affiliations), e.g. a Helmholtz institute next to the university that OpenAlex gives as the main one. The person stays
one row; coverage counts them for those institutions too.
Institution reserve (large fields): when the lists are full, each institution's best people (institution_reserve:
per_university, per_institute; score at least more_candidates.min_score) are read and kept on "More candidates" even
beyond its cap, so a big field does not hide whole institutions. Small fields, whose lists are not full, are unchanged.
"""
from __future__ import annotations

import csv
import json
import math
import re
import sqlite3
from collections import defaultdict
from dataclasses import dataclass, field, fields, asdict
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
EST_PROFILES_PER_WORK = 2.0     # author-profile records per field work in all journals (summed over batches)
EST_WORKS_PER_PERSON = {True: 20, False: 30}  # papers read per person (all their papers in the window, any topic)
EST_INSTITUTION_PAGES = 1.2     # pages per institution list and topic batch
EST_PROFILES_PER_MIN_WORK = 0.09   # share of profile records lost per step of author_profiles_min_works above 3
# (calibrated on the benchmark runs of 30 Nov 2026, from the cached requests of each run)
ONE_DAY_SHARE = 0.9             # one-day mode aims at an estimate below this share of the daily allowance
PRICE_USD = 0.0001              # one list, filter or group_by page
DAILY_ALLOWANCE_USD = 1.0       # free OpenAlex allowance per day with a free key
PAPER_GROUP_AUTHORS = 10        # authors per paper query: OpenAlex slows OR-lists of more than 10 values
PAPER_GROUP_WORKS = 1200        # expected papers per paper query (12 pages of 100)
PAPER_MAX_AUTHORS = 25          # mean authors per paper above which papers are read one person at a time
LEAD_DEFAULTS = {"use": "auto", "min_papers": 5, "min_last_share": 0.35, "min_mean_authors": 5.0}
BROAD_SHARE_DEFAULTS = {"use": "auto", "below": 0.35, "floor": 0.2, "min_people": 30}
RESERVE_DEFAULTS = {"use": "auto", "per_university": 3, "per_institute": 2}
RESERVE_NOTE = "kept for its institution (institution_reserve)"
# International federations, societies and associations: their address says nothing about where a member works
INTERNATIONAL_BODY = re.compile(r"\b(international|world|global|european|internationale|europaische|europeenne)\b.*"
                                r"\b(federation|society|association|union|alliance|council|network|consortium|"
                                r"federacion|federazione|vereinigung|gesellschaft|societe)\b|"
                                r"\bfederation (internationale|international)\b")
NOT_A_BODY = re.compile(r"universit|institut|hospital|klinik|clinic|college|school|laborator|research cent|"
                        r"\bcentre\b|\bcenter\b|academy of sciences")
# ORCID role titles of research leaders that the role rules of scoring.py do not class as leadership
LEADER_ROLE = re.compile(r"group lead|team lead|lab(oratory)? (head|lead)|head of (the )?(research |junior )?(lab|"
                         r"laboratory|group|department|division|unit|section|institute|research)|principal investigator|"
                         r"\bpi\b|(forschungs|arbeits|nachwuchs)?gruppenleit|abteilungsleit|institutsleit|"
                         r"\bdirect(or|eur|rice)\b|\bdirektor")
NOT_RESEARCH_LEAD = re.compile(r"administrat|finance|human resource|personnel|communication|press|marketing|"
                               r"\bit\b|office|library|facility manag|operations|verwaltung")


def is_international_body(inst: dict) -> bool:
    """An international federation, society or association (not a university, institute or hospital)."""
    name = fold((inst or {}).get("display_name") or "")
    return bool(INTERNATIONAL_BODY.search(name)) and not NOT_A_BODY.search(name)


def research_leader(role_title: str) -> bool:
    t = fold(role_title or "")
    return bool(t.strip()) and bool(LEADER_ROLE.search(t)) and not NOT_RESEARCH_LEAD.search(t)


def _quantile(values, q: float) -> float:
    v = sorted(values)
    if not v:
        return 0.0
    return v[min(len(v) - 1, max(0, int(round(q * (len(v) - 1)))))]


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
    list_band: str = ""             # "" = main list; "More candidates" = the next band (own sheet)
    # from the website step (coverage.py merges Web_complement_*.json into the workbook)
    web_title: str = ""             # the title on the institution's own page, e.g. "Professor (Prof. Dr.)"
    web_evidence: str = ""          # that page
    web_confidence: str = ""        # high, medium or low
    scored: bool = True             # False: found on a website, no Supervisor score (not on the finder's lists)
    # author positions on the person's papers in the window (read with their author lists)
    papers_with_authors: int = 0
    last_author_papers: int = 0
    mean_authors: float = 0.0
    also_at: list = field(default_factory=list)     # other institutions in the country on papers of the last 3 years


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
        rel = cfg.get("fit_related_weight", scoring.RELATED_FIT_WEIGHT)
        self.fit_compiled = compile_fit(cfg.get("fit_terms") or {}, cfg.get("field_profile"),
                                        None if rel is None else float(rel))
        self.score_cfg = scoring.score_settings(cfg)
        self._init_score_weights(cfg.get("topic_tier") or {})
        self.targets = {k: float(cfg.get(k) or 0) for k in ("min_field_works", "min_field_share", "min_h_index")}
        self.floors = {"field_works": float(cfg.get("floor_field_works", 1) or 0),
                       "field_share": float(cfg.get("floor_field_share", 0) or 0),
                       "h_index": float(cfg.get("floor_h_index", 0) or 0)}
        self.excluded = set(cfg.get("exclude_ranks") or [])
        self.min_score = float(cfg.get("min_supervisor_score", 50) or 0)
        mc = cfg.get("more_candidates") or {}
        self.more_min = float(mc.get("min_score", 35) or 0)
        self.more_max = max(0, int(mc.get("max_per_country", 1000) or 0))
        self.more: list[Professor] = []
        disc = {**DISCOVERY_DEFAULTS, **(cfg.get("discovery") or {})}
        self.max_pages = max(0, int(disc.get("max_pages_per_batch") or 0))
        self.profiles_on = bool(disc.get("author_profiles", True))
        self.profile_min_works = max(0, int(disc.get("author_profiles_min_works") or 0))
        self.inst_mode = _mode(disc.get("institution_lists", "auto"))
        self.inst_per_country = max(1, int(disc.get("institutions_per_country") or 20))
        self.lookup_min = max(1, int(disc.get("lookup_min_field_works") or 1))
        # allowance_mode: one_day (default) leaves out the cheapest-to-lose parts so that a full Europe run
        # fits one day of the free OpenAlex allowance; full reads everything and may need a second day.
        mode = str(cfg.get("allowance_mode") or "one_day").strip().lower().replace("-", "_").replace(" ", "_")
        self.one_day = mode not in ("full", "all")
        self.allowance_mode = "one_day" if self.one_day else "full"
        if self.one_day:
            self.lookup_min = max(2, self.lookup_min)
            self.profile_min_works = max(5, self.profile_min_works)
        self.below: list[dict] = []     # everyone who passed the floors but is on neither sheet
        lead = {**LEAD_DEFAULTS, **(cfg.get("lead_author") or {})}
        self.lead_mode = _mode(lead.get("use", "auto"))
        self.lead = {k: float(lead.get(k) if lead.get(k) is not None else LEAD_DEFAULTS[k])
                     for k in ("min_papers", "min_last_share", "min_mean_authors")}
        broad = {**BROAD_SHARE_DEFAULTS, **(cfg.get("broad_field_share") or {})}
        self.broad_mode = _mode(broad.get("use", "auto"))
        self.broad = {k: float(broad.get(k) if broad.get(k) is not None else BROAD_SHARE_DEFAULTS[k])
                      for k in ("below", "floor", "min_people")}
        self._cc_score_cfg: dict[str, dict] = {}
        res_cfg = {**RESERVE_DEFAULTS, **(cfg.get("institution_reserve") or {})}
        self.reserve_mode = _mode(res_cfg.get("use", "auto"))
        self.reserve = {"University": max(0, int(res_cfg.get("per_university") or 0)),
                        "other": max(0, int(res_cfg.get("per_institute") or 0))}
        # one-day mode: the author lists of topic batches that hold only adjacent or subfield topics are
        # not read (people who publish only there have no core-topic paper and score low)
        self.list_on = [not (self.one_day and self.tiered and bp[0] == 0) for bp in self.batch_parts]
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
        """How many of a country's best-scored candidates get their papers read."""
        v = self.cfg.get("enrich_per_country", "auto")
        if str(v).strip().lower() in ("auto", "", "none"):
            if cap <= 0:
                return 300
            return cap if self.one_day else int(math.ceil(cap * 1.2)) + 10
        return max(0, int(v))

    def orcid_count(self, cap: int) -> int:
        """How many of a country's best-scored candidates get ORCID read (free): auto = everyone who can
        reach the main sheet or 'More candidates'."""
        v = (self.cfg.get("enrich") or {}).get("orcid_per_country", "auto")
        if str(v).strip().lower() in ("auto", "", "none"):
            return self.enrich_count(cap) + (self.more_max if cap > 0 else 0)
        return max(0, int(v))

    def keep_count(self, cap: int) -> int:
        """Candidates per country kept as full records after discovery (the rest go below the line)."""
        if cap <= 0:
            return 0
        return max(self.orcid_count(cap), self.enrich_count(cap), int(math.ceil(cap * 1.5)) + self.more_max)

    def _below_row(self, p: Professor, why: str) -> dict:
        return {"country_code": p.country_code, "country": p.country, "name": p.name, "openalex_id": p.openalex_id,
                "orcid": p.orcid, "institution": p.institution, "institution_id": p.institution_id,
                "supervisor_score": p.supervisor_score, "field_works": p.field_works, "h_index": p.h_index,
                "rank": p.rank, "found_by": p.found_by, "why_below": why}

    # ------------------------------------------------------------------ helpers
    def _field_share(self, author: dict) -> float:
        total = hit = 0
        for t in author.get("topics") or []:
            c = int(t.get("count") or 0)
            total += c
            if short_id(t.get("id")) in self.topic_set:
                hit += c
        return hit / total if total else 0.0

    def _init_score_weights(self, tiers: dict):
        """Score weight per topic: its weight ** topic_weight_power, times adjacent_factor or subfield_factor
        for those tiers (core and hand-picked topics count in full). Per topic batch: the share of core
        topics and the mean score weight of its core and of its other topics."""
        s = self.score_cfg
        mult = {"adjacent": s["adjacent_factor"], "subfield": s["subfield_factor"]}
        self.core_topic: dict[str, bool] = {}
        self.sw: dict[str, float] = {}
        for t in self.topic_ids:
            tier = str(tiers.get(t) or "core").strip().lower()
            self.core_topic[t] = tier not in mult
            self.sw[t] = self.weight.get(t, 1.0) ** s["topic_weight_power"] * mult.get(tier, 1.0)
        self.tiered = not all(self.core_topic.values())
        # author profiles: core topics only. A profile without a core topic scores low (tested: no main-list
        # row and no benchmark professor lost), and profile pages are the biggest part of the cost.
        core_ids = [t for t in self.topic_ids if self.core_topic[t]]
        self.profile_batches = (topic_batches(core_ids, self.weight or None, OpenAlex.TOPIC_CHUNK)
                                if self.tiered and core_ids else self.batches)
        self.batch_parts = []
        for tids, _w in self.batches:
            n = len(tids) or 1
            self.batch_parts.append((sum(1 for t in tids if self.core_topic.get(t, True)) / n,
                                     sum(self.sw.get(t, 1.0) for t in tids if self.core_topic.get(t, True)) / n,
                                     sum(self.sw.get(t, 1.0) for t in tids if not self.core_topic.get(t, True)) / n))

    def mode_text(self) -> str:
        """One plain sentence for the log and the workbook: which allowance mode ran and what it left out."""
        if not self.one_day:
            return ("Allowance mode: full. Every author list is read; a big run can need more than one day of "
                    "the free OpenAlex allowance and then stops cleanly; run it again the next day to finish "
                    "from the cache.")
        left = [f"authors with a single field paper in the author lists, unless their OpenAlex profile lists a "
                f"field topic (lookup_min_field_works {self.lookup_min})",
                f"author profiles with fewer than {self.profile_min_works} works in total",
                "the papers of people outside each country's best max_per_country (they keep the counts from "
                "the lists)"]
        off = sum(1 for on in self.list_on if not on)
        if off:
            left.append(f"the author lists of {off} of {len(self.list_on)} topic batches that hold only adjacent "
                        "or subfield topics (people who publish only there and have no core topic in their profile)")
        return ("Allowance mode: one day (to fit a full Europe run into one day of the free OpenAlex allowance). "
                "Left out: " + "; ".join(left) + ". Set allowance_mode: full to include them.")

    def _anchor_topics(self) -> list[str]:
        """With topic tiers: the core topics with the top weight (at most 10), the centre of the field."""
        if not self.tiered:
            return []
        core = [t for t in self.topic_ids if self.core_topic.get(t)]
        if not core:
            return []
        top = max(self.weight.get(t, 1.0) for t in core)
        return sorted((t for t in core if self.weight.get(t, 1.0) >= top - 0.05),
                      key=lambda t: (-self.weight.get(t, 1.0), t))[:10]

    def _weighted(self, core_fw: float, sw_core: float, sw_other: float) -> float:
        """Score-weighted value: related-topic work counts only no_core_factor for people with no core work."""
        nc = 1.0 if core_fw >= 0.5 or not self.tiered else self.score_cfg["no_core_factor"]
        return sw_core + nc * sw_other

    def _profile_parts(self, author: dict) -> tuple[float, float, float, float]:
        """Profile topic counts: (core field topics, score-weighted core, score-weighted other, all topics)."""
        total = core = swc = swo = 0.0
        for t in author.get("topics") or []:
            c = int(t.get("count") or 0)
            total += c
            tid = short_id(t.get("id"))
            if tid in self.topic_set:
                if self.core_topic.get(tid, True):
                    core += c
                    swc += c * self.sw.get(tid, 1.0)
                else:
                    swo += c * self.sw.get(tid, 1.0)
        return core, swc, swo, total

    def _field_share_weighted(self, author: dict, core_fw: float = 1.0) -> float:
        _c, swc, swo, total = self._profile_parts(author)
        return self._weighted(core_fw, swc, swo) / total if total else 0.0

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
        """(institution, note): where the person is listed when scanning `cc`, or (None, "").
        International federations and societies are left out: their country is not the person's."""
        lki = [i for i in a.get("last_known_institutions") or [] if i.get("country_code")
               and not is_international_body(i)]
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
                  and not is_international_body(af.get("institution"))
                  and any(y >= y1 - 1 for y in af.get("years") or [])]
        if not recent:
            return None, ""
        last = "; ".join(f"{i['display_name']} ({i['country_code']})" for i in lki[:2]) or "none"
        return self._best(recent, a), f"{RECENT_PLACEMENT} (last known: {last})"

    def _also_at(self, a: dict, cc: str, main_id: str) -> list[dict]:
        """Other institutions in the country on the person's papers of the last three years (no federations)."""
        y1 = int(self.cfg["to_year"])
        out, seen = [], {main_id}
        for af in a.get("affiliations") or []:
            i = af.get("institution") or {}
            iid = short_id(i.get("id"))
            if not iid or iid in seen or str(i.get("country_code") or "").upper() != cc:
                continue
            if not any(isinstance(y, int) and y >= y1 - 2 for y in af.get("years") or []) or is_international_body(i):
                continue
            seen.add(iid)
            out.append({"id": iid, "name": i.get("display_name") or "",
                        "type": TYPE_LABELS.get(i.get("type") or "", i.get("type") or "")})
        return out[:6]

    def reserve_k(self, inst_type: str) -> int:
        """How many of an institution's best people the institution reserve keeps (0: companies and the like)."""
        if inst_type == "University":
            return self.reserve["University"]
        if inst_type in ("Research institute", "Research institute / non-profit", "Healthcare", "Government"):
            return self.reserve["other"]
        return 0

    def _reserved(self, people: list, taken: set) -> list:
        """Each institution's best people (by score, at least more_candidates.min_score) who are not in `taken`."""
        if self.reserve_mode == "never":
            return []
        by_inst = defaultdict(list)
        for p in people:
            if p.institution_id and p.supervisor_score >= self.more_min:
                by_inst[p.institution_id].append(p)
        out = []
        for lst in by_inst.values():
            lst.sort(key=score_order)
            for p in lst[:self.reserve_k(lst[0].institution_type)]:
                if id(p) not in taken:
                    out.append(p)
        return sorted(out, key=score_order)

    def _window_works(self, a: dict) -> int:
        y0, y1 = int(self.cfg["from_year"]), int(self.cfg["to_year"])
        return sum(c["works_count"] for c in a.get("counts_by_year") or [] if y0 <= c["year"] <= y1)

    def _recent_works(self, a: dict) -> int:
        y1 = int(self.cfg["to_year"])
        return sum(c["works_count"] for c in a.get("counts_by_year") or [] if y1 - 2 <= c["year"] <= y1)

    def _profile_estimate(self, a: dict, core: bool, cc: str) -> tuple[int, float, float, float]:
        """Field papers in the window for a person found only through the author profile: the profile's
        field-topic counts (all years, all journals) scaled to the window. The count passes the floor when
        the profile shows field work in the window; the weighted value for the score is also scaled, with
        core journals, to the country's share of field works in core journals. Reading the person's papers
        replaces both with exact counts. Returns (count, core-topic count, score-weighted core, other)."""
        fw = 0.0
        cf, swc, swo, _total = self._profile_parts(a)
        for t in a.get("topics") or []:
            if short_id(t.get("id")) in self.topic_set:
                fw += int(t.get("count") or 0)
        works = int(a.get("works_count") or 0)
        f = min(1.0, self._window_works(a) / works) if works else 0.0
        fw, cf, swc, swo = fw * f, cf * f, swc * f, swo * f
        if core:
            swc, swo = swc * self.core_share.get(cc, 1.0), swo * self.core_share.get(cc, 1.0)
        return (max(1, int(fw + 0.5)) if fw >= 0.5 else 0), cf, swc, swo

    def _score(self, p: Professor):
        x = {"wfw": p.field_works_weighted, "fw": p.field_works, "estimated": p.field_works_estimated,
             "weighted": self.weighted, "share": p.field_share, "share_w": p.field_share_weighted,
             "fit": p.fit, "has_fit": bool(self.fit_compiled), "rank": p.rank, "rank_source": p.rank_source,
             "role_class": self._role_class(p.role_title),
             "inst_type": RAW_TYPE.get(p.institution_type, p.institution_type), "inst_name": p.institution,
             "h": p.h_index, "recent": p.recent_works, "recent_years": self.recent_label,
             "targets": self.targets, "excluded": self.excluded, "institution_note": p.institution_source,
             "papers_none": getattr(p, "_papers_none", False),
             "no_core": self.tiered and getattr(p, "_core_fw", 1.0) < 0.5}
        p.supervisor_score, p.score_parts, penalties = scoring.supervisor_score(
            x, self._cc_score_cfg.get(p.country_code, self.score_cfg))
        p.why_listed = scoring.why_listed(x, penalties)
        if p.also_at:
            p.why_listed += "; also at " + ", ".join(i["name"] for i in p.also_at[:3]) + f" (papers {self.recent_label})"

    @staticmethod
    def _role_class(role_title: str) -> str:
        """The role class of an ORCID role title; research leaders (group leader, head of department, director)
        count as leadership even where the role rules see 'researcher' or nothing."""
        if not role_title:
            return ""
        c = classify_role(role_title)
        if c in ("Other (see role title)", "Postdoc / researcher", "") and research_leader(role_title):
            return "Leadership / other"
        return c

    def _lead_author_check(self, cc: str, lst: list) -> bool:
        """Is this a field where the last author leads the group? The median number of authors per paper among
        the people whose papers were read with their author lists (lead_author.use: auto, always, never)."""
        if self.lead_mode == "never":
            return False
        read = [p.mean_authors for p in lst if p.papers_with_authors >= 3]
        med = _quantile(read, 0.5) if read else 0.0
        self.country_stats.setdefault(cc, {})["median_authors_per_paper"] = round(med, 1)
        if self.lead_mode == "always":
            return True
        return len(read) >= 10 and med >= self.lead["min_mean_authors"]

    def _apply_lead_author(self, p: Professor) -> bool:
        """An estimated rank becomes "Likely professor (est.)" for a frequent last author (lab fields)."""
        n, k = p.papers_with_authors, p.last_author_papers
        if p.rank_source == "ORCID role title" or n < self.lead["min_papers"] or k / n < self.lead["min_last_share"]:
            return False
        base, _sep, rest = (p.rank or "").partition(" | ")
        senior = scoring.ESTIMATE_LABELS["senior"]
        if base in (scoring.ESTIMATE_LABELS["junior"], scoring.ESTIMATE_LABELS["mid"],
                    scoring.ESTIMATE_LABELS["early"]):
            base = senior
        p.rank = " | ".join(x for x in (base, rest, f"last author on {k} of {n} papers") if x)
        return True

    def _broad_share(self, cc: str, lst: list):
        """Broad fields: full marks for field share at the country's 90th percentile when that is below
        broad_field_share.below (lab sciences spread over many topics)."""
        self._cc_score_cfg.pop(cc, None)
        if self.broad_mode == "never":
            return
        need = max(1.0, self.targets.get("min_field_works") or 0)
        shares = [p.field_share_weighted for p in lst if p.field_works >= need]
        if len(shares) < self.broad["min_people"]:
            return
        p90 = _quantile(shares, 0.9)
        st = self.country_stats.setdefault(cc, {})
        st["field_share_p90"] = round(p90, 3)
        full = self.score_cfg["field_share_full"]
        if self.broad_mode == "always" or p90 < self.broad["below"]:
            new = round(max(self.broad["floor"], min(full, p90)), 3)
            if new < full:
                self._cc_score_cfg[cc] = dict(self.score_cfg, field_share_full=new)
                st["field_share_full"] = new
                self.log(f"{countries.name(cc)}: the field is spread over many topics (90% of the candidates have less "
                         f"than {100 * p90:.0f}% of their topics in it), so field share earns full marks from "
                         f"{100 * new:.0f}% instead of {100 * full:.0f}% (broad_field_share)")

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
        # With expanded topics the journal choice looks at the field's anchor topics (the core topics with
        # the top weight): related topics often sit in core journals when the field itself does not.
        anchor = self._anchor_topics() if mode == "auto" else []
        anchor_core: dict = {}
        anchor_all: dict = {}
        if anchor and not self.budget_hit:
            try:
                anchor_core = self.oa.country_work_counts([(anchor, 1.0)], y0, y1, True)
                anchor_all = self.oa.country_work_counts([(anchor, 1.0)], y0, y1, False)
            except BudgetExhausted as exc:
                self._stopped(exc)
        thr = float(cfg.get("auto_core_min_share", 0.25) or 0)
        volumes = {}
        for _g, cc, _cap in plan:
            c = sum(core_counts.get(cc) or [0] * nb)
            a = sum(all_counts.get(cc) or [0] * nb)
            share = c / a if a else None
            decide = share
            if anchor and (anchor_all.get(cc) or [0])[0]:
                decide = (anchor_core.get(cc) or [0])[0] / anchor_all[cc][0]
            if mode == "auto":
                use_core = decide is None or decide >= thr
            else:
                use_core = bool(mode)
            self.journals[cc] = use_core
            self.core_share[cc] = share if share is not None else 1.0
            volumes[cc] = (core_counts if use_core else all_counts).get(cc) or [0] * nb
            st = self.country_stats.setdefault(cc, {"country": countries.name(cc)})
            st.update(journals="core" if use_core else "all", core_share=share, field_works=sum(volumes[cc]))
            if anchor:
                st["anchor_core_share"] = decide
        if mode == "auto":
            def pct(cc):
                v = self.country_stats[cc].get("anchor_core_share", self.country_stats[cc].get("core_share"))
                return f" ({100 * v:.0f}% core)" if v is not None else ""
            picks = ", ".join(f"{cc} {'core' if self.journals[cc] else 'all'}{pct(cc)}" for _g, cc, _c in plan)
            self.log(f"Journals (auto, core journals when they hold at least {100 * thr:.0f}% of the field's "
                     f"works" + (f" in its anchor topics {', '.join(anchor)}" if anchor else "") + f"): {picks}")
        self.cost_estimate = self._estimate(plan, volumes, {cc: all_counts.get(cc) or volumes[cc] for cc in volumes})
        e = self.cost_estimate["usd"]
        left = self.http.openalex_remaining_usd
        self.log(f"Estimated OpenAlex cost of this run: up to about ${e['total']:.2f} before cached answers "
                 f"(author lists ${e['lists']:.2f}, author records ${e['records']:.2f}, author profiles "
                 f"${e['profiles']:.2f}, papers ${e['papers']:.2f}, other ${e['other']:.2f})"
                 + (f"; budget left today ${left:.2f}" if left is not None else ""))
        if self.one_day and e["total"] > ONE_DAY_SHARE * (DAILY_ALLOWANCE_USD if self.oa.api_key else 0.1):
            self.log(f"One-day mode: this run is still estimated above {100 * ONE_DAY_SHARE:.0f}% of the daily "
                     "allowance; it stops cleanly when the allowance is used up and continues the next day.")
        if left is not None and e["total"] > left:
            self.log("This may be more than today's budget. The run stops cleanly when the budget runs out; "
                     "run it again tomorrow to finish from the cache.")

    def _estimate(self, plan, volumes, all_volumes: dict | None = None) -> dict:
        """Requests a run will make before cached answers, per part. Author profiles do not depend on the
        journals, so they are estimated from the field's works in all journals."""
        key = bool(self.oa.api_key)
        all_volumes = all_volumes or volumes
        req = {"lists": 2 * len(self.batches), "records": 0, "profiles": 0, "papers": 0, "other": 0}
        for _g, cc, cap in plan:
            w = [x for x, on in zip(volumes.get(cc) or [], self.list_on) if on]
            groups = [EST_AUTHORS_PER_WORK * x for x in w]
            if key:
                req["lists"] += sum(max(1, math.ceil(g / 200)) for g in groups)
            else:
                req["lists"] += len(groups)
                groups = [min(g, 200) for g in groups]
            if self.inst_mode == "always" or (self.inst_mode == "auto" and not key):
                req["lists"] += math.ceil(self.inst_per_country * len(w) * EST_INSTITUTION_PAGES)
            distinct = sum(groups) * (0.8 if len(groups) > 1 else 1.0)
            req["records"] += math.ceil(distinct * (0.4 if self.lookup_min > 1 else 1.0) / 100)
            if self.profiles_on:
                wa = [x * bp[0] for x, bp in zip(all_volumes.get(cc) or w, self.batch_parts)]   # core topics only
                fewer = max(0.5, 1 - EST_PROFILES_PER_MIN_WORK * max(0, self.profile_min_works - 3))
                req["profiles"] += (max(len(self.profile_batches),
                                        math.ceil(EST_PROFILES_PER_WORK * fewer * sum(wa) / 100))
                                    if key else len(self.profile_batches))
            cands = EST_PLACED_SHARE * distinct
            e = min(cands, self.enrich_count(cap))
            per_group = math.ceil(PAPER_GROUP_AUTHORS * EST_WORKS_PER_PERSON[self.journals.get(cc, True)] / 100)
            req["papers"] += math.ceil(e / PAPER_GROUP_AUTHORS) * max(1, per_group)
            req["other"] += math.ceil(min(cands, (cap + self.more_max) if cap else cands) / 100)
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
        p.also_at = self._also_at(a, cc, p.institution_id)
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
            if not self.list_on[b]:
                continue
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
                    if not self.list_on[b]:
                        continue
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
            for tids, _w in self.profile_batches:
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
                cf = sum(c * bp[0] for c, bp in zip(row, self.batch_parts))
                swc = sum(c * bp[1] for c, bp in zip(row, self.batch_parts))
                swo = sum(c * bp[2] for c, bp in zip(row, self.batch_parts))
                est = False
            else:
                fw, cf, swc, swo = self._profile_estimate(a, core, cc)
                est = True
            wfw = self._weighted(cf, swc, swo)
            share = self._field_share(a)
            h = int((a.get("summary_stats") or {}).get("h_index") or 0)
            if fw < floor_fw or share < self.floors["field_share"] or h < self.floors["h_index"]:
                self._w(aid, f"{cc}: below a floor (field works {fw}, share {share:.2f}, h-index {h})")
                continue
            p = self._make(aid, a, inst, note, group, cc, fw, wfw, est, share, self._field_share_weighted(a, cf),
                           found[aid])
            p._core_fw = cf
            p._prof_parts = self._profile_parts(a)[1:]
            p._batch_counts = list(row) if row and sum(row) else None
            self._score(p)
            cands.append(p)
        self._prune_records()
        cands.sort(key=score_order)
        n_keep = self.keep_count(cap)
        keep = cands if not n_keep else cands[:n_keep]
        if len(keep) < len(cands) and self.more_max and self.reserve_mode != "never":
            extra = self._reserved(cands, {id(p) for p in keep})
            for p in extra:
                p._reserved = True
            if extra:
                keep = sorted(keep + extra, key=score_order)
                st["reserved_kept"] = len(extra)
        for pos, p in enumerate(cands, 1):
            if p.openalex_id in self.watch:
                self._w(p.openalex_id, f"{cc}: placed at {p.institution}, first score {p.supervisor_score} "
                                       f"(#{pos} of {len(cands)})" + ("" if pos <= len(keep) else
                                       ", below the line (papers and ORCID not read)"))
        kept_ids = {id(p) for p in keep}
        for p in (p for p in cands if id(p) not in kept_ids):   # nobody who passed the floors is lost: below the line
            self.below.append(self._below_row(p, "first score below the best "
                                              f"{len(keep):,} of the country (papers and ORCID not read)"))
        st.update(authors_in_lists=len(set(counts) | profile_ids), placed=placed, passed=len(cands), kept=len(keep),
                  below_unread=len(cands) - len(keep))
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
        n = last = sizes = 0
        for w in works:
            aus = w.get("authorships")
            if not aus:
                continue
            mine = [a for a in aus if short_id((a.get("author") or {}).get("id")) == p.openalex_id]
            if not mine:
                continue
            n += 1
            sizes += len(aus)
            if len(aus) >= 2 and mine[0].get("author_position") == "last":
                last += 1
        if n:
            p.papers_with_authors, p.last_author_papers, p.mean_authors = n, last, round(sizes / n, 1)
        fieldw = [w for w in works if short_id((w.get("primary_topic") or {}).get("id")) in self.topic_set]
        fw = len(fieldw)
        tids = [short_id((w.get("primary_topic") or {}).get("id")) for w in fieldw]
        cf = sum(1 for t in tids if self.core_topic.get(t, True))
        swc = sum(self.sw.get(t, 1.0) for t in tids if self.core_topic.get(t, True))
        swo = sum(self.sw.get(t, 1.0) for t in tids if not self.core_topic.get(t, True))
        if p.field_works_estimated and not fw:
            # found through the profile, but no paper in the window has a field topic as main topic:
            # keep the profile estimate (and say so) rather than dropping a person the profile shows in the field
            p._papers_none = True
        elif p.field_works_estimated or fw >= p.field_works:
            p.field_works, p.field_works_weighted = fw, round(self._weighted(cf, swc, swo), 2)
            p.field_works_estimated = False
            p._core_fw = cf
            pp = getattr(p, "_prof_parts", None)
            if pp and pp[2]:
                p.field_share_weighted = round(self._weighted(cf, pp[0], pp[1]) / pp[2], 3)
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
            orcid_todo = {cc: lst[: self.orcid_count(self.country_stats[cc]["cap"])]
                          + [p for p in lst[self.orcid_count(self.country_stats[cc]["cap"]):] if getattr(p, "_reserved", False)]
                          for cc, lst in kept.items()}
            people = [p for lst in orcid_todo.values() for p in lst if p.orcid]
            self.log(f"ORCID records to read (free; everyone who can reach the main list or 'More candidates'): "
                     f"{len(people):,}")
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
            for lst in orcid_todo.values():
                for p in lst:
                    p._orcid_read = True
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
            self._broad_share(cc, lst)
            lab = self._lead_author_check(cc, lst)
            led = 0
            for p in lst:
                p.rank, p.rank_source = seniority(p.role_title, p.h_index, p.first_year, p.works_count)
                if lab and self._apply_lead_author(p):
                    led += 1
                if p.rank_source == "ORCID role title" and p.rank in self.excluded:
                    excluded += 1
                    self.below.append(self._below_row(p, f"ORCID states {p.rank} (exclude_ranks)"))
                    self._w(p.openalex_id, f"{cc}: removed, ORCID rank {p.rank}")
                    continue
                if getattr(p, "_papers_none", False):
                    dropped += 1        # kept with the profile estimate; counted for the log
                    self._w(p.openalex_id, f"{cc}: papers read, none with a field topic as main topic; "
                                           "kept with the profile estimate")
                self._score(p)
                final.append(p)
            final.sort(key=score_order)
            everyone = final
            final = [p for p in everyone if p.supervisor_score >= self.min_score]
            if cap > 0:
                read = [p for p in final if p.details_read]
                final = sorted((read + [p for p in final if not p.details_read])[:cap], key=score_order)
            main = {id(p) for p in final}
            more = [p for p in everyone if id(p) not in main and p.supervisor_score >= self.more_min][:self.more_max]
            pool = [p for p in everyone if id(p) not in main and p.supervisor_score >= self.more_min]
            if len(pool) > len(more) and self.more_max and self.reserve_mode != "never":   # full lists: a large field
                extra = self._reserved(everyone, main | {id(p) for p in more})
                for p in extra:
                    p._reserved = True
                    p.why_listed += "; " + RESERVE_NOTE
                more = more + extra
                st["reserved_more"] = len(extra)
                if extra:
                    self.log(f"{countries.name(cc)}: {len(extra):,} more candidates kept for their institution "
                             f"(each institution's best {self.reserve['University']} per university, "
                             f"{self.reserve['other']} per institute or hospital; institution_reserve)")
            for p in more:
                p.list_band = "More candidates"
            self.more.extend(more)
            for pos, p in enumerate(final, 1):
                self._w(p.openalex_id, f"{cc}: listed #{pos} of {len(final)}, score {p.supervisor_score}")
            for pos, p in enumerate(more, len(final) + 1):
                self._w(p.openalex_id, f"{cc}: in 'More candidates' (#{pos} of the country), score {p.supervisor_score}")
            below = [p for p in everyone if id(p) not in main and p.list_band != "More candidates"]
            for p in below:
                self._w(p.openalex_id, f"{cc}: below the line, score {p.supervisor_score}")
                self.below.append(self._below_row(
                    p, f"score below {self.more_min:g}" if p.supervisor_score < self.more_min else
                    (f"score below {self.min_score:g} and beyond the {self.more_max:,} more candidates"
                     if p.supervisor_score < self.min_score else
                     f"beyond the cap of {cap} and the {self.more_max:,} more candidates")))
            if lab:
                st["last_author_rank"] = led
                self.log(f"{countries.name(cc)}: papers here have {st.get('median_authors_per_paper')} authors "
                         f"(median), so the last author counts as the group's head: {led} estimated rank(s) "
                         "use it (lead_author)")
            st.update(excluded=excluded, profile_only_after_papers=dropped, shown=len(final), more=len(more),
                      below_line=len(below) + excluded + st.get("below_unread", 0),
                      passed_final=st.get("passed", 0))
            self.log(f"{countries.name(cc)}: {len(final):,} listed"
                     + (f" (score {self.min_score:g}+, cap {cap})" if cap > 0 else f" (score {self.min_score:g}+, no cap)")
                     + (f", {len(more):,} more candidates" if more else "")
                     + f" of {st.get('passed', 0):,} who passed the floors"
                     + (f"; {excluded} removed by an ORCID rank in exclude_ranks" if excluded else "")
                     + (f"; {dropped} kept from the profile though none of their papers read had a field "
                        "main topic" if dropped else ""))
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
        self.log(self.mode_text())
        self.notes.append(self.mode_text())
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
        self._decorate(people + self.more)
        self.more = order_people(self.more)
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


PROFESSOR_FIELDS = {f.name for f in fields(Professor)}


def from_dict(row: dict) -> Professor:
    """A Professor from a row of the finder's JSON (keys it does not know are left out)."""
    base = {"openalex_id": "", "name": "", "group": "", "country_code": ""}
    return Professor(**{**base, **{k: v for k, v in row.items() if k in PROFESSOR_FIELDS and v is not None}})
