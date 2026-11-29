"""Pipeline: field topics -> top authors per country -> filters -> enrichment -> rows."""
from __future__ import annotations

import csv
import json
from dataclasses import dataclass, field, asdict
from datetime import date
from pathlib import Path

from . import countries
from .http import Http, BudgetExhausted
from .linkedin import (LinkedInSearch, fold, google_linkedin_url, linkedin_search_url,
                       name_tokens, scholar_search_url)
from .openalex import OpenAlex, publication_order, short_id
from .orcid import Orcid, homepage_from_links, linkedin_from_links, orcid_id
from .scoring import career_start_year, compile_fit, fit_score, seniority
from .wikidata import Wikidata

TYPE_LABELS = {"education": "University", "facility": "Research institute",
               "nonprofit": "Research institute / non-profit", "government": "Government",
               "company": "Company", "healthcare": "Healthcare", "archive": "Archive",
               "other": "Other", "funder": "Funder"}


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


class Finder:
    def __init__(self, cfg: dict, log=print):
        self.cfg = cfg
        self.log = log
        email = (cfg.get("contact_email") or "").strip()
        ua = "ProfessorFinder/1.0 (academic job search tool" + (f"; mailto:{email}" if email else "") + ")"
        self.http = Http(cfg["cache_dir"], ua, cache_days=float(cfg.get("cache_days", 30)), log=log)
        self.oa = OpenAlex(self.http, cfg.get("openalex_api_key"))
        self.orcid = Orcid(self.http)
        self.wikidata = Wikidata(self.http)
        s = cfg.get("search_api") or {}
        self.search = LinkedInSearch(self.http, s.get("provider", "none"), s.get("api_key", ""),
                                     int(s.get("max_queries_per_run", 200)), log=log)
        self.topic_ids = cfg["topic_ids"]
        self.topic_set = set(self.topic_ids)
        self.fit_compiled = compile_fit(cfg.get("fit_terms") or {})
        self.budget_hit = False
        self.notes: list[str] = []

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
            cap = int(g.get("max_per_country", 50))
            name = g.get("name", "Countries")
            if g.get("countries") == "auto":
                if only:
                    continue
                try:
                    counts = self.oa.country_counts(self.topic_ids, cfg["from_year"], cfg["to_year"],
                                                    cfg["core_journals_only"])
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

    # ------------------------------------------------------------------ helpers
    def _field_share(self, author: dict) -> float:
        total = hit = 0
        for t in author.get("topics") or []:
            c = int(t.get("count") or 0)
            total += c
            if short_id(t.get("id")) in self.topic_set:
                hit += c
        return hit / total if total else 0.0

    def _field_themes(self, author: dict) -> str:
        groups = []
        for t in author.get("topics") or []:
            g = self.cfg["topic_groups"].get(short_id(t.get("id")))
            if g and g not in groups:
                groups.append(g)
        return "; ".join(groups)

    @staticmethod
    def _pick_institution(author: dict, cc: str):
        insts = [i for i in author.get("last_known_institutions") or []
                 if (i.get("country_code") or "").upper() == cc]
        if not insts:
            return None
        insts.sort(key=lambda i: 0 if i.get("type") == "education" else 1)
        return insts[0]

    # ------------------------------------------------------------------ main
    def run(self, only_countries: list[str] | None = None) -> list[Professor]:
        cfg = self.cfg
        plan = self.country_plan(only_countries)
        self.log(f"Countries to scan: {len(plan)}")
        people: dict[str, Professor] = {}
        authors_raw: dict[str, dict] = {}
        per_country: dict[str, list[str]] = {}
        caps: dict[str, int] = {}

        for i, (group, cc, cap) in enumerate(plan, 1):
            if self.budget_hit:
                break
            try:
                tops = self.oa.top_authors(self.topic_ids, cc, cfg["from_year"], cfg["to_year"],
                                           cfg["core_journals_only"])
                tops = [t for t in tops if t[2] >= int(cfg["min_field_works"]) and t[0] not in people]
                recs = self.oa.authors([t[0] for t in tops])
            except BudgetExhausted:
                self.budget_hit = True
                break
            cands = []
            for aid, gname, n in tops:
                a = recs.get(aid)
                if not a:
                    continue
                inst = self._pick_institution(a, cc)
                if not inst:
                    continue
                h = int((a.get("summary_stats") or {}).get("h_index") or 0)
                if h < int(cfg["min_h_index"]):
                    continue
                share = self._field_share(a)
                if share < float(cfg["min_field_share"]):
                    continue
                cands.append((n, h, aid, a, inst, share))
            cands.sort(key=lambda x: (-x[0], -x[1]))
            keep = cands[: int(cap * 1.4) + 5]   # head-room for rank exclusions later
            ids = []
            for n, h, aid, a, inst, share in keep:
                p = Professor(openalex_id=aid, name=a.get("display_name") or "", group=group,
                              country_code=cc, country=countries.name(cc), region=countries.region(cc),
                              orcid=orcid_id(a.get("orcid")), institution=inst.get("display_name") or "",
                              institution_id=short_id(inst.get("id")),
                              institution_type=TYPE_LABELS.get(inst.get("type") or "", inst.get("type") or ""),
                              field_works=n, works_count=int(a.get("works_count") or 0),
                              cited_by=int(a.get("cited_by_count") or 0), h_index=h,
                              first_year=career_start_year(a), field_share=round(share, 2),
                              field_themes=self._field_themes(a),
                              top_topics=[t.get("display_name") for t in (a.get("topics") or [])[:5]])
                people[aid] = p
                authors_raw[aid] = a
                ids.append(aid)
            per_country[cc] = ids
            caps[cc] = cap
            self.log(f"[{i}/{len(plan)}] {countries.name(cc)}: {len(tops)} active authors, "
                     f"{len(cands)} pass the filters, {len(ids)} kept for enrichment")

        if not people:
            return []
        # institutions
        try:
            insts = self.oa.institutions(sorted({p.institution_id for p in people.values()}))
        except BudgetExhausted:
            self.budget_hit = True
            insts = {}
        for p in people.values():
            inst = insts.get(p.institution_id) or {}
            p.city = ((inst.get("geo") or {}).get("city")) or ""
            p.institution_homepage = inst.get("homepage_url") or ""

        # ORCID
        if (cfg.get("enrich") or {}).get("orcid", True):
            todo = [p for p in people.values() if p.orcid]
            self.log(f"ORCID records to read: {len(todo)}")
            for k, p in enumerate(todo, 1):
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
                if k % 100 == 0:
                    self.log(f"  ORCID {k}/{len(todo)}")

        # rank and exclusions, then trim to the per-country cap
        exclude = set(cfg.get("exclude_ranks") or [])
        for cc, ids in per_country.items():
            kept = 0
            for aid in ids:
                p = people[aid]
                p.rank, p.rank_source = seniority(p.role_title, p.h_index, p.first_year, p.works_count)
                base_rank = p.rank.split(" | ")[0]
                if base_rank in exclude or kept >= caps[cc]:
                    people.pop(aid, None)
                    continue
                kept += 1

        # key papers and fit
        if (cfg.get("enrich") or {}).get("key_papers", True) and not self.budget_hit:
            self.log(f"Reading field papers for {len(people)} researchers")
            for k, p in enumerate(list(people.values()), 1):
                try:
                    works = self.oa.author_field_works(p.openalex_id, self.topic_ids, cfg["from_year"],
                                                       cfg["to_year"], cfg["core_journals_only"])
                except BudgetExhausted:
                    self.budget_hit = True
                    break
                if works:
                    p.key_paper = _paper(works[0])
                latest = max(works, key=publication_order, default={})
                if cfg["enrich"].get("latest_paper", True):
                    try:
                        recent = self.oa.author_latest_field_work(p.openalex_id, self.topic_ids, cfg["from_year"],
                                                                  cfg["to_year"], cfg["core_journals_only"])
                        latest = max((latest, recent), key=publication_order)
                    except BudgetExhausted:
                        self.budget_hit = True
                if latest:
                    p.latest_paper = _paper(latest)
                fit_works = works if works else ([latest] if latest else [])
                titles = [w.get("display_name") or "" for w in fit_works] or p.top_topics
                p.fit, themes = fit_score(titles, self.fit_compiled)
                p.fit_themes = "; ".join(themes[:4])
                if k % 100 == 0:
                    self.log(f"  papers {k}/{len(people)}")
                if self.budget_hit:
                    break
        for p in people.values():
            if not p.fit_themes and not p.fit:
                p.fit, themes = fit_score(p.top_topics, self.fit_compiled)
                p.fit_themes = "; ".join(themes[:4])

        # Wikidata
        if (cfg.get("enrich") or {}).get("wikidata", True):
            wd = self.wikidata.lookup([p.orcid for p in people.values()],
                                      [p.openalex_id for p in people.values()])
            for p in people.values():
                rec = wd.get(p.orcid) or wd.get(p.openalex_id) or {}
                if rec.get("linkedin") and not p.linkedin_url:
                    p.linkedin_url, p.linkedin_source = rec["linkedin"], "Wikidata"
                if rec.get("scholar"):
                    p.scholar_url, p.scholar_source = rec["scholar"], "Wikidata"
                if rec.get("website") and not p.website:
                    p.website = rec["website"]

        # optional search API, best fit first
        if self.search.enabled:
            order = sorted([p for p in people.values() if not p.linkedin_url],
                           key=lambda p: (-p.fit, -p.field_works))
            for p in order:
                url, conf = self.search.find(p.name, p.institution)
                if url:
                    p.linkedin_url = url
                    p.linkedin_source = f"Web search match ({conf}), please check"
                if self.search.used >= self.search.max_queries:
                    break

        # links, known contacts, new flags
        known = load_known(cfg["known_contacts_file"])
        seen_path = Path(cfg["cache_dir"]) / "seen_professors.json"
        seen = json.loads(seen_path.read_text(encoding="utf-8")) if seen_path.exists() else {}
        today = date.today().isoformat()
        for p in people.values():
            p.linkedin_search = linkedin_search_url(p.name, p.institution)
            p.google_linkedin = google_linkedin_url(p.name, p.institution)
            if not p.linkedin_url:
                p.linkedin_source = "Search link (not verified)"
            if not p.scholar_url:
                p.scholar_url, p.scholar_source = scholar_search_url(p.name, p.institution), "Search link"
            if not p.website:
                p.website = p.institution_homepage
            p.known = "Yes" if is_known(p, known) else ""
            first = seen.get(p.openalex_id)
            if not first:
                seen[p.openalex_id] = today
                p.new = "Yes" if seen_path.exists() else ""
            elif first == today:
                p.new = "Yes"
        seen_path.parent.mkdir(parents=True, exist_ok=True)
        seen_path.write_text(json.dumps(seen), encoding="utf-8")

        if self.budget_hit:
            self.notes.append("The OpenAlex daily budget ran out during this run, so some countries or "
                              "papers are missing. Run again tomorrow: everything already fetched is "
                              "cached and costs nothing the second time.")
        return list(people.values())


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
