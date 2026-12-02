"""Load professors_config.yaml with defaults and environment overrides."""
from __future__ import annotations

import os
import shutil
from datetime import date
from pathlib import Path

import yaml

DEFAULTS = {
    "openalex_api_key": "",
    "contact_email": "",
    "search_api": {"provider": "none", "api_key": "", "max_queries_per_run": 200},
    "topics": {},
    "core_journals_only": True,         # true, false or auto (per country, see auto_core_min_share)
    "auto_core_min_share": 0.25,
    "from_year": 2019,
    "to_year": 2026,
    "fit_terms": {},
    # fit terms that field expansion took from OpenAlex keyword lists count this much (your own keywords keep
    # their theme's weight, 2 by default); None = as written
    "fit_related_weight": 1,
    "topic_weights": {},
    "country_groups": [],
    # hard floors: below these a person is not listed
    "floor_field_works": 1,
    "floor_field_share": 0.0,
    "floor_h_index": 0,
    # targets: missing one lowers the Supervisor score (they no longer remove anyone)
    "min_field_works": 3,
    "min_field_share": 0.15,
    "min_h_index": 6,
    "exclude_ranks": ["PhD candidate", "Early career (est.)", "Emeritus / retired"],
    "supervisor_score": {},
    "allowance_mode": "one_day",        # one_day: fit a full Europe run into one free day; full: read everything
    "min_supervisor_score": 50,         # the main list: at least this score, at most max_per_country rows
    "more_candidates": {"min_score": 35, "max_per_country": 1000},   # the next band, on its own sheet
    # coverage sheets and the website step merged into the workbook (coverage.py)
    "coverage": {"active_min_works": 10, "active_share_of_country": 0.002, "active_min_people": 3,
                 "active_people_from": "lists", "web_title_bonus": 5, "merge_web": True, "web_merge": "strict",
                 "web_results_days": 180, "worklist_size": 20,
                 "search_categories": ["university", "research institute", "hospital"]},
    "discovery": {"max_pages_per_batch": 0, "author_profiles": True, "author_profiles_min_works": 3,
                  "institution_lists": "auto", "institutions_per_country": 20, "lookup_min_field_works": 1},
    "enrich_per_country": "auto",
    "max_run_cost_usd": 0,
    "track_new": True,
    "enrich": {"orcid": True, "wikidata": True, "key_papers": True, "latest_paper": True},
    "known_contacts_file": "known_contacts.csv",
    "output_dir": "output",
    "cache_dir": "auto",
    "cache_days": 30,
}


def load(path: Path) -> dict:
    path = Path(path)
    cfg = {k: (v.copy() if isinstance(v, dict) else v) for k, v in DEFAULTS.items()}
    if path.exists():
        user = yaml.safe_load(path.read_text(encoding="utf-8")) or {}
        for k, v in user.items():
            if isinstance(v, dict) and isinstance(cfg.get(k), dict) and k not in ("topics", "fit_terms"):
                cfg[k].update(v)
            else:
                cfg[k] = v
    env_key = os.environ.get("OPENALEX_API_KEY", "").strip()
    if cfg.get("to_year") == "auto":
        cfg["to_year"] = date.today().year
    if env_key and not str(cfg.get("openalex_api_key") or "").strip():
        cfg["openalex_api_key"] = env_key
    env_search = os.environ.get("SEARCH_API_KEY", "").strip()
    if env_search and not str(cfg["search_api"].get("api_key") or "").strip():
        cfg["search_api"]["api_key"] = env_search
    for g in cfg.get("country_groups") or []:
        if isinstance(g.get("countries"), list):
            # YAML reads the bare code NO (Norway) as the boolean false
            g["countries"] = ["NO" if c is False else str(c).strip().upper() for c in g["countries"]]
    base = path.parent
    cfg["cache_dir"], cfg["cache_note"] = resolve_cache_dir(cfg.get("cache_dir"), base, "professors")
    for k in ("output_dir", "known_contacts_file"):
        p = Path(str(cfg[k]))
        cfg[k] = p if p.is_absolute() else base / p
    cfg["topic_ids"], cfg["topic_names"], cfg["topic_groups"] = flatten_topics(cfg["topics"])
    cfg["core_journals_only"] = journals_mode(cfg.get("core_journals_only", True))
    cfg["topic_weight"], cfg["topic_tier"] = topic_weight_map(cfg.get("topic_weights"))
    return cfg


def journals_mode(value):
    """core_journals_only as True, False or "auto" (YAML may give yes/no or a string)."""
    if isinstance(value, bool):
        return value
    v = str(value if value is not None else "true").strip().lower()
    if v == "auto":
        return "auto"
    return v not in ("false", "no", "off", "0")


def topic_weight_map(raw) -> tuple[dict, dict]:
    """topic_weights ({T123: {weight: 0.8, tier: core}} or {T123: 0.8}) as {id: weight 0-1}, {id: tier}."""
    weights, tiers = {}, {}
    if not isinstance(raw, dict):
        return weights, tiers
    for tid, spec in raw.items():
        tier = ""
        if isinstance(spec, dict):
            value, tier = spec.get("weight", 1.0), spec.get("tier") or ""
        else:
            value = spec
        try:
            w = float(value)
        except (TypeError, ValueError):
            continue
        tid = str(tid).strip()
        weights[tid] = min(1.0, max(0.0, w))
        tiers[tid] = str(tier)
    return weights, tiers


def resolve_cache_dir(value, base: Path, tool: str) -> tuple[Path, str]:
    """Where the cache lives. "auto" (the default) means %USERPROFILE%\\.scientific_scraper\\cache\\<tool>, outside
    OneDrive, so thousands of small cache files are not synced. A cache folder from an older version next to
    the tool is moved there once. Any other value is a folder (relative to the tool folder, or absolute)."""
    v = str(value or "auto").strip()
    if v.lower() != "auto":
        p = Path(os.path.expandvars(os.path.expanduser(v)))
        return (p if p.is_absolute() else Path(base) / p), ""
    new = Path.home() / ".scientific_scraper" / "cache" / tool
    old = Path(base) / "cache"
    note = ""
    if old.is_dir() and not new.exists():
        try:
            new.parent.mkdir(parents=True, exist_ok=True)
            shutil.move(str(old), str(new))
            note = f"Moved the cache to {new} (outside OneDrive)."
        except OSError as exc:
            return old, f"Could not move the cache ({exc.__class__.__name__}); still using {old}."
    new.mkdir(parents=True, exist_ok=True)
    return new, note


def flatten_topics(topics) -> tuple[list[str], dict, dict]:
    ids, names, groups = [], {}, {}
    if isinstance(topics, list):
        topics = {"Field": {t: "" for t in topics}}
    for group, entries in (topics or {}).items():
        if isinstance(entries, list):
            entries = {t: "" for t in entries}
        for tid, tname in (entries or {}).items():
            tid = str(tid).strip()
            if tid and tid not in names:
                ids.append(tid)
                names[tid] = tname or ""
                groups[tid] = group
    return ids, names, groups
