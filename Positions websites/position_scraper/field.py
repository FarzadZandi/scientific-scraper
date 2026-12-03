"""Your field, described once: the PhD-position search reads the field saved by the professor finder.

"Build my field" (Professors/expand_field.bat or the app) saves the field in Professors/professors_config.yaml
under field_profile: your keywords and their reviewed translations into the European languages. Every run of the
position scraper adds them to the position profile (profiles/*.yaml), so the same field drives both tools:
  - your keywords count as core terms (weight 4; a keyword the field build found too broad on its own counts 3),
  - each translation gets the weight of its keyword, unless a term of the profile already matches it,
  - your keywords become search queries ("PhD <keyword>") for sites that need a search term.
The profile keeps what only matters for job ads: position types, minimum score, unwanted fields, warnings.
Turn this off with use_saved_field: false in settings.yaml.
"""
from __future__ import annotations

from pathlib import Path

import yaml

from .profile import Profile, fold

DEFAULT_SOURCE = "../Professors/professors_config.yaml"
MAX_QUERIES = 10


def config_path(settings: dict, base: Path) -> Path:
    p = Path(str(settings.get("field_from") or DEFAULT_SOURCE))
    return p if p.is_absolute() else (Path(base) / p).resolve()


def load_field(path: Path) -> dict:
    """{'keywords': [...], 'broad': [...], 'translations': {keyword: [terms]}, 'saved': '...'} or {} when no field
    has been saved. YAML 1.1 reads the language code no (Norwegian) as false; only the terms are used here."""
    path = Path(path)
    if not path.is_file():
        return {}
    try:
        data = yaml.safe_load(path.read_text(encoding="utf-8-sig")) or {}
    except (OSError, yaml.YAMLError):
        return {}
    prof = data.get("field_profile") if isinstance(data.get("field_profile"), dict) else {}
    keywords = [" ".join(str(k).split()) for k in prof.get("keywords") or [] if str(k).strip()]
    if not keywords:
        return {}
    translations = {}
    saved = prof.get("translations") if isinstance(prof.get("translations"), dict) else {}
    for kw, labels in saved.items():
        terms = []
        for names in (labels.values() if isinstance(labels, dict) else [labels]):
            for n in (names if isinstance(names, list) else [names]):
                n = " ".join(str(n or "").split())
                if n and n not in terms:
                    terms.append(n)
        translations[str(kw)] = terms
    return {"keywords": keywords, "broad": [str(b) for b in prof.get("broad_keywords") or []],
            "translations": translations, "saved": str(prof.get("saved") or "")}


def apply(profile: Profile, field: dict) -> dict:
    """Add the field's keywords, translations and search queries to the profile (in memory only).
    Returns what was added, for the run log and the workbook."""
    if not field or not field.get("keywords"):
        return {}
    broad = {fold(b) for b in field.get("broad") or []}
    added_kw, added_tr = [], []

    def covered(term: str) -> bool:
        t = fold(term)
        return any(rx.search(t) for _w, _term, rx in profile.terms)

    weight_of = {}
    for kw in field["keywords"]:
        own = [w for w, _t, rx in profile.terms if rx.search(fold(kw))]
        w = max(own) if own else (3.0 if fold(kw) in broad else 4.0)
        weight_of[fold(kw)] = w
        if not covered(kw):
            profile.add_term(kw, w)
            added_kw.append(kw)
    for kw, terms in (field.get("translations") or {}).items():
        w = weight_of.get(fold(kw), 4.0)
        for term in terms:
            if len(fold(term)) < 4 or covered(term):
                continue
            profile.add_term(term, w)
            added_tr.append(term)
    if profile.require_any:
        for term in added_kw + added_tr:
            profile.require_any.append(Profile._rx(term))
    queries = [q for q in profile.queries if str(q).strip() and str(q).strip().lower() != "phd"]
    have = {fold(q) for q in queries}
    for kw in field["keywords"]:
        q = f"PhD {kw.replace('*', '').strip()}"
        if fold(q) not in have and len(queries) < MAX_QUERIES:
            queries.append(q)
            have.add(fold(q))
    profile.queries = queries or ["PhD"]
    profile.field_note = (f"Field from the professor finder ({', '.join(field['keywords'])}): "
                          f"{len(added_kw)} keywords and {len(added_tr)} translations added to the profile")
    return {"keywords": added_kw, "translations": added_tr, "queries": profile.queries}
