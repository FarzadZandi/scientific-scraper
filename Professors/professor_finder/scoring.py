"""Seniority (from ORCID role titles, else estimated from bibliometrics) and field-fit scoring."""
from __future__ import annotations

import re
from datetime import date

from .linkedin import fold

# Ordered: first match wins. Patterns are applied to the folded (accent-free, lower-case) role title.
ROLE_RULES = [
    ("Emeritus / retired", r"emerit|retired|im ruhestand|pensioner"),
    ("PhD candidate", r"\bph\.?d\.? (candidate|student|fellow|researcher)|\bdoctoral (candidate|student|researcher)|\bdoktorand|\bpromovend|\bdoctorant|\bdottorand|\bdoctorand"),
    ("Associate professor / senior lecturer", r"associate prof|assoc\.? prof|senior lecturer|\breader\b|\bdocent\b|\bdozent|\bw2\b|apl\.? prof|ausserplanm|professeur associe|professore associato|profesor titular|universitetslektor|\blektor\b|maitre de conferences|forsteamanuensis|førsteamanuensis"),
    ("Assistant professor / lecturer", r"assistant prof|asst\.? prof|junior ?prof|juniorprofessor|tenure[- ]track|\bw1\b|\blecturer\b|ricercatore|profesor ayudante|adjunkt|universitetsadjunkt"),
    ("Professor", r"\bprof|chair|lehrstuhl|\bw3\b|ordinari|universitatsprofessor|universitaetsprofessor|hochschullehrer|catedratic|professeur|professore|profesor"),
    ("Postdoc / researcher", r"post-?doc|research (fellow|associate|scientist)|researcher|scientist|wissenschaftliche[rn]? mitarbeiter|habilitand|akademische[rn]? rat"),
    ("Leadership / other", r"dean|director|head|president|rector|vice|leiter|founder|ceo|managing"),
]

ESTIMATE_LABELS = {
    "senior": "Likely professor (est.)",
    "mid": "Likely assoc. prof. / senior lecturer (est.)",
    "junior": "Likely assistant prof. / postdoc (est.)",
    "early": "Early career (est.)",
}


def classify_role(role_title: str) -> str:
    t = fold(role_title)
    if not t.strip():
        return ""
    for label, pattern in ROLE_RULES:
        if re.search(pattern, t):
            return label
    return "Other (see role title)"


def career_start_year(author: dict) -> int | None:
    years = []
    for aff in author.get("affiliations") or []:
        years.extend(y for y in aff.get("years") or [] if isinstance(y, int))
    for c in author.get("counts_by_year") or []:
        if c.get("works_count"):
            years.append(int(c["year"]))
    return min(years) if years else None


def estimate_seniority(h_index: int, career_years: int | None, works: int) -> str:
    cy = career_years or 0
    if cy >= 15 and h_index >= 15:
        return ESTIMATE_LABELS["senior"]
    if cy >= 10 and h_index >= 10:
        return ESTIMATE_LABELS["mid"] if h_index < 20 else ESTIMATE_LABELS["senior"]
    if cy >= 5 and (h_index >= 5 or works >= 15):
        return ESTIMATE_LABELS["junior"]
    return ESTIMATE_LABELS["early"]


def seniority(role_title: str, h_index: int, first_year: int | None, works: int) -> tuple[str, str]:
    """Return (rank label, source)."""
    label = classify_role(role_title)
    if label and label not in ("Other (see role title)", "Leadership / other"):
        return label, "ORCID role title"
    career = (date.today().year - first_year) if first_year else None
    est = estimate_seniority(h_index or 0, career, works or 0)
    if label:
        return f"{est} | ORCID: {role_title[:60]}", "Estimated + ORCID"
    return est, "Estimated from publication record"


def compile_fit(fit_terms: dict) -> list[tuple[str, int, re.Pattern]]:
    """fit_terms: {theme: {"weight": int, "terms": [...]}} -> compiled list."""
    out = []
    for theme, spec in (fit_terms or {}).items():
        w = int(spec.get("weight", 1))
        for term in spec.get("terms", []):
            term = fold(str(term)).strip()
            if not term:
                continue
            pat = re.escape(term).replace(r"\*", r"\w*")
            tail = "" if term.endswith("*") else r"\b"
            out.append((theme, w, re.compile(rf"\b{pat}{tail}")))
    return out


def fit_score(texts: list[str], compiled, cap: int = 6) -> tuple[int, list[str]]:
    """0-100: how strongly the person's field papers match your fit terms.

    Each paper title earns the summed weights of the distinct themes it mentions (capped at `cap`,
    e.g. two core themes); the score is the average over papers, scaled to 0-100. A researcher whose
    every paper is on, say, digitalization of family SMEs scores near 100; one or two matching
    papers out of fifty score low. Also returns the themes, most frequent first."""
    texts = [t for t in texts if t]
    if not texts or not compiled:
        return 0, []
    total = 0.0
    hits: dict[str, int] = {}
    for t in texts:
        ft = fold(t)
        matched: dict[str, int] = {}
        for theme, w, pat in compiled:
            if pat.search(ft):
                matched[theme] = max(matched.get(theme, 0), w)
        total += min(cap, sum(matched.values()))
        for th in matched:
            hits[th] = hits.get(th, 0) + 1
    score = round(100 * total / (cap * len(texts)))
    ranked = sorted(hits.items(), key=lambda kv: -kv[1])
    return min(100, score), [t for t, _ in ranked]
