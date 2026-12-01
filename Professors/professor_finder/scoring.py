"""Seniority (from ORCID role titles, else estimated from bibliometrics), field-fit scoring and the
Supervisor score (0-100) that ranks each country's list."""
from __future__ import annotations

import math
import re
from datetime import date

from .linkedin import fold

# Ordered: first match wins. Patterns are applied to the folded (accent-free, lower-case) role title.
ROLE_RULES = [
    ("Emeritus / retired", r"emerit|retired|im ruhestand|pensioner"),
    ("PhD candidate", r"\bph\.?d\.? (candidate|student|fellow|researcher)|\bdoctoral (candidate|student|researcher)|\bdoktorand|\bpromovend|\bdoctorant|\bdottorand|\bdoctorand"),
    # visiting, adjunct and honorary posts say little about the person's main post: the rank stays an estimate
    ("Visiting / adjunct", r"\bvisiting|\badjunct|\bhonorary|guest (prof|lectur|research)|gastprof|gastwissensch|lehrbeauftragt|\baffiliated prof"),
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
    "retired": "Likely emeritus (est.)",
}
# Estimated labels that stand for an ORCID rank in exclude_ranks (they cost points instead of removing)
ESTIMATE_EQUIV = {ESTIMATE_LABELS["retired"]: "Emeritus / retired"}
RETIRED_CAREER_YEARS = 45   # first paper this many years ago: most people have retired (tested on the benchmark)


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
    if cy >= RETIRED_CAREER_YEARS:
        return ESTIMATE_LABELS["retired"]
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
    if label and label not in ("Other (see role title)", "Leadership / other", "Visiting / adjunct"):
        return label, "ORCID role title"
    career = (date.today().year - first_year) if first_year else None
    est = estimate_seniority(h_index or 0, career, works or 0)
    if label:
        return f"{est} | ORCID: {role_title[:60]}", "Estimated + ORCID"
    return est, "Estimated from publication record"


RELATED_FIT_WEIGHT = 1   # fit terms field expansion took from OpenAlex keyword lists (your own keywords: 2)


def compile_fit(fit_terms: dict, profile: dict | None = None,
                related_weight: float | None = RELATED_FIT_WEIGHT) -> list[tuple[str, float, re.Pattern]]:
    """fit_terms: {theme: {"weight": int, "terms": [...]}} -> [(theme, weight, pattern)], one per term.

    Themes that field expansion generated (field_profile.fit_themes) hold one of your keywords plus related
    keywords from OpenAlex's keyword lists, which can be broad ("innovation", "social capital"). Those related
    terms count related_weight (fit_related_weight in the settings), at most the theme's weight; your own keyword
    keeps the theme's weight. Your own themes are used as written. Terms without two letters or digits (";",
    "a", left by older field expansions) are skipped."""
    profile = profile if isinstance(profile, dict) else {}
    generated = {str(t) for t in profile.get("fit_themes") or []}
    own = {fold(str(k)).strip().rstrip("*") for k in profile.get("keywords") or []}
    out = []
    for theme, spec in (fit_terms or {}).items():
        if not isinstance(spec, dict):
            continue
        w = float(spec.get("weight", 1) or 0)
        for term in spec.get("terms", []) or []:
            term = fold(str(term)).strip()
            if len(re.sub(r"[^a-z0-9]", "", term)) < 2:
                continue
            tw = w
            if related_weight is not None and theme in generated and term.rstrip("*") not in own:
                tw = min(w, float(related_weight))
            pat = re.escape(term).replace(r"\*", r"\w*")
            tail = "" if term.endswith("*") else r"\b"
            out.append((theme, tw, re.compile(rf"\b{pat}{tail}")))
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



# ---------------------------------------------------------------------------- Supervisor score
# How much each rank says about "can supervise a PhD" (0-1). ORCID-stated ranks count more than estimates.
RANK_VALUE = {
    "Professor": 1.0,
    "Associate professor / senior lecturer": 0.85,
    "Assistant professor / lecturer": 0.6,
    "Postdoc / researcher": 0.25,
    "Emeritus / retired": 0.2,
    "PhD candidate": 0.0,
    ESTIMATE_LABELS["senior"]: 0.75,
    ESTIMATE_LABELS["mid"]: 0.6,
    ESTIMATE_LABELS["junior"]: 0.4,
    ESTIMATE_LABELS["early"]: 0.15,
    ESTIMATE_LABELS["retired"]: 0.2,
}
LEADERSHIP_FLOOR = 0.7      # ORCID says dean, director, head ...: at least this, whatever the estimate

# Universities of applied sciences rarely award doctorates; matched on the folded institution name.
APPLIED = re.compile(r"applied science|fachhochschule|hochschule fur angewandte|hogeschool|haute ecole|"
                     r"\bhes-so\b|\bzhaw\b|\(fh\)|^fh |\bfh-|ammattikorkeakoulu|instituto politecnico|"
                     r"politecnico de |yrkeshogskola|university college of applied")

SCORE_DEFAULTS = {
    # points per part; they are rescaled to add up to 100 (fit is left out when no fit terms are set)
    # (tested on the benchmark: share of work in the field ranks senior people better than paper counts)
    "weights": {"field_works": 10, "field_share": 50, "fit": 10, "rank": 20, "h_index": 10, "recent": 10},
    "field_works_full": 20,     # weighted field papers in the window that earn full marks
    "field_share_full": 0.6,    # share of the person's main topics in the field for full marks
    # topic tiers from expand_field.bat: a topic counts weight ** topic_weight_power, adjacent and
    # subfield topics count adjacent_factor / subfield_factor of that, and only no_core_factor of it again
    # for people without a single core-topic paper (discovery still uses every topic)
    "topic_weight_power": 4,
    "adjacent_factor": 0.25,
    "subfield_factor": 0.15,
    "no_core_factor": 0.4,
    "h_index_full": 30,
    "recent_full": 6,           # papers in the last three years for full marks
    "target_penalty": 5,        # points off for each target missed (min_field_works, min_field_share, min_h_index)
    "estimated_excluded_penalty": 15,   # points off when an estimated rank is in exclude_ranks
}


def score_settings(cfg: dict) -> dict:
    user = cfg.get("supervisor_score") or {}
    s = {**SCORE_DEFAULTS, **{k: v for k, v in user.items() if k != "weights"}}
    s["weights"] = {**SCORE_DEFAULTS["weights"], **(user.get("weights") or {})}
    s["weights"] = {k: max(0.0, float(v or 0)) for k, v in s["weights"].items()}
    for k in ("field_works_full", "field_share_full", "h_index_full", "recent_full"):
        s[k] = max(float(s[k] or 0), 1e-6)
    s["topic_weight_power"] = max(0.0, float(s["topic_weight_power"] if s["topic_weight_power"] is not None else 1))
    for k in ("adjacent_factor", "subfield_factor", "no_core_factor"):
        s[k] = min(1.0, max(0.0, float(s[k] if s[k] is not None else 1)))
    s["target_penalty"] = float(s["target_penalty"] or 0)
    s["estimated_excluded_penalty"] = float(s["estimated_excluded_penalty"] or 0)
    return s


def is_applied_sciences(name: str) -> bool:
    return bool(APPLIED.search(fold(name or "")))


def institution_factor(inst_type: str, name: str) -> tuple[float, str]:
    """How likely the institution lets the person supervise a doctorate (0-1), with a short note."""
    t = (inst_type or "").lower()
    if is_applied_sciences(name):
        return 0.5, "university of applied sciences"
    if t == "education":
        return 1.0, ""
    if t in ("facility", "nonprofit", "government"):
        return 0.8, "research institute"
    if t == "healthcare":
        return 0.7, "hospital"
    if t == "company":
        return 0.4, "company"
    return 0.6, (t or "institution type unknown")


def _log_part(value: float, full: float) -> float:
    return min(1.0, math.log1p(max(0.0, value)) / math.log1p(full))


def supervisor_score(x: dict, s: dict) -> tuple[int, dict, list[str]]:
    """Supervisor score 0-100 from the parts in x, with the part values (0-1) and the penalties.

    x: wfw (weighted field papers), fw (plain count), share (plain field share), share_w (weighted),
    fit (0-100), has_fit, rank, rank_source, role_class, inst_type, inst_name, h, recent, targets
    ({min_field_works, min_field_share, min_h_index}), excluded (exclude_ranks)."""
    w = dict(s["weights"])
    if not x.get("has_fit"):
        w["fit"] = 0.0
    total = sum(w.values()) or 1.0
    rank_value = RANK_VALUE.get((x.get("rank") or "").split(" | ")[0], 0.3)
    if x.get("role_class") == "Leadership / other":
        rank_value = max(rank_value, LEADERSHIP_FLOOR)
    inst_value, _note = institution_factor(x.get("inst_type", ""), x.get("inst_name", ""))
    parts = {
        "field_works": _log_part(float(x.get("wfw") or 0), s["field_works_full"]),
        "field_share": min(1.0, float(x.get("share_w") or 0) / s["field_share_full"]),
        "fit": min(1.0, float(x.get("fit") or 0) / 100.0),
        "rank": rank_value * inst_value,
        "h_index": _log_part(float(x.get("h") or 0), s["h_index_full"]),
        "recent": min(1.0, float(x.get("recent") or 0) / s["recent_full"]),
    }
    score = 100.0 * sum(w[k] * parts[k] for k in parts) / total
    penalties = []
    t = x.get("targets") or {}
    if x.get("fw", 0) < float(t.get("min_field_works") or 0):
        penalties.append((f"below your target of {t['min_field_works']:g} field papers", s["target_penalty"]))
    if float(x.get("share") or 0) < float(t.get("min_field_share") or 0):
        penalties.append((f"field share below your target of {100 * float(t['min_field_share']):.0f}%",
                          s["target_penalty"]))
    if int(x.get("h") or 0) < float(t.get("min_h_index") or 0):
        penalties.append((f"h-index below your target of {t['min_h_index']:g}", s["target_penalty"]))
    base_rank = (x.get("rank") or "").split(" | ")[0]
    excluded = x.get("excluded") or ()
    if x.get("rank_source") != "ORCID role title" and (base_rank in excluded or ESTIMATE_EQUIV.get(base_rank) in excluded):
        penalties.append((f"estimated rank {base_rank}", s["estimated_excluded_penalty"]))
    points = sum(p for _t, p in penalties if p)
    score -= points
    out = {k: round(v, 3) for k, v in parts.items()}
    out["penalty_points"] = points
    return max(0, min(100, int(round(score)))), out, [t for t, p in penalties if p]


def why_listed(x: dict, penalties: list[str]) -> str:
    """One line for the "Why listed" column."""
    bits = []
    if x.get("institution_note"):
        bits.append(x["institution_note"])
    fw = int(x.get("fw") or 0)
    if x.get("estimated"):
        bits.append(f"about {fw} field paper{'s' if fw != 1 else ''} (estimated from the OpenAlex profile"
                    + ("; none of the papers read had a field topic as main topic" if x.get("papers_none") else "")
                    + ")")
    else:
        text = f"{fw} field paper{'s' if fw != 1 else ''}"
        wfw = float(x.get("wfw") or 0)
        if x.get("weighted") and abs(wfw - fw) >= 0.05:
            text += f" ({wfw:.1f} after topic weights)"
        bits.append(text)
    if x.get("no_core"):
        bits.append("no core-topic papers, so related topics count less")
    bits.append(f"{100 * float(x.get('share') or 0):.0f}% of main topics in the field")
    rank = (x.get("rank") or "").split(" | ")[0]
    if rank:
        bits.append(rank + (" (ORCID)" if x.get("rank_source") == "ORCID role title" else ""))
    _v, note = institution_factor(x.get("inst_type", ""), x.get("inst_name", ""))
    if note:
        bits.append(f"at a {note}" if not note.startswith("institution") else note)
    bits.append(f"h-index {int(x.get('h') or 0)}")
    if x.get("recent_years"):
        bits.append(f"{int(x.get('recent') or 0)} papers {x['recent_years']}")
    if x.get("has_fit"):
        bits.append(f"fit {int(x.get('fit') or 0)}")
    bits.extend(penalties)
    return "; ".join(bits)
