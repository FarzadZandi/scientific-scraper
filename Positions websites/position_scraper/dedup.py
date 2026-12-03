"""Merge the same ad found on several sites (e.g. a university site, EURAXESS and Academic Positions)."""
from __future__ import annotations

import re
from difflib import SequenceMatcher

from .models import Position
from .profile import fold
from .store import url_key

GENDER = r"\((m|w|d|f|x|div|all genders|m/w/d|w/m/d|f/m/x|m/f/d|f/m/d|m/f/x|all)[^)]{0,12}\)"
# preferred source when the same ad appears twice: direct and national sources first
PRIORITY = {"jobbnorge": 1, "ba_jobsuche": 3, "jobtech": 2, "rss": 1, "xml_jobs": 1, "jsonld_listing": 2,
            "sitemap_jsonld": 2, "euraxess": 3, "html_css": 2, "aggregator": 4}


def norm_title(t: str) -> str:
    t = fold(t)
    t = re.sub(GENDER, " ", t)
    t = re.sub(r"[*:/_|()\[\],.;!?\"'’`–-]+", " ", t)
    t = re.sub(r"\b(in|im|der|die|das|for|of|the|at|and|und|a|an|position|stelle)\b", " ", t)
    return " ".join(t.split())


def norm_org(o: str) -> str:
    o = fold(o)
    o = re.sub(r"\b(university|universitat|universitet|universiteit|universite|universita|"
               r"of|the|der|des|i|de|di|for|technical|technische|hochschule)\b", " ", o)
    return " ".join(re.sub(r"[^a-z0-9 ]", " ", o).split())


def _better(a: Position, b: Position, kinds: dict) -> Position:
    def rank(p):
        return (PRIORITY.get(kinds.get(p.source_id, ""), 2), 0 if p.deadline else 1, -len(p.description or ""))
    return a if rank(a) <= rank(b) else b


def dedupe(positions: list[Position], kinds: dict) -> list[Position]:
    out: list[Position] = []
    keys: list[tuple[str, str, str, str]] = []
    for p in positions:
        t, o, u, c = norm_title(p.title), norm_org(p.employer), url_key(p.url), (p.country or "").lower()
        merged = False
        for i, (t2, o2, u2, c2) in enumerate(keys):
            if u == u2:
                merged = True
                break
            same_title = t == t2 or (len(t) > 25 and SequenceMatcher(None, t, t2).ratio() > 0.9)
            same_org = (not o or not o2 or o == o2 or SequenceMatcher(None, o, o2).ratio() > 0.6
                        or o in o2 or o2 in o)
            # a long identical title in the same country is the same ad even when the employer is written
            # differently ("Kungliga Tekniska Hogskolan" on Platsbanken, "KTH Royal Institute of Technology" on Varbi)
            if not same_org and t == t2 and len(t) >= 30 and c and c == c2:
                same_org = True
            if same_title and same_org:
                keep = _better(out[i], p, kinds)
                other = p if keep is out[i] else out[i]
                keep.also_on = list(dict.fromkeys(keep.also_on + [f"{other.source_name}|{other.url}"]
                                                  + other.also_on))
                keep.flags = list(dict.fromkeys(keep.flags + other.flags))
                keep.deadline = keep.deadline or other.deadline
                keep.score = max(keep.score, other.score)
                out[i] = keep
                merged = True
                break
        if not merged:
            out.append(p)
            keys.append((t, o, u, c))
    return out
