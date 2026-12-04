"""Field expansion: a few keywords become the field definition of the professor finder.

Run:  python -m professor_finder.field_expand --keywords "entrepreneurship, family business" [--write]

Without --write it only writes output/Field_<date>_<keywords>.xlsx (and a .json) for review. With
--write it also saves the result in professors_config.yaml and keeps a copy of the old file (.bak in
the output folder, with the keys blanked out). Settings: field_expansion in professors_config.yaml.

1. Core topics. For each keyword OpenAlex groups the works that mention it (title, abstract or
   keywords; the config's publication years) by primary topic. A topic is core when it holds at
   least min_share of these works and at least min_lift times its usual share of all works. Topics
   whose name matches the keyword (OpenAlex topic search) need only name_match_min_share. Weight
   0.75 to 1: each keyword's strongest topic gets 1.
2. Broad keywords. A keyword whose strongest topic holds less than broad_below of its works (a
   single word such as "strategy") never adds topics on its own text. Without journal evidence (3)
   it is used only inside the subfields where the other keywords have core topics (shares counted
   within those subfields); such topics are core with weight broad_weight, and the workbook says
   the keyword was too broad.
2b. Journal evidence (journal_evidence: auto). A discipline name such as "pharmacology" is broad in
   text because papers use it as an adjective ("non-pharmacological treatment"), while the
   discipline's own papers rarely say it. So for a broad keyword, and for a keyword that names an
   OpenAlex field or subfield, the topics also come from the journals named after the keyword
   (OpenAlex sources whose name holds every word of the keyword, also in plural or close forms such
   as Sciences or Pharmaceutics; searched by name, largest first; at least journal_min_works works;
   at most journal_max; only journals with a top topic in the keyword's fields). A topic is core when
   it holds at least min_share of these journals' works (a journal counts with the square root of its
   size, so big journals count more without one of them deciding alone), min_lift times its usual
   share, and appears in at least journal_min_journals of them. Topics of a broad keyword weigh
   broad_weight to core_floor, unless no specific keyword gave core topics; then they are the centre
   of the field (core_floor to 1). A broad keyword with journal evidence no longer borrows the other
   keywords' subfields.
3. Journals. Recommends core_journals_only from the share of the core topics' works that are in
   core journals, compared with the same share for all fields.
4. Adjacent topics. The most active authors of the core topics (top 200 per batch of 10 topics) and
   the other topics they publish in most. A topic is adjacent when enough of these authors list it
   and its subfield is related: a subfield of a core topic, or any subfield of an OpenAlex field that
   holds related_field_share of the core weight. Weight 0.5 to 0.75, by how many authors list it.
5. Subfield topics. In each subfield that holds at least subfield_min_core core topics, the other
   topics of that subfield are added when at least subfield_min_authors of the most active authors
   list them and the keywords appear there at least subfield_min_lift times as often as usual.
   Weight subfield_weight (0.5). Every kept topic weighs at least 0.5, so that a weighted count of
   field works is never narrower than today's hand-picked list.
6. Related English keywords from the core topics' OpenAlex keywords, and translations of the
   keywords from Wikidata. An item is used only when its description fits a concept or field of
   study and Wikidata classes it as one (subclass of a concept, or an instance of field of study,
   academic discipline, concept); companies, people, works, places and products are rejected.
   When nothing safe is found there is no translation. Every translation is marked "check".
7. Topic groups: every kept topic carries its OpenAlex subfield as its group (res["themes"]), so a
   user can leave out a whole group (for example pharmacy practice) before the search.
8. --write: the topics, grouped by keyword and tier, under `topics` (what the finder uses today);
   weight and tier per topic under the new key `topic_weights`; one fit-term theme per keyword under
   `fit_terms` (the user's own themes stay); core_journals_only; a record of the run in `field_profile`.
"""
from __future__ import annotations

import argparse
import json
import math
import os
import re
import sys
import unicodedata
from collections import Counter, defaultdict
from datetime import date, datetime
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from . import config as config_mod
from .http import BudgetExhausted, Http
from .linkedin import fold
from .openalex import short_id

HERE = Path(__file__).resolve().parent.parent
OPENALEX = "https://api.openalex.org"
WIKIDATA = "https://www.wikidata.org/w/api.php"
SPARQL = "https://query.wikidata.org/sparql"
PROJECT_URL = "https://github.com/FarzadZandi/scientific-scraper"
TOPIC_CHUNK = 10        # OpenAlex slows OR-lists of more than 10 primary_topic.id values to 1 request/second
LOOKUP_BATCH = 50       # IDs per entity look-up (openalex:A1|A2|...)
GROUP_PAGE = 200        # most groups OpenAlex returns per page
MAX_BASE_PAGES = 40     # the 4,516 topics fit in 23 pages of 200
ADJACENT_GROUP = "Adjacent topics"
SUBFIELD_GROUP = "Subfield topics"
TIERS = ("core", "adjacent", "subfield")

DEFAULTS = {
    "min_share": 0.01,              # core: share of the keyword's works in the topic
    "min_lift": 3.0,                # core: times the topic's usual share of all works
    "name_match_min_share": 0.005,  # core: lower share for topics whose name matches the keyword
    "broad_below": 0.10,            # a keyword whose best topic holds less than this is broad
    "max_core_per_keyword": 16,
    "max_core": 40,
    "adjacent_min_authors": 3,
    "adjacent_min_author_share": 0.02,
    "related_field_share": 0.20,
    "max_adjacent": 40,
    "subfield_min_core": 2,         # subfield topics: the subfield holds at least this many core topics
    "subfield_min_authors": 2,      # ... at least this many of the most active authors list the topic
    "subfield_min_lift": 2.0,       # ... and the keywords appear there at least this many times as often as usual
    "max_subfield": 40,
    "core_floor": 0.75,             # weights: core 0.75-1, adjacent 0.5-0.75, subfield 0.5, broad keyword 0.6
    "adjacent_floor": 0.5,
    "adjacent_top": 0.75,
    "subfield_weight": 0.5,
    "broad_weight": 0.6,
    "max_related_keywords": 30,
    "terms_per_theme": 10,
    "fit_weight": 2,
    "journals_min_ratio": 0.5,      # keep core journals when the field's core share is at least half the all-fields share
    "journals_min_share": 0.20,     # used only when the all-fields share is unknown
    "count_extra_topics": True,     # look up works and core-journal shares of non-core topics (for the workbook)
    "languages": ["de", "fr", "it", "es", "pt", "nl", "pl", "cs", "sk", "sl", "hr", "sr", "bg", "ro", "hu",
                  "el", "sv", "da", "nb", "fi", "et", "lv", "lt", "uk", "tr", "ga", "is", "sq", "mk", "ca"],
    "max_cost_usd": 0.10,
    # journals named after a keyword (2b): auto = broad keywords and keywords that name an OpenAlex field or
    # subfield; always = every keyword; never = off
    "journal_evidence": "auto",
    "journal_max": 15,
    "journal_min_works": 1000,
    "journal_min_journals": 2,
    "journal_top_topics": 10,       # a journal is used when one of its top topics is in the keyword's fields
}
JOURNAL_MODES = ("auto", "always", "never")
STOP_WORDS = {"and", "of", "the", "in", "for", "on", "to", "an", "with", "de", "der", "und", "la", "le", "et"}
_SUFFIXES = ("ical", "ics", "ies", "ic", "al", "es", "s", "y", "e")

LANGUAGE_NAMES = {
    "en": "English", "de": "German", "fr": "French", "it": "Italian", "es": "Spanish", "pt": "Portuguese",
    "nl": "Dutch", "pl": "Polish", "cs": "Czech", "sk": "Slovak", "sl": "Slovenian", "hr": "Croatian",
    "sr": "Serbian", "bs": "Bosnian", "bg": "Bulgarian", "ro": "Romanian", "hu": "Hungarian", "el": "Greek",
    "sv": "Swedish", "da": "Danish", "nb": "Norwegian (Bokmal)", "nn": "Norwegian (Nynorsk)", "fi": "Finnish",
    "et": "Estonian", "lv": "Latvian", "lt": "Lithuanian", "uk": "Ukrainian", "tr": "Turkish", "ga": "Irish",
    "is": "Icelandic", "sq": "Albanian", "mk": "Macedonian", "ca": "Catalan", "mt": "Maltese", "eu": "Basque",
    "gl": "Galician", "lb": "Luxembourgish", "ru": "Russian", "be": "Belarusian",
}

# Wikidata classes (P31 "instance of") that mark an item as something other than a concept or field.
BAD_CLASSES = {
    "Q5": "human", "Q4830453": "business", "Q6881511": "enterprise", "Q783794": "company",
    "Q891723": "public company", "Q43229": "organization", "Q163740": "nonprofit organization",
    "Q3918": "university", "Q2085381": "publisher", "Q7366": "song", "Q134556": "single", "Q482994": "album",
    "Q169930": "extended play", "Q105543609": "musical work", "Q2188189": "musical work",
    "Q7302866": "audio track", "Q55850593": "music track with vocals", "Q11424": "film",
    "Q5398426": "television series", "Q21191270": "television series episode", "Q15416": "television program",
    "Q7725634": "literary work", "Q571": "book", "Q47461344": "written work", "Q3331189": "edition",
    "Q13442814": "scholarly article", "Q5633421": "scientific journal", "Q737498": "academic journal",
    "Q1002697": "periodical", "Q7889": "video game", "Q7397": "software", "Q2424752": "product",
    "Q431289": "brand", "Q35127": "website", "Q4167410": "disambiguation page", "Q4167836": "Wikimedia category",
    "Q13406463": "Wikimedia list", "Q101352": "family name", "Q202444": "given name", "Q515": "city",
    "Q486972": "human settlement", "Q532": "village", "Q3957": "town", "Q215380": "musical group",
    "Q1656682": "event",
}
# Classes that mark a concept or field of study (an item with any P279 "subclass of" is a concept too).
GOOD_CLASSES = {
    "Q11862829": "academic discipline", "Q2267705": "field of study", "Q1047113": "specialty",
    "Q2465832": "branch of science", "Q151885": "concept", "Q4671286": "academic major", "Q17737": "theory",
    "Q1914636": "activity", "Q3249551": "process", "Q336": "science", "Q16889133": "class",
}


# ----------------------------------------------------------------------------- HTTP with a cap
class CostCapReached(RuntimeError):
    """The field expansion reached its own OpenAlex spending cap (field_expansion.max_cost_usd)."""


class CappedHttp(Http):
    """The finder's Http client with a spending cap for OpenAlex; cached answers stay free. Spending is
    the larger of the cost OpenAlex reports and an estimate from its price list."""

    PRICE_SEARCH, PRICE_LIST = 0.001, 0.0001

    def __init__(self, *args, max_cost: float = 0.10, **kwargs):
        super().__init__(*args, **kwargs)
        self.max_cost = float(max_cost)
        self.estimated_cost = 0.0

    def spent(self) -> float:
        return max(float(self.stats.get("openalex_cost_usd") or 0.0), self.estimated_cost)

    @classmethod
    def price(cls, full_url: str) -> float:
        parts = urlsplit(full_url)
        if parts.netloc != "api.openalex.org":
            return 0.0
        q = parse_qs(parts.query)
        if any(k == "search" or k.startswith("search.") for k in q) or ".search:" in (q.get("filter") or [""])[0]:
            return cls.PRICE_SEARCH
        if re.fullmatch(r"/[a-z]+/[A-Za-z0-9]+", parts.path) and "filter" not in q:
            return 0.0                                   # singleton GET
        return cls.PRICE_LIST

    def get_json(self, url, params=None, headers=None, max_age_days=None, retries=4):
        full = self.build_url(url, params)
        if urlsplit(full).netloc == "api.openalex.org" and not self.offline:
            age = self.cache_days if max_age_days is None else max_age_days
            if self._read_cache(full, age) is None:
                p = self.price(full)
                if self.spent() + p > self.max_cost + 1e-9:
                    raise CostCapReached(f"the OpenAlex spending cap of ${self.max_cost:g} for this run is reached")
                self.estimated_cost += p
        return super().get_json(url, params=params, headers=headers, max_age_days=max_age_days, retries=retries)


def user_agent(cfg) -> str:
    email = (cfg.get("contact_email") or "").strip()
    return f"ScientificScraper/1.0 (field expansion; {PROJECT_URL}" + (f"; mailto:{email}" if email else "") + ")"


# ----------------------------------------------------------------------------- small helpers
def settings(cfg: dict) -> dict:
    """DEFAULTS, overridden by field_expansion in professors_config.yaml."""
    opts = {k: (list(v) if isinstance(v, list) else v) for k, v in DEFAULTS.items()}
    user = cfg.get("field_expansion")
    if isinstance(user, dict):
        for k, v in user.items():
            if k in DEFAULTS and v is not None:
                opts[k] = v
    for k, v in DEFAULTS.items():
        if isinstance(v, bool):
            opts[k] = bool(opts[k])
        elif isinstance(v, float):
            opts[k] = float(opts[k])
        elif isinstance(v, int):
            opts[k] = int(opts[k])
    langs = opts["languages"]
    if isinstance(langs, str):
        langs = re.split(r"[,|\s]+", langs)
    # YAML 1.1 reads a bare no (Norwegian) as false; Wikidata calls Norwegian Bokmal nb
    opts["languages"] = list(dict.fromkeys("nb" if x is False else str(x).strip().lower()
                                           for x in langs or [] if str(x).strip()))
    mode = (user or {}).get("journal_evidence") if isinstance(user, dict) else None
    if mode is True:
        mode = "always"
    elif mode is False:
        mode = "never"
    mode = str(mode if mode is not None else DEFAULTS["journal_evidence"]).strip().lower()
    opts["journal_evidence"] = mode if mode in JOURNAL_MODES else "auto"
    return opts


def clean_term(term, min_len: int = 3) -> str:
    """The term with spaces tidied, or "" when it is too short or has no letter (no ";", "a", "12")."""
    t = " ".join(str(term or "").split())
    return t if len(t) >= min_len and any(ch.isalpha() for ch in t) else ""


def as_list(value) -> list:
    """A list from a list, or from one string that holds several entries separated by semicolons (as OpenAlex
    gives a topic's legacy_keywords). A string is never iterated character by character."""
    if value is None:
        return []
    if isinstance(value, str):
        return [p for p in re.split(r"\s*;\s*", value) if p.strip()]
    if isinstance(value, (list, tuple, set)):
        return list(value)
    return [value]


_EUROPEAN_SCRIPTS = ("LATIN", "GREEK", "CYRILLIC", "FEMININE ORDINAL", "MASCULINE ORDINAL")


def fits_script(name: str, lang: str) -> bool:
    """For the European languages of LANGUAGE_NAMES, a name must be written in Latin, Greek or Cyrillic letters
    (Wikidata sometimes lists Chinese aliases under Ukrainian, for example). Modifier letters such as the
    Ukrainian apostrophe are fine."""
    if lang not in LANGUAGE_NAMES:
        return True
    for ch in str(name):
        if (ch.isalpha() and unicodedata.category(ch) != "Lm"
                and not unicodedata.name(ch, "").startswith(_EUROPEAN_SCRIPTS)):
            return False
    return True


def parse_keywords(text) -> list[str]:
    """The user's keywords: split at commas, semicolons or new lines; each needs a letter and two characters."""
    parts = text if isinstance(text, (list, tuple)) else re.split(r"[,;\n]+", str(text or ""))
    out, seen = [], set()
    for p in parts:
        k = clean_term(p, min_len=2)
        if k and fold(k) not in seen:
            seen.add(fold(k))
            out.append(k)
    return out


def search_query(keyword: str) -> str:
    """Quote a keyword of several words so OpenAlex searches the phrase (words without operators are ANDed)."""
    k = keyword.strip()
    if '"' in k or re.search(r"\b(AND|OR|NOT)\b", k) or " " not in k:
        return k
    return f'"{k}"'


def plain(keyword: str) -> str:
    return " ".join(str(keyword).replace('"', " ").split())


def stem(word: str) -> str:
    """A light English stem, so that the forms of a word meet: pharmaceutical/pharmaceutics -> pharmaceut,
    pharmacology/pharmacological -> pharmacolog, pharmacy -> pharmac, science/sciences -> scienc."""
    w = fold(word)
    for suf in _SUFFIXES:
        if w.endswith(suf) and len(w) - len(suf) >= 4:
            w = w[:-len(suf)]
            if suf in ("es", "s") and w.endswith("e") and len(w) >= 5:
                w = w[:-1]
            break
    return w


def stems(text: str) -> list[str]:
    return [stem(t) for t in re.findall(r"[a-z]+", fold(plain(text))) if t not in STOP_WORDS and len(t) >= 3]


CLOSE_FORM_MIN = 8      # a stem this long also matches longer forms that start with it (pharmaceut- in Pharmaceutica)


def _same_word(a: str, b: str) -> bool:
    if a == b:
        return True
    short, long_ = (a, b) if len(a) <= len(b) else (b, a)
    return len(short) >= CLOSE_FORM_MIN and long_.startswith(short)


def names_keyword(keyword: str, name: str) -> bool:
    """Every word of the keyword appears in the name, in the same or a close form: "pharmaceutical science" names
    "European Journal of Pharmaceutical Sciences" and "Acta Pharmaceutica Sciencia"; "pharmacology" does not name
    "Pharmacy Practice" (pharmac- is too short to stand for pharmacolog-)."""
    k = set(stems(keyword))
    n = set(stems(name))
    return bool(k) and all(any(_same_word(w, x) for x in n) for w in k)


def slug(keywords, limit: int = 48) -> str:
    parts = (re.sub(r"[^a-z0-9]+", "-", fold(plain(k))).strip("-") for k in keywords[:3])
    s = "-".join(p for p in parts if p)
    return s[:limit].rstrip("-") or "field"


def pct(x) -> str:
    if x is None:
        return ""
    v = 100 * float(x)
    return f"{v:.0f}%" if v >= 10 else f"{v:.1f}%"


def chunks(seq, n):
    seq = list(seq)
    for i in range(0, len(seq), n):
        yield seq[i:i + n]


def place(topic: dict) -> dict:
    """Subfield and field of a topic, or of an entry in an author's topic list."""
    sub, fld = topic.get("subfield") or {}, topic.get("field") or {}
    return {"subfield_id": short_id(sub.get("id")), "subfield": sub.get("display_name") or "",
            "field_id": short_id(fld.get("id")), "field": fld.get("display_name") or ""}


def subfield_index(meta: dict) -> tuple[dict, dict]:
    """(topic -> place, subfield -> {topic: name}) from the topic records and their sibling lists."""
    where, members = {}, defaultdict(dict)
    for tid, t in meta.items():
        p = place(t)
        if not p["subfield_id"]:
            continue
        where[tid] = p
        members[p["subfield_id"]][tid] = t.get("display_name") or ""
        for s in t.get("siblings") or []:
            sid = short_id(s.get("id"))
            if sid:
                where.setdefault(sid, p)
                members[p["subfield_id"]].setdefault(sid, s.get("display_name") or "")
    return where, members


# ----------------------------------------------------------------------------- web calls
class Client:
    """The OpenAlex and Wikidata calls of the field expansion, through the finder's cached Http."""

    def __init__(self, http, api_key: str = ""):
        self.http = http
        self.key = (api_key or "").strip()

    def oa(self, path: str, params: dict):
        params = dict(params)
        if self.key:
            params["api_key"] = self.key
        return self.http.get_json(OPENALEX + path, params=params)

    def keyword_topics(self, query: str, y0: int, y1: int) -> dict | None:
        """Works mentioning the keyword (title, abstract or keywords), grouped by primary topic."""
        years = f"publication_year:{y0}-{y1}"
        form = "search.title_abstract_keywords"
        data = self.oa("/works", {"search.title_abstract_keywords": query, "filter": years,
                                  "group_by": "primary_topic.id", "per-page": GROUP_PAGE})
        if data is None:                                  # the filter form of the same search
            form = "filter title_abstract_keywords.search"
            data = self.oa("/works", {"filter": f"title_abstract_keywords.search:{query},{years}",
                                      "group_by": "primary_topic.id", "per-page": GROUP_PAGE})
        if data is None:
            return None
        groups = [(short_id(g.get("key")), g.get("key_display_name") or "", int(g.get("count") or 0))
                  for g in data.get("group_by") or []]
        groups = [g for g in groups if g[0].startswith("T") and g[2] > 0]
        total = max(int((data.get("meta") or {}).get("count") or 0), sum(g[2] for g in groups))
        return {"total": total, "groups": groups, "form": form}

    def sources(self, query: str):
        """Journals whose name holds the keyword, with their top topics, largest first. OpenAlex's name search
        matches words exactly ("pharmaceutical science" misses "...Pharmaceutical Sciences"), so it runs for the
        whole keyword and for each of its (at most 3) longest words; names_keyword() then keeps the journals that
        hold every word in some form. The general source search fills in when the name searches find nothing.
        None when OpenAlex did not answer."""
        sel = "id,display_name,works_count,is_core,topics"
        words = [w for w in re.findall(r"[^\W\d_]+", plain(query)) if len(w) >= 4 and fold(w) not in STOP_WORDS]
        terms = list(dict.fromkeys([plain(query)] + sorted(words, key=lambda w: (-len(w), w))[:3]))
        found, answered = {}, False
        for term in terms:
            data = self.oa("/sources", {"filter": f"type:journal,display_name.search:{term}",
                                        "sort": "works_count:desc", "per-page": 200 if term != plain(query) else 100,
                                        "select": sel})
            if data is None:
                continue
            answered = True
            for src in data.get("results") or []:
                found.setdefault(src.get("id"), src)
        if not found:
            more = self.oa("/sources", {"search": plain(query), "filter": "type:journal", "per-page": 50, "select": sel})
            if more is not None:
                answered = True
                for src in more.get("results") or []:
                    found.setdefault(src.get("id"), src)
        return list(found.values()) if answered else None

    def taxonomy(self) -> list[dict]:
        """OpenAlex fields and subfields: [{kind, id, name, field_id, field}]."""
        out = []
        data = self.oa("/fields", {"per-page": 50, "select": "id,display_name"})
        for f in (data or {}).get("results") or []:
            fid, name = short_id(f.get("id")), f.get("display_name") or ""
            out.append({"kind": "field", "id": fid, "name": name, "field_id": fid, "field": name})
        for page in (1, 2):
            data = self.oa("/subfields", {"per-page": 200, "page": page, "select": "id,display_name,field"})
            res = (data or {}).get("results") or []
            for sf in res:
                fld = sf.get("field") or {}
                out.append({"kind": "subfield", "id": short_id(sf.get("id")), "name": sf.get("display_name") or "",
                            "field_id": short_id(fld.get("id")), "field": fld.get("display_name") or ""})
            if len(res) < 200:
                break
        return out

    def search_topics(self, query: str) -> list[dict]:
        data = self.oa("/topics", {"search": query, "per-page": 25})
        return (data or {}).get("results") or []

    def topic_sizes(self, y0: int, y1: int) -> tuple[dict, int, bool]:
        """Works per primary topic in the years: every topic with a key (cursor pages), else the top 200."""
        sizes, total, complete = {}, 0, False
        cursor = "*" if self.key else None
        for _ in range(MAX_BASE_PAGES):
            params = {"filter": f"publication_year:{y0}-{y1}", "group_by": "primary_topic.id", "per-page": GROUP_PAGE}
            if cursor:
                params["cursor"] = cursor
            data = self.oa("/works", params)
            if data is None:
                break
            meta = data.get("meta") or {}
            total = max(total, int(meta.get("count") or 0))
            for g in data.get("group_by") or []:
                k = short_id(g.get("key"))
                if k.startswith("T"):
                    sizes[k] = int(g.get("count") or 0)
            if not cursor:
                break
            cursor = meta.get("next_cursor")
            if not cursor:
                complete = True
                break
        return sizes, total, complete

    def works_total(self, y0=None, y1=None, core: bool = False) -> int:
        parts = [f"publication_year:{y0}-{y1}"] if y0 else []
        if core:
            parts.append("primary_location.source.is_core:true")
        params = {"filter": ",".join(parts)} if parts else {}
        params.update({"select": "id", "per-page": 1})
        data = self.oa("/works", params)
        return int(((data or {}).get("meta") or {}).get("count") or 0)

    def topics(self, ids) -> dict:
        out = {}
        for chunk in chunks([i for i in dict.fromkeys(ids) if i], LOOKUP_BATCH):
            data = self.oa("/topics", {"filter": "openalex:" + "|".join(chunk), "per-page": LOOKUP_BATCH})
            for t in (data or {}).get("results") or []:
                out[short_id(t.get("id"))] = t
        return out

    def topic_counts(self, ids, y0: int, y1: int, core: bool) -> dict:
        out = {}
        for chunk in chunks(ids, TOPIC_CHUNK):
            flt = f"primary_topic.id:{'|'.join(chunk)},publication_year:{y0}-{y1}"
            if core:
                flt += ",primary_location.source.is_core:true"
            data = self.oa("/works", {"filter": flt, "group_by": "primary_topic.id", "per-page": GROUP_PAGE})
            for g in (data or {}).get("group_by") or []:
                k = short_id(g.get("key"))
                if k:
                    out[k] = int(g.get("count") or 0)
        return out

    def top_authors(self, ids, y0: int, y1: int, core: bool) -> tuple[dict, int]:
        """Most active authors in the topics: the top 200 per batch of 10 topics, works summed."""
        works, batches = defaultdict(int), 0
        for chunk in chunks(ids, TOPIC_CHUNK):
            flt = f"primary_topic.id:{'|'.join(chunk)},publication_year:{y0}-{y1}"
            if core:
                flt += ",primary_location.source.is_core:true"
            data = self.oa("/works", {"filter": flt, "group_by": "authorships.author.id", "per-page": GROUP_PAGE})
            batches += 1
            for g in (data or {}).get("group_by") or []:
                k = short_id(g.get("key"))
                if k.startswith("A"):
                    works[k] += int(g.get("count") or 0)
        return dict(works), batches

    def authors(self, ids) -> dict:
        out = {}
        for chunk in chunks(ids, LOOKUP_BATCH):
            data = self.oa("/authors", {"filter": "openalex:" + "|".join(chunk), "per-page": LOOKUP_BATCH,
                                        "select": "id,display_name,works_count,topics"})
            for a in (data or {}).get("results") or []:
                out[short_id(a.get("id"))] = a
        return out

    def wd_search(self, term: str):
        data = self.http.get_json(WIKIDATA, params={"action": "wbsearchentities", "search": term, "language": "en",
                                                    "uselang": "en", "type": "item", "limit": 10, "format": "json"},
                                  max_age_days=30)
        if data is None:
            return None
        return data.get("search") or []

    def wd_labels(self, qid: str, languages) -> dict:
        data = self.http.get_json(WIKIDATA, params={"action": "wbgetentities", "ids": qid,
                                                    "props": "labels|aliases|descriptions",
                                                    "languages": "|".join(languages), "format": "json"},
                                  max_age_days=30)
        return ((data or {}).get("entities") or {}).get(qid) or {}

    def wd_classes(self, qids) -> dict | None:
        """P31 (instance of) and P279 (subclass of) of Wikidata items in one query; None when it fails."""
        qids = [q for q in dict.fromkeys(qids) if re.fullmatch(r"Q\d+", q or "")]
        if not qids:
            return {}
        sparql = ("PREFIX wd: <http://www.wikidata.org/entity/>\nPREFIX wdt: <http://www.wikidata.org/prop/direct/>\n"
                  "SELECT ?item ?p ?class WHERE { VALUES ?item { " + " ".join(f"wd:{q}" for q in qids) + " } "
                  "VALUES ?p { wdt:P31 wdt:P279 } ?item ?p ?class . }")
        data = self.http.get_json(SPARQL, params={"format": "json", "query": sparql},
                                  headers={"Accept": "application/sparql-results+json"}, max_age_days=30)
        if data is None:
            return None
        out = {q: {"P31": set(), "P279": set()} for q in qids}
        for b in ((data.get("results") or {}).get("bindings") or []):
            q = (b.get("item") or {}).get("value", "").rsplit("/", 1)[-1]
            p = (b.get("p") or {}).get("value", "").rsplit("/", 1)[-1]
            c = (b.get("class") or {}).get("value", "").rsplit("/", 1)[-1]
            if q in out and p in out[q] and c:
                out[q][p].add(c)
        return out


# ----------------------------------------------------------------------------- core topics
def base_share(tid: str, base: dict, meta: dict):
    """The topic's usual share of all works: works in the years, or all-time counts without a key."""
    sizes, total = base.get("sizes") or {}, base.get("total") or 0
    if tid in sizes and total:
        return sizes[tid] / total
    wc, all_time = (meta.get(tid) or {}).get("works_count"), base.get("all_time_total")
    if wc and all_time:
        return wc / all_time
    return None


def taxonomy_matches(keyword: str, tax: list[dict]) -> list[dict]:
    """The OpenAlex fields and subfields whose name holds every word of the keyword."""
    return [t for t in tax if names_keyword(keyword, t["name"])]


def wants_journals(mode: str, broad: bool, named: list) -> bool:
    if mode == "always":
        return True
    if mode == "never":
        return False
    return broad or bool(named)


def journal_evidence(keyword: str, found: list | None, target_fields: set, base: dict, meta: dict,
                     opts: dict) -> dict:
    """Topics of the journals named after the keyword. Each journal counts the same: a topic's share is the mean,
    over the journals, of the share of the journal's works in that topic."""
    out = {"keyword": keyword, "journals": [], "skipped": [], "rows": [], "target_fields": sorted(target_fields),
           "answered": found is not None}
    cands = []
    for src in found or []:
        name = src.get("display_name") or ""
        if not names_keyword(keyword, name):
            continue
        works = int(src.get("works_count") or 0)
        if works < opts["journal_min_works"]:
            out["skipped"].append(f"{name}: only {works} works")
            continue
        tops = sorted(src.get("topics") or [], key=lambda t: -int(t.get("count") or 0))
        fields_ = {short_id((t.get("field") or {}).get("id")) for t in tops[:opts["journal_top_topics"]]}
        if target_fields and not (fields_ & target_fields):
            out["skipped"].append(f"{name}: its main topics are outside the keyword's fields")
            continue
        cands.append({"id": short_id(src.get("id")), "name": name, "works": works,
                      "is_core": bool(src.get("is_core")), "topics": tops})
    if any(c["is_core"] for c in cands):                 # core journals only, when there are any
        out["skipped"] += [f"{c['name']}: not a core journal" for c in cands if not c["is_core"]]
        cands = [c for c in cands if c["is_core"]]
    cands.sort(key=lambda c: (-c["works"], c["id"]))
    used = cands[:opts["journal_max"]]
    n = len(used)
    out["journals"] = [{k: c[k] for k in ("id", "name", "works", "is_core")} for c in used]
    if not n:
        return out
    share, seen, info, counts = defaultdict(float), Counter(), {}, defaultdict(int)
    weight = {c["id"]: math.sqrt(c["works"]) for c in used}
    wsum = sum(weight.values()) or 1.0
    for c in used:
        for t in c["topics"]:
            tid = short_id(t.get("id"))
            if not tid.startswith("T"):
                continue
            share[tid] += int(t.get("count") or 0) / c["works"] * weight[c["id"]] / wsum
            counts[tid] += int(t.get("count") or 0)
            seen[tid] += 1
            info.setdefault(tid, {"name": t.get("display_name") or "", **place(t)})
    need = min(opts["journal_min_journals"], n) if n >= 3 else 1
    top = max(share.values()) if share else 0.0
    rows = []
    for tid in sorted(share, key=lambda t: (-share[t], t)):
        b = base_share(tid, base, meta)
        lift = share[tid] / b if b else None
        ok = share[tid] >= opts["min_share"] and (lift is None or lift >= opts["min_lift"]) and seen[tid] >= need
        why = (f'{pct(share[tid])} of the works of {n} journal(s) named after "{keyword}" ({seen[tid]} list it)'
               + (f", {lift:.0f}x the usual rate" if lift else ""))
        if not ok:
            why += (f" (needs {pct(opts['min_share'])}, {opts['min_lift']:g}x and {need} journals)")
        rows.append({"keyword": keyword, "id": tid, "name": info[tid]["name"], "share": share[tid], "lift": lift,
                     "journals": seen[tid], "journal_works": counts[tid], "status": "keep" if ok else "drop", "why": why, "rel": share[tid] / top
                     if top else 0.0, **{k: info[tid][k] for k in ("subfield_id", "subfield", "field_id", "field")}})
    kept = [r for r in rows if r["status"] == "keep"]
    for r in kept[opts["max_core_per_keyword"]:]:
        r["status"], r["why"] = "drop", r["why"] + f'; beyond the {opts["max_core_per_keyword"]} strongest topics'
    out["rows"] = rows
    return out


def pick_core(searches: list, base: dict, meta: dict, opts: dict,
              journals: dict | None = None) -> tuple[dict, list, dict]:
    """Core topics from the keyword searches. Returns (core by topic ID, every scored row, info).
    Core records found by a specific keyword carry anchor=True; only those steer journals and authors."""
    min_share, min_lift = opts["min_share"], opts["min_lift"]
    name_min = opts["name_match_min_share"]
    per_kw = []
    for s in searches:
        kw, n_all, hits = s["keyword"], s.get("total") or 0, set(s.get("name_hits") or [])
        rows = []
        for tid, name, c in s.get("groups") or []:
            share = c / n_all if n_all else 0.0
            b = base_share(tid, base, meta)
            lift = share / b if b else None
            rows.append({"keyword": kw, "id": tid, "name": name or (meta.get(tid) or {}).get("display_name", ""),
                         "count": c, "share": share, "lift": lift, "name_hit": tid in hits, "status": "", "why": ""})
        rows.sort(key=lambda r: (-r["share"], r["id"]))
        top = rows[0]["share"] if rows else 0.0
        per_kw.append({"keyword": kw, "rows": rows, "top": top, "total": n_all,
                       "top_name": rows[0]["name"] if rows else "", "broad": bool(rows) and top < opts["broad_below"]})

    def judge(r, kw, share, extra=""):
        lift_ok = r["lift"] is None or r["lift"] >= min_lift
        rate = f", {r['lift']:.0f}x the usual rate" if r["lift"] else ""
        if share >= min_share and lift_ok:
            return "keep", f'{pct(share)} of the works on "{kw}"{extra}{rate}'
        if r["name_hit"] and share >= name_min and lift_ok:
            return "keep", f'topic name matches "{kw}"; {pct(share)} of its works{extra}{rate}'
        if not lift_ok and (share >= min_share or (r["name_hit"] and share >= name_min)):
            return "drop", (f'{pct(share)} of the works on "{kw}"{extra} but only {r["lift"]:.1f}x the usual rate '
                            f'(a big general topic; needs {min_lift:g}x)')
        return "drop", (f'topic name matches "{kw}", but ' if r["name_hit"] else "") + \
            f'only {pct(share)} of the works on "{kw}"{extra} (needs {pct(name_min if r["name_hit"] else min_share)})'

    journals = journals or {}

    def add_journal_topics(kw: str, lo: float, hi: float, anchor: bool, label: str) -> list[str]:
        added = []
        top = None
        for r in (journals.get(kw) or {}).get("rows") or []:
            if r["status"] != "keep":
                continue
            top = top or r["share"]
            rel = r["share"] / top if top else 0.0
            weight = round(lo + (hi - lo) * rel, 2)
            strength = round(0.5 + 0.5 * rel, 2) if anchor else 0.0
            why = f"{label}{r['why']}"
            rec = core.get(r["id"])
            if rec is None:
                rec = core[r["id"]] = {"id": r["id"], "name": r["name"], "tier": "core", "weight": weight,
                                       "strength": strength, "anchor": anchor, "group": kw, "found_by": [],
                                       "shares": {}, "lifts": {}, "whys": [], "name_hit": False, "journal": True,
                                       **{x: r.get(x, "") for x in ("subfield_id", "subfield", "field_id", "field")}}
                added.append(r["id"])
            else:
                if anchor and strength > rec["strength"]:
                    rec["strength"], rec["anchor"] = strength, True
                if weight > rec["weight"]:
                    rec["weight"], rec["group"] = weight, kw
            if kw not in rec["found_by"]:
                rec["found_by"].append(kw)
            rec["shares"].setdefault(f"{kw} (journals)", r["share"])
            rec["lifts"].setdefault(f"{kw} (journals)", r["lift"])
            rec["whys"].append(why)
        return added

    # specific keywords: the anchor of the field
    core: dict[str, dict] = {}
    for k in per_kw:
        if k["broad"]:
            continue
        for r in k["rows"]:
            r["status"], r["why"] = judge(r, k["keyword"], r["share"])
        kept = [r for r in k["rows"] if r["status"] == "keep"]
        for r in kept[opts["max_core_per_keyword"]:]:
            r["status"], r["why"] = "drop", f'beyond the {opts["max_core_per_keyword"]} strongest topics of "{k["keyword"]}"'
        kept = kept[:opts["max_core_per_keyword"]]
        if not kept:
            continue
        top = kept[0]["share"]
        for r in kept:
            rel = r["share"] / top
            strength = round(0.5 + 0.5 * rel, 2)           # ordering key (fixed, so the topic batches stay stable)
            weight = round(opts["core_floor"] + (1 - opts["core_floor"]) * rel, 2)
            rec = core.setdefault(r["id"], {"id": r["id"], "name": r["name"], "tier": "core", "weight": 0.0,
                                            "strength": 0.0, "anchor": True, "group": k["keyword"], "found_by": [],
                                            "shares": {}, "lifts": {}, "whys": [], "name_hit": False})
            rec["found_by"].append(k["keyword"])
            rec["shares"][k["keyword"]] = r["share"]
            rec["lifts"][k["keyword"]] = r["lift"]
            rec["whys"].append(r["why"])
            rec["name_hit"] = rec["name_hit"] or r["name_hit"]
            if strength > rec["strength"]:
                rec["strength"], rec["weight"], rec["group"] = strength, weight, k["keyword"]
    journal_added = {}
    for k in per_kw:
        if not k["broad"] and (journals.get(k["keyword"]) or {}).get("rows"):
            journal_added[k["keyword"]] = add_journal_topics(k["keyword"], opts["core_floor"], 1.0, True,
                                                             "journals: ")
    specific_anchor = any(c["anchor"] for c in core.values())
    for k in per_kw:
        if k["broad"] and any(r["status"] == "keep" for r in (journals.get(k["keyword"]) or {}).get("rows") or []):
            if specific_anchor:
                lo, hi, anchor = opts["broad_weight"], opts["core_floor"], False
            else:
                lo, hi, anchor = opts["core_floor"], 1.0, True
            journal_added[k["keyword"]] = add_journal_topics(k["keyword"], lo, hi, anchor, "journals: ")
            k["by_journals"] = True
    if len(core) > opts["max_core"]:
        order = sorted(core.values(), key=lambda c: (-c["strength"], -sum(c["shares"].values()), c["id"]))
        for c in order[opts["max_core"]:]:
            core.pop(c["id"])
            for k in per_kw:
                for r in k["rows"]:
                    if r["id"] == c["id"] and r["status"] == "keep":
                        r["status"], r["why"] = "drop", f'beyond the {opts["max_core"]} strongest core topics'
    for c in core.values():
        if meta.get(c["id"]) or not c.get("subfield_id"):
            c.update(place(meta.get(c["id"]) or {}))
    # the subfields the specific keywords point to: those holding several core topics
    where, members = subfield_index(meta)
    counts = Counter(c.get("subfield_id") for c in core.values() if c.get("subfield_id"))
    context = {s for s, n in counts.items() if n >= opts["subfield_min_core"]} or set(counts)
    notes = []
    for k in per_kw:
        if not k["broad"]:
            continue
        kw = k["keyword"]
        head = (f'"{kw}" is too broad: {k["total"]:,} works mention it and its strongest topic '
                f'({k["top_name"] or "none"}) holds only {pct(k["top"])} of them.')
        if k.get("by_journals"):
            je = journals.get(kw) or {}
            for r in k["rows"]:
                r["status"], r["why"] = "drop", (f'"{kw}" is broad in text; its topics come from the journals '
                                                 f'named after it')
            names = ", ".join(j["name"] for j in (je.get("journals") or [])[:4])
            notes.append(f'"{kw}" is broad in text ({k["total"]:,} works mention it; the strongest topic holds only '
                         f'{pct(k["top"])}), so its topics come from {len(je.get("journals") or [])} journals named '
                         f'after it ({names}): {len(journal_added.get(kw) or [])} topic(s).')
            continue
        if not core:
            for r in k["rows"]:
                r["status"], r["why"] = "drop", f'"{kw}" is too broad and no specific keyword gives it a context'
            notes.append(head + " None of your keywords is specific enough to give it a context, so it added no "
                                "topics. Add a more specific keyword or phrase.")
            continue
        inside = {r["id"] for r in k["rows"] if (where.get(r["id"]) or {}).get("subfield_id") in context}
        total_inside = sum(r["count"] for r in k["rows"] if r["id"] in inside) or 1
        added = []
        for r in k["rows"]:
            if r["id"] not in inside:
                r["status"], r["why"] = "drop", (f'"{kw}" is a broad keyword, and this topic is outside the subfields '
                                                 f'of your other keywords')
                continue
            r["share_inside"] = r["count"] / total_inside
            r["status"], r["why"] = judge(r, kw, r["share_inside"], extra=" inside the subfields of your other keywords")
            if r["status"] != "keep":
                continue
            if r["id"] in core:
                c = core[r["id"]]
                c["found_by"].append(kw)
                c["shares"][kw] = r["share"]
                c["lifts"][kw] = r["lift"]
                c["whys"].append(r["why"])
                continue
            added.append(r["id"])
            core[r["id"]] = {"id": r["id"], "name": r["name"], "tier": "core", "weight": opts["broad_weight"],
                             "strength": 0.0, "anchor": False, "group": kw, "found_by": [kw], "shares": {kw: r["share"]},
                             "lifts": {kw: r["lift"]}, "whys": [f"broad keyword: {r['why']}"], "name_hit": r["name_hit"],
                             **(where.get(r["id"]) or place(meta.get(r["id"]) or {}))}
        notes.append(head + f" It was used only together with your other keywords, inside the {len(context)} "
                            f"subfields where they have core topics, and added {len(added)} topic(s) there. "
                            "A more specific phrase gives better topics.")
    for c in core.values():
        c["why"] = "; ".join(c["whys"])
    info = {"context_subfields": sorted(context), "broad": [k["keyword"] for k in per_kw if k["broad"]],
            "notes": notes, "subfield_core_counts": dict(counts),
            "per_keyword": [{"keyword": k["keyword"], "total": k["total"], "top": k["top"], "top_name": k["top_name"],
                             "broad": k["broad"], "kept": sum(1 for r in k["rows"] if r["status"] == "keep"),
                             "journal_topics": len(journal_added.get(k["keyword"]) or []),
                             "journals": [j["name"] for j in (journals.get(k["keyword"]) or {}).get("journals") or []]}
                            for k in per_kw],
            "journal_added": journal_added}
    rows = [r for k in per_kw for r in k["rows"]]
    return core, rows, info


# ----------------------------------------------------------------------------- journals
def journals_advice(core_ids, all_counts: dict, core_counts: dict, global_all: int, global_core: int,
                    opts: dict, years) -> dict:
    a = sum(all_counts.get(t, 0) for t in core_ids)
    c = sum(core_counts.get(t, 0) for t in core_ids)
    share = c / a if a else None
    g = global_core / global_all if global_all and global_core else None
    if share is None:
        return {"recommend": None, "share": None, "all_fields_share": g, "limit": None,
                "text": "The core topics have no works in these years, so there is no recommendation."}
    if g:
        limit = opts["journals_min_ratio"] * g
        rule = f"at least {opts['journals_min_ratio']:g} times the all-fields share of {pct(g)}"
    else:
        limit = opts["journals_min_share"]
        rule = f"at least {pct(limit)} (the all-fields share was not available)"
    rec = share >= limit
    text = (f"{pct(share)} of the core topics' works {years[0]}-{years[1]} are in core journals"
            + (f" (all fields: {pct(g)})" if g else "") + ". "
            + ("Keep core_journals_only: true; it removes most predatory and local outlets." if rec else
               "Set core_journals_only: false; the core-journal filter would drop most of this field's work."))
    return {"recommend": rec, "share": share, "all_fields_share": g, "limit": limit, "rule": rule, "text": text,
            "works": a, "core_works": c}


# ----------------------------------------------------------------------------- adjacent and subfield topics
def pick_adjacent(core: dict, pool: dict, records: dict, opts: dict) -> tuple[dict, list, dict, dict]:
    """Topics that the most active authors of the core topics also list among their main topics.
    Also returns how many of these authors list each topic (for the subfield tier)."""
    core_ids = set(core)
    core_subfields = {c.get("subfield_id") for c in core.values()} - {"", None}
    weight_sum = sum(c["weight"] for c in core.values()) or 1.0
    mass, names = defaultdict(float), {}
    for c in core.values():
        if c.get("field_id"):
            mass[c["field_id"]] += c["weight"] / weight_sum
            names[c["field_id"]] = c.get("field") or ""
    strong = {f for f, m in mass.items() if m >= opts["related_field_share"]}
    count, works, info = defaultdict(int), defaultdict(int), {}
    authors = [a for a in pool if a in records]
    for aid in authors:
        for t in records[aid].get("topics") or []:
            tid = short_id(t.get("id"))
            if not tid or tid in core_ids:
                continue
            count[tid] += 1
            works[tid] += int(t.get("count") or 0)
            if tid not in info:
                info[tid] = {"name": t.get("display_name") or "", **place(t)}
    size = len(authors)
    need = max(opts["adjacent_min_authors"], math.ceil(opts["adjacent_min_author_share"] * size))
    rows, kept = [], []
    for tid in sorted(count, key=lambda t: (-count[t], -works[t], t)):
        i = info[tid]
        if i["subfield_id"] in core_subfields:
            relation = f'subfield {i["subfield"]} also holds core topics'
        elif i["field_id"] in strong:
            relation = f'field {i["field"]} holds {pct(mass[i["field_id"]])} of the core weight'
        else:
            relation = ""
        listed = f"{count[tid]} of the {size} most active authors in the core topics list it"
        if count[tid] < need:
            status, why = "drop", f"{listed} (needs {need})"
        elif not relation:
            status, why = "drop", f'{listed}, but its subfield ({i["subfield"] or "unknown"}) is not related to the core topics'
        elif len(kept) >= opts["max_adjacent"]:
            status, why = "drop", f"{listed}; beyond the {opts['max_adjacent']} most shared topics"
        else:
            status, why = "keep", f"{listed}; {relation}"
            kept.append(tid)
        rows.append({"id": tid, "name": i["name"], "authors": count[tid], "author_works": works[tid],
                     "status": status, "why": why, **{k: i[k] for k in ("subfield_id", "subfield", "field_id", "field")}})
    top = count[kept[0]] if kept else 1
    lo, hi = opts["adjacent_floor"], opts["adjacent_top"]
    adjacent = {}
    for r in rows:
        if r["status"] == "keep":
            adjacent[r["id"]] = {**r, "tier": "adjacent", "weight": round(lo + (hi - lo) * r["authors"] / top, 2),
                                 "pool": size}
    return adjacent, rows, {"pool": size, "need": need, "core_subfields": sorted(core_subfields),
                            "strong_fields": sorted(names.get(f, f) for f in strong)}, dict(count)


def keyword_lifts(core_rows: list) -> dict:
    """The highest rate of any keyword in each topic, relative to the topic's usual share of all works."""
    out = {}
    for r in core_rows:
        if r.get("lift") and r["lift"] > out.get(r["id"], 0):
            out[r["id"]] = r["lift"]
    return out


def pick_subfield(core: dict, adjacent: dict, author_counts: dict, pool_size: int, meta: dict, lifts: dict,
                  opts: dict) -> tuple[dict, list, dict]:
    """Other topics of the subfields that hold several core topics, when the field's most active authors
    publish in them and the keywords appear there more often than usual."""
    where, members = subfield_index(meta)
    counts = Counter(c.get("subfield_id") for c in core.values() if c.get("anchor") and c.get("subfield_id"))
    subs = sorted(s for s, n in counts.items() if n >= opts["subfield_min_core"])
    taken = set(core) | set(adjacent)
    rows = []
    for s in subs:
        for tid, name in members.get(s, {}).items():
            if tid in taken:
                continue
            n, lift = author_counts.get(tid, 0), lifts.get(tid)
            p = where.get(tid) or {}
            sub_text = f'in subfield {p.get("subfield", s)}, which holds {counts[s]} core topics'
            if n < opts["subfield_min_authors"]:
                status, why = "drop", (f"{sub_text}, but only {n} of the {pool_size} most active authors list it "
                                       f"(needs {opts['subfield_min_authors']})")
            elif (lift or 0) < opts["subfield_min_lift"]:
                status, why = "drop", (f"{sub_text}; {n} of the {pool_size} most active authors list it, but your "
                                       f"keywords rarely appear there (needs {opts['subfield_min_lift']:g}x the usual rate)")
            else:
                status = "keep"
                why = f"{sub_text}; {n} of the {pool_size} most active authors list it" + (
                    f"; your keywords appear there {lift:.0f}x as often as usual" if lift else "")
            rows.append({"id": tid, "name": name, "authors": n, "lift": lift, "status": status, "why": why,
                         "subfield_core": counts[s], **p})
    rows.sort(key=lambda r: (r["status"] != "keep", -r["authors"], -(r["lift"] or 0), r["id"]))
    kept = [r for r in rows if r["status"] == "keep"]
    for r in kept[opts["max_subfield"]:]:
        r["status"], r["why"] = "drop", f"{r['why']}; beyond the {opts['max_subfield']} strongest subfield topics"
    subfield = {r["id"]: {**r, "tier": "subfield", "weight": opts["subfield_weight"], "pool": pool_size}
                for r in kept[:opts["max_subfield"]]}
    return subfield, rows, {"subfields": [{"id": s, "name": next(iter(v["subfield"] for v in where.values()
                                                                       if v["subfield_id"] == s), s),
                                           "core_topics": counts[s], "topics": len(members.get(s, {}))} for s in subs]}


# ----------------------------------------------------------------------------- keywords and translations
def topic_keywords(topic: dict) -> list[tuple[str, float]]:
    """(keyword, score) pairs of a topic: the October 2026 keyword list with scores and the old phrases.
    OpenAlex gives legacy_keywords as one string ("Entrepreneurial Orientation; Opportunity Recognition; ..."),
    so it is split at the semicolons; terms shorter than 3 characters or without a letter are dropped."""
    out = []
    for k in as_list(topic.get("keywords")):
        if isinstance(k, dict):
            try:
                score = float(k.get("score") or 0.5)
            except (TypeError, ValueError):
                score = 0.5
            out.append((k.get("display_name") or "", score))
        elif k is not None:
            out.append((str(k), 0.5))
    for k in as_list(topic.get("legacy_keywords")):
        out.append(((k.get("display_name") or "") if isinstance(k, dict) else str(k), 0.3))
    return [(t, s) for t, s in ((clean_term(n), s) for n, s in out) if t]


def related_keywords(keywords, core: dict, meta: dict, translations: list, opts: dict) -> list[dict]:
    mine = {fold(plain(k)) for k in keywords}
    score, display, topics_of = defaultdict(float), {}, defaultdict(list)
    theme = defaultdict(lambda: defaultdict(float))
    for tid, c in core.items():
        seen = set()
        for name, s in topic_keywords(meta.get(tid) or {}):
            key = fold(name)
            if key in mine or key in seen:
                continue
            seen.add(key)
            display.setdefault(key, name)
            v = c["weight"] * s
            score[key] += v
            theme[key][c["group"]] += v
            topics_of[key].append(c["name"])
    out = [{"term": display[k], "score": round(score[k], 3), "theme": max(theme[k].items(), key=lambda kv: kv[1])[0],
            "source": "OpenAlex keywords of the core topics", "topics": topics_of[k]} for k in score]
    out.sort(key=lambda r: (-r["score"], r["term"].lower()))
    out = out[:opts["max_related_keywords"]]
    have = {fold(r["term"]) for r in out} | mine
    for t in translations:
        for alias in as_list(t.get("aliases_en")):
            alias = clean_term(alias)
            if alias and fold(alias) not in have:
                have.add(fold(alias))
                out.append({"term": alias, "score": None, "theme": t["keyword"], "topics": [],
                            "source": f"Wikidata, other English name of {t['qid']} (check)"})
    return out


_HEAD = r"\s*(\(.*\))?\s*$"            # the noun ends the description, as in "American technology company"
# (what, pattern, short_only): short_only patterns apply to short noun phrases (five words or fewer, not
# "type of ..."), the way Wikidata describes one company, person or product.
REJECT = [
    ("a song, album or other recording", r"\b(song|single|vocal track|track|album|ep|extended play|mixtape|soundtrack|"
                                         r"studio recording)\b", False),
    ("a book or periodical", r"\b(book|novel|novella|short story|poem|magazine|newspaper|periodical|journal|comic|manga)\b"
                             r"|\b(play|drama) (by|written)\b", False),
    ("a film or broadcast", r"\b(film|movie|documentary|television|tv|sitcom|telenovela|podcast|episode)\b"
                            r"|\b(web|tv|television|film) series\b", False),
    ("an article or thesis", r"\b(scholarly|scientific|research|journal|news) article\b|\b(thesis|dissertation|preprint)\b"
                             r"|^article$", False),
    ("a person or a name", r"\b(born|died|family name|surname|given name|first name)\b", False),
    ("a person", r"\b(politician|businessman|businesswoman|businessperson|actor|actress|singer|rapper|musician|writer|"
                 r"footballer|painter|economist|historian|sociologist|philosopher|scientist|researcher|professor|"
                 r"academic|engineer|lawyer|journalist|entrepreneur|investor|artist|composer|athlete|player)" + _HEAD,
     True),
    ("a band or group", r"\b(band|musical group|duo|trio|orchestra|choir)\b", False),
    ("a place", r"\b(village|town|city|municipality|commune|county|district|province|river|lake|mountain|"
                r"island|street|neighbou?rhood|capital of)\b", False),
    ("a company or organisation", r"\b(company|corporation|conglomerate|manufacturer|startup|retailer|bank|airline|"
                                  r"publisher|record label|firm|organi[sz]ation|institute|university|school|college|"
                                  r"foundation|association|agency|ministry|party|club|team|consultancy|"
                                  r"observatory|centre|center)" + _HEAD, True),
    ("a company or organisation", r"\b(company|corporation|firm|organi[sz]ation|institute|university|school|college|"
                                  r"foundation|association|agency|ministry|party|club|team|group|unit of research) "
                                  r"(based|headquartered|founded|located|registered) in\b"
                                  r"|\b(company|unit of research|research group) in (the )?[a-z]+,"
                                  r"|\b(non-?profit|charitable) organi[sz]ation\b", False),
    ("a product or brand", r"\b(brand|product|model|device|smartphone|vehicle|car|drug|medication|software|app|"
                           r"application|platform|website|web site|service|genre)" + _HEAD, True),
    ("a product or brand", r"\b(video game|board game|mobile app|itunes)\b", False),
    ("a Wikimedia page", r"\b(wikimedia|wikipedia|disambiguation|category|template|list of)\b", False),
    ("an artwork or event", r"\b(painting|sculpture|artwork|photograph|exhibition|festival|conference|award|"
                            r"prize|tournament|election)\b", False),
    ("a dated work or event", r"^(1[5-9]|20)\d\d\b|\b(published|released|recorded|developed) (in|on|by)\b", False),
]
_GENERIC = re.compile(r"^(a |an |the )?(type|kind|form|class|category|branch|field|area|subfield|part) of\b")
FIT = re.compile(r"\b(field|fields|discipline|branch|study|studies|science|sciences|scientific|theory|concept|notion|"
                 r"area|subfield|domain|process|practice|activity|activities|phenomenon|approach|method|management|"
                 r"economics|economic|economy|business|businesses|enterprise|commerce|trade|history|historiography|"
                 r"period|era|ages|philosophy|sociology|psychology|politics|law|policy|strategy|plan|planning|"
                 r"innovation|research|type|form|kind|aspect|system|set|creation|value)\b"
                 r"|^(company|business|firm|enterprise|organi[sz]ation) (that|which|in which|whose|owned|run|controlled)\b")


def judge_item(item: dict) -> tuple[str, str]:
    """('fit' | 'possible' | 'rejected', reason) for one Wikidata search result, from its description."""
    desc = fold((item.get("description") or "").strip())
    if not desc:
        return "rejected", "no description, so the meaning cannot be checked"
    short = len(desc.split()) <= 5 and not _GENERIC.match(desc)
    for what, pattern, short_only in REJECT:
        if (short or not short_only) and re.search(pattern, desc):
            return "rejected", f"the description reads like {what}"
    if FIT.search(desc):
        return "fit", "the description fits a field of study or concept"
    return "possible", "the description names no field or concept; used only with an exact name match"


def judge_classes(classes: dict | None) -> tuple[bool, str]:
    """Is the item a concept or field of study by its Wikidata classes?"""
    p31, p279 = set((classes or {}).get("P31") or ()), set((classes or {}).get("P279") or ())
    bad = sorted(BAD_CLASSES[c] for c in p31 if c in BAD_CLASSES)
    if bad:
        return False, f"Wikidata classes it as {', '.join(bad)}"
    if p279:
        return True, "Wikidata classes it as a kind of something (subclass of), so a concept"
    good = sorted(GOOD_CLASSES[c] for c in p31 if c in GOOD_CLASSES)
    if good:
        return True, f"Wikidata classes it as {', '.join(good)}"
    return False, "Wikidata does not class it as a concept or field of study"


def name_match(term: str, item: dict) -> str:
    t = fold(plain(term))
    names = [item.get("label") or ""] + list(item.get("aliases") or []) + [(item.get("match") or {}).get("text") or ""]
    folded = [fold(n).strip() for n in names if n]
    if t in folded:
        return "exact"
    words = set(re.findall(r"\w+", t))
    if words and any(words <= set(re.findall(r"\w+", n)) for n in folded):
        return "close"
    return "different"


def choose_item(term: str, results: list) -> tuple[list, list]:
    """(candidates worth a class check, best first; every result with its verdict)."""
    rows = []
    for rank, r in enumerate(results or [], 1):
        verdict, why = judge_item(r)
        rows.append({"rank": rank, "qid": r.get("id") or "", "label": r.get("label") or "",
                     "description": r.get("description") or "", "match": name_match(term, r),
                     "verdict": verdict, "reason": why, "classes": "", "chosen": False})
    order = []
    for want in (("fit", "exact"), ("possible", "exact"), ("fit", "close")):
        order += [row for row in rows if (row["verdict"], row["match"]) == want]
    return order, rows


def label_value(ent: dict, lang: str) -> str:
    """A Wikidata item's label in one language ("" when there is none)."""
    label = ((ent or {}).get("labels") or {}).get(lang)
    return str((label.get("value") if isinstance(label, dict) else label) or "")


def alias_values(ent: dict, lang: str) -> list[str]:
    """A Wikidata item's aliases in one language, as plain strings (never split into characters)."""
    out = []
    for a in as_list(((ent or {}).get("aliases") or {}).get(lang)):
        v = a.get("value") if isinstance(a, dict) else a
        if v:
            out.append(str(v))
    return out


def translate(client: Client, keywords, languages, log=print) -> list[dict]:
    out = []
    for kw in keywords:
        term = plain(kw)
        rec = {"keyword": kw, "qid": "", "label": "", "description": "", "labels": {}, "aliases_en": [],
               "candidates": [], "status": "", "note": ""}
        out.append(rec)
        results = client.wd_search(term)
        if results is None:
            rec["note"] = "Wikidata did not answer"
            log(f'Translations for "{kw}": Wikidata did not answer.')
            continue
        order, rows = choose_item(term, results)
        rec["candidates"] = rows
        classes = client.wd_classes([r["qid"] for r in order[:5]]) if order else {}
        chosen = None
        for row in order[:5]:
            if classes is None:          # the class query failed: only a clear description passes
                row["classes"] = "not checked (the Wikidata query failed)"
                if row["verdict"] == "fit" and row["match"] == "exact":
                    chosen = row
                    break
                continue
            ok, why = judge_classes(classes.get(row["qid"]))
            row["classes"] = why
            if ok:
                chosen = row
                break
            row["verdict"], row["reason"] = "rejected", why
        skipped = sum(1 for r in rows if r["verdict"] == "rejected" and r["match"] == "exact")
        if not chosen:
            rec["note"] = ("no Wikidata item that is clearly a concept or field of study, so no translation"
                           if rows else "no Wikidata item found")
            log(f'Translations for "{kw}": {rec["note"]}.')
            continue
        chosen["chosen"] = True
        ent = client.wd_labels(chosen["qid"], ["en"] + [x for x in languages if x != "en"])
        labels = {}
        for lang in languages:
            if lang == "en":
                continue
            names = []
            for v in [label_value(ent, lang)] + alias_values(ent, lang):
                v = clean_term(v)
                if v and fits_script(v, lang) and v not in names:
                    names.append(v)
            if names:
                labels[lang] = names[:4]
        aliases = []
        for v in alias_values(ent, "en"):
            v = clean_term(v)
            if v and v not in aliases:
                aliases.append(v)
        rec.update(qid=chosen["qid"], label=chosen["label"], description=chosen["description"], labels=labels,
                   aliases_en=aliases[:6], status="check", note=f'{chosen["reason"]}; {chosen["classes"]}')
        log(f'Translations for "{kw}": {len(labels)} languages from Wikidata {chosen["qid"]} '
            f'("{chosen["description"][:70]}")' + (f"; skipped {skipped} item(s) with another meaning" if skipped else ""))
    return out


# ----------------------------------------------------------------------------- the whole run
def expand(cfg: dict, keywords, http, log=print, opts: dict | None = None) -> dict:
    """Everything the workbook and --write need, as one dict (also saved as JSON)."""
    opts = opts or settings(cfg)
    keywords = parse_keywords(keywords)
    y0 = int(cfg.get("from_year") or 2019)
    y1 = int(cfg.get("to_year") or date.today().year)
    client = Client(http, cfg.get("openalex_api_key"))
    stats0 = dict(getattr(http, "stats", {}) or {})
    spent0 = http.spent() if hasattr(http, "spent") else None
    res = {"keywords": keywords, "years": [y0, y1], "made": datetime.now().strftime("%Y-%m-%d %H:%M"),
           "openalex_key": bool(client.key), "settings": {k: v for k, v in opts.items() if k != "languages"},
           "languages": opts["languages"], "searches": [], "core": [], "adjacent": [], "subfield": [],
           "core_rows": [], "adjacent_rows": [], "subfield_rows": [], "core_info": {}, "adjacent_info": {},
           "subfield_info": {}, "journals": {}, "related_keywords": [], "translations": [], "notes": [],
           "stopped": "", "base": {},
           "config_topics": list(cfg.get("topic_ids") or []), "config_topic_names": dict(cfg.get("topic_names") or {})}
    notes = res["notes"]
    meta: dict[str, dict] = {}
    core: dict[str, dict] = {}
    adjacent: dict[str, dict] = {}
    subfield: dict[str, dict] = {}
    log(f"Field expansion for: {', '.join(keywords)} (works {y0}-{y1})")
    if not client.key:
        notes.append("No OpenAlex key: usual topic sizes come from the first result page and all-time counts. "
                     "Add the free key for exact numbers.")
    try:
        searches = []
        for kw in keywords:
            q = search_query(kw)
            r = client.keyword_topics(q, y0, y1)
            hits = client.search_topics(q)
            for t in hits:
                meta.setdefault(short_id(t.get("id")), t)
            if r is None:
                notes.append(f'OpenAlex did not answer the search for "{kw}".')
                r = {"total": 0, "groups": [], "form": ""}
            elif not r["total"]:
                notes.append(f'No works from {y0}-{y1} mention "{kw}". Check the spelling or use the English term.')
            searches.append({"keyword": kw, "query": q, "total": r["total"], "groups": r["groups"], "form": r["form"],
                             "name_hits": [short_id(t.get("id")) for t in hits]})
            best = r["groups"][0] if r["groups"] else None
            log(f'  "{kw}": {r["total"]:,} works' + (f'; strongest topic {best[1]} ({pct(best[2] / r["total"])})'
                                                      if best and r["total"] else ""))
        res["searches"] = [{k: v for k, v in s.items() if k != "groups"} | {"groups": s["groups"][:40]}
                           for s in searches]
        sizes, total, complete = client.topic_sizes(y0, y1)
        base = {"sizes": sizes, "total": total, "complete": complete}
        if not complete:
            base["all_time_total"] = client.works_total()
        res["base"] = {"topics": len(sizes), "works": total, "complete": complete}
        log(f"  usual topic sizes: {len(sizes):,} topics, {total:,} works" + ("" if complete else " (first page only)"))
        need = set()
        for s in searches:
            n_all = s["total"] or 0
            for tid, _name, c in s["groups"]:
                share = c / n_all if n_all else 0.0
                if share >= opts["min_share"] or (tid in s["name_hits"] and share >= opts["name_match_min_share"]):
                    need.add(tid)
        meta.update(client.topics(sorted(t for t in need if "subfield" not in (meta.get(t) or {}))))
        journals = journal_step(client, searches, base, meta, opts, log)
        res["journal_evidence"] = {kw: {k: v for k, v in je.items() if k != "rows"} | {
            "topics": [{k: r.get(k) for k in ("id", "name", "share", "lift", "journals", "journal_works", "status", "why")}
                       for r in je["rows"][:40]]} for kw, je in journals.items()}
        core, core_rows, info = pick_core(searches, base, meta, opts, journals)
        res["core_rows"], res["core_info"] = core_rows, info
        notes.extend(info["notes"])
        for n in info["notes"]:
            log("  " + n)
        anchor = sorted((t for t in core if core[t]["anchor"]), key=lambda t: (-core[t]["strength"], t))
        log(f"Core topics: {len(core)}" + (f" ({len(core) - len(anchor)} through broad keywords)"
                                           if len(core) > len(anchor) else ""))
        if not anchor:
            notes.append("No core topics: no topic holds enough of the keywords' works. Try more specific keywords.")
        else:
            all_counts = client.topic_counts(anchor, y0, y1, core=False)
            core_counts = client.topic_counts(anchor, y0, y1, core=True)
            g_all = total or client.works_total(y0, y1)
            g_core = client.works_total(y0, y1, core=True)
            res["journals"] = journals_advice(anchor, all_counts, core_counts, g_all, g_core, opts, (y0, y1))
            for t in anchor:
                core[t]["works"], core[t]["core_works"] = all_counts.get(t), core_counts.get(t)
            log("Journals: " + res["journals"]["text"])
            use_core = res["journals"]["recommend"]
            if use_core is None:
                use_core = bool(cfg.get("core_journals_only", True))
            pool, batches = client.top_authors(anchor, y0, y1, use_core)
            records = client.authors(sorted(pool))
            adjacent, adj_rows, adj_info, author_counts = pick_adjacent(core, pool, records, opts)
            adj_info["batches"] = batches
            adj_info["core_journals_only"] = use_core
            res["adjacent_rows"], res["adjacent_info"] = adj_rows[:80], adj_info
            log(f"Adjacent topics: {len(adjacent)} (from {adj_info['pool']} most active authors; "
                f"a topic needs {adj_info['need']} of them)")
            subfield, sub_rows, sub_info = pick_subfield(core, adjacent, author_counts, adj_info["pool"], meta,
                                                         keyword_lifts(core_rows), opts)
            res["subfield_rows"], res["subfield_info"] = [r for r in sub_rows if r["status"] == "keep"] + \
                [r for r in sub_rows if r["status"] != "keep"][:60], sub_info
            log(f"Subfield topics: {len(subfield)} (from {len(sub_info['subfields'])} subfields that hold at least "
                f"{opts['subfield_min_core']} core topics)")
            extra = sorted([t for t in core if not core[t]["anchor"]] + list(adjacent) + list(subfield))
            if extra and opts["count_extra_topics"]:
                e_all = client.topic_counts(extra, y0, y1, core=False)
                e_core = client.topic_counts(extra, y0, y1, core=True)
                for t in extra:
                    rec = core.get(t) or adjacent.get(t) or subfield.get(t)
                    rec["works"], rec["core_works"] = e_all.get(t), e_core.get(t)
    except (CostCapReached, BudgetExhausted) as exc:
        res["stopped"] = str(exc)
        notes.append(f"Stopped early: {exc}. Run again later; answers already fetched are cached and free.")
        log(f"Stopped early: {exc}")
    res["core"] = sorted(core.values(), key=lambda c: (-c["weight"], c["id"]))
    res["adjacent"] = sorted(adjacent.values(), key=lambda a: (-a["weight"], a["id"]))
    res["subfield"] = sorted(subfield.values(), key=lambda s: (-s["authors"], s["id"]))
    res["themes"] = topic_themes(res)
    if res["themes"]:
        log("Topic groups (OpenAlex subfields; leave out a group that is not your field): " + "; ".join(
            f'{g["name"]} ({len(g["topics"])})' for g in res["themes"][:12]) + (" ..." if len(res["themes"]) > 12 else ""))
    try:
        res["translations"] = translate(client, keywords, opts["languages"], log)
    except Exception as exc:                       # Wikidata trouble never stops the run
        notes.append(f"Translations failed ({type(exc).__name__}: {exc}).")
    res["related_keywords"] = related_keywords(keywords, core, meta, res["translations"], opts)
    for t in res["core"] + res["adjacent"] + res["subfield"]:
        t["core_share"] = (t["core_works"] / t["works"]) if t.get("works") and t.get("core_works") is not None else None
        t["in_config"] = t["id"] in res["config_topics"]
    st = dict(getattr(http, "stats", {}) or {})
    res["cost"] = {"requests": st.get("requests", 0) - stats0.get("requests", 0),
                   "cache_hits": st.get("cache_hits", 0) - stats0.get("cache_hits", 0),
                   "errors": st.get("errors", 0) - stats0.get("errors", 0),
                   "openalex_usd": round(float(st.get("openalex_cost_usd", 0) or 0)
                                         - float(stats0.get("openalex_cost_usd", 0) or 0), 5)}
    if spent0 is not None:
        res["cost"]["openalex_usd_estimated"] = round(http.spent() - spent0, 5)
    log(f"Requests (OpenAlex and Wikidata): {res['cost']['requests']}, {res['cost']['cache_hits']} answered from "
        f"the cache; OpenAlex cost ${res['cost']['openalex_usd']:.4f}")
    return res


def journal_step(client, searches: list, base: dict, meta: dict, opts: dict, log=print) -> dict:
    """Journal evidence (2b) for the keywords that need it: keyword -> journal_evidence(...)."""
    mode = opts.get("journal_evidence", "auto")
    if mode == "never":
        return {}
    tax = None
    out = {}
    for s in searches:
        kw, n_all = s["keyword"], s.get("total") or 0
        groups = sorted(s.get("groups") or [], key=lambda g: -g[2])
        top = groups[0][2] / n_all if groups and n_all else 0.0
        broad = bool(groups) and top < opts["broad_below"]
        if tax is None:
            tax = client.taxonomy() or []
        named = taxonomy_matches(kw, tax)
        if not wants_journals(mode, broad, named):
            continue
        targets = {t["field_id"] for t in named if t["field_id"]}
        if not targets:
            targets = {place(meta.get(g[0]) or {})["field_id"] for g in groups[:3]} - {""}
        je = journal_evidence(kw, client.sources(kw), targets, base, meta, opts)
        je["named"] = [f'{t["kind"]} "{t["name"]}"' for t in named]
        je["broad"] = broad
        out[kw] = je
        kept = [r for r in je["rows"] if r["status"] == "keep"]
        log(f'  "{kw}": {len(je["journals"])} journals named after it'
            + (f' ({", ".join(j["name"] for j in je["journals"][:3])}{" ..." if len(je["journals"]) > 3 else ""})'
               if je["journals"] else "") + f"; {len(kept)} journal topics"
            + (f'; names OpenAlex {", ".join(je["named"][:2])}' if je["named"] else ""))
    need = {r["id"] for je in out.values() for r in je["rows"] if r["status"] == "keep"}
    missing = sorted(t for t in need if "subfield" not in (meta.get(t) or {}))
    if missing:
        meta.update(client.topics(missing))
    return out


def topic_themes(res: dict) -> list[dict]:
    """Topic groups for the user: every kept topic under its OpenAlex subfield, biggest groups first. Each topic
    gets "theme" (the group's name)."""
    groups: dict[str, dict] = {}
    for tier in TIERS:
        for t in res.get(tier) or []:
            name = t.get("subfield") or t.get("field") or "Other"
            t["theme"] = name
            g = groups.setdefault(name, {"name": name, "field": t.get("field") or "", "topics": [], "core": 0,
                                         "adjacent": 0, "subfield": 0, "weight": 0.0, "keywords": []})
            if t["id"] in g["topics"]:
                continue
            g["topics"].append(t["id"])
            g[tier] += 1
            g["weight"] += float(t.get("weight") or 0.0)
            for kw in (t.get("found_by") or []) if tier == "core" else []:
                if kw not in g["keywords"]:
                    g["keywords"].append(kw)
    out = sorted(groups.values(), key=lambda g: (-g["core"], -g["weight"], g["name"]))
    for g in out:
        g["weight"] = round(g["weight"], 2)
    return out


def drop_themes(res: dict, names) -> dict:
    """A copy of a build without the topic groups named (what the app does when a group is left out)."""
    drop = {str(n) for n in names or []}
    out = dict(res)
    for tier in TIERS:
        out[tier] = [dict(t) for t in res.get(tier) or [] if (t.get("theme") or t.get("subfield") or "") not in drop]
    out["themes"] = [g for g in res.get("themes") or [] if g["name"] not in drop]
    return out


def tier_weights(res: dict, tiers=TIERS) -> dict:
    """Topic ID -> weight for the tiers asked for (core first, so a topic keeps its highest tier)."""
    out = {}
    for tier in tiers:
        for t in res.get(tier) or []:
            out.setdefault(t["id"], t["weight"])
    return out


# ----------------------------------------------------------------------------- workbook
HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(bold=True, color="FFFFFF")
LINK_FONT = Font(color="0563C1", underline="single")
WRAP = Alignment(wrap_text=True, vertical="top")
TIER_FILL = {"core": PatternFill("solid", fgColor="E2EFDA"), "adjacent": PatternFill("solid", fgColor="FFF2CC"),
             "subfield": PatternFill("solid", fgColor="DDEBF7")}


def topic_rows(res: dict) -> list[dict]:
    """One row per topic for the workbook: the three tiers, candidates not kept, topics only in the config."""
    rows, seen = [], set()
    for c in res["core"]:
        lifts = [v for v in c["lifts"].values() if v]
        rows.append({**c, "found_by_text": ", ".join(c["found_by"]),
                     "share_text": "; ".join(f"{k} {pct(v)}" for k, v in c["shares"].items()),
                     "lift": round(max(lifts), 1) if lifts else None, "authors_text": ""})
        seen.add(c["id"])
    for a in res["adjacent"]:
        rows.append({**a, "found_by_text": "", "share_text": "", "lift": None,
                     "authors_text": f"{a['authors']} of {a.get('pool', '')}"})
        seen.add(a["id"])
    for s in res["subfield"]:
        rows.append({**s, "found_by_text": "", "share_text": "", "lift": round(s["lift"], 1) if s.get("lift") else None,
                     "authors_text": f"{s['authors']} of {s.get('pool', '')}"})
        seen.add(s["id"])
    best = {}
    for r in res["core_rows"]:
        if r["id"] in seen or r["status"] != "drop":
            continue
        share = r.get("share_inside", r["share"])
        if share < res["settings"]["min_share"] / 4 and not r["name_hit"]:
            continue
        if r["id"] not in best or share > best[r["id"]][0]:
            best[r["id"]] = (share, r)
    for share, r in sorted(best.values(), key=lambda x: -x[0])[:40]:
        rows.append({"tier": "not kept", "weight": None, "id": r["id"], "name": r["name"], "why": r["why"],
                     "found_by_text": r["keyword"], "share_text": f"{r['keyword']} {pct(r['share'])}",
                     "lift": round(r["lift"], 1) if r["lift"] else None, "authors_text": ""})
        seen.add(r["id"])
    for r in list(res["adjacent_rows"]) + list(res["subfield_rows"]):
        if r["id"] in seen or r["status"] != "drop" or len(rows) > 400:
            continue
        rows.append({"tier": "not kept", "weight": None, "id": r["id"], "name": r["name"], "why": r["why"],
                     "found_by_text": "", "share_text": "", "lift": round(r["lift"], 1) if r.get("lift") else None,
                     "authors_text": f"{r['authors']} of {res['adjacent_info'].get('pool', '')}",
                     "subfield": r.get("subfield", ""), "field": r.get("field", "")})
        seen.add(r["id"])
    for tid in res["config_topics"]:
        if tid not in seen:
            rows.append({"tier": "only in your config", "weight": None, "id": tid,
                         "name": res["config_topic_names"].get(tid, ""), "in_config": True,
                         "why": "in professors_config.yaml today but not found from these keywords: "
                                "saving with Y drops it, K keeps it", "found_by_text": "", "share_text": "",
                         "lift": None, "authors_text": ""})
    return rows


def _header(ws, columns):
    for c, (h, w) in enumerate(columns, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "A2"


def _link(cell, url, text=None):
    cell.value = text if text is not None else cell.value
    if url:
        cell.hyperlink = url
        cell.font = LINK_FONT


def readme_rows(res: dict) -> list[tuple[str, str]]:
    o, (y0, y1) = res["settings"], res["years"]
    ai, j, cost = res.get("adjacent_info") or {}, res.get("journals") or {}, res.get("cost") or {}
    subs = (res.get("subfield_info") or {}).get("subfields") or []
    return [
        ("What this is", f"The field definition made on {res['made']} from your keywords: {', '.join(res['keywords'])}. "
                         "It lists OpenAlex topics in three tiers with weights, related keywords, translations and "
                         "a recommendation for the core-journal setting."),
        ("Core topics", f"What your keywords are about. For each keyword OpenAlex counts the works from {y0} to {y1} "
                        "that mention it (title, abstract or keywords) per topic. A topic is core when it holds at "
                        f"least {pct(o['min_share'])} of them and at least {o['min_lift']:g} times its usual share of "
                        f"all works, or when its name matches the keyword and it holds {pct(o['name_match_min_share'])}. "
                        f"Weight {o['core_floor']:g} to 1: each keyword's strongest topic gets 1."),
        ("Broad keywords", "A keyword whose strongest topic holds less than "
                           f"{pct(o['broad_below'])} of its works (a single word such as strategy) is too broad to "
                           "add topics on its own. It is used only inside the subfields where your other keywords "
                           f"have core topics; topics found that way are core with weight {o['broad_weight']:g}."),
        ("Adjacent topics", "Where the people of your field also publish: the main topics of the "
                            f"{ai.get('pool', 0)} most active authors in the core topics. A topic is adjacent when at "
                            f"least {ai.get('need', '?')} of them list it and its subfield is related (a subfield of a "
                            "core topic, or a field that holds much of the core weight). Weight "
                            f"{o['adjacent_floor']:g} to {o['adjacent_top']:g}, by how many authors list it."),
        ("Subfield topics", f"Other topics of the {len(subs)} OpenAlex subfields that hold at least "
                            f"{o['subfield_min_core']} core topics, when at least {o['subfield_min_authors']} of the "
                            "most active authors list them and your keywords appear there at least "
                            f"{o['subfield_min_lift']:g} times as often as usual. Weight {o['subfield_weight']:g}."),
        ("Weights", "Every kept topic weighs at least 0.5: two works in an adjacent or subfield topic count as much "
                    "as one work in a core topic, so a weighted count of field works stays wider than a hand-picked "
                    "list."),
        ("Not kept", "Candidates that missed a rule. The Why column says which."),
        ("Only in your config", "Topics in professors_config.yaml today that these keywords did not find at all. "
                                "Topics of your config that were found but not kept show Yes in the last column. "
                                "Saving with Y drops both; K keeps them."),
        ("Keywords sheet", "Related English keywords from OpenAlex (the core topics' keywords) and other English names "
                           f"from Wikidata. Up to {o['terms_per_theme']} per keyword become fit terms when you save."),
        ("Translations sheet", "Your keywords in other European languages from Wikidata. Wikidata often lists other "
                               "meanings first (a song called Family Business, a company called Strategy), so an item "
                               "is used only when its description reads like a concept and Wikidata classes it as a "
                               "concept or field of study. When nothing is safe there is no translation. Check every "
                               "translation before you use it."),
        ("Journals", j.get("text", "")),
        ("How to save", "In the expand_field.bat window, type Y to save these topics in professors_config.yaml "
                        "(they replace your current topics) or K to keep your current topics and add these. A copy "
                        "of the old file goes to the output folder (professors_config_<date>.yaml.bak), with the keys "
                        "left out: paste your OpenAlex key again if you ever restore it."),
        ("What saving changes", "topics (grouped by keyword and tier), topic_weights (weight and tier per topic), "
                                f"fit_terms (one theme per keyword with weight {o['fit_weight']}; your own themes "
                                "stay), core_journals_only (set to the recommendation) and field_profile (keywords, "
                                "date, translations). Countries, keys and everything else stay as they are."),
        ("Cost", f"{cost.get('requests', 0)} requests to OpenAlex and Wikidata, {cost.get('cache_hits', 0)} answered "
                 f"from the cache. OpenAlex cost ${cost.get('openalex_usd', 0):.4f}; Wikidata is free. Running again "
                 "with the same keywords within 30 days is free (cached)."),
        ("Notes", " ".join(res["notes"]) or "None."),
        ("Settings used", ", ".join(f"{k} {v}" for k, v in o.items())),
    ]


def write_excel(res: dict, path: Path) -> Path:
    wb = Workbook()
    y0, y1 = res["years"]
    ws = wb.active
    ws.title = "Topics"
    cols = [("Tier", 12), ("Weight (0-1)", 9), ("Topic ID", 10), ("Topic", 40), ("Why", 64),
            ("Found by keyword", 22), ("Share of the keyword's works", 26), ("Times the usual rate", 10),
            ("Authors who list it", 12), ("Subfield", 30), ("Field", 26), (f"Works {y0}-{y1}", 11),
            ("In core journals", 10), ("In your config now", 9)]
    _header(ws, cols)
    in_config = set(res.get("config_topics") or [])
    for r in topic_rows(res):
        ws.append([r.get("tier"), r.get("weight"), r.get("id"), r.get("name"), r.get("why"), r.get("found_by_text"),
                   r.get("share_text"), r.get("lift"), r.get("authors_text"), r.get("subfield", ""),
                   r.get("field", ""), r.get("works"), r.get("core_share"), "Yes" if r["id"] in in_config else ""])
        row = ws.max_row
        _link(ws.cell(row=row, column=3), f"https://openalex.org/{r['id']}")
        ws.cell(row=row, column=5).alignment = WRAP
        ws.cell(row=row, column=13).number_format = "0%"
        fill = TIER_FILL.get(r.get("tier"))
        if fill:
            for col in range(1, 5):
                ws.cell(row=row, column=col).fill = fill
    ws.auto_filter.ref = ws.dimensions

    ws = wb.create_sheet("Topic groups")
    _header(ws, [("Topic group (OpenAlex subfield)", 40), ("Field", 30), ("Core", 7), ("Adjacent", 9),
                 ("Subfield", 9), ("Sum of weights", 10), ("Found by keyword", 30), ("Topics", 90)])
    names = {t["id"]: t.get("name", "") for tier in TIERS for t in res.get(tier) or []}
    for g in res.get("themes") or []:
        ws.append([g["name"], g["field"], g["core"], g["adjacent"], g["subfield"], g["weight"],
                   ", ".join(g["keywords"]), "; ".join(names.get(t, t) for t in g["topics"])])
        ws.cell(row=ws.max_row, column=8).alignment = WRAP
    ws.append([])
    ws.append(["Leave out a whole group in the app (Build my field) when it is not your field, e.g. pharmacy practice "
               "or health policy when you look for pharmaceutical scientists."])

    ws = wb.create_sheet("Keyword journals")
    _header(ws, [("Keyword", 24), ("Why journals", 34), ("Journal", 50), ("Works", 9), ("Core journal", 8)])
    for kw, je in (res.get("journal_evidence") or {}).items():
        why = ("broad in text" if je.get("broad") else "") + ("; " if je.get("broad") and je.get("named") else "") + \
            ("names " + ", ".join(je.get("named") or []) if je.get("named") else "")
        if not je.get("journals"):
            ws.append([kw, why or "every keyword", "no journal named after it in the keyword's fields", None, ""])
        for j in je.get("journals") or []:
            ws.append([kw, why or "every keyword", j["name"], j["works"], "Yes" if j.get("is_core") else ""])
            _link(ws.cell(row=ws.max_row, column=3), f"https://openalex.org/{j['id']}")

    ws = wb.create_sheet("Keywords")
    _header(ws, [("Keyword", 34), ("For your keyword", 22), ("Score", 8), ("Source", 40), ("From topics", 70)])
    for kw in res["keywords"]:
        ws.append([kw, kw, None, "your keyword", ""])
    for r in res["related_keywords"]:
        ws.append([r["term"], r["theme"], r["score"], r["source"], "; ".join(r["topics"][:6])])
    ws.auto_filter.ref = ws.dimensions

    ws = wb.create_sheet("Translations")
    _header(ws, [("Your keyword", 22), ("Language", 18), ("Code", 6), ("Translation", 34), ("Other names", 44),
                 ("Status", 8), ("Wikidata item", 12), ("Item description", 50)])
    for t in res["translations"]:
        if not t.get("qid"):
            ws.append([t["keyword"], "", "", "", "", "", "", t.get("note", "")])
            continue
        for lang, names in t["labels"].items():
            ws.append([t["keyword"], LANGUAGE_NAMES.get(lang, lang), lang, names[0], "; ".join(names[1:]),
                       t["status"], t["qid"], t["description"]])
            _link(ws.cell(row=ws.max_row, column=7), f"https://www.wikidata.org/wiki/{t['qid']}")
    ws.auto_filter.ref = ws.dimensions

    ws = wb.create_sheet("Wikidata choices")
    _header(ws, [("Your keyword", 22), ("Rank", 6), ("Item", 12), ("Label", 28), ("Description", 50),
                 ("Name match", 10), ("Verdict", 10), ("Reason", 50), ("Classes", 44), ("Used", 6)])
    for t in res["translations"]:
        for c in t.get("candidates") or []:
            ws.append([t["keyword"], c["rank"], c["qid"], c["label"], c["description"], c["match"], c["verdict"],
                       c["reason"], c.get("classes", ""), "Yes" if c["chosen"] else ""])
            _link(ws.cell(row=ws.max_row, column=3), f"https://www.wikidata.org/wiki/{c['qid']}" if c["qid"] else "")

    ws = wb.create_sheet("Journals")
    _header(ws, [("Item", 34), ("Value", 90)])
    j = res.get("journals") or {}
    rec = j.get("recommend")
    for k, v in [("Recommendation", "" if rec is None else f"core_journals_only: {'true' if rec else 'false'}"),
                 ("Why", j.get("text", "")), ("Share of the core topics' works in core journals", pct(j.get("share"))),
                 ("Same share for all fields", pct(j.get("all_fields_share"))),
                 ("Rule", j.get("rule", "")),
                 ("Author pool used core journals only", str((res.get("adjacent_info") or {}).get("core_journals_only", "")))]:
        ws.append([k, v])
        ws.cell(row=ws.max_row, column=2).alignment = WRAP

    ws = wb.create_sheet("Keyword searches")
    _header(ws, [("Your keyword", 22), ("Query sent", 26), ("Works found", 11), ("Broad keyword", 9), ("Topic ID", 10),
                 ("Topic", 40), ("Works", 9), ("Share", 8), ("Share inside your subfields", 10),
                 ("Times the usual rate", 10), ("Kept", 8), ("Why", 64)])
    by_kw = defaultdict(list)
    for r in res["core_rows"]:
        by_kw[r["keyword"]].append(r)
    broad = set((res.get("core_info") or {}).get("broad") or [])
    for s in res["searches"]:
        rows = by_kw.get(s["keyword"]) or []
        if not rows:
            ws.append([s["keyword"], s["query"], s["total"], "", "", "", "", "", "", "", "", "no topics"])
        if s["keyword"] in broad:                       # show the topics inside the context first
            rows = sorted(rows, key=lambda r: (r.get("share_inside") is None, -(r.get("share_inside") or 0), -r["share"]))
        for r in rows[:15]:
            ws.append([s["keyword"], s["query"], s["total"], "yes, too broad" if s["keyword"] in broad else "", r["id"],
                       r["name"], r["count"], round(r["share"], 4),
                       round(r["share_inside"], 4) if r.get("share_inside") is not None else None,
                       round(r["lift"], 1) if r["lift"] else None, "yes" if r["status"] == "keep" else "", r["why"]])
            ws.cell(row=ws.max_row, column=8).number_format = "0.0%"
            ws.cell(row=ws.max_row, column=9).number_format = "0.0%"

    ws = wb.create_sheet("Read me")
    _header(ws, [("Item", 24), ("Text", 120)])
    for k, v in readme_rows(res):
        ws.append([k, v])
        ws.cell(row=ws.max_row, column=2).alignment = WRAP

    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    for target in [path] + [path.with_name(f"{path.stem}_{i}{path.suffix}") for i in range(2, 30)]:
        try:
            wb.save(target)
            return target
        except PermissionError:          # the file is open in Excel
            continue
    raise PermissionError(f"Could not save {path.name}: close it in Excel and run again.")


# ----------------------------------------------------------------------------- saving to the config
_TOP_KEY = re.compile(r"^([A-Za-z_][\w\-]*)\s*:(?:\s|$)")
_KEY_LINE = re.compile(r"^(\s*(?:openalex_api_key|api_key)\s*:).*$", re.M)


def blank_keys(text: str) -> str:
    """The config text with every API key value replaced by an empty string (for backups)."""
    return _KEY_LINE.sub(lambda m: m.group(1) + " ''", text)


def _spans(lines: list[str]) -> dict:
    starts = []
    for i, line in enumerate(lines):
        m = _TOP_KEY.match(line)
        if m:
            starts.append((i, m.group(1)))
    spans = {}
    for j, (i, key) in enumerate(starts):
        end = starts[j + 1][0] if j + 1 < len(starts) else len(lines)
        while end - 1 > i and (not lines[end - 1].strip() or lines[end - 1].startswith("#")):
            end -= 1                    # blank lines and comments before the next key stay with it
        spans.setdefault(key, (i, end))
    return spans


def dump_block(key: str, value) -> list[str]:
    return yaml.safe_dump({key: value}, sort_keys=False, allow_unicode=True, width=4096).rstrip("\n").split("\n")


def replace_blocks(text: str, values: dict, anchors: dict | None = None) -> str:
    """Replace (or add) top-level YAML keys and leave every other line as it was, comments included."""
    lines = text.split("\n")
    spans = _spans(lines)
    for key in sorted((k for k in values if k in spans), key=lambda k: -spans[k][0]):
        start, end = spans[key]
        lines[start:end] = dump_block(key, values[key])
    for key in [k for k in values if k not in spans]:
        cur = _spans(lines)
        anchor = (anchors or {}).get(key)
        if anchor in cur:
            pos = cur[anchor][1]
        else:
            pos = len(lines)
            while pos > 0 and not lines[pos - 1].strip():
                pos -= 1
        lines[pos:pos] = dump_block(key, values[key])
    out = "\n".join(lines)
    return out if out.endswith("\n") else out + "\n"


def wildcard(term: str) -> str:
    t = plain(term).lower()
    return t if t.endswith("*") or len(t) < 4 else t + "*"


def fit_themes(res: dict) -> dict:
    """The fit terms --write saves: per keyword, the keyword itself plus its best related keywords. A related keyword
    needs 3 characters and a letter, so no ";" or "a" (the user's own keyword is kept as typed)."""
    o = res["settings"]
    out = {}
    for kw in res["keywords"]:
        terms = [wildcard(kw)]
        for r in res["related_keywords"]:
            term = clean_term(plain(r.get("term") or ""))
            if r["theme"] == kw and r["score"] is not None and term and len(terms) <= o["terms_per_theme"]:
                terms.append(wildcard(term))
        out[kw] = {"weight": int(o["fit_weight"]), "terms": list(dict.fromkeys(terms))}
    return out


def clean_translations(translations) -> dict:
    """Keyword -> {language: names} for the settings file, keeping only names with 3 characters, a letter and a
    script that fits the language."""
    out = {}
    for t in translations or []:
        labels = {}
        for lang, names in (t.get("labels") or {}).items():
            keep = []
            for v in as_list(names):
                v = clean_term(v)
                if v and fits_script(v, lang) and v not in keep:
                    keep.append(v)
            if keep:
                labels[lang] = keep
        if labels:
            out[t["keyword"]] = labels
    return out


def config_values(res: dict, data: dict, keep_current: bool = False, core_only: bool = False) -> dict:
    """The top-level keys that --write sets, built from the run and the current config."""
    topics, weights = {}, {}
    for kw in res["keywords"]:
        for c in res["core"]:
            if c["group"] == kw:
                topics.setdefault(kw, {})[c["id"]] = c["name"]
                weights[c["id"]] = {"weight": float(c["weight"]), "tier": "core"}
    if not core_only:
        for tier, group in (("adjacent", ADJACENT_GROUP), ("subfield", SUBFIELD_GROUP)):
            for t in res.get(tier) or []:
                if t["id"] not in weights:
                    topics.setdefault(group, {})[t["id"]] = t["name"]
                    weights[t["id"]] = {"weight": float(t["weight"]), "tier": tier}
    kept_old = []
    if keep_current:
        ids, names, groups = config_mod.flatten_topics(data.get("topics"))
        for tid in ids:
            if tid not in weights:
                topics.setdefault(groups.get(tid) or "Your topics", {})[tid] = names.get(tid, "")
                weights[tid] = {"weight": 1.0, "tier": "manual"}
                kept_old.append(tid)
    old_fit = data.get("fit_terms") if isinstance(data.get("fit_terms"), dict) else {}
    profile_old = data.get("field_profile") if isinstance(data.get("field_profile"), dict) else {}
    generated_before = set(as_list(profile_old.get("fit_themes")))
    fit = {k: v for k, v in old_fit.items() if k not in generated_before}
    own = {str(k).lower() for k in fit}
    generated = []
    for kw, spec in fit_themes(res).items():
        name = kw if kw.lower() not in own else f"{kw} (field expansion)"
        fit[name] = spec
        generated.append(name)
    j = res.get("journals") or {}
    y0, y1 = res["years"]
    tiers = Counter(w["tier"] for w in weights.values())
    profile = {
        "keywords": res["keywords"], "saved": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "workbook": res.get("workbook", ""), "years": f"{y0}-{y1}",
        "core_topics": tiers.get("core", 0), "adjacent_topics": tiers.get("adjacent", 0),
        "subfield_topics": tiers.get("subfield", 0), "kept_from_before": len(kept_old),
        "broad_keywords": (res.get("core_info") or {}).get("broad") or [],
        "core_journals": {"recommended": j.get("recommend"), "before": data.get("core_journals_only"),
                          "why": j.get("text", "")},
        "fit_themes": generated,
        "related_keywords": list(dict.fromkeys(t for t in (clean_term(r.get("term")) for r in res["related_keywords"])
                                               if t)),
        "translations_status": "check",
        "translations": clean_translations(res["translations"]),
    }
    values = {"topics": topics, "topic_weights": weights, "fit_terms": fit}
    if j.get("recommend") is not None:
        values["core_journals_only"] = bool(j["recommend"])
    values["field_profile"] = profile
    return values


def apply_to_config(res: dict, cfg_path: Path, backup_dir: Path, keep_current: bool = False,
                    core_only: bool = False) -> dict:
    cfg_path = Path(cfg_path)
    raw = cfg_path.read_bytes()
    bom = raw.startswith(b"\xef\xbb\xbf")
    text = raw.decode("utf-8-sig")
    newline = "\r\n" if "\r\n" in text else "\n"
    text = text.replace("\r\n", "\n")
    data = yaml.safe_load(text) or {}
    if not isinstance(data, dict):
        raise ValueError(f"{cfg_path.name} should contain a set of settings.")
    values = config_values(res, data, keep_current, core_only)
    expected = {**data, **values}
    new_text, method = replace_blocks(text, values, anchors={"topic_weights": "topics"}), "changed keys only"
    try:
        same = yaml.safe_load(new_text) == expected
    except yaml.YAMLError:
        same = False
    if not same:                        # unusual layout: write the whole file the way the app does
        new_text, method = yaml.safe_dump(expected, sort_keys=False, allow_unicode=True), "whole file"
    backup_dir = Path(backup_dir)
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = f"{cfg_path.stem}_{datetime.now():%Y-%m-%d_%H%M%S}"
    backup, n = backup_dir / f"{stamp}.yaml.bak", 2
    while backup.exists():
        backup, n = backup_dir / f"{stamp}_{n}.yaml.bak", n + 1
    backup.write_bytes(blank_keys(text).replace("\n", newline).encode("utf-8"))
    out = new_text.replace("\n", newline).encode("utf-8")
    temp = cfg_path.with_name(cfg_path.name + ".tmp")
    temp.write_bytes((b"\xef\xbb\xbf" if bom else b"") + out)
    os.replace(temp, cfg_path)
    return {"backup": backup, "method": method, "tiers": dict(Counter(w["tier"] for w in values["topic_weights"].values())),
            "fit_themes": values["field_profile"]["fit_themes"], "core_journals_only": values.get("core_journals_only")}


# ----------------------------------------------------------------------------- command line
class Logger:
    def __init__(self, path: Path):
        path.parent.mkdir(parents=True, exist_ok=True)
        self.fh = path.open("a", encoding="utf-8")

    def __call__(self, msg: str):
        line = f"{datetime.now():%H:%M:%S} {msg}"
        try:
            print(line, flush=True)
        except UnicodeEncodeError:
            print(line.encode("ascii", "replace").decode(), flush=True)
        self.fh.write(line + "\n")
        self.fh.flush()


def _json_safe(obj):
    if isinstance(obj, dict):
        return {str(k): _json_safe(v) for k, v in obj.items()}
    if isinstance(obj, (list, tuple, set)):
        return [_json_safe(v) for v in obj]
    if isinstance(obj, float) and not math.isfinite(obj):
        return None
    if isinstance(obj, Path):
        return str(obj)
    return obj


def main(argv=None, http=None) -> int:
    """Exit codes: 0 done, 1 error, 2 no keywords, 3 stopped early or nothing found (nothing to save)."""
    ap = argparse.ArgumentParser(prog="professor_finder.field_expand", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--keywords", help='comma-separated, e.g. "entrepreneurship, family business" '
                                       "(default: the FIELD_KEYWORDS environment variable)")
    ap.add_argument("--config", default=str(HERE / "professors_config.yaml"))
    ap.add_argument("--write", action="store_true", help="save topics, weights and fit terms in the config (backup kept)")
    ap.add_argument("--keep-current", action="store_true", help="with --write: keep the topics already in the config")
    ap.add_argument("--core-only", action="store_true", help="with --write: save core topics only")
    ap.add_argument("--no-excel", action="store_true", help="do not write the workbook")
    ap.add_argument("--open", action="store_true", help="open the workbook when done (Windows)")
    ap.add_argument("--offline", action="store_true", help="cached answers only")
    args = ap.parse_args(argv)
    cfg_path = Path(args.config)
    cfg = config_mod.load(cfg_path if cfg_path.exists() else HERE / "professors_config.example.yaml")
    out_dir = Path(cfg["output_dir"])
    log = Logger(out_dir / "field_expand_log.txt")
    keywords = parse_keywords(args.keywords if args.keywords is not None else os.environ.get("FIELD_KEYWORDS", ""))
    log("--- field expansion ---")
    if not keywords:
        log('Give one or more keywords, e.g. --keywords "medieval history" (or double-click expand_field.bat).')
        return 2
    if args.write and not cfg_path.exists():
        log(f"{cfg_path.name} does not exist yet. Run Setup.bat once, then save the field again.")
        return 1
    try:
        opts = settings(cfg)
        http = http or CappedHttp(cfg["cache_dir"], user_agent(cfg), cache_days=float(cfg.get("cache_days", 30)),
                                  min_interval={"www.wikidata.org": 1.0}, offline=args.offline, log=log,
                                  max_cost=opts["max_cost_usd"])
        res = expand(cfg, keywords, http, log, opts)
        stem = f"Field_{date.today():%Y-%m-%d}_{slug(keywords)}"
        xlsx = None
        if not args.no_excel:
            xlsx = write_excel(res, out_dir / f"{stem}.xlsx")
            res["workbook"] = xlsx.name
            log(f"Workbook ready: {xlsx}")
        else:
            res["workbook"] = f"{stem}.xlsx"
        (out_dir / f"{(xlsx.stem if xlsx else stem)}.json").write_text(
            json.dumps(_json_safe(res), ensure_ascii=False, indent=1), encoding="utf-8")
        for n in res["notes"]:
            log("NOTE: " + n)
        if args.open and xlsx is not None and hasattr(os, "startfile"):
            try:
                os.startfile(str(xlsx))          # noqa: S606 - opens the workbook in Excel on Windows
            except OSError:
                pass
        if res["stopped"] or not res["core"]:
            if args.write:
                log("Nothing was saved: the run " + ("stopped early." if res["stopped"] else "found no core topics."))
            return 3
        if args.write:
            info = apply_to_config(res, cfg_path, out_dir, keep_current=args.keep_current, core_only=args.core_only)
            t = info["tiers"]
            log(f"Saved in {cfg_path.name}: {t.get('core', 0)} core, {t.get('adjacent', 0)} adjacent and "
                f"{t.get('subfield', 0)} subfield topics" + (f", {t['manual']} kept from before" if t.get("manual") else "")
                + f"; fit themes {', '.join(info['fit_themes'])}"
                + ("" if info["core_journals_only"] is None else f"; core_journals_only: {str(info['core_journals_only']).lower()}")
                + f". Copy of the previous file (keys left out): {info['backup']}")
        return 0
    except KeyboardInterrupt:
        log("Stopped by user.")
        return 130
    except Exception:
        import traceback
        log("ERROR, the run stopped:\n" + traceback.format_exc())
        return 1


if __name__ == "__main__":
    sys.exit(main())
