"""Coverage of your field per institution, with the website step merged into the finder's workbook.

The finder ranks people from OpenAlex. Here they are joined to the institution database
(build_institution_db.bat) to see, institution by institution, whether the field is covered:
a university active in the field needs web_complement.university_target confirmed professors (2), a
research institute or hospital web_complement.institute_target confirmed PIs (1).
Active in the field: enough works in the field's core topics there (institution database; coverage.active_*),
or enough people there on the finder's lists; banks, ministries, UN bodies and funders get no target.
Confirmed: a rank that ORCID states (professor, associate or assistant professor), or a title on the
institution's own website (find_on_websites.bat) with at least web_complement.count_confidence.
At a research institute or hospital (coverage.institute_leaders, default on) a research leader confirms a PI too:
an ORCID role title such as group leader, head of department or director, or the website title classes "Group
leader or PI", "Chair or head" and "Director of research" (non-university institutes rarely give professor titles).
International federations, societies and associations get no target.
A person also counts for the other institutions on their papers of the last three years (the finder's "also_at",
e.g. a Helmholtz or Fraunhofer institute next to the university OpenAlex gives as the main one): that institution's row
shows them and they confirm its target by the same rules. They stay one row on the lists.

Results of the website step (Web_complement_*.json) for the same field are merged. With web_merge: strict (the
default until the website step is trusted on new sites) only people with a professor title whose own line or unit
names a specific term of the field are used; every other website person goes to "Website - to check" and counts
toward nothing, and nobody moves to the main list on a website result alone. Used people: those the finder lists get
the title from their institution's page, the page link and a score bonus (coverage.web_title_bonus); those it did
not list but OpenAlex knows are added ("Found by: website"); those not in OpenAlex go to "Website only". All of them
count toward the targets. Every Web_complement file of the same field is used; per institution the newest reading.

Sheets: "Universities", "Research institutes & hospitals", "Coverage", "Website only", "Website - to check", and the
file Worklist_<date>.xlsx: per country the 20 most active institutions below target (coverage.worklist_size), with
search links and a column to paste the right page; the app's "Next 20" shows the next ones.
`python -m professor_finder coverage` rebuilds the newest workbook and the worklist and keeps what you typed in
"My status", "Notes" and the worklist. The finder's JSON is never changed: it stays the finder's own list.
"""
from __future__ import annotations

import csv
import json
import re
import sqlite3
import unicodedata
from collections import Counter, defaultdict
from dataclasses import dataclass, field, replace
from datetime import datetime, timedelta
from pathlib import Path

from . import countries

DEFAULTS = {
    # Active in the field (an institution gets a target): at least active_min_works works in the core topics
    # there (institution database; all topics when the field has no tiers), or active_share_of_country of the
    # country's core-topic works when that is more (so big countries need more), or at least active_min_people
    # people there on the finder's lists (active_people_from: lists = main list and More candidates; floors =
    # everyone who passed the finder's floors).
    "active_min_works": 10,
    "active_share_of_country": 0.002,
    "active_min_people": 3,
    "active_people_from": "lists",
    # Organisations that do not supervise doctorates are left out (until the institution database says so itself:
    # its columns supervision_likely and can_award_doctorate are read when they exist). Not applied to universities.
    "exclude_names": [r"\bbank\b", r"\bbanque\b", r"\bbanca\b", r"bundesbank", r"nationalbank", r"zentralbank",
                      r"central bank", r"nederlandsche bank", r"ministr", r"ministerium", r"ministere", r"ministerio",
                      r"ministerie", r"united nations(?!.*universit)", r"\bunido\b", r"\bunesco\b",
                      r"\bunicef\b", r"world health organi", r"international monetary fund", r"\boecd\b",
                      r"european commission", r"\beurostat\b", r"european parliament", r"research council",
                      r"forschungsgemeinschaft", r"science fund", r"nationalfonds", r"\bfwf\b",
                      r"european research council", r"volkswagenstiftung",
                      # international federations, societies and associations (members, not employees)
                      r"\b(international|world|global|european)\b.*\b(federation|society|association|union|alliance)\b"
                      r"(?!.*(universit|institut|hospital|klinik))"],
    # at a research institute or hospital, a confirmed research leader (group leader, head of department,
    # director) counts toward the target like a professor
    "institute_leaders": True,
    "web_title_bonus": 5,       # Supervisor score points for a title confirmed on the institution's website
    "merge_web": True,          # merge the website step's results (Web_complement_*.json) into the workbook
    # strict: only people with a professor title whose own line or unit names a specific term of your field are
    # merged (and nobody moves to the main list on a website result alone); the others go to "Website - to check".
    # all: every website person is merged.
    "web_merge": "strict",
    "web_results_days": 180,    # website results older than this are not merged (0 = any age)
    "worklist_size": 20,        # institutions below target shown per country in the worklist at a time
    "search_categories": ["university", "research institute", "hospital"],   # what the app's website search reads
}
PROFESSOR_CLASSES = {"Professor", "Associate professor", "Assistant professor", "Junior professor"}
LEADER_CLASSES = {"Group leader or PI", "Chair or head", "Director of research"}     # web_find.LEAD_CLASSES
WEB_CHECK_SHEET = "Website - to check"
CATEGORIES = ("university", "research institute", "hospital")
CATEGORY_TITLE = {"university": "University", "research institute": "Research institute", "hospital": "Hospital",
                  "other": "Other"}
CONFIRMED_RANKS = {"Professor", "Associate professor / senior lecturer", "Assistant professor / lecturer"}
ESTIMATED_SENIOR = "Likely professor (est.)"
CONFIDENCE = {"high": 3, "medium": 2, "low": 1}
RUN_INFO_SUFFIX = "_run.txt"
RUN_INFO_KEYS = ("from_year", "to_year", "core_journals_only", "auto_core_min_share", "floor_field_works",
                 "floor_field_share", "floor_h_index", "min_field_works", "min_field_share", "min_h_index",
                 "min_supervisor_score", "more_candidates", "allowance_mode", "topic_ids", "topic_names",
                 "topic_groups", "topic_weight", "topic_tier")
# Excel allows 31 characters in a sheet name
UNI_SHEET, INST_SHEET, SUMMARY_SHEET, WEB_SHEET = ("Universities", "Research institutes & hospitals", "Coverage",
                                                   "Website only")
SUMMARY_RX = re.compile(r"Coverage: (\d+) of (\d+) universities and (\d+) of (\d+) institutes and hospitals")


# ------------------------------------------------------------------------------------------ settings
def categories(value) -> list[str]:
    """Institution categories from a setting or the app: university, research institute, hospital."""
    if isinstance(value, str):
        value = re.split(r"[,;]", value)
    out = []
    for v in value or []:
        v = str(v).strip().lower()
        v = {"universities": "university", "institute": "research institute", "institutes": "research institute",
             "research institutes": "research institute", "hospitals": "hospital"}.get(v, v)
        if v in CATEGORIES and v not in out:
            out.append(v)
    return [c for c in CATEGORIES if c in out]


def settings(cfg: dict) -> dict:
    own = cfg.get("coverage") if isinstance(cfg.get("coverage"), dict) else {}
    web = cfg.get("web_complement") if isinstance(cfg.get("web_complement"), dict) else {}
    s = {**DEFAULTS, **{k: v for k, v in own.items() if v is not None}}
    if "min_field_works" in own and "active_min_works" not in own:     # the name of 1 Dec
        s["active_min_works"] = own["min_field_works"]
    s["active_min_works"] = max(0, int(s["active_min_works"] or 0))
    s["active_share_of_country"] = max(0.0, float(s["active_share_of_country"] or 0))
    s["active_min_people"] = max(0, int(s["active_min_people"] or 0))
    s["active_people_from"] = "floors" if str(s["active_people_from"]).strip().lower() == "floors" else "lists"
    s["exclude_rx"] = [re.compile(str(x)) for x in (s.get("exclude_names") or [])]
    s["web_merge"] = "all" if str(s["web_merge"]).strip().lower() == "all" else "strict"
    s["worklist_size"] = max(1, int(s["worklist_size"] or 20))
    s["web_title_bonus"] = max(0.0, float(s["web_title_bonus"] or 0))
    s["merge_web"] = bool(s["merge_web"])
    s["institute_leaders"] = bool(s["institute_leaders"])
    s["web_results_days"] = max(0, int(s["web_results_days"] or 0))
    s["search_categories"] = categories(s.get("search_categories")) or list(CATEGORIES)
    # the targets and what counts are the website step's settings, so both tools agree
    s["university_target"] = max(0, int(web.get("university_target", 2) if web.get("university_target") is not None else 2))
    s["institute_target"] = max(0, int(web.get("institute_target", 1) if web.get("institute_target") is not None else 1))
    s["count_confidence"] = str(web.get("count_confidence") or "medium").strip().lower()
    s["count_estimated_ranks"] = bool(web.get("count_estimated_ranks", False))
    return s


def target_of(category: str, s: dict) -> int:
    if category == "university":
        return s["university_target"]
    return s["institute_target"] if category in CATEGORIES else 0


# ------------------------------------------------------------------------------------------ names
_TRANS = str.maketrans({"ł": "l", "Ł": "l", "ø": "o", "Ø": "o", "đ": "d", "Đ": "d", "æ": "ae", "Æ": "ae",
                        "œ": "oe", "Œ": "oe", "ı": "i", "þ": "th", "ð": "d", "ß": "ss", "’": "'", "‘": "'"})
PARTICLES = {"von", "van", "der", "den", "de", "del", "della", "dalla", "di", "da", "dos", "das", "du", "la",
             "le", "ten", "ter", "zu", "zur", "y", "e", "af", "av", "bin", "ibn", "al", "el", "mac", "vom"}
TITLE_WORDS = {"prof", "dr", "phd", "msc", "mba", "univ", "dipl", "hab", "habil", "mgr", "dott"}


def fold(s) -> str:
    s = unicodedata.normalize("NFKD", str(s or "").translate(_TRANS))
    return "".join(c for c in s if not unicodedata.combining(c)).casefold()


def name_tokens(name: str) -> list[str]:
    return [t for t in re.findall(r"[a-z]+", fold(name)) if t not in PARTICLES and t not in TITLE_WORDS]


def _alt(t: str) -> str:
    return t.replace("ue", "u").replace("ae", "a").replace("oe", "o")


def same_person(a: str, b: str) -> bool:
    """Same person: same family name (also ue/u, ae/a, oe/o) and a matching first name or initial."""
    ta, tb = name_tokens(a), name_tokens(b)
    la, lb = [t for t in ta if len(t) > 1], [t for t in tb if len(t) > 1]
    if not la or not lb:
        return False
    xa, xb = {_alt(t) for t in la}, {_alt(t) for t in lb}
    if _alt(la[-1]) not in xb and _alt(lb[-1]) not in xa:
        return False
    a0, b0 = ta[0], tb[0]
    if len(a0) == 1 or len(b0) == 1:
        return a0[0] == b0[0]
    return _alt(a0) == _alt(b0) or xa <= xb or xb <= xa


def name_key(name: str) -> str:
    toks = name_tokens(name)
    long = [_alt(t) for t in toks if len(t) > 1]
    return (toks[0][:1] if toks else "") + "|" + (long[-1] if long else "")


def person_key(openalex_id: str = "", name: str = "", institution: str = "") -> str:
    """Key of a person row, to keep what the user typed in "My status" and "Notes" when a workbook is rebuilt."""
    if str(openalex_id or "").strip():
        return "oa:" + str(openalex_id).strip()
    return "web:" + fold(institution) + "|" + name_key(name)


# ------------------------------------------------------------------------------------------ finder output
def run_info_path(json_path: Path) -> Path:
    json_path = Path(json_path)
    return json_path.with_name(json_path.stem + RUN_INFO_SUFFIX)


def write_run_info(json_path: Path, cfg: dict, finder=None, countries_run=None) -> dict:
    """Next to Professors_<date>.json: what the workbook needs to be rebuilt later without a new run (the
    run's settings, per-country numbers, statistics and notes). A .txt so that nothing looking for
    Professors_*.json picks it up."""
    conf = {}
    for k in RUN_INFO_KEYS:
        v = cfg.get(k)
        conf[k] = v
    profile = cfg.get("field_profile") if isinstance(cfg.get("field_profile"), dict) else {}
    stats = dict(getattr(finder, "country_stats", {}) or {})
    info = {"made": datetime.now().isoformat(timespec="seconds"), "tool": "professor_finder", "version": 1,
            "finder_output": Path(json_path).name, "config": conf,
            "field_keywords": [str(k) for k in profile.get("keywords") or []],
            "countries": list(countries_run or stats or []),
            "country_stats": stats, "stats": dict(getattr(getattr(finder, "http", None), "stats", {}) or {}),
            "notes": list(getattr(finder, "notes", []) or []),
            "estimate": dict(getattr(finder, "cost_estimate", {}) or {})}
    path = run_info_path(json_path)
    path.write_text(json.dumps(info, ensure_ascii=False, indent=1, default=str), encoding="utf-8")
    return info


def read_run_info(json_path: Path) -> dict:
    try:
        data = json.loads(run_info_path(json_path).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}
    return data if isinstance(data, dict) else {}


BELOW_FIELDS = {"Country": "country", "Name": "name", "Institution": "institution", "Supervisor score":
                "supervisor_score", "Why below the line": "why_below", "Field papers": "field_works",
                "h-index": "h_index", "Rank": "rank", "Found by": "found_by", "OpenAlex": "openalex_id",
                "ORCID": "orcid", "Institution ID": "institution_id"}


def read_below(json_path: Path) -> list[dict]:
    path = Path(json_path).with_name(Path(json_path).stem + "_below_the_line.csv")
    if not path.exists():
        return []
    with path.open(encoding="utf-8-sig", newline="") as fh:
        return [{k: r.get(h, "") for h, k in BELOW_FIELDS.items()} for r in csv.DictReader(fh)]


def newest_finder_output(out_dir: Path) -> Path | None:
    files = [p for p in Path(out_dir).glob("Professors_*.json")]
    return max(files, key=lambda p: p.stat().st_mtime) if files else None


def load_finder_output(json_path: Path) -> dict:
    from .finder import from_dict
    rows = json.loads(Path(json_path).read_text(encoding="utf-8"))
    if not isinstance(rows, list):
        raise ValueError(f"{Path(json_path).name} is not a finder output (a list of people).")
    people = [from_dict(r) for r in rows if isinstance(r, dict) and not r.get("list_band")]
    more = [from_dict(r) for r in rows if isinstance(r, dict) and r.get("list_band")]
    return {"people": people, "more": more, "below": read_below(json_path), "info": read_run_info(json_path)}


def topics_of(json_path: Path, cache: dict | None = None) -> set[str] | None:
    """The topic IDs a finder output was made with: from its run information, else from its workbook's
    "Topics used" sheet. None when neither is there."""
    json_path = Path(json_path)
    if cache is not None and str(json_path) in cache:
        return cache[str(json_path)]
    got = None
    info = read_run_info(json_path)
    if (info.get("config") or {}).get("topic_ids"):
        got = {str(t) for t in info["config"]["topic_ids"]}
    else:
        xlsx = json_path.with_suffix(".xlsx")
        if xlsx.exists():
            try:
                from openpyxl import load_workbook
                book = load_workbook(xlsx, read_only=True)
                try:
                    if "Topics used" in book.sheetnames:
                        got = {str(r[1]).strip() for r in book["Topics used"].iter_rows(min_row=2, values_only=True)
                               if len(r) > 1 and r[1] and re.fullmatch(r"T\d+", str(r[1]).strip())}
                finally:
                    book.close()
            except Exception:
                got = None
    if cache is not None:
        cache[str(json_path)] = got
    return got or None


def same_field(a: set | None, b: set | None) -> bool:
    """Two topic sets are the same field when at least half of the smaller one is in the other."""
    if not a or not b:
        return False
    return len(a & b) >= 0.5 * min(len(a), len(b))


# ------------------------------------------------------------------------------------------ website results
def web_files(out_dir: Path) -> list[Path]:
    """Web_complement_*.json in the output folder, newest first."""
    files = [p for p in Path(out_dir).glob("Web_complement_*.json") if not p.name.startswith("~$")]
    return sorted(files, key=lambda p: p.stat().st_mtime, reverse=True)


def load_web(out_dir: Path, target_json: Path | None, topic_ids, s: dict, log=print) -> dict:
    """People and institution notes from every Web_complement file of the same field, newest first.

    A file counts when it was made from the target finder output itself, or from one made with mostly
    the same topics, and when it is not older than web_results_days. For each institution the newest file
    that read it decides (an older reading of the same institution is replaced, also its people); within
    that, a person found twice keeps the best evidence."""
    topic_ids = {str(t) for t in topic_ids or []}
    cache: dict = {}
    used, skipped = [], []
    people: list[dict] = []
    insts: dict[str, dict] = {}
    by_place: dict[str, list[int]] = defaultdict(list)
    done: set[str] = set()              # institutions read by a newer file
    cutoff = datetime.now() - timedelta(days=s["web_results_days"]) if s["web_results_days"] else None
    found = []
    for path in web_files(out_dir):
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            skipped.append(f"{path.name}: not readable")
            continue
        if not isinstance(data, dict) or not isinstance(data.get("people"), list):
            skipped.append(f"{path.name}: not a website result")
            continue
        found.append((_when(data.get("made")) or datetime.fromtimestamp(path.stat().st_mtime), path, data))
    found.sort(key=lambda x: x[0], reverse=True)          # newest first, by the time the file says it was made
    for made, path, data in found:
        if cutoff and made < cutoff:
            skipped.append(f"{path.name}: older than {s['web_results_days']} days")
            continue
        base = Path(str(data.get("finder_output") or "").replace("\\", "/")).name
        if target_json is not None and base == Path(target_json).name:
            ok = True
        elif base and (Path(out_dir) / base).exists():
            ok = same_field(topic_ids, topics_of(Path(out_dir) / base, cache))
            if not ok:
                skipped.append(f"{path.name}: made for another field")
                continue
        else:
            skipped.append(f"{path.name}: its finder output ({base or 'unknown'}) is not in the folder")
            continue
        used.append(path.name)
        read_here = {str(w.get("institution_key") or fold(w.get("institution"))) for w in data["people"]
                     if isinstance(w, dict)}
        for d in data.get("institutions") or []:
            if isinstance(d, dict) and d.get("key"):
                if d.get("read"):
                    read_here.add(str(d["key"]))
                if d["key"] not in insts:
                    insts[d["key"]] = {**d, "_file": path.name}
        for w in data["people"]:
            if not isinstance(w, dict) or not str(w.get("name") or "").strip():
                continue
            w = {**w, "_file": path.name, "_made": made.isoformat(timespec="minutes")}
            place = str(w.get("institution_key") or fold(w.get("institution")))
            if place in done:                    # a newer file read this institution: its reading counts
                continue
            dup = next((i for i in by_place[place] if same_person(people[i]["name"], w["name"])), None)
            if dup is None:
                by_place[place].append(len(people))
                people.append(w)
            elif _conf(w) > _conf(people[dup]):          # files come newest first: keep the newer on a tie
                people[dup] = w
        done |= read_here
    if skipped:
        log("Website results not merged: " + "; ".join(skipped[:6]) + (" ..." if len(skipped) > 6 else ""))
    if used:
        log(f"Website results merged from {len(used)} file(s): {', '.join(used[:4])}{' ...' if len(used) > 4 else ''} "
            f"({len(people)} people)")
    return {"people": people, "institutions": insts, "files": used, "skipped": skipped}


def _when(text) -> datetime | None:
    try:
        return datetime.fromisoformat(str(text))
    except (TypeError, ValueError):
        return None


def _conf(w: dict) -> int:
    return CONFIDENCE.get(str(w.get("confidence") or "").lower(), 1)


def web_title(w: dict) -> str:
    cls = str(w.get("title_class") or "").strip()
    written = re.sub(r"\s+", " ", str(w.get("title") or "")).strip()
    if len(written) > 60:
        written = written[:59].rstrip() + "…"
    if cls and written and fold(written) != fold(cls):
        return f"{cls} ({written})"
    return cls or written


# ------------------------------------------------------------------------------------------ institutions
@dataclass
class Place:
    key: str
    name: str
    country: str
    category: str = "university"          # university, research institute, hospital, other
    applied: bool = False
    network: str = ""
    city: str = ""
    website: str = ""
    ror_id: str = ""
    openalex_ids: set = field(default_factory=set)
    works: int | None = None              # None: no field counts in the institution database
    core_works: int | None = None         # works in the core topics (None: not counted; then works is used)
    rank: int | None = None
    people: int = 0                       # people there on the finder's lists (or past its floors), for activity
    left_out: str = ""                    # why it gets no target (a bank, a ministry, no doctorates ...)
    supervision: str = ""                 # institution database: supervision_likely, when the column exists
    doctorate: str = ""                   # institution database: can_award_doctorate
    source: str = ""                      # institution database, finder, website
    main: list = field(default_factory=list)
    more: list = field(default_factory=list)
    web_only: list = field(default_factory=list)
    confirmed: dict = field(default_factory=dict)     # person key -> (name, where)
    web: dict = field(default_factory=dict)           # what the website step noted (read, pages, reason)

    @property
    def ident(self) -> str:
        """What find_on_websites.bat --institutions understands: the ROR ID, else the OpenAlex ID."""
        return self.ror_id or (sorted(self.openalex_ids)[0] if self.openalex_ids else self.key)


TYPE_CATEGORY = {"University": "university", "Research institute": "research institute",
                 "Research institute / non-profit": "research institute", "Government": "research institute",
                 "Healthcare": "hospital", "Company": "other", "Archive": "other", "Other": "other",
                 "Funder": "other", "education": "university", "facility": "research institute",
                 "nonprofit": "research institute", "government": "research institute", "healthcare": "hospital"}
HOSPITAL_RX = re.compile(r"hospital|klinik|clinic|ospedale|hopital|szpital|ziekenhuis|sjukhus|nhs trust|krankenhaus")
UNI_RX = re.compile(r"univers|hochschul|college|school of|politec|polytech|ecole|academy of")


def category_from(type_label: str, name: str = "") -> str:
    n = fold(name)
    cat = TYPE_CATEGORY.get(str(type_label or "").strip(), "")
    if cat in ("", "other") and HOSPITAL_RX.search(n):
        return "hospital"
    if cat in ("", "other") and UNI_RX.search(n):
        return "university"
    if not cat:
        return "research institute" if n else "other"
    return cat


def db_ready(cfg: dict) -> Path | None:
    try:
        from . import institution_db
        path = institution_db.db_path(cfg)
    except Exception:
        return None
    return path if path.exists() else None


def core_topics(cfg: dict) -> list[str]:
    """The field's core topics: tier core (or chosen by hand); every topic when the field has no tiers."""
    ids = [str(t) for t in cfg.get("topic_ids") or []]
    tiers = cfg.get("topic_tier") or {}
    if not any(str(tiers.get(t) or "") for t in ids):
        return ids
    return [t for t in ids if str(tiers.get(t) or "core").strip().lower() not in ("adjacent", "subfield")]


NO = {"no", "false", "0", "n", "unlikely"}


def left_out_why(place: "Place", s: dict) -> str:
    """Why an institution gets no target: the database says it does not supervise or award doctorates, or its name
    is plainly a bank, a ministry, a UN body or a funder."""
    if place.supervision and fold(place.supervision).strip() in NO:
        return "supervision unlikely (institution database)"
    if place.category == "university" and place.doctorate and fold(place.doctorate).strip() in NO:
        return "does not award doctorates (institution database)"
    if place.category != "university":
        n = fold(place.name)
        for rx in s["exclude_rx"]:
            if rx.search(n):
                return "not a place that supervises doctorates (bank, ministry, UN body or funder)"
    return ""


def db_orgs(path: Path, oa_ids) -> dict[str, dict]:
    """Institution database rows for OpenAlex institution IDs (read only)."""
    ids = sorted({i for i in oa_ids if i})
    out: dict[str, dict] = {}
    if not ids or path is None:
        return out
    try:
        conn = sqlite3.connect(path.resolve().as_uri() + "?mode=ro", uri=True)
        conn.row_factory = sqlite3.Row
    except sqlite3.Error:
        return out
    try:
        names = {r[0] for r in conn.execute("SELECT name FROM sqlite_master")}
        if "org" not in names:
            return out
        for i in range(0, len(ids), 400):
            part = ids[i:i + 400]
            qs = ",".join("?" * len(part))
            for r in conn.execute(f"SELECT * FROM org WHERE openalex_id IN ({qs})", part):
                out.setdefault(r["openalex_id"], dict(r))
            for table in ("oa_inst", "oa_list"):
                rest = [x for x in part if x not in out]
                if not rest or table not in names:
                    continue
                q = (f"SELECT t.openalex_id AS oa_key, o.* FROM {table} t JOIN org o ON o.ror_id = t.ror_id "
                     f"WHERE t.ror_id != '' AND t.openalex_id IN ({','.join('?' * len(rest))})")
                for r in conn.execute(q, rest):
                    d = dict(r)
                    out.setdefault(d.pop("oa_key"), d)
    except sqlite3.Error:
        pass
    finally:
        conn.close()
    return out


class Universe:
    """Every institution of the run's countries: from the institution database (with field works for the
    run's topics), else from the people found."""

    def __init__(self, cfg: dict, countries_run, s: dict, log=print):
        self.cfg, self.s, self.log = cfg, s, log
        self.places: dict[str, Place] = {}
        self.by_oa: dict[str, Place] = {}
        self.by_ror: dict[str, Place] = {}
        self.by_name: dict[tuple, Place] = {}
        self.db_state: dict[str, str] = {}
        self.path = db_ready(cfg)
        for cc in countries_run:
            self._load(cc)

    def _load(self, cc: str):
        if self.path is None:
            self.db_state[cc] = "not built"
            return
        try:
            from . import institution_db
            res = institution_db.ranked(self.cfg, cc)
        except Exception as exc:                       # an unreadable database never stops the workbook
            self.db_state[cc] = f"not readable ({exc.__class__.__name__})"
            return
        if not res:
            self.db_state[cc] = "no field works for these topics"
            return
        self.db_state[cc] = "field works" + ("" if res.get("complete") else " (first page only)")
        for r in res["rows"]:
            p = self._from_org(r, cc)
            p.works = int(r.get("works") or 0)
            p.rank = r.get("rank")
        core = core_topics(self.cfg)
        if core and set(core) != set(self.cfg.get("topic_ids") or []):
            try:
                from . import institution_db
                got = institution_db.ranked({**self.cfg, "topic_ids": core}, cc)
            except Exception:
                got = None
            if got:
                self.db_state[cc] += "; core-topic works"
                for r in got["rows"]:
                    place = self.places.get(str(r.get("org_id") or r.get("ror_id") or ""))
                    if place is not None:
                        place.core_works = int(r.get("works") or 0)
                for place in self.places.values():
                    if place.country == cc and place.core_works is None:
                        place.core_works = 0
            else:
                self.db_state[cc] += "; core-topic works not counted yet (all field topics used)"
        else:
            for place in self.places.values():
                if place.country == cc:
                    place.core_works = place.works

    def _add(self, p: Place) -> Place:
        self.places[p.key] = p
        for oid in p.openalex_ids:
            self.by_oa.setdefault(oid, p)
        if p.ror_id:
            self.by_ror.setdefault(p.ror_id, p)
        self.by_name.setdefault((p.country, fold(p.name)), p)
        return p

    def _from_org(self, r: dict, cc: str) -> Place:
        key = str(r.get("org_id") or r.get("ror_id") or "")
        if key in self.places:
            return self.places[key]
        ids = {i.strip() for i in re.split(r"[,\s]+", f"{r.get('openalex_ids') or ''},{r.get('openalex_id') or ''}")
               if i.strip()}
        domains = [d for d in str(r.get("domains") or "").split() if d]
        p = Place(key=key, name=str(r.get("name") or "?"), country=str(r.get("country") or cc).upper(),
                  category=str(r.get("category") or "") or category_from(r.get("types") or "", r.get("name") or ""),
                  applied=bool(r.get("applied")), network=str(r.get("network") or r.get("parent_name") or ""),
                  city=str(r.get("city") or ""), website=f"https://{domains[0]}/" if domains else "",
                  ror_id=str(r.get("ror_id") or ""), openalex_ids=ids, source="institution database",
                  supervision=str(r.get("supervision_likely") if r.get("supervision_likely") is not None else ""),
                  doctorate=str(r.get("doctorate") or r.get("can_award_doctorate") or ""))
        if self.db_state.get(p.country, "").startswith("field works"):
            p.works = 0
        return self._add(p)

    def prefetch(self, oa_ids):
        """Look up, in one go, the database rows of institutions that are not among the ranked ones."""
        missing = {i for i in oa_ids if i and i not in self.by_oa}
        for oid, r in db_orgs(self.path, missing).items():
            p = self._from_org(r, str(r.get("country") or ""))
            p.openalex_ids.add(oid)
            self.by_oa.setdefault(oid, p)

    def for_person(self, p) -> Place:
        return self.for_institution(str(getattr(p, "institution_id", "") or ""), p.institution, p.country_code,
                                    p.institution_type, p.city or "", p.institution_homepage or "")

    def for_institution(self, iid: str, name: str, cc: str, itype: str = "", city: str = "", website: str = "") -> Place:
        iid = str(iid or "")
        if iid and iid in self.by_oa:
            return self.by_oa[iid]
        cc = str(cc or "").upper()
        hit = self.by_name.get((cc, fold(name)))
        if hit is not None:
            if iid:
                hit.openalex_ids.add(iid)
                self.by_oa.setdefault(iid, hit)
            return hit
        key = "openalex:" + iid if iid else "name:" + cc + ":" + fold(name or "?")
        place = self.places.get(key) or self._add(Place(
            key=key, name=name or "?", country=cc, category=category_from(itype, name), city=city, website=website,
            openalex_ids={iid} if iid else set(), source="finder"))
        return place

    def also_places(self, p, home: Place) -> list:
        """The other institutions of a person's recent papers (finder's also_at), without their main one."""
        out = []
        for i in getattr(p, "also_at", None) or []:
            if not isinstance(i, dict) or not (i.get("id") or i.get("name")):
                continue
            place = self.for_institution(i.get("id", ""), i.get("name", ""), p.country_code, i.get("type", ""))
            if place is not home and place not in out:
                out.append(place)
        return out

    def for_web(self, w: dict) -> Place:
        key = str(w.get("institution_key") or "")
        if key in self.places:
            return self.places[key]
        for oid in w.get("institution_openalex_ids") or []:
            if oid in self.by_oa:
                return self.by_oa[oid]
        ror = str(w.get("ror_id") or "")
        if ror and ror in self.by_ror:
            return self.by_ror[ror]
        cc = str(w.get("country_code") or "").upper()
        hit = self.by_name.get((cc, fold(w.get("institution"))))
        if hit is not None:
            return hit
        cat = str(w.get("category") or "").strip().lower()
        cat = cat if cat in CATEGORIES or cat == "other" else category_from("", w.get("institution") or "")
        return self._add(Place(key=key or "web:" + cc + ":" + fold(w.get("institution") or "?"),
                               name=str(w.get("institution") or "?"), country=cc, category=cat, ror_id=ror,
                               openalex_ids=set(w.get("institution_openalex_ids") or []), source="website"))

    def note_web(self, insts: dict):
        """What the website step noted per institution (read or not, pages, why it stopped)."""
        for d in insts.values():
            place = self.places.get(str(d.get("key") or ""))
            if place is None:
                place = next((self.by_oa[o] for o in d.get("openalex_ids") or [] if o in self.by_oa), None)
            if place is not None and not place.web:
                place.web = d
            if place is not None and not place.website:
                doms = d.get("domains") or []
                place.website = d.get("homepage") or (f"https://{doms[0]}/" if doms else "")


# ------------------------------------------------------------------------------------------ merge and count
@dataclass
class Result:
    people: list
    more: list
    web_only: list
    rows: list                      # Place, shown on the two institution sheets
    summary: list                   # per country
    totals: dict
    settings: dict
    notes: list = field(default_factory=list)
    files: list = field(default_factory=list)
    stats: dict = field(default_factory=dict)
    to_check: list = field(default_factory=list)      # website people that are not merged (web_merge: strict)
    left_out: list = field(default_factory=list)      # active places that get no target (banks, ministries ...)
    thresholds: dict = field(default_factory=dict)    # field works that make an institution active, per country

    @property
    def text(self) -> str:
        t = self.totals
        return (f"Coverage: {t['university'][1]} of {t['university'][0]} universities and "
                f"{t['research institute'][1] + t['hospital'][1]} of "
                f"{t['research institute'][0] + t['hospital'][0]} institutes and hospitals reached the target")


def _confirmed_by_finder(p, s: dict, category: str = "") -> bool:
    if p.rank_source == "ORCID role title" and p.rank in CONFIRMED_RANKS:
        return True
    if s.get("institute_leaders") and category in ("research institute", "hospital") and _leads_research(p):
        return True
    return bool(s["count_estimated_ranks"] and not p.list_band and str(p.rank).startswith(ESTIMATED_SENIOR))


def _leads_research(p) -> bool:
    """An ORCID role title of a research leader (group leader, head of department, director, PI)."""
    from .finder import research_leader
    return bool(getattr(p, "role_title", "")) and research_leader(p.role_title)


def is_leader_class(w: dict) -> bool:
    """A website title class of a research leader, at a research institute or hospital."""
    cat = str(w.get("category") or "").lower()
    return str(w.get("title_class") or "") in LEADER_CLASSES and cat in ("research institute", "hospital")


def build(cfg: dict, people: list, more: list, below: list, info: dict | None, out_dir: Path,
          target_json: Path | None = None, log=print, merge_web: bool = True) -> Result:
    """Merge the website step's results into copies of the finder's lists and count every institution.

    people and more are the finder's main list and "More candidates" (never changed: copies are made);
    below its below-the-line rows (scores for people the websites add); info its run information."""
    from .finder import Professor, order_people
    from .linkedin import google_linkedin_url, linkedin_search_url, scholar_search_url
    s = settings(cfg)
    need = CONFIDENCE.get(s["count_confidence"], 2)
    info = info or {}
    run_conf = info.get("config") or {}
    topic_ids = (run_conf.get("topic_ids") or (sorted(topics_of(target_json) or []) if target_json else [])
                 or cfg.get("topic_ids") or [])
    min_main = float(run_conf.get("min_supervisor_score", cfg.get("min_supervisor_score", 50)) or 0)
    caps = {cc: (st or {}).get("cap") for cc, st in (info.get("country_stats") or {}).items()}
    main = [replace(p) for p in people]
    band = [replace(p) for p in more]
    countries_run = list(dict.fromkeys(
        [str(c).upper() for c in info.get("countries") or []] + [p.country_code for p in main + band]))
    notes, stats = [], Counter()

    web = {"people": [], "institutions": {}, "files": [], "skipped": []}
    if merge_web and s["merge_web"]:
        web = load_web(out_dir, target_json, topic_ids, s, log)
    to_check = []
    if s["web_merge"] == "strict" and web["people"]:
        specific = specific_terms(cfg)
        kept = []
        for w in web["people"]:
            why = strict_why_not(w, specific, s["institute_leaders"])
            if why:
                to_check.append({**w, "_why_not": why})
            else:
                kept.append(w)
        web["people"] = kept
    by_oa = {p.openalex_id: p for p in main + band if p.openalex_id}
    by_inst, by_key = defaultdict(list), defaultdict(list)
    for p in main + band:
        by_inst[p.institution_id].append(p)
        by_key[(p.country_code, name_key(p.name))].append(p)
    below_by_oa = {str(r.get("openalex_id") or ""): r for r in below or [] if r.get("openalex_id")}

    def match(w: dict):
        oid = str(w.get("openalex_id") or "")
        if oid and oid in by_oa:
            return by_oa[oid]
        for iid in w.get("institution_openalex_ids") or []:
            for p in by_inst.get(iid, []):
                if same_person(w["name"], p.name):
                    return p
        cc = str(w.get("country_code") or "").upper()
        for p in by_key.get((cc, name_key(w["name"])), []):
            if same_person(w["name"], p.name):
                return p
        return None

    web_of: dict[int, dict] = {}                 # id(person) -> the website record that confirms them
    added, web_only = [], []
    for w in web["people"]:
        p = match(w)
        if p is not None:
            old = web_of.get(id(p))
            if old is None or _conf(w) > _conf(old):
                web_of[id(p)] = w
            continue
        oid = str(w.get("openalex_id") or "")
        if not oid:
            web_only.append(w)
            continue
        b = below_by_oa.get(oid) or {}
        cc = str(w.get("country_code") or b.get("country_code") or "").upper()
        inst = str(w.get("institution") or b.get("institution") or "")     # the website names the current post
        iid = str(next(iter(w.get("institution_openalex_ids") or []), "") or b.get("institution_id") or "")
        name = str(b.get("name") or w["name"])
        p = Professor(openalex_id=oid, name=name, group="", country_code=cc, country=countries.name(cc),
                      region=countries.region(cc), institution=inst, institution_id=iid,
                      institution_type=CATEGORY_TITLE.get(str(w.get("category") or "").lower(), "University"),
                      orcid=str(b.get("orcid") or ""), found_by="website")
        p.rank, p.rank_source = str(w.get("title_class") or "Title on the website"), "Institution website"
        try:
            p.field_works, p.h_index = int(float(b.get("field_works") or 0)), int(float(b.get("h_index") or 0))
        except (TypeError, ValueError):
            pass
        if b:
            p.supervisor_score = int(float(b.get("supervisor_score") or 0))
            p.why_listed = ("found on the institution's website; below the finder's line before ("
                            + str(b.get("why_below") or "score too low") + ")")
        else:
            p.scored = False
            p.why_listed = ("found on the institution's website; " + str(w.get("reason") or "in OpenAlex, not on the "
                                                                                           "finder's lists")
                            + "; no Supervisor score")
        p.linkedin_search = linkedin_search_url(p.name, p.institution)
        p.google_linkedin = google_linkedin_url(p.name, p.institution)
        p.linkedin_source = "Search link (not verified)"
        sch = str(w.get("scholar_url") or "")
        p.scholar_url = sch or scholar_search_url(p.name, p.institution)
        p.scholar_source = "Wikidata" if sch and "user=" in sch else "Search link"
        web_of[id(p)] = w
        by_oa[oid] = p
        added.append(p)

    # the title from the website, the page and the bonus
    bonus = s["web_title_bonus"]
    for p in main + band + added:
        w = web_of.get(id(p))
        if w is None:
            continue
        p.web_title, p.web_evidence, p.web_confidence = web_title(w), str(w.get("evidence_url") or ""), \
            str(w.get("confidence") or "")
        if _conf(w) >= need:
            stats["confirmed by a website"] += 1
            if p.found_by != "website":
                p.why_listed = (p.why_listed + "; " if p.why_listed else "") + \
                    f"title confirmed on the institution's website (+{bonus:g})"
            elif p.scored:
                p.why_listed += f"; +{bonus:g} for the title on the website"
            if p.scored and bonus:
                p.supervisor_score = int(min(100, round(p.supervisor_score + bonus)))

    # a 'More candidates' person (or one the websites add) whose score now reaches the main list moves up
    by_cc = defaultdict(list)
    for p in main:
        by_cc[p.country_code].append(p)
    lowest = {cc: min(p.supervisor_score for p in lst) for cc, lst in by_cc.items() if lst}

    def reaches_main(p) -> bool:
        if not p.scored or p.supervisor_score < min_main:
            return False
        cap = caps.get(p.country_code)
        if not cap or len(by_cc[p.country_code]) < cap:
            return True
        return p.supervisor_score >= lowest.get(p.country_code, 0)

    # A 'More candidates' person whose title is confirmed on a website moves up when the new score reaches the main
    # list. Strict: only someone the finder holds, confirmed on their own institution's website (the strict rule has
    # already checked the professor title and the field on their own line or unit): two independent sources. People
    # known only from a website never go to the main list.
    strict = s["web_merge"] == "strict"
    for p in list(band):
        w = web_of.get(id(p))
        if w is not None and p.web_confidence and _conf(w) >= need and reaches_main(p) \
                and (not strict or _own_institution(p, w)):
            band.remove(p)
            p.list_band = ""
            p.why_listed += "; moved up from More candidates"
            main.append(p)
            stats["moved up"] += 1
    for p in added:
        if not strict and reaches_main(p):
            p.list_band = ""
            main.append(p)
        else:
            p.list_band = "More candidates"
            band.append(p)
    stats["added"] = len(added)
    stats["website only"] = len(web_only)
    stats["to check"] = len(to_check)

    # count per institution
    uni = Universe(cfg, countries_run, s, log)
    uni.prefetch([p.institution_id for p in main + band] +
                 [i.get("id", "") for p in main + band for i in getattr(p, "also_at", None) or [] if isinstance(i, dict)] +
                 [o for w in web["people"] for o in w.get("institution_openalex_ids") or []])
    uni.note_web(web["institutions"])
    for where, lst in (("main", main), ("more", band)):
        for p in lst:
            home = uni.for_person(p)
            (home.main if where == "main" else home.more).append(p)
            pk = person_key(p.openalex_id, p.name, p.institution)
            w = web_of.get(id(p))
            web_ok = w is not None and _conf(w) >= need
            web_place = uni.for_web(w) if web_ok else None
            if _confirmed_by_finder(p, s, home.category) or (web_ok and web_place is home):
                home.confirmed.setdefault(pk, (p.name, where))
            if web_ok and web_place is not home:
                web_place.confirmed.setdefault(pk, (p.name, f"website; listed at {p.institution}"))
            for other in uni.also_places(p, home):        # institutions on the person's recent papers
                (other.main if where == "main" else other.more).append(p)
                if _confirmed_by_finder(p, s, other.category):
                    other.confirmed.setdefault(pk, (p.name, f"{where}; recent papers, listed at {p.institution}"))
                stats["counted at a second institution"] += 1
    for w in web_only:
        place = uni.for_web(w)
        place.web_only.append(w)
        if _conf(w) >= need:
            place.confirmed.setdefault(person_key("", w["name"], place.name), (w["name"], "website only"))

    # people there on the finder's own lists (or past its floors): one sign of activity
    counted = list(people) + list(more)
    for p in counted:
        home = uni.for_person(p)
        home.people += 1
        for other in uni.also_places(p, home):
            other.people += 1
    if s["active_people_from"] == "floors":
        for b in below or []:
            iid = str(b.get("institution_id") or "")
            if iid and iid in uni.by_oa:
                uni.by_oa[iid].people += 1
    thresholds = activity_thresholds(uni, countries_run, s)
    rows, left_out = [], []
    for place in uni.places.values():
        if place.category not in CATEGORIES:
            continue
        if not is_active(place, thresholds, s):
            continue
        place.left_out = left_out_why(place, s)
        (left_out if place.left_out else rows).append(place)
    rows.sort(key=lambda r: (countries.name(r.country), -field_works(r), -len(r.confirmed), fold(r.name)))
    left_out.sort(key=lambda r: (countries.name(r.country), -field_works(r), fold(r.name)))
    summary, totals = _summarise(rows, countries_run, uni, main + band, web_only, s, left_out, thresholds,
                                  to_check)
    if not uni.path:
        notes.append("No institution database yet: only institutions with people on the lists are counted. "
                     "Build the institution list (build_institution_db.bat or the app) for every institution "
                     "active in your field.")
    res = Result(people=order_people(main), more=order_people(band), web_only=web_only, rows=rows, summary=summary,
                 totals=totals, settings=s, notes=notes, files=web["files"], stats=dict(stats), to_check=to_check,
                 left_out=left_out, thresholds=thresholds)
    log(res.text + (f"; {stats['confirmed by a website']} titles confirmed on websites, {stats['added']} people added, "
                    f"{stats['website only']} only on websites" if web["files"] else ""))
    return res


def _own_institution(p, w: dict) -> bool:
    """Whether a website record comes from the institution the finder lists the person at."""
    iid = str(getattr(p, "institution_id", "") or "")
    if iid and iid in {str(i) for i in w.get("institution_openalex_ids") or []}:
        return True
    a, b = fold(getattr(p, "institution", "") or "").strip(), fold(w.get("institution") or "").strip()
    return bool(a) and a == b


def specific_terms(cfg: dict) -> set[str]:
    """Your field's specific terms: its keywords (not the broad ones) and their translations; without a field profile,
    the terms of your fit themes."""
    prof = cfg.get("field_profile") if isinstance(cfg.get("field_profile"), dict) else {}
    broad = {fold(b).strip() for b in prof.get("broad_keywords") or []}
    out = set()
    for kw in prof.get("keywords") or []:
        if fold(kw).strip() in broad:
            continue
        out.add(fold(kw).strip())
        labels = (prof.get("translations") or {}).get(kw) if isinstance(prof.get("translations"), dict) else None
        for names in (labels or {}).values():
            for n in (names if isinstance(names, list) else [names]):
                for part in str(n).split(";"):
                    if part.strip():
                        out.add(fold(part).strip())
    if not out:
        for spec in (cfg.get("fit_terms") or {}).values():
            for t in (spec or {}).get("terms") or [] if isinstance(spec, dict) else []:
                t = fold(t).strip().rstrip("*").strip()
                if len(re.sub(r"[^a-z0-9]", "", t)) >= 3:
                    out.add(t)
    return {t for t in out if len(t) >= 3}


def strict_why_not(w: dict, specific: set[str], leaders: bool = True) -> str:
    """Why a website person is not merged under web_merge: strict ('' = merged). At a research institute or hospital
    a research leader's title counts like a professor title (institute_leaders)."""
    if str(w.get("title_class") or "") not in PROFESSOR_CLASSES and not (leaders and is_leader_class(w)):
        return f"title class '{w.get('title_class') or '?'}' is not a professor title"
    match = str(w.get("field_match") or "")
    if match not in ("own line", "unit"):
        return "the field is not on the person's own line or unit" + (f" ({match})" if match else "")
    terms = [fold(t).strip().rstrip("*").strip() for t in w.get("field_terms") or []]
    if not any(t and any(t == sp or (len(sp) >= 5 and sp in t) or (len(t) >= 5 and t in sp) for sp in specific)
               for t in terms):
        return "only general words of the field next to the person (" + ", ".join(w.get("field_terms") or []) + ")"
    return ""


def field_works(place: Place) -> int:
    """The works that decide activity and order: core topics when counted, else all field topics."""
    v = place.core_works if place.core_works is not None else place.works
    return int(v or 0)


def activity_thresholds(uni: Universe, countries_run, s: dict) -> dict:
    out = {}
    for cc in set(countries_run) | {p.country for p in uni.places.values()}:
        total = sum(field_works(p) for p in uni.places.values() if p.country == cc and p.category in CATEGORIES)
        out[cc] = max(s["active_min_works"], int(round(s["active_share_of_country"] * total)))
    return out


def is_active(place: Place, thresholds: dict, s: dict) -> bool:
    known = place.core_works is not None or place.works is not None
    if known and field_works(place) >= max(1, thresholds.get(place.country, s["active_min_works"])):
        return True
    return bool(s["active_min_people"]) and place.people >= s["active_min_people"]


def status_of(place: Place, s: dict) -> str:
    if len(place.confirmed) >= target_of(place.category, s):
        return "reached"
    if place.main or place.more or place.web_only:
        return "below target"
    return "nobody found"


def _empty() -> dict:
    return {c: [0, 0] for c in CATEGORIES} | {"applied": [0, 0], "nobody": 0, "below": 0, "confirmed_web": 0,
                                             "added": 0, "web_only": 0, "to_check": 0, "left_out": 0}


def _summarise(rows, countries_run, uni: Universe, listed, web_only, s, left_out=(), thresholds=None,
               to_check=()):
    per: dict[str, dict] = {cc: _empty() for cc in countries_run}
    for r in rows:
        d = per.setdefault(r.country, _empty())
        d[r.category][0] += 1
        st = status_of(r, s)
        if r.category == "university" and r.applied:
            d["applied"][0] += 1
            d["applied"][1] += st == "reached"
        if st == "reached":
            d[r.category][1] += 1
        else:
            d["below"] += 1
            d["nobody"] += st == "nobody found"
    for r in left_out:
        per.setdefault(r.country, _empty())["left_out"] += 1
    for p in listed:
        d = per.get(p.country_code)
        if d is None:
            continue
        if p.found_by == "website":
            d["added"] += 1
        elif p.web_title and CONFIDENCE.get(p.web_confidence, 1) >= CONFIDENCE.get(s["count_confidence"], 2):
            d["confirmed_web"] += 1
    for key, lst in (("web_only", web_only), ("to_check", to_check)):
        for w in lst:
            d = per.get(str(w.get("country_code") or "").upper())
            if d is not None:
                d[key] += 1
    summary = []
    for cc in sorted(per, key=countries.name):
        summary.append({"country": cc, **per[cc], "database": uni.db_state.get(cc, "not built"),
                        "threshold": (thresholds or {}).get(cc)})
    totals = {c: [sum(d[c][0] for d in per.values()), sum(d[c][1] for d in per.values())]
              for c in list(CATEGORIES) + ["applied"]}
    for k in ("nobody", "below", "confirmed_web", "added", "web_only", "to_check", "left_out"):
        totals[k] = sum(d[k] for d in per.values())
    return summary, totals


# ------------------------------------------------------------------------------------------ sheets
def _next_step(place: Place, s: dict) -> str:
    if status_of(place, s) == "reached":
        return ""
    w = place.web or {}
    why = str(w.get("reason") or "").strip()
    if w.get("read"):
        return "Worklist: open the people page yourself" + (f" (the website step: {why})" if why else "")
    if why.startswith("not read"):          # beyond the website step's number per country
        return f"Worklist: open the people page yourself (the website step reads the most active first; {why})"
    if not place.website:
        return "Worklist: no website known; search for its people page"
    return "Search institution websites"


def _names(place: Place) -> str:
    out = []
    for name, where in list(place.confirmed.values())[:8]:
        out.append(f"{name} ({where})")
    if len(place.confirmed) > 8:
        out.append(f"+{len(place.confirmed) - 8} more")
    return "; ".join(out)


INST_HEADERS = [("Country", 14), ("Institution", 42), ("Category", 16), ("Network or parent", 26), ("City", 14),
                ("Core-topic works", 10), ("Field works (all topics)", 10), ("Rank in country", 9),
                ("Active because", 30), ("People on the main list", 10), ("Confirmed on the main list", 10),
                ("People on More candidates", 10), ("Confirmed on More candidates", 10),
                ("Found on its website only", 10), ("Confirmed in total", 10), ("Target", 7), ("Status", 13),
                ("Confirmed people", 60), ("Next step", 44), ("Doctorates or supervision (database)", 18),
                ("Website", 12), ("ID", 30)]
INST_COL = {h: k for k, (h, _w) in enumerate(INST_HEADERS, 1)}


def _active_why(place: Place, res: "Result") -> str:
    s = res.settings
    bits = []
    t = res.thresholds.get(place.country, s["active_min_works"])
    if (place.core_works is not None or place.works is not None) and field_works(place) >= max(1, t):
        bits.append(f"{field_works(place)} {'core-topic' if place.core_works is not None else 'field'} works "
                    f"(at least {t} in {place.country})")
    if s["active_min_people"] and place.people >= s["active_min_people"]:
        bits.append(f"{place.people} people on the finder's "
                    + ("lists" if s["active_people_from"] == "lists" else "lists or past its floors"))
    return "; ".join(bits)


def write_sheets(wb, res: Result, keep: dict | None = None, header=None, link=None):
    """Add "Website only", "Website - to check", "Universities", "Research institutes & hospitals" and "Coverage"
    to a workbook. header(ws, titles, widths) and link(cell, url, text) are excel.py's helpers."""
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    keep = keep or {}
    s = res.settings
    green, amber, red = (PatternFill("solid", fgColor=c) for c in ("E2EFDA", "FFF2CC", "FCE4D6"))
    fills = {"reached": green, "below target": amber, "nobody found": red}
    need = CONFIDENCE.get(s["count_confidence"], 2)

    def web_sheet(title, lst, why_col):
        ws = wb.create_sheet(title)
        heads = [("Country", 14), ("Institution", 40), ("Category", 16), ("Name", 26), ("Title as written", 40),
                 ("Title class", 20), ("Unit", 34), ("Confidence", 10), ("Field match", 11), ("Field words", 26)]
        heads += [("Why not merged", 46)] if why_col else [("Counts toward the target", 10)]
        heads += [("Evidence", 10), ("More evidence", 40), ("Google Scholar", 12), ("Website result file", 30),
                  ("My status", 14), ("Notes", 30)]
        header(ws, [h for h, _ in heads], [w for _, w in heads])
        rows = sorted(lst, key=lambda w: (countries.name(str(w.get("country_code") or "")), fold(w.get("institution")),
                                          fold(w.get("name"))))
        for r, w in enumerate(rows, 2):
            cc = str(w.get("country_code") or "").upper()
            k = keep.get(person_key("", w.get("name"), w.get("institution")), ("", ""))
            vals = [countries.name(cc), w.get("institution"),
                    CATEGORY_TITLE.get(str(w.get("category") or "").lower(), w.get("category") or ""),
                    w.get("name"), w.get("title"), w.get("title_class"), w.get("unit"), w.get("confidence"),
                    w.get("field_match") or "", ", ".join(w.get("field_terms") or []),
                    w.get("_why_not") if why_col else ("yes" if _conf(w) >= need else "no"),
                    None, "; ".join((w.get("evidence_urls") or [])[1:4]), None, w.get("_file"), k[0], k[1]]
            for c, v in enumerate(vals, 1):
                ws.cell(row=r, column=c, value=v if v is not None else "")
            link(ws.cell(row=r, column=12), str(w.get("evidence_url") or ""), "Page")
            link(ws.cell(row=r, column=14), str(w.get("scholar_url") or ""), "Scholar")
        ws.auto_filter.ref = f"A1:{get_column_letter(len(heads))}{max(2, len(rows) + 1)}"

    web_sheet(WEB_SHEET, res.web_only, False)
    if s["web_merge"] == "strict":
        web_sheet(WEB_CHECK_SHEET, res.to_check, True)

    for title, cats in ((UNI_SHEET, ("university",)), (INST_SHEET, ("research institute", "hospital"))):
        ws = wb.create_sheet(title)
        header(ws, [h for h, _ in INST_HEADERS], [w for _, w in INST_HEADERS])
        rows = [p for p in res.rows if p.category in cats]
        for r, p in enumerate(rows, 2):
            st = status_of(p, s)
            main_c = sum(1 for _n, where in p.confirmed.values() if where == "main")
            more_c = sum(1 for _n, where in p.confirmed.values() if where == "more")
            web_c = sum(1 for _n, where in p.confirmed.values() if where.startswith("website"))
            cat = "University of applied sciences" if p.category == "university" and p.applied else \
                CATEGORY_TITLE[p.category]
            vals = [countries.name(p.country), p.name, cat, p.network, p.city,
                    p.core_works if p.core_works is not None else "", p.works if p.works is not None else "",
                    p.rank or "", _active_why(p, res), len(p.main), main_c, len(p.more), more_c, web_c,
                    len(p.confirmed), target_of(p.category, s), st, _names(p), _next_step(p, s),
                    p.doctorate if p.category == "university" else p.supervision, None, p.ident]
            for c, v in enumerate(vals, 1):
                ws.cell(row=r, column=c, value=v if v is not None else "")
            ws.cell(row=r, column=INST_COL["Status"]).fill = fills[st]
            link(ws.cell(row=r, column=INST_COL["Website"]), p.website, "Website")
        ws.auto_filter.ref = f"A1:{get_column_letter(len(INST_HEADERS))}{max(2, len(rows) + 1)}"

    ws = wb.create_sheet(SUMMARY_SHEET)
    heads = [("Country", 16), ("Universities in the field", 11), ("Universities at target", 11), ("Share", 8),
             ("Institutes in the field", 11), ("Institutes at target", 11), ("Share", 8),
             ("Hospitals in the field", 11), ("Hospitals at target", 11), ("Share", 8),
             ("Of the universities: applied sciences", 12), ("Below target (worklist)", 11), ("Nobody found yet", 10),
             ("Left out (no supervision)", 10), ("Titles confirmed on websites", 11), ("Added from websites", 10),
             ("Website only", 9), ("Website: to check", 9), ("Active from (works)", 9), ("Institution database", 34)]
    header(ws, [h for h, _ in heads], [w for _, w in heads])

    def share(pair):
        return round(pair[1] / pair[0], 2) if pair[0] else ""

    lines = [[countries.name(d["country"]), d["university"][0], d["university"][1], share(d["university"]),
              d["research institute"][0], d["research institute"][1], share(d["research institute"]),
              d["hospital"][0], d["hospital"][1], share(d["hospital"]), d["applied"][0], d["below"], d["nobody"],
              d["left_out"], d["confirmed_web"], d["added"], d["web_only"], d["to_check"], d.get("threshold") or "",
              d["database"]] for d in res.summary]
    t = res.totals
    lines.append(["All countries", t["university"][0], t["university"][1], share(t["university"]),
                  t["research institute"][0], t["research institute"][1], share(t["research institute"]),
                  t["hospital"][0], t["hospital"][1], share(t["hospital"]), t["applied"][0], t["below"], t["nobody"],
                  t["left_out"], t["confirmed_web"], t["added"], t["web_only"], t["to_check"], "", ""])
    for r, vals in enumerate(lines, 2):
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=r, column=c, value=v)
            if c in (4, 7, 10) and v != "":
                cell.number_format = "0%"
    for c in range(1, len(heads) + 1):
        ws.cell(row=len(lines) + 1, column=c).font = Font(bold=True)
    row = len(lines) + 3
    notes = [res.text + ".",
             f"Targets: {s['university_target']} confirmed professors per university, {s['institute_target']} confirmed PI "
             "per research institute or hospital active in your field. Active: at least the 'Active from' number of "
             "works in your core topics there (institution database), or at least "
             f"{s['active_min_people']} people there on the finder's "
             + ("lists" if s["active_people_from"] == "lists" else "lists or past its floors") + ". Confirmed = a rank "
             f"ORCID states, or a professor title on the institution's own website. The sheets '{UNI_SHEET}' and "
             f"'{INST_SHEET}' list every institution with its status and the next step; the file Worklist_<date>.xlsx "
             f"shows the {s['worklist_size']} most active ones below target per country at a time."]
    if res.left_out:
        notes.append("Left out (no target): " + "; ".join(f"{p.name} ({p.left_out})" for p in res.left_out[:40])
                     + (f" and {len(res.left_out) - 40} more" if len(res.left_out) > 40 else ""))
    for k, text in enumerate(notes):
        ws.cell(row=row + k, column=1, value=text)
    return ws


def readme_lines(res: Result) -> list[str]:
    s = res.settings
    lines = [
        "",
        f"Coverage of your field (sheets '{UNI_SHEET}', '{INST_SHEET}', '{SUMMARY_SHEET}')",
        f"{res.text}.",
        "An institution is in your field when the institution database counts enough works in your core topics there "
        f"(at least {s['active_min_works']}, more in big countries: {s['active_share_of_country']:.1%} of the country's "
        f"works; see 'Active from' on '{SUMMARY_SHEET}'), or when at least {s['active_min_people']} people there are on "
        "the finder's " + ("lists" if s["active_people_from"] == "lists" else "lists or past its floors") + ". Banks, "
        "ministries, UN bodies and funders get no target. Its target: "
        f"{s['university_target']} confirmed professors for a university, {s['institute_target']} confirmed PI for "
        "a research institute or hospital. Confirmed: a rank ORCID states (professor, associate or assistant "
        "professor), or a professor title on the institution's own website. Status: reached, below target (people "
        "found, not enough confirmed), nobody found. 'Next step' says what to do.",
        f"Your worklist is the file Worklist_<date>.xlsx next to this workbook: the {s['worklist_size']} most active "
        "institutions below target per country, with search links and a column for the page address. 'Next 20' in "
        "the app (or find_on_websites.bat, choice 4) shows the next ones.",
    ]
    if res.files:
        strict = s["web_merge"] == "strict"
        lines += [
            "Website results merged: " + ", ".join(res.files[:6]) + (" ..." if len(res.files) > 6 else "") + ".",
            ("Strict merge (web_merge: strict): only people with a professor title whose own line or unit names a "
             f"specific term of your field are used; the others are on '{WEB_CHECK_SHEET}' and count toward nothing. "
             "Nobody moves to the main list on a website result alone. " if strict else "")
            + "People the finder lists get the title from their institution's page in 'Title on the institution's "
            f"website', the page in 'Website evidence', and +{s['web_title_bonus']:g} on the Supervisor score. "
            + ("A 'More candidates' person confirmed on their own institution's website whose new score reaches the "
               "main list moved up (two sources: the finder and the website). " if strict else
               "A 'More candidates' person whose new score reaches the main list moved up. ")
            + "People the finder did not list but OpenAlex knows are added with 'Found by: website' on 'More "
            "candidates'" + ("" if strict else " (or the main list, by their score)") + ". People only on websites "
            "(not in OpenAlex) are on the sheet 'Website only'.",
        ]
    lines += [f"Note: {n}" for n in res.notes]
    return lines


# ------------------------------------------------------------------------------------------ worklist
WORKLIST_SHEET = "Worklist (your turn)"
WL_ALL, WL_STATE = "All below target", "_state"
WL_HEADS = [("Country", 8), ("Institution", 44), ("Category", 16), ("Core-topic works", 10), ("Found so far", 8),
            ("Target", 7), ("Status", 13), ("In the country's list", 11), ("Next step", 40), ("Search on Google", 12),
            ("Search on Bing", 12), ("Search on DuckDuckGo", 12), ("Paste the right page address here", 50),
            ("Saved page file (Ctrl+S)", 26), ("Website", 26), ("Institution key", 30)]
WL_KEEP = ("Paste the right page address here", "Saved page file (Ctrl+S)")


def worklist_path(json_path: Path) -> Path:
    stem = Path(json_path).stem
    return Path(json_path).with_name("Worklist_" + (stem[len("Professors_"):] if stem.startswith("Professors_")
                                                    else stem) + ".xlsx")


def _search_links(cfg: dict):
    """The website step's own search links (site:domain + a field term + title words), when it can be imported."""
    try:
        from types import SimpleNamespace
        from . import web_find
        terms = web_find.field_terms_from(cfg, web_find.settings(cfg), lambda *_a: None)

        def links(name, cc, website):
            dom = re.sub(r"^https?://(www\.)?", "", website or "").split("/")[0]
            return web_find.search_links(SimpleNamespace(domains=[dom] if dom else [], country=cc, name=name), terms, cfg)
        return links
    except Exception:
        from urllib.parse import quote_plus

        def links(name, cc, website):
            dom = re.sub(r"^https?://(www\.)?", "", website or "").split("/")[0]
            q = (f"site:{dom}" if dom else f'"{name}"') + " professor"
            return {"google": "https://www.google.com/search?q=" + quote_plus(q),
                    "bing": "https://www.bing.com/search?q=" + quote_plus(q),
                    "duckduckgo": "https://duckduckgo.com/?q=" + quote_plus(q)}
        return links


def worklist_entries(res: Result, cfg: dict) -> list[dict]:
    """Every institution below target, per country, most core-topic works first."""
    s = res.settings
    links = _search_links(cfg)
    out = []
    for p in res.rows:
        st = status_of(p, s)
        if st == "reached":
            continue
        cat = "University of applied sciences" if p.category == "university" and p.applied else CATEGORY_TITLE[p.category]
        lk = links(p.name, p.country, p.website) if p.website else {}
        out.append({"Country": p.country, "Institution": p.name, "Category": cat, "Core-topic works": field_works(p),
                    "Found so far": len(p.confirmed), "Target": target_of(p.category, s), "Status": st,
                    "Next step": _next_step(p, s), "Search on Google": lk.get("google", ""),
                    "Search on Bing": lk.get("bing", ""), "Search on DuckDuckGo": lk.get("duckduckgo", ""),
                    "Website": p.website, "Institution key": p.key})
    return out


def _read_worklist(path: Path) -> tuple[dict, int, list]:
    """What the user typed (by institution key), the page shown, and every entry, from a worklist file."""
    from openpyxl import load_workbook
    kept, offset, entries = {}, 0, []
    if not Path(path).exists():
        return kept, offset, entries
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        if WORKLIST_SHEET in book.sheetnames:
            it = book[WORKLIST_SHEET].iter_rows(values_only=True)
            head = [str(h or "") for h in next(it, ())]
            for row in it:
                d = dict(zip(head, row))
                typed = {k: d.get(k) for k in WL_KEEP if d.get(k) not in (None, "")}
                if typed and d.get("Institution key"):
                    kept[str(d["Institution key"])] = typed
        if WL_STATE in book.sheetnames:
            v = next(book[WL_STATE].iter_rows(values_only=True), (0,))[0]
            offset = int(v or 0)
        if WL_ALL in book.sheetnames:
            it = book[WL_ALL].iter_rows(values_only=True)
            head = [str(h or "") for h in next(it, ())]
            entries = [dict(zip(head, row)) for row in it if row and row[0]]
    finally:
        book.close()
    return kept, offset, entries


def write_worklist(path: Path, entries: list[dict], size: int = 20, offset: int | None = None) -> dict:
    """The worklist file: per country the next `size` institutions below target (most active first), what you
    typed in it kept, and a counter ("1-20 of 141"). Its sheet 'Worklist (your turn)' is the one
    find_on_websites.bat (drop the file on it) and the app's 'Read the pages I pasted' read."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    path = Path(path)
    kept, old_offset, _old = _read_worklist(path)
    offset = old_offset if offset is None else max(0, int(offset))
    by_cc: dict[str, list] = {}
    for e in entries:
        by_cc.setdefault(str(e.get("Country") or ""), []).append(e)
    shown, counters = [], {}
    for cc, lst in by_cc.items():
        n = len(lst)
        pages = max(1, -(-n // size))
        start = ((offset // size) % pages) * size
        page = lst[start:start + size]
        extra = [e for e in lst if str(e.get("Institution key")) in kept and e not in page]
        for k, e in enumerate(lst, 1):
            e["In the country's list"] = f"{k} of {n}"
        shown += page + extra
        counters[cc] = (start + 1 if page else 0, start + len(page), n)
    book = Workbook()
    ws = book.active
    ws.title = WORKLIST_SHEET
    heads = [h for h, _ in WL_HEADS]
    ws.append(heads)
    bold, fill, yellow = Font(bold=True), PatternFill("solid", fgColor="DDEBF7"), PatternFill("solid", fgColor="FFF2CC")
    for c, (_h, w) in zip(ws[1], WL_HEADS):
        c.font, c.fill = bold, fill
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.column_dimensions[c.column_letter].width = w
    ws.freeze_panes = "B2"
    for e in shown:
        typed = kept.get(str(e.get("Institution key")), {})
        ws.append([typed.get(h, e.get(h, "")) if h in WL_KEEP else e.get(h, "") for h in heads])
        for c in ws[ws.max_row]:
            h = heads[c.column - 1]
            if h.startswith("Search on") and c.value:
                c.hyperlink, c.value, c.style = c.value, "open search", "Hyperlink"
            elif h == "Website" and c.value:
                c.hyperlink, c.style = c.value, "Hyperlink"
            elif h in WL_KEEP:
                c.fill = yellow
    ws.column_dimensions["P"].hidden = True
    ws.auto_filter.ref = f"A1:P{max(2, ws.max_row)}"
    total = len(entries)
    rm = book.create_sheet("Read me")
    rm.column_dimensions["A"].width = 120
    lines = [f"Your worklist: {len(shown)} of {total} institutions below target are shown "
             f"({size} per country, the most active in your field first).",
             "For each one: open a search link in your own browser, find the page that lists its professors or PIs in your "
             "field, and paste its address in the yellow column (several addresses may share a cell). Or save the page "
             "with Ctrl+S and write the file's name. Save this file, then choose 'Read the pages I pasted' in the app "
             "(or drop this file onto Professors\\find_on_websites.bat). The tool reads only those pages.",
             "When you are done with these (or cannot find them), 'Next 20' in the app shows the next ones. What you "
             "typed stays.", ""]
    lines += [f"{countries.name(cc)}: {a}-{b} of {n} shown" if n else f"{countries.name(cc)}: none below target"
              for cc, (a, b, n) in sorted(counters.items(), key=lambda kv: countries.name(kv[0]))]
    for line in lines:
        rm.append([line])
        rm[rm.max_row][0].alignment = Alignment(wrap_text=True, vertical="top")
    rm["A1"].font = bold
    al = book.create_sheet(WL_ALL)
    keys = [h for h, _ in WL_HEADS if h not in WL_KEEP]
    al.append(keys)
    for e in entries:
        al.append([e.get(h, "") for h in keys])
    al.sheet_state = "hidden"
    st = book.create_sheet(WL_STATE)
    st.append([offset])
    for cc, (a, b, n) in counters.items():
        st.append([cc, a, b, n])
    st.sheet_state = "hidden"
    book.active = 0
    for sheet in book.worksheets:                 # one selected tab only, or Excel groups the sheets
        sheet.sheet_view.tabSelected = sheet.title == WORKLIST_SHEET
    try:
        book.save(path)
    except PermissionError as exc:
        raise ValueError(f"{path.name} is open in Excel: close it, then try again.") from exc
    return {"path": path, "shown": len(shown), "total": total, "counters": counters}


def page_worklist(path: Path, step: int = 1, size: int = 20) -> dict:
    """Show the next (step 1) or the first (step 0) institutions of every country in a worklist file."""
    _kept, offset, entries = _read_worklist(path)
    return write_worklist(path, entries, size, 0 if step == 0 else offset + step * size)


def worklist_view(path: Path) -> dict | None:
    """The rows shown in a worklist file and its counters, for the app."""
    from openpyxl import load_workbook
    if not path or not Path(path).exists():
        return None
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        it = book[WORKLIST_SHEET].iter_rows(values_only=True)
        head = [str(h or "") for h in next(it, ())]
        rows = [dict(zip(head, r)) for r in it if r and r[0]]
        counters = {}
        if WL_STATE in book.sheetnames:
            for r in list(book[WL_STATE].iter_rows(values_only=True))[1:]:
                if r and r[0]:
                    counters[str(r[0])] = (int(r[1] or 0), int(r[2] or 0), int(r[3] or 0))
    finally:
        book.close()
    return {"path": Path(path), "rows": rows, "counters": counters,
            "shown": sum(b - a + 1 for a, b, _n in counters.values() if a), "total": sum(n for *_x, n in counters.values())}


def save_worklist(res: Result, cfg: dict, json_path: Path, log=print) -> dict | None:
    """Write (or update) the worklist file next to a finder output."""
    try:
        info = write_worklist(worklist_path(json_path), worklist_entries(res, cfg), res.settings["worklist_size"])
    except (ValueError, OSError) as exc:
        log(f"Worklist not updated: {exc}")
        return None
    log(f"Worklist: {info['path'].name}: {info['shown']} of {info['total']} institutions below target shown "
        f"({res.settings['worklist_size']} per country)")
    return info


# ------------------------------------------------------------------------------------------ rebuild
def run_config(cfg: dict, info: dict) -> dict:
    """The settings a finder output was made with (from its run information), on top of today's settings."""
    out = dict(cfg)
    for k, v in (info.get("config") or {}).items():
        if v is not None:
            out[k] = v
    return out


def refresh(cfg: dict, json_path=None, log=print, merge_web: bool = True) -> dict:
    """Rebuild the workbook of a finder output (the newest by default) with the coverage sheets and the website
    results, keeping what was typed in "My status" and "Notes"."""
    from . import excel
    out_dir = Path(cfg["output_dir"])
    if json_path:
        json_path = Path(json_path)
        if not json_path.is_absolute() and not json_path.exists():
            json_path = out_dir / json_path
    else:
        json_path = newest_finder_output(out_dir)
    if not json_path or not Path(json_path).exists():
        raise ValueError("No professor list yet (Professors_*.json in the output folder). Run Find professors first.")
    data = load_finder_output(json_path)
    info = data["info"]
    rcfg = run_config(cfg, info)
    if not info:
        log(f"{json_path.name} has no run information (made before this version): the sheets 'By country' and "
            "'Read me' are rebuilt from the lists and today's settings.")
        topics = topics_of(json_path)           # the run's own topics, from its workbook's 'Topics used'
        if topics:
            rcfg["topic_ids"] = sorted(topics)
    res = build(rcfg, data["people"], data["more"], data["below"], info, out_dir, json_path, log, merge_web)
    xlsx = json_path.with_suffix(".xlsx")
    keep = excel.read_user_columns(xlsx) if xlsx.exists() else {}
    notes = list(info.get("notes") or []) or [f"Rebuilt from {json_path.name}; run statistics are not available."]
    path = excel.write(res.people, rcfg, xlsx, info.get("stats") or {}, notes,
                       country_stats=info.get("country_stats") or None, estimate=info.get("estimate") or None,
                       more=res.more, coverage=res, keep=keep)
    if Path(path) != xlsx:
        log(f"{xlsx.name} is open in Excel, so the update went to {Path(path).name}. Close Excel before the next step.")
    wl = save_worklist(res, rcfg, json_path, log)
    return {"path": Path(path), "result": res, "json": json_path, "worklist": wl}


def summary_from_text(text: str) -> dict | None:
    m = SUMMARY_RX.search(text or "")
    if not m:
        return None
    a, b, c, d = map(int, m.groups())
    return {"universities": (a, b), "institutes": (c, d)}
