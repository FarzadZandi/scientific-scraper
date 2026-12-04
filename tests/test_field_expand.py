"""Offline checks for the field expansion (keywords -> topics, keywords, translations, config). Web traffic is faked."""
import json
import os
import re
import sys
import tempfile
import unicodedata
from collections import defaultdict
from pathlib import Path
from urllib.parse import parse_qsl, urlsplit

import yaml
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "Professors"))
from professor_finder import config, field_expand as fe  # noqa: E402
from professor_finder.finder import Finder  # noqa: E402

FIX = Path(__file__).resolve().parent / "fixtures"
OA = json.loads((FIX / "field_openalex.json").read_text(encoding="utf-8"))
WD = json.loads((FIX / "field_wikidata.json").read_text(encoding="utf-8"))
A_KEYWORDS = ["entrepreneurship", "family business", "innovation management", "strategy"]
A_ANCHOR = {"T10058", "T13276", "T11903", "T10003", "T11843", "T10910", "T14000"}
A_CORE = A_ANCHOR | {"T13151"}                       # T13151 comes from the broad keyword "strategy"
A_ADJACENT = ["T10344", "T12751", "T10019", "T10856"]
A_SUBFIELD = ["T12345"]
B_CORE = {"T10595", "T12999", "T14021", "T12076", "T14451", "T13739"}
QUIET = lambda _msg: None  # noqa: E731


def topic_obj(tid):
    t = OA["topics"][tid]
    siblings = [{"id": f"https://openalex.org/{o}", "display_name": v["name"]} for o, v in OA["topics"].items()
                if v["subfield"][0] == t["subfield"][0] and o != tid]
    return {"id": f"https://openalex.org/{tid}", "display_name": t["name"], "works_count": t["size"] * 3,
            "subfield": {"id": f"https://openalex.org/subfields/{t['subfield'][0]}", "display_name": t["subfield"][1]},
            "field": {"id": f"https://openalex.org/fields/{t['field'][0]}", "display_name": t["field"][1]},
            "keywords": [{"id": "https://openalex.org/keywords/" + n.lower().replace(" ", "-"), "display_name": n,
                          "score": s} for n, s in t.get("keywords", [])],
            # as OpenAlex gives it: one string, the old phrases separated by semicolons
            "legacy_keywords": t.get("legacy", ""), "siblings": siblings}


def author_obj(aid):
    topics = []
    for tid, count in OA["authors"][aid]:
        t = topic_obj(tid)
        topics.append({"id": t["id"], "display_name": t["display_name"], "count": count,
                       "subfield": t["subfield"], "field": t["field"]})
    return {"id": f"https://openalex.org/{aid}", "display_name": f"Author {aid}", "works_count": 100, "topics": topics}


def group(tid, count):
    return {"key": f"https://openalex.org/{tid}", "key_display_name": OA["topics"][tid]["name"], "count": count}


class FakeHttp:
    """OpenAlex and Wikidata answers from the fixtures, with the checks the real services would enforce."""

    def __init__(self, key=True):
        self.key = key
        self.calls, self.pool_calls = [], []
        self.stats = {"requests": 0, "cache_hits": 0, "errors": 0, "openalex_cost_usd": 0.0}

    def get_json(self, url, params=None, headers=None, max_age_days=None, retries=4):
        p = dict(params or {})
        self.calls.append((url, p))
        self.stats["requests"] += 1
        if url.startswith("https://www.wikidata.org"):
            return self.wikidata(p)
        if url.startswith("https://query.wikidata.org"):
            return self.sparql(p, headers)
        assert ("api_key" in p) == self.key, p
        self.stats["openalex_cost_usd"] += 0.001 if any(k.startswith("search") for k in p) else 0.0001
        path = urlsplit(url).path
        if path == "/fields":
            seen = {tuple(v["field"]) for v in OA["topics"].values()}
            return {"results": [{"id": f"https://openalex.org/fields/{f}", "display_name": n} for f, n in sorted(seen)]}
        if path == "/subfields":
            if int(p.get("page", 1)) > 1:
                return {"results": []}
            seen = {(tuple(v["subfield"]), tuple(v["field"])) for v in OA["topics"].values()}
            return {"results": [{"id": f"https://openalex.org/subfields/{sf}", "display_name": sn,
                                 "field": {"id": f"https://openalex.org/fields/{f}", "display_name": fn}}
                                for (sf, sn), (f, fn) in sorted(seen)]}
        if path == "/sources":
            assert p["filter"].startswith("type:journal") and "topics" in p["select"]
            if "display_name.search:" in p["filter"]:          # the name search, largest journals first
                assert p.get("sort") == "works_count:desc"
                query = p["filter"].split("display_name.search:", 1)[1]
                found = OA.get("sources", {}).get(query, [])
            else:
                found = OA.get("general_sources", {}).get(p["search"], [])
            out = []
            for src in found:
                topics = []
                for tid, count in src["topics"]:
                    t = topic_obj(tid)
                    topics.append({"id": t["id"], "display_name": t["display_name"], "count": count,
                                   "subfield": t["subfield"], "field": t["field"]})
                out.append({"id": f"https://openalex.org/{src['id']}", "display_name": src["name"],
                            "works_count": src["works"], "is_core": src.get("core", True), "topics": topics})
            return {"results": out}
        if path == "/topics":
            if "search" in p:
                return {"results": [topic_obj(t) for t in OA["name_hits"].get(p["search"].strip('"'), [])]}
            ids = p["filter"].split(":", 1)[1].split("|")
            assert len(ids) <= fe.LOOKUP_BATCH
            return {"results": [topic_obj(t) for t in ids if t in OA["topics"]]}
        if path == "/authors":
            ids = p["filter"].split(":", 1)[1].split("|")
            assert len(ids) <= fe.LOOKUP_BATCH and "topics" in p["select"]
            return {"results": [author_obj(a) for a in ids if a in OA["authors"]]}
        assert path == "/works", path
        flt = dict(part.split(":", 1) for part in p.get("filter", "").split(",") if part)
        core = flt.get("primary_location.source.is_core") == "true"
        if not flt:                                               # all works, all years
            return {"meta": {"count": OA["total"] * 3}, "results": [{"id": "W1"}]}
        assert flt["publication_year"] == "2019-2026", flt
        if "search.title_abstract_keywords" in p:
            s = OA["searches"][p["search.title_abstract_keywords"].strip('"')]
            assert p["group_by"] == "primary_topic.id" and p["per-page"] == 200
            return {"meta": {"count": s["total"]}, "group_by": [group(t, c) for t, c in s["groups"]]}
        if "group_by" not in p:
            return {"meta": {"count": OA["core_total"] if core else OA["total"]}, "results": [{"id": "W1"}]}
        if "primary_topic.id" not in flt:                         # usual sizes of all topics
            assert p["group_by"] == "primary_topic.id"
            if "cursor" not in p:                                 # without a key: the first page only
                biggest = sorted(OA["topics"], key=lambda t: -OA["topics"][t]["size"])[:OA["first_page"]]
                return {"meta": {"count": OA["total"]}, "group_by": [group(t, OA["topics"][t]["size"]) for t in biggest]}
            keys = sorted(OA["topics"])
            half = len(keys) // 2
            part, nxt = (keys[:half], "page2") if p["cursor"] == "*" else (keys[half:], None)
            return {"meta": {"count": OA["total"], "next_cursor": nxt},
                    "group_by": [group(t, OA["topics"][t]["size"]) for t in part]}
        ids = flt["primary_topic.id"].split("|")
        assert len(ids) <= 10, ids
        if p["group_by"] == "primary_topic.id":
            return {"meta": {}, "group_by": [
                group(t, round(OA["topics"][t]["size"] * (OA["topics"][t]["core_share"] if core else 1))) for t in ids]}
        assert p["group_by"] == "authorships.author.id"
        self.pool_calls.append((ids, core))
        works = defaultdict(int)
        for t in ids:
            for a, c in OA["topic_authors"].get(t, []):
                works[a] += c
        return {"group_by": [{"key": f"https://openalex.org/{a}", "key_display_name": f"Author {a}", "count": c}
                             for a, c in sorted(works.items(), key=lambda kv: -kv[1])]}

    @staticmethod
    def wikidata(p):
        if p["action"] == "wbsearchentities":
            assert p["language"] == "en" and p["type"] == "item"
            return {"search": WD["search"].get(p["search"], []), "success": 1}
        assert p["action"] == "wbgetentities"
        e, langs = WD["entities"][p["ids"]], p["languages"].split("|")
        return {"entities": {p["ids"]: {
            "labels": {lang: {"language": lang, "value": v} for lang, v in e["labels"].items() if lang in langs},
            "aliases": {lang: [{"language": lang, "value": v} for v in vs]
                        for lang, vs in e.get("aliases", {}).items() if lang in langs}}}}

    @staticmethod
    def sparql(p, headers):
        assert p["format"] == "json" and "PREFIX wdt:" in p["query"] and "sparql-results" in (headers or {}).get("Accept", "")
        rows = []
        for q in re.findall(r"wd:(Q\d+)", p["query"]):
            for prop, classes in WD["classes"].get(q, {}).items():
                for c in classes:
                    rows.append({"item": {"value": f"http://www.wikidata.org/entity/{q}"},
                                 "p": {"value": f"http://www.wikidata.org/prop/direct/{prop}"},
                                 "class": {"value": f"http://www.wikidata.org/entity/{c}"}})
        return {"results": {"bindings": rows}}


class FakeResponse:
    def __init__(self, data, cost):
        self.status_code = 200 if data is not None else 404
        self._data = data
        self.headers = {"X-RateLimit-Cost-USD": f"{cost:.4f}", "X-RateLimit-Remaining-USD": "0.9"}

    def json(self):
        return self._data


class FakeSession:
    """Stands in for requests.Session inside the real (capped) Http client."""

    def __init__(self, fake):
        self.fake, self.headers = fake, {}

    def get(self, url, headers=None, timeout=None):
        parts = urlsplit(url)
        params = dict(parse_qsl(parts.query, keep_blank_values=True))
        if "per-page" in params:
            params["per-page"] = int(params["per-page"])
        before = self.fake.stats["openalex_cost_usd"]
        data = self.fake.get_json(f"{parts.scheme}://{parts.netloc}{parts.path}", params=params, headers=headers)
        return FakeResponse(data, self.fake.stats["openalex_cost_usd"] - before)


CONFIG = """# My settings (this comment stays)
openalex_api_key: '{key}'
contact_email: ''
search_api:
  provider: serper
  api_key: secret-search-key
topics:
  Entrepreneurship:
    T10058: Entrepreneurship Studies and Influences
    T12225: Political Influence and Corporate Strategies
core_journals_only: true
from_year: 2019
to_year: 2026
fit_terms:
  Digitalization:
    weight: 3
    terms:
    - digital*
country_groups:
- name: Europe
  countries:
  - DE
  - 'NO'
  max_per_country: 80
cache_dir: '{cache}'
output_dir: '{out}'
"""


def make_cfg(folder: Path, key="fake-key", crlf=False) -> Path:
    text = CONFIG.format(key=key, cache=(folder / "cache").as_posix(), out=(folder / "out").as_posix())
    path = folder / "professors_config.yaml"
    path.write_bytes(text.replace("\n", "\r\n" if crlf else "\n").encode("utf-8"))
    return path


EUROPEAN = ("LATIN", "GREEK", "CYRILLIC")


def junk(term) -> bool:
    """A keyword no search can use: under 3 characters or without a letter (";", "a", "12"), the star aside."""
    t = str(term).strip().rstrip("*").strip()
    return len(t) < 3 or not any(ch.isalpha() for ch in t)


def foreign_script(name) -> bool:
    return any(ch.isalpha() and not unicodedata.name(ch, "").startswith(EUROPEAN) for ch in str(name))


def assert_clean_result(res):
    """No junk in what a run hands on: related keywords, other English names and translations."""
    bad = [r["term"] for r in res["related_keywords"] if junk(r["term"])]
    assert not bad, f"junk related keywords: {bad}"
    for t in res["translations"]:
        bad = [a for a in t["aliases_en"] if junk(a)]
        bad += [(lang, n) for lang, names in t["labels"].items() for n in names if junk(n) or foreign_script(n)]
        assert not bad, f'junk translations of "{t["keyword"]}": {bad}'


def assert_clean_config(raw):
    """No junk in what --write saved: the generated fit terms, the related keywords and the translations."""
    prof = raw["field_profile"]
    assert prof["fit_themes"]
    for theme in prof["fit_themes"]:
        bad = [x for x in raw["fit_terms"][theme]["terms"] if junk(x)]
        assert not bad, f'junk fit terms in "{theme}": {bad}'
    bad = [x for x in prof["related_keywords"] if junk(x)]
    assert not bad, f"junk related keywords saved: {bad}"
    for kw, labels in prof["translations"].items():
        bad = [(lang, n) for lang, names in labels.items() for n in names if junk(n) or foreign_script(n)]
        assert not bad, f'junk translations of "{kw}" saved: {bad}'


def test_management_field():
    with tempfile.TemporaryDirectory() as tmp:
        cfg = config.load(make_cfg(Path(tmp)))
        http = FakeHttp()
        res = fe.expand(cfg, A_KEYWORDS, http, log=QUIET)
        core = {c["id"]: c for c in res["core"]}
        assert set(core) == A_CORE, sorted(core)
        assert {t for t, c in core.items() if c["anchor"]} == A_ANCHOR
        assert core["T10058"]["weight"] == 1.0 and core["T11843"]["weight"] == 1.0 and core["T10003"]["weight"] == 1.0
        assert all(0.75 <= c["weight"] <= 1.0 for c in core.values() if c["anchor"])
        assert core["T10058"]["found_by"] == A_KEYWORDS and core["T11843"]["group"] == "family business"
        assert "name matches" in core["T14000"]["why"]
        # the broad keyword adds a topic only inside the subfields of the other keywords, at weight 0.6
        assert core["T13151"]["weight"] == 0.6 and core["T13151"]["group"] == "strategy"
        assert "broad keyword" in core["T13151"]["why"] and "inside the subfields" in core["T13151"]["why"]
        assert res["core_info"]["broad"] == ["strategy"] and res["core_info"]["context_subfields"] == ["1405", "1408", "2003"]
        assert any('"strategy" is too broad' in n and "added 1 topic" in n for n in res["notes"])
        dropped = {r["id"]: r["why"] for r in res["core_rows"] if r["status"] == "drop"}
        assert "usual rate" in dropped["T20004"]                                     # a big general topic
        for t in ("T20001", "T20002", "T20003"):                                       # strategy outside the subfields
            assert "broad keyword" in dropped[t] and "outside the subfields" in dropped[t], dropped[t]
        assert "only 0.1%" in dropped["T14001"]
        # adjacent: shared by enough top authors and in a related subfield
        assert [a["id"] for a in res["adjacent"]] == A_ADJACENT
        assert res["adjacent"][0]["weight"] == 0.75 and all(0.5 <= a["weight"] <= 0.75 for a in res["adjacent"])
        rows = {r["id"]: r for r in res["adjacent_rows"]}
        assert rows["T11675"]["status"] == "drop" and "not related" in rows["T11675"]["why"]
        assert rows["T10970"]["status"] == "drop" and "not related" in rows["T10970"]["why"]
        assert rows["T12345"]["status"] == "drop" and "needs 3" in rows["T12345"]["why"]
        assert "also holds core topics" in rows["T10019"]["why"] and "core weight" in rows["T10344"]["why"]
        # subfield topics: same subfield as several core topics, listed by 2 top authors, keywords 2x as often
        assert [s["id"] for s in res["subfield"]] == A_SUBFIELD and res["subfield"][0]["weight"] == 0.5
        assert "holds 3 core topics" in res["subfield"][0]["why"]
        srows = {r["id"]: r for r in res["subfield_rows"]}
        assert srows["T30001"]["status"] == "drop" and "rarely appear" in srows["T30001"]["why"]
        assert srows["T99001"]["status"] == "drop" and "only 0 of the 10" in srows["T99001"]["why"]
        # every kept topic weighs at least 0.5
        assert min(fe.tier_weights(res).values()) >= 0.5
        # journals: management keeps the core-journal filter; the author pool follows it and uses the anchor only
        assert res["journals"]["recommend"] is True and abs(res["journals"]["share"] - 0.45) < 0.01
        assert http.pool_calls and all(c for _ids, c in http.pool_calls)
        assert not any("T13151" in ids for ids, _c in http.pool_calls)
        assert core["T10058"]["works"] == 20000 and abs(core["T10058"]["core_share"] - 0.45) < 0.001
        assert core["T13151"]["works"] == 30000                                       # counted for the workbook
        cursors = [p.get("cursor") for _u, p in http.calls if "cursor" in p]
        assert cursors == ["*", "page2"]
        # translations: songs, films, a company and software are skipped; the class check decides
        tr = {t["keyword"]: t for t in res["translations"]}
        assert tr["family business"]["qid"] == "Q90000002" and tr["family business"]["status"] == "check"
        song, film = tr["family business"]["candidates"][:2]
        assert song["verdict"] == "rejected" and "song" in song["reason"] and "film" in film["reason"]
        assert tr["family business"]["labels"]["de"] == ["Familienunternehmen"]
        st = {c["qid"]: c for c in tr["strategy"]["candidates"]}
        assert tr["strategy"]["qid"] == "Q185451"
        assert "company" in st["Q1192211"]["reason"] and st["Q90000003"]["verdict"] == "rejected"
        assert "software" in st["Q90000003"]["reason"] and "subclass" in st["Q185451"]["classes"]
        assert tr["entrepreneurship"]["labels"]["de"] == ["Unternehmertum", "Entrepreneurship"]
        assert "en" not in tr["entrepreneurship"]["labels"]
        assert tr["innovation management"]["qid"] == "" and "no translation" in tr["innovation management"]["note"]
        # related keywords: from the core topics, attributed to the keyword that found the topic
        rel = {r["term"]: r for r in res["related_keywords"]}
        assert rel["Socioemotional Wealth"]["theme"] == "family business"
        assert rel["Triple Helix"]["theme"] in ("entrepreneurship", "innovation management")
        assert "Entrepreneurship" not in rel                              # the user's own keyword
        assert "Wikidata" in rel["family firm"]["source"]
        # no single characters: legacy_keywords is one string, split at the semicolons ("x", "12", "a" dropped)
        assert_clean_result(res)
        assert rel["Self-Efficacy"]["score"] == 0.3 and "FB" not in rel
        assert "uk" not in tr["strategy"]["labels"] and tr["strategy"]["labels"]["de"] == ["Strategie"]
        assert tr["family business"]["aliases_en"] == ["family firm", "family-owned business"]
        assert res["cost"]["requests"] == len(http.calls)
        # workbook
        path = fe.write_excel(res, Path(tmp) / "out" / "Field_test.xlsx")
        book = load_workbook(path)
        assert book.sheetnames == ["Topics", "Topic groups", "Keyword journals", "Keywords", "Translations",
                                   "Wikidata choices", "Journals", "Keyword searches", "Read me"]
        # topic groups: every kept topic sits in its OpenAlex subfield
        assert {g["name"] for g in res["themes"]} >= {"Strategy and Management"}
        assert all(t.get("theme") for tier in fe.TIERS for t in res[tier])
        ws = book["Topics"]
        rows = list(ws.iter_rows(min_row=2, values_only=True))
        tiers = [r[0] for r in rows]
        assert tiers[:8] == ["core"] * 8 and tiers[8:12] == ["adjacent"] * 4 and tiers[12] == "subfield"
        assert ("only in your config", "T12225") in {(r[0], r[2]) for r in rows}
        assert "not kept" in tiers and ws.cell(row=2, column=3).hyperlink.target.startswith("https://openalex.org/T")
        assert {r[2]: r[13] for r in rows}["T10058"] == "Yes"
        trans = [r for r in book["Translations"].iter_rows(min_row=2, values_only=True) if r[3]]
        assert trans and all(r[5] == "check" for r in trans)
        assert ("family business", "German", "de", "Familienunternehmen") in {r[:4] for r in trans}
        used = [r for r in book["Wikidata choices"].iter_rows(min_row=2, values_only=True) if r[9] == "Yes"]
        assert {r[2] for r in used} == {"Q3908516", "Q90000002", "Q185451"}
        assert "core_journals_only: true" in [r[1] for r in book["Journals"].iter_rows(values_only=True)]
        searches = list(book["Keyword searches"].iter_rows(min_row=2, values_only=True))
        assert any(r[0] == "strategy" and r[3] == "yes, too broad" for r in searches)
        readme = {r[0]: r[1] for r in book["Read me"].iter_rows(min_row=2, values_only=True)}
        assert "too broad" in readme["Notes"] and "at least 0.5" in readme["Weights"]
        book.close()


def test_medieval_history():
    with tempfile.TemporaryDirectory() as tmp:
        cfg = config.load(make_cfg(Path(tmp)))
        http = FakeHttp()
        res = fe.expand(cfg, ["medieval history"], http, log=QUIET)
        core = {c["id"]: c for c in res["core"]}
        assert set(core) == B_CORE, sorted(core)
        assert core["T10595"]["weight"] == 1.0 and "name matches" in core["T13739"]["why"]
        dropped = {r["id"]: r["why"] for r in res["core_rows"] if r["status"] == "drop"}
        assert "usual rate" in dropped["T99002"]
        assert res["core_info"]["broad"] == [] and not any("too broad" in n for n in res["notes"])
        assert [a["id"] for a in res["adjacent"]] == ["T12886"]
        rows = {r["id"]: r for r in res["adjacent_rows"]}
        assert rows["T10605"]["status"] == "drop" and "not related" in rows["T10605"]["why"]
        # the History subfield holds all six core topics: its other topics come in when authors and keywords agree
        assert [s["id"] for s in res["subfield"]] == ["T30002"]
        srows = {r["id"]: r for r in res["subfield_rows"]}
        assert "rarely appear" in srows["T30003"]["why"]                       # Australian history: no keyword there
        # history: most work is outside core journals, so the filter should go
        assert res["journals"]["recommend"] is False and res["journals"]["share"] < 0.05
        assert http.pool_calls and not any(c for _ids, c in http.pool_calls)
        tr = res["translations"][0]
        assert tr["qid"] == "Q27992545" and tr["labels"]["de"] == ["Mittlere Geschichte"]
        assert tr["labels"]["pl"] == ["historia średniowiecza"] and "academic discipline" in tr["note"]
        assert_clean_result(res)
        assert [r["term"] for r in res["related_keywords"]].count("Crusades") == 1


def test_without_key():
    with tempfile.TemporaryDirectory() as tmp:
        cfg = config.load(make_cfg(Path(tmp), key=""))
        http = FakeHttp(key=False)
        res = fe.expand(cfg, A_KEYWORDS, http, log=QUIET)
        assert {c["id"] for c in res["core"]} == A_CORE                   # all-time counts give the same rates
        assert not any("cursor" in p for _u, p in http.calls)
        assert res["base"]["complete"] is False and any("No OpenAlex key" in n for n in res["notes"])


def test_write_config_and_keep():
    with tempfile.TemporaryDirectory() as tmp:
        folder = Path(tmp)
        path = make_cfg(folder, crlf=True)
        original = path.read_bytes()
        out = folder / "out"
        args = ["--keywords", ", ".join(A_KEYWORDS), "--config", str(path)]
        # without --write the config stays as it is
        assert fe.main(args, http=FakeHttp()) == 0
        assert path.read_bytes() == original
        books = list(out.glob("Field_*_entrepreneurship-family-business-innovation-mana*.xlsx"))
        assert len(books) == 1 and books[0].with_suffix(".json").exists()
        data = json.loads(books[0].with_suffix(".json").read_text(encoding="utf-8"))
        assert data["keywords"] == A_KEYWORDS and len(data["core"]) == 8 and len(data["subfield"]) == 1
        # --write: topics, weights, fit terms, journals and a record; a backup without keys; other lines unchanged
        assert fe.main(args + ["--write"], http=FakeHttp()) == 0
        backups = list(out.glob("professors_config_*.yaml.bak"))
        assert len(backups) == 1
        backup = backups[0].read_bytes().decode("utf-8")
        assert "fake-key" not in backup and "secret-search-key" not in backup
        assert "openalex_api_key: ''" in backup and "  api_key: ''" in backup
        assert backup.replace("\r\n", "\n").replace("openalex_api_key: ''", "openalex_api_key: 'fake-key'").replace(
            "  api_key: ''", "  api_key: secret-search-key") == original.decode("utf-8").replace("\r\n", "\n")
        new = path.read_bytes()
        assert b"\n" not in new.replace(b"\r\n", b"")                     # Windows line ends kept
        text = new.decode("utf-8").replace("\r\n", "\n")
        for line in ["# My settings (this comment stays)", "openalex_api_key: 'fake-key'", "  api_key: secret-search-key",
                     "  - 'NO'", "  max_per_country: 80", "from_year: 2019"]:
            assert line in text.split("\n"), line
        keys = [m.group(1) for m in re.finditer(r"^([a-z_]+):", text, re.M)]
        assert keys.index("topic_weights") == keys.index("topics") + 1
        cfg = config.load(path)
        assert set(cfg["topic_ids"]) == A_CORE | set(A_ADJACENT) | set(A_SUBFIELD) and "T12225" not in cfg["topic_ids"]
        assert cfg["topic_groups"]["T11843"] == "family business" and cfg["topic_groups"]["T10344"] == fe.ADJACENT_GROUP
        assert cfg["topic_groups"]["T13151"] == "strategy" and cfg["topic_groups"]["T12345"] == fe.SUBFIELD_GROUP
        assert cfg["country_groups"][0]["countries"] == ["DE", "NO"] and cfg["core_journals_only"] is True
        raw = yaml.safe_load(text)
        assert raw["topic_weights"]["T10058"] == {"weight": 1.0, "tier": "core"}
        assert raw["topic_weights"]["T13151"] == {"weight": 0.6, "tier": "core"}
        assert raw["topic_weights"]["T10344"] == {"weight": 0.75, "tier": "adjacent"}
        assert raw["topic_weights"]["T12345"] == {"weight": 0.5, "tier": "subfield"}
        assert raw["fit_terms"]["Digitalization"] == {"weight": 3, "terms": ["digital*"]}       # own theme stays
        fb = raw["fit_terms"]["family business"]
        assert fb["weight"] == 2 and fb["terms"][0] == "family business*" and "socioemotional wealth*" in fb["terms"]
        prof = raw["field_profile"]
        assert prof["keywords"] == A_KEYWORDS and prof["translations_status"] == "check"
        assert prof["translations"]["family business"]["de"] == ["Familienunternehmen"]
        assert (prof["core_topics"], prof["adjacent_topics"], prof["subfield_topics"]) == (8, 4, 1)
        assert prof["broad_keywords"] == ["strategy"]
        assert_clean_config(raw)
        assert "uk" not in prof["translations"]["strategy"] and "Self-Efficacy" in prof["related_keywords"]
        Finder(cfg)                                                       # today's finder reads the new config
        # K for another field: earlier topics stay as "manual", earlier generated fit themes are replaced
        os.environ["FIELD_KEYWORDS"] = "medieval history"
        try:
            code = fe.main(["--config", str(path), "--write", "--keep-current", "--no-excel"], http=FakeHttp())
        finally:
            del os.environ["FIELD_KEYWORDS"]
        assert code == 0
        raw = yaml.safe_load(path.read_text(encoding="utf-8"))
        assert raw["topic_weights"]["T10595"]["tier"] == "core" and raw["topic_weights"]["T10058"]["tier"] == "manual"
        assert raw["topic_weights"]["T12886"]["tier"] == "adjacent" and raw["topic_weights"]["T30002"]["tier"] == "subfield"
        assert set(raw["fit_terms"]) == {"Digitalization", "medieval history"}
        assert_clean_config(raw)
        assert raw["core_journals_only"] is False and raw["field_profile"]["kept_from_before"] == 13
        assert len(list(out.glob("professors_config_*.yaml.bak"))) == 2
        # core only
        assert fe.main(["--keywords", "medieval history", "--config", str(path), "--write", "--core-only",
                        "--no-excel"], http=FakeHttp()) == 0
        raw = yaml.safe_load(path.read_text(encoding="utf-8"))
        assert {w["tier"] for w in raw["topic_weights"].values()} == {"core"}
        assert fe.ADJACENT_GROUP not in raw["topics"] and fe.SUBFIELD_GROUP not in raw["topics"]
        # a broad keyword alone adds nothing and says so; no keywords, or no file to write to
        before = path.read_bytes()
        assert fe.main(["--keywords", "strategy", "--config", str(path), "--write"], http=FakeHttp()) == 3
        assert path.read_bytes() == before
        alone = json.loads(next(out.glob("Field_*_strategy.json")).read_text(encoding="utf-8"))
        assert alone["core"] == [] and any("too broad" in n and "added no topics" in n for n in alone["notes"])
        assert fe.main(["--keywords", " , ", "--config", str(path)], http=FakeHttp()) == 2
        assert fe.main(["--keywords", "strategy", "--config", str(folder / "missing.yaml"), "--write"],
                       http=FakeHttp()) == 1


def test_junk_from_before_is_replaced():
    """A settings file saved before the fix, with single characters in a generated fit theme and in the related
    keywords, is clean again after the next save of a field; the owner's own themes stay as they are."""
    with tempfile.TemporaryDirectory() as tmp:
        path = make_cfg(Path(tmp))
        text = path.read_text(encoding="utf-8").replace(
            "fit_terms:\n", "fit_terms:\n  medieval history:\n    weight: 2\n    terms:\n    - medieval history*\n"
                            "    - ;\n    - a\n    - c\n")
        text += "field_profile:\n  fit_themes:\n  - medieval history\n  related_keywords:\n  - ;\n  - a\n  - Crusades\n"
        path.write_text(text, encoding="utf-8")
        before = yaml.safe_load(text)
        assert junk(";") and ";" in before["fit_terms"]["medieval history"]["terms"]
        assert fe.main(["--keywords", "medieval history", "--config", str(path), "--write", "--no-excel"],
                       http=FakeHttp()) == 0
        raw = yaml.safe_load(path.read_text(encoding="utf-8"))
        assert set(raw["fit_terms"]) == {"Digitalization", "medieval history"}
        assert raw["fit_terms"]["Digitalization"] == {"weight": 3, "terms": ["digital*"]}
        terms = raw["fit_terms"]["medieval history"]["terms"]
        assert terms[0] == "medieval history*" and "middle ages*" in terms and "crusades*" in terms
        assert raw["field_profile"]["fit_themes"] == ["medieval history"]
        assert_clean_config(raw)


def test_cost_cap():
    with tempfile.TemporaryDirectory() as tmp:
        path = make_cfg(Path(tmp))
        cfg = config.load(path)
        http = fe.CappedHttp(cfg["cache_dir"], "test", max_cost=0.0025, log=QUIET,
                             min_interval={"api.openalex.org": 0, "www.wikidata.org": 0, "query.wikidata.org": 0,
                                           "default": 0})
        fake = FakeHttp()
        http.session = FakeSession(fake)
        before = path.read_bytes()
        assert fe.main(["--keywords", ", ".join(A_KEYWORDS), "--config", str(path), "--write"], http=http) == 3
        assert path.read_bytes() == before                                # nothing saved from a partial run
        searches = [p for _u, p in fake.calls if "search.title_abstract_keywords" in p]
        assert len(searches) == 1 and http.spent() <= 0.0025 + 1e-9
        res = json.loads(next((Path(tmp) / "out").glob("Field_*.json")).read_text(encoding="utf-8"))
        assert "spending cap" in res["stopped"] and res["translations"]  # translations still come (Wikidata is free)
        # the answers already paid for are cached: a second run with a higher cap does not ask again for them
        http2 = fe.CappedHttp(cfg["cache_dir"], "test", max_cost=1.0, log=QUIET,
                              min_interval={"api.openalex.org": 0, "www.wikidata.org": 0, "query.wikidata.org": 0,
                                            "default": 0})
        fake2 = FakeHttp()
        http2.session = FakeSession(fake2)
        res2 = fe.expand(cfg, A_KEYWORDS, http2, log=QUIET)
        assert {c["id"] for c in res2["core"]} == A_CORE and http2.stats["cache_hits"] >= 2
        assert len([p for _u, p in fake2.calls if "search.title_abstract_keywords" in p]) == 3


def test_helpers():
    assert fe.parse_keywords("entrepreneurship, Family business ;family Business\nstrategy, ") == [
        "entrepreneurship", "Family business", "strategy"]
    assert fe.parse_keywords("AI, ;, a, 12, -, family business") == ["AI", "family business"]   # own keywords: 2+
    # keywords: never a string read letter by letter, never shorter than 3 characters or without a letter
    assert fe.as_list("Family Firms; Succession ;; x") == ["Family Firms", "Succession", "x"]
    assert fe.as_list(["a; b"]) == ["a; b"] and fe.as_list(None) == [] and fe.as_list(5) == [5]
    for term in [";", "a", "12", "  ", None, "-", "x1", "ab"]:
        assert fe.clean_term(term) == "", term
    assert fe.clean_term("  Family   Firms ") == "Family Firms" and fe.clean_term("R&D") == "R&D"
    topic = {"keywords": [{"display_name": "Triple Helix", "score": 0.9}, {"display_name": "a", "score": 0.9},
                          {"display_name": ";", "score": 0.8}],
             "legacy_keywords": "Family Firms; ; x; 12; Succession"}
    assert fe.topic_keywords(topic) == [("Triple Helix", 0.9), ("Family Firms", 0.3), ("Succession", 0.3)]
    assert fe.topic_keywords({"legacy_keywords": ["Family Firms", "b"]}) == [("Family Firms", 0.3)]
    assert fe.topic_keywords({"keywords": None, "legacy_keywords": None}) == []
    assert not fe.fits_script("战略管理", "uk") and fe.fits_script("стратегія", "uk") and fe.fits_script("мʼясо", "uk")
    assert fe.fits_script("στρατηγική", "el") and fe.fits_script("Strategie", "de") and fe.fits_script("战略管理", "zh")
    res = {"settings": fe.settings({}), "keywords": ["history"],
           "related_keywords": [{"term": t, "score": 1.0, "theme": "history"}
                                for t in [";", "a", "12", '"x"', "Middle Ages", "Middle Ages"]]}
    assert fe.fit_themes(res)["history"]["terms"] == ["history*", "middle ages*"]
    assert fe.clean_translations([{"keyword": "strategy", "labels": {"uk": ["战略管理", "стратегія"],
                                                                    "de": ["S", "Strategie"], "fr": [";"]}},
                                  {"keyword": "x", "labels": {}}]) == {"strategy": {"uk": ["стратегія"],
                                                                                    "de": ["Strategie"]}}
    assert fe.search_query("family business") == '"family business"' and fe.search_query("strategy") == "strategy"
    assert fe.search_query("kelp OR seaweed") == "kelp OR seaweed"
    assert fe.slug(["Médiéval history"]) == "medieval-history" and fe.slug([]) == "field"
    assert fe.wildcard("Family Firms") == "family firms*" and fe.wildcard("AI") == "ai"
    assert fe.CappedHttp.price("https://api.openalex.org/works?search.title_abstract_keywords=x&group_by=a") == 0.001
    assert fe.CappedHttp.price("https://api.openalex.org/works?filter=a:b&group_by=c") == 0.0001
    assert fe.CappedHttp.price("https://api.openalex.org/works/W123") == 0.0
    assert fe.CappedHttp.price("https://www.wikidata.org/w/api.php?action=x") == 0.0
    assert fe.settings({"field_expansion": {"min_share": "0.05", "languages": ["de", False]}})["languages"] == ["de", "nb"]
    assert fe.settings({"field_expansion": {"min_share": "0.05"}})["min_share"] == 0.05
    assert fe.settings({})["count_extra_topics"] is True and fe.settings({})["subfield_min_authors"] == 2
    # Wikidata judgement: descriptions first, then the classes
    for desc in ["2004 vocal track by Kanye West", "American television series", "German economist (born 1960)",
                 "Wikimedia disambiguation page", "American technology company", "company in Gothenburg, Sweden",
                 "Japanese multinational conglomerate", "smartphone model", "iTunes U genre", "book series"]:
        assert fe.judge_item({"description": desc})[0] == "rejected", desc
    for desc in ["history during the Middle Ages", "creation or extraction of economic value", "type of company",
                 "company that is significantly influenced by a family", "branch of economics",
                 "management of innovation within an organization", "high-level plan to achieve objectives"]:
        assert fe.judge_item({"description": desc})[0] == "fit", desc
    assert fe.judge_item({"description": "large bird"})[0] == "possible"
    assert fe.judge_classes({"P31": {"Q891723"}, "P279": set()}) == (False, "Wikidata classes it as public company")
    assert fe.judge_classes({"P31": {"Q891723"}, "P279": {"Q1"}})[0] is False          # an instance of a company
    assert fe.judge_classes({"P31": set(), "P279": {"Q1"}})[0] is True
    assert fe.judge_classes({"P31": {"Q11862829"}, "P279": set()})[0] is True
    assert fe.judge_classes({"P31": {"Q12345678"}, "P279": set()})[0] is False
    assert fe.judge_classes(None)[0] is False
    order, rows = fe.choose_item("crane", [{"id": "Q1", "label": "Crane", "description": "1990 song"},
                                           {"id": "Q2", "label": "crane", "description": "large bird"},
                                           {"id": "Q3", "label": "tower crane", "description": "type of machine"}])
    assert [r["qid"] for r in order] == ["Q2", "Q3"] and rows[0]["verdict"] == "rejected"
    assert fe.name_match("family business", {"label": "family-owned business", "aliases": ["Family Business"]}) == "exact"
    # backups: keys blanked, everything else kept
    assert fe.blank_keys("openalex_api_key: abc\nsearch_api:\n  api_key: 'x y'\n  provider: brave\n") == \
        "openalex_api_key: ''\nsearch_api:\n  api_key: ''\n  provider: brave\n"
    # YAML blocks: replaced in place, missing keys added after their anchor or at the end
    text = "# top\na: 1\ntopics: []\n\n# about b\nb:\n- x\n- y\nc: 'NO'\n"
    new = fe.replace_blocks(text, {"topics": {"G": {"T1": "One"}}, "topic_weights": {"T1": {"weight": 1.0, "tier": "core"}},
                                   "b": ["z"], "d": True}, anchors={"topic_weights": "topics"})
    assert new.split("\n")[:4] == ["# top", "a: 1", "topics:", "  G:"]
    assert "# about b" in new and "c: 'NO'" in new and new.endswith("d: true\n")
    assert new.index("topic_weights:") < new.index("# about b")
    assert yaml.safe_load(new) == {"a": 1, "topics": {"G": {"T1": "One"}}, "topic_weights": {"T1": {"weight": 1.0, "tier": "core"}},
                                   "b": ["z"], "c": "NO", "d": True}


def test_bat_file():
    raw = (ROOT / "Professors" / "expand_field.bat").read_bytes()
    assert b"\r\n" in raw and b"\n" not in raw.replace(b"\r\n", b""), "expand_field.bat needs CRLF line ends"
    text = raw.decode("ascii")
    assert 'set "PATH=%SystemRoot%\\System32;' in text and '"%ROOT%\\_tools\\ensure_env.bat"' in text
    assert "FIELD_KEYWORDS" in text and "-m professor_finder.field_expand --open" in text
    assert "--write --keep-current --no-excel" in text and "if errorlevel 3" in text


# ----------------------------------------------------------------------------- broad lab-science words
def _ph_topic(name, sub, field, size, core_share=0.8):
    return {"name": name, "subfield": list(sub), "field": list(field), "size": size, "core_share": core_share}


HP, MED, PH, MB = ("36", "Health Professions"), ("27", "Medicine"), ("30", "Pharmacology, Toxicology and Pharmaceutics"), \
    ("13", "Biochemistry, Genetics and Molecular Biology")
PHARMA_OA = {
    "total": 1_000_000, "core_total": 700_000, "first_page": 5,
    "topics": {
        "T901": _ph_topic("Pharmacy and Medical Practices", ("3611", "Pharmacy"), HP, 2000),
        "T902": _ph_topic("Medication Adherence and Compliance", ("3611", "Pharmacy"), HP, 1500),
        "T903": _ph_topic("Smoking Behavior and Cessation", ("2739", "Public Health"), MED, 3000),
        "T904": _ph_topic("Drug Solubulity and Delivery Systems", ("3003", "Pharmaceutical Science"), PH, 1200),
        "T905": _ph_topic("Advanced Drug Delivery Systems", ("3003", "Pharmaceutical Science"), PH, 1300),
        "T906": _ph_topic("Computational Drug Discovery Methods", ("3002", "Drug Discovery"), PH, 1500),
        "T907": _ph_topic("Pharmacological Receptor Mechanisms and Effects", ("3004", "Pharmacology"), PH, 900),
        "T908": _ph_topic("Receptor Mechanisms and Signaling", ("1312", "Molecular Biology"), MB, 1800),
        "T909": _ph_topic("Inflammatory Bowel Disease", ("2715", "Gastroenterology"), MED, 4000),
        "T910": _ph_topic("Cancer research", ("2730", "Oncology"), MED, 400_000),
        "T911": _ph_topic("Other research", ("1312", "Molecular Biology"), MB, 580_000),
    },
    "searches": {
        "pharmacy": {"total": 1000, "groups": [["T901", 420], ["T902", 230], ["T903", 5], ["T910", 30]]},
        # a discipline name in text: mostly adjectives in clinical papers, the best topic holds only 3%
        "pharmacology": {"total": 10000, "groups": [["T903", 310], ["T906", 300], ["T909", 260], ["T907", 200],
                                                    ["T908", 150], ["T910", 900], ["T911", 900]]},
        "pharmaceutical science": {"total": 6000, "groups": [["T901", 400], ["T904", 300], ["T910", 900],
                                                             ["T911", 900]]},
    },
    "name_hits": {},
    "sources": {
        "pharmacology": [
            {"id": "S1", "name": "British Journal of Pharmacology", "works": 20000,
             "topics": [["T908", 4000], ["T907", 3000], ["T906", 1500], ["T911", 2500]]},
            {"id": "S2", "name": "European Journal of Pharmacology", "works": 30000,
             "topics": [["T908", 5000], ["T907", 4000], ["T904", 900], ["T911", 4000]]},
            {"id": "S3", "name": "Molecular Pharmacology", "works": 10000,
             "topics": [["T908", 2500], ["T906", 1200], ["T907", 900]]},
            # another sense of the word: a gut journal whose topics are outside the keyword's field
            {"id": "S4", "name": "Alimentary Pharmacology & Therapeutics", "works": 15000,
             "topics": [["T909", 9000], ["T903", 500]]},
            {"id": "S5", "name": "Pharmacy Practice", "works": 2000, "topics": [["T901", 900]]},
            # too small to count (journal_min_works)
            {"id": "S6", "name": "Pharmacology Letters", "works": 400, "topics": [["T903", 300]]},
        ],
        # OpenAlex's name search matches words exactly: the phrase finds only the singular "Science" titles ...
        "pharmaceutical science": [
            {"id": "S20", "name": "Journal of Applied Pharmaceutical Science", "works": 4000,
             "topics": [["T909", 1500], ["T904", 300]]},
            {"id": "S21", "name": "Pharmaceutical Science Today", "works": 300, "topics": [["T904", 100]]},
        ],
        # ... and the word finds the big "Sciences" journals (and Pharmaceutics titles, which lack "science")
        "pharmaceutical": [
            {"id": "S22", "name": "Journal of Pharmaceutical Sciences", "works": 28000,
             "topics": [["T904", 6000], ["T905", 5000], ["T906", 2000]]},
            {"id": "S23", "name": "European Journal of Pharmaceutical Sciences", "works": 9700,
             "topics": [["T904", 2000], ["T905", 1500], ["T906", 900]]},
            {"id": "S24", "name": "International Journal of Pharmaceutics", "works": 40000,
             "topics": [["T905", 9000], ["T904", 8000]]},
            {"id": "S20", "name": "Journal of Applied Pharmaceutical Science", "works": 4000,
             "topics": [["T909", 1500], ["T904", 300]]},
        ],
    },
    "topic_authors": {"T901": [["A1", 5]], "T902": [["A1", 3]], "T907": [["A2", 6]], "T908": [["A2", 4]],
                      "T906": [["A3", 5]], "T904": [["A3", 2]]},
    "authors": {"A1": [["T901", 5], ["T902", 3]], "A2": [["T907", 6], ["T908", 4]], "A3": [["T906", 5], ["T904", 2]]},
}


def test_lab_field_journals():
    """A broad discipline word ("pharmacology") takes its topics from the journals named after it, not from the
    subfields of another keyword ("pharmacy"); the result is grouped by subfield and a group can be left out."""
    global OA
    saved, OA = OA, PHARMA_OA
    try:
        with tempfile.TemporaryDirectory() as tmp:
            cfg = config.load(make_cfg(Path(tmp)))
            res = fe.expand(cfg, ["pharmacy", "pharmacology"], FakeHttp(), log=QUIET)
            core = {c["id"]: c for c in res["core"]}
            assert {"T901", "T902"} <= set(core), sorted(core)                      # pharmacy practice, from text
            assert {"T907", "T908", "T906"} <= set(core), sorted(core)              # pharmacology, from its journals
            assert "T903" not in core and "T909" not in core, sorted(core)          # adjectives, the gut journal
            assert all(0.6 <= core[t]["weight"] <= 0.75 for t in ("T907", "T908", "T906"))
            assert all(core[t]["weight"] >= 0.75 for t in ("T901", "T902"))
            je = res["journal_evidence"]["pharmacology"]
            assert {j["name"] for j in je["journals"]} == {"British Journal of Pharmacology",
                                                           "European Journal of Pharmacology", "Molecular Pharmacology"}
            assert any("journals named" in n for n in res["notes"]), res["notes"]
            groups = {g["name"]: g for g in res["themes"]}
            assert {"Pharmacy", "Pharmacology", "Molecular Biology", "Drug Discovery"} <= set(groups), sorted(groups)
            assert set(groups["Pharmacy"]["topics"]) == {"T901", "T902"}
            kept = fe.drop_themes(res, ["Pharmacy"])
            assert not {"T901", "T902"} & {t["id"] for t in kept["core"]} and "T907" in {t["id"] for t in kept["core"]}
            vals = fe.config_values(kept, {}, False, False)
            assert "T901" not in vals["topic_weights"] and "T907" in vals["topic_weights"]
            path = fe.write_excel(res, Path(tmp) / "out" / "Field_pharma.xlsx")
            book = load_workbook(path)
            names = [r[0] for r in book["Topic groups"].iter_rows(min_row=2, values_only=True) if r[0]]
            assert "Pharmacy" in names and "Pharmacology" in names

            # the discipline word alone: its journal topics are the centre of the field (no "too broad, nothing")
            res = fe.expand(cfg, ["pharmacology"], FakeHttp(), log=QUIET)
            core = {c["id"]: c for c in res["core"]}
            assert {"T907", "T908", "T906"} <= set(core) and core["T908"]["weight"] == 1.0, core
            assert any(c["anchor"] for c in core.values())

            # a phrase: the journals of its words count too, in plural and close forms, the big ones most
            res = fe.expand(cfg, ["pharmaceutical science"], FakeHttp(), log=QUIET)
            je = res["journal_evidence"]["pharmaceutical science"]
            names = [j["name"] for j in je["journals"]]
            assert names[:2] == ["Journal of Pharmaceutical Sciences", "European Journal of Pharmaceutical Sciences"], names
            assert "International Journal of Pharmaceutics" not in names and "Pharmaceutical Science Today" not in names
            core = {c["id"]: c for c in res["core"]}
            assert {"T904", "T905"} <= set(core) and core["T904"]["weight"] == 1.0, sorted(core)
            assert "T909" not in core, "one small journal's own topic does not lead the field"

            # switched off: the old behaviour (a broad word alone adds nothing)
            cfg2 = dict(cfg, field_expansion={"journal_evidence": False})
            res = fe.expand(cfg2, ["pharmacology"], FakeHttp(), log=QUIET)
            assert not res["core"] and not res.get("journal_evidence")
            assert fe.settings(cfg2)["journal_evidence"] == "never"
    finally:
        OA = saved
    # the stems used to match keywords, journal names and OpenAlex subfields
    assert fe.stem("pharmaceutical") == fe.stem("pharmaceutics") == "pharmaceut"
    assert fe.stem("pharmacology") == fe.stem("pharmacological") != fe.stem("pharmacy")
    assert fe.names_keyword("pharmaceutical science", "European Journal of Pharmaceutical Sciences")
    assert fe.names_keyword("pharmaceutical", "Acta Pharmaceutica") and fe.names_keyword("pharmaceutical science",
                                                                                        "Journal of Pharmaceutical Sciences")
    assert not fe.names_keyword("pharmacology", "Pharmacy Practice")
    assert not fe.names_keyword("pharmacy", "British Journal of Pharmacology")
    assert not fe.names_keyword("pharmaceutical science", "International Journal of Pharmaceutics")
    print("broad lab words: journal evidence and topic groups OK")


if __name__ == "__main__":
    test_lab_field_journals()
    test_helpers()
    test_management_field()
    test_medieval_history()
    test_without_key()
    test_write_config_and_keep()
    test_junk_from_before_is_replaced()
    test_cost_cap()
    test_bat_file()
    print("field expansion tests passed")
