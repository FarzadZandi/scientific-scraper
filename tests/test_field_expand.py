"""Offline checks for the field expansion (keywords -> topics, keywords, translations, config). Web traffic is faked."""
import json
import os
import re
import sys
import tempfile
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
A_CORE = {"T10058", "T13276", "T11903", "T10003", "T11843", "T10910", "T14000", "T13151"}
A_ADJACENT = ["T10344", "T12751", "T10019", "T10856"]
QUIET = lambda _msg: None  # noqa: E731


def topic_obj(tid):
    t = OA["topics"][tid]
    return {"id": f"https://openalex.org/{tid}", "display_name": t["name"], "works_count": t["size"] * 3,
            "subfield": {"id": f"https://openalex.org/subfields/{t['subfield'][0]}", "display_name": t["subfield"][1]},
            "field": {"id": f"https://openalex.org/fields/{t['field'][0]}", "display_name": t["field"][1]},
            "keywords": [{"id": "https://openalex.org/keywords/" + n.lower().replace(" ", "-"), "display_name": n,
                          "score": s} for n, s in t.get("keywords", [])],
            "legacy_keywords": t.get("legacy", [])}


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
        assert ("api_key" in p) == self.key, p
        self.stats["openalex_cost_usd"] += 0.001 if any(k.startswith("search") for k in p) else 0.0001
        path = urlsplit(url).path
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
        data = self.fake.get_json(f"{parts.scheme}://{parts.netloc}{parts.path}", params=params)
        return FakeResponse(data, self.fake.stats["openalex_cost_usd"] - before)


CONFIG = """# My settings (this comment stays)
openalex_api_key: '{key}'
contact_email: ''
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


def test_management_field():
    with tempfile.TemporaryDirectory() as tmp:
        cfg = config.load(make_cfg(Path(tmp)))
        http = FakeHttp()
        res = fe.expand(cfg, A_KEYWORDS, http, log=QUIET)
        core = {c["id"]: c for c in res["core"]}
        assert set(core) == A_CORE, sorted(core)
        assert core["T10058"]["weight"] == 1.0 and core["T13151"]["weight"] == 1.0 and core["T11843"]["weight"] == 1.0
        assert all(0.5 <= c["weight"] <= 1.0 for c in core.values())
        assert core["T10058"]["found_by"] == A_KEYWORDS and core["T11843"]["group"] == "family business"
        assert "name matches" in core["T14000"]["why"]
        dropped = {r["id"]: r["why"] for r in res["core_rows"] if r["status"] == "drop"}
        assert "usual rate" in dropped["T20001"] and "usual rate" in dropped["T20004"]       # big general topics
        assert "broad keyword" in dropped["T20002"] and "broad keyword" in dropped["T20003"]  # strategy, other fields
        assert "only 0.1%" in dropped["T14001"]
        assert res["core_info"]["broad"] == ["strategy"] and res["core_info"]["context_fields"] == ["14"]
        # adjacent: shared by enough top authors and in a related subfield
        assert [a["id"] for a in res["adjacent"]] == A_ADJACENT
        assert res["adjacent"][0]["weight"] == 0.5 and all(0.1 <= a["weight"] <= 0.5 for a in res["adjacent"])
        rows = {r["id"]: r for r in res["adjacent_rows"]}
        assert rows["T11675"]["status"] == "drop" and "not related" in rows["T11675"]["why"]
        assert rows["T10970"]["status"] == "drop" and "not related" in rows["T10970"]["why"]
        assert rows["T12345"]["status"] == "drop" and "needs 3" in rows["T12345"]["why"]
        assert "also holds core topics" in rows["T10019"]["why"] and "core weight" in rows["T10344"]["why"]
        # journals: management keeps the core-journal filter; the author pool follows it
        assert res["journals"]["recommend"] is True and abs(res["journals"]["share"] - 0.45) < 0.01
        assert http.pool_calls and all(c for _ids, c in http.pool_calls)
        assert core["T10058"]["works"] == 20000 and abs(core["T10058"]["core_share"] - 0.45) < 0.001
        # every usual-size page was read with the key (cursor paging)
        cursors = [p.get("cursor") for _u, p in http.calls if "cursor" in p]
        assert cursors == ["*", "page2"]
        # translations: the song and the film are skipped
        tr = {t["keyword"]: t for t in res["translations"]}
        assert tr["family business"]["qid"] == "Q90000002" and tr["family business"]["status"] == "check"
        song, film = tr["family business"]["candidates"][:2]
        assert song["verdict"] == "rejected" and "song" in song["reason"] and "film" in film["reason"]
        assert tr["family business"]["labels"]["de"] == ["Familienunternehmen"]
        assert tr["entrepreneurship"]["labels"]["de"] == ["Unternehmertum", "Entrepreneurship"]
        assert "en" not in tr["entrepreneurship"]["labels"]
        assert tr["innovation management"]["qid"] == "" and "no Wikidata item" in tr["innovation management"]["note"]
        # related keywords: from the core topics, attributed to the keyword that found the topic
        rel = {r["term"]: r for r in res["related_keywords"]}
        assert rel["Socioemotional Wealth"]["theme"] == "family business"
        assert rel["Triple Helix"]["theme"] in ("entrepreneurship", "innovation management")
        assert "Entrepreneurship" not in rel                              # the user's own keyword
        assert "Wikidata" in rel["family firm"]["source"]
        assert res["cost"]["requests"] == len(http.calls)
        # workbook
        path = fe.write_excel(res, Path(tmp) / "out" / "Field_test.xlsx")
        book = load_workbook(path)
        assert book.sheetnames == ["Topics", "Keywords", "Translations", "Wikidata choices", "Journals",
                                   "Keyword searches", "Read me"]
        ws = book["Topics"]
        rows = list(ws.iter_rows(min_row=2, values_only=True))
        tiers = [r[0] for r in rows]
        assert tiers[:8] == ["core"] * 8 and tiers[8:12] == ["adjacent"] * 4
        assert ("only in your config", "T12225") in {(r[0], r[2]) for r in rows}
        assert "not kept" in tiers and ws.cell(row=2, column=3).hyperlink.target.startswith("https://openalex.org/T")
        assert {r[2]: r[13] for r in rows}["T10058"] == "Yes"
        trans = [r for r in book["Translations"].iter_rows(min_row=2, values_only=True) if r[3]]
        assert trans and all(r[5] == "check" for r in trans)
        assert ("family business", "German", "de", "Familienunternehmen") in {r[:4] for r in trans}
        assert any(r[8] == "Yes" and r[2] == "Q90000002" for r in book["Wikidata choices"].iter_rows(values_only=True))
        assert "core_journals_only: true" in [r[1] for r in book["Journals"].iter_rows(values_only=True)]
        book.close()


def test_medieval_history():
    with tempfile.TemporaryDirectory() as tmp:
        cfg = config.load(make_cfg(Path(tmp)))
        http = FakeHttp()
        res = fe.expand(cfg, ["medieval history"], http, log=QUIET)
        core = {c["id"]: c for c in res["core"]}
        assert set(core) == {"T10595", "T12999", "T14021", "T12076", "T13739"}, sorted(core)
        assert core["T10595"]["weight"] == 1.0 and "name matches" in core["T13739"]["why"]
        dropped = {r["id"]: r["why"] for r in res["core_rows"] if r["status"] == "drop"}
        assert "only 1.2%" in dropped["T14451"] and "usual rate" in dropped["T99002"]
        assert res["core_info"]["broad"] == []
        assert [a["id"] for a in res["adjacent"]] == ["T14451", "T12886"]
        rows = {r["id"]: r for r in res["adjacent_rows"]}
        assert rows["T10605"]["status"] == "drop" and "not related" in rows["T10605"]["why"]
        # history: most work is outside core journals, so the filter should go
        assert res["journals"]["recommend"] is False and res["journals"]["share"] < 0.05
        assert http.pool_calls and not any(c for _ids, c in http.pool_calls)
        tr = res["translations"][0]
        assert tr["qid"] == "Q27992545" and tr["labels"]["de"] == ["Mittlere Geschichte"]
        assert tr["labels"]["pl"] == ["historia średniowiecza"]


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
        assert data["keywords"] == A_KEYWORDS and len(data["core"]) == 8
        # --write: topics, weights, fit terms, journals and a record; a backup; other lines unchanged
        assert fe.main(args + ["--write"], http=FakeHttp()) == 0
        backups = list(out.glob("professors_config_*.yaml.bak"))
        assert len(backups) == 1 and backups[0].read_bytes() == original
        new = path.read_bytes()
        assert b"\n" not in new.replace(b"\r\n", b"")                     # Windows line ends kept
        text = new.decode("utf-8").replace("\r\n", "\n")
        for line in ["# My settings (this comment stays)", "openalex_api_key: 'fake-key'", "  - 'NO'",
                     "  max_per_country: 80", "from_year: 2019"]:
            assert line in text.split("\n"), line
        keys = [m.group(1) for m in re.finditer(r"^([a-z_]+):", text, re.M)]
        assert keys.index("topic_weights") == keys.index("topics") + 1
        cfg = config.load(path)
        assert set(cfg["topic_ids"]) == A_CORE | set(A_ADJACENT) and "T12225" not in cfg["topic_ids"]
        assert cfg["topic_groups"]["T11843"] == "family business" and cfg["topic_groups"]["T10344"] == fe.ADJACENT_GROUP
        assert cfg["country_groups"][0]["countries"] == ["DE", "NO"] and cfg["core_journals_only"] is True
        raw = yaml.safe_load(text)
        assert raw["topic_weights"]["T10058"] == {"weight": 1.0, "tier": "core"}
        assert raw["topic_weights"]["T10344"] == {"weight": 0.5, "tier": "adjacent"}
        assert raw["fit_terms"]["Digitalization"] == {"weight": 3, "terms": ["digital*"]}       # own theme stays
        fb = raw["fit_terms"]["family business"]
        assert fb["weight"] == 2 and fb["terms"][0] == "family business*" and "socioemotional wealth*" in fb["terms"]
        assert raw["field_profile"]["keywords"] == A_KEYWORDS and raw["field_profile"]["translations_status"] == "check"
        assert raw["field_profile"]["translations"]["family business"]["de"] == ["Familienunternehmen"]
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
        assert raw["topic_weights"]["T14451"]["tier"] == "adjacent"
        assert set(raw["fit_terms"]) == {"Digitalization", "medieval history"}
        assert raw["core_journals_only"] is False and raw["field_profile"]["kept_from_before"] == 12
        assert len(list(out.glob("professors_config_*.yaml.bak"))) == 2
        # core only
        assert fe.main(["--keywords", "medieval history", "--config", str(path), "--write", "--core-only",
                        "--no-excel"], http=FakeHttp()) == 0
        raw = yaml.safe_load(path.read_text(encoding="utf-8"))
        assert {w["tier"] for w in raw["topic_weights"].values()} == {"core"} and fe.ADJACENT_GROUP not in raw["topics"]
        # no keywords, or no file to write to
        assert fe.main(["--keywords", " , ", "--config", str(path)], http=FakeHttp()) == 2
        assert fe.main(["--keywords", "strategy", "--config", str(folder / "missing.yaml"), "--write"],
                       http=FakeHttp()) == 1


def test_cost_cap():
    with tempfile.TemporaryDirectory() as tmp:
        path = make_cfg(Path(tmp))
        cfg = config.load(path)
        http = fe.CappedHttp(cfg["cache_dir"], "test", max_cost=0.0025, log=QUIET,
                             min_interval={"api.openalex.org": 0, "www.wikidata.org": 0, "default": 0})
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
                              min_interval={"api.openalex.org": 0, "www.wikidata.org": 0, "default": 0})
        fake2 = FakeHttp()
        http2.session = FakeSession(fake2)
        res2 = fe.expand(cfg, A_KEYWORDS, http2, log=QUIET)
        assert {c["id"] for c in res2["core"]} == A_CORE and http2.stats["cache_hits"] >= 2
        assert len([p for _u, p in fake2.calls if "search.title_abstract_keywords" in p]) == 3


def test_helpers():
    assert fe.parse_keywords("entrepreneurship, Family business ;family Business\nstrategy, ") == [
        "entrepreneurship", "Family business", "strategy"]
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
    # Wikidata judgement
    assert fe.judge_item({"description": "2004 vocal track by Kanye West"})[0] == "rejected"
    assert fe.judge_item({"description": "American television series"})[0] == "rejected"
    assert fe.judge_item({"description": "German economist (born 1960)"})[0] == "rejected"
    assert fe.judge_item({"description": "Wikimedia disambiguation page"})[0] == "rejected"
    assert fe.judge_item({"description": "history during the Middle Ages"})[0] == "fit"
    assert fe.judge_item({"description": "creation or extraction of economic value"})[0] == "fit"
    assert fe.judge_item({"description": "large bird"})[0] == "possible"
    chosen, rows = fe.choose_item("crane", [{"id": "Q1", "label": "Crane", "description": "1990 song"},
                                            {"id": "Q2", "label": "crane", "description": "large bird"}])
    assert chosen["qid"] == "Q2" and rows[0]["verdict"] == "rejected"
    assert fe.choose_item("crane", [{"id": "Q3", "label": "tower crane", "description": "large bird"}])[0] is None
    assert fe.name_match("family business", {"label": "family-owned business", "aliases": ["Family Business"]}) == "exact"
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


if __name__ == "__main__":
    test_helpers()
    test_management_field()
    test_medieval_history()
    test_without_key()
    test_write_config_and_keep()
    test_cost_cap()
    test_bat_file()
    print("field expansion tests passed")
