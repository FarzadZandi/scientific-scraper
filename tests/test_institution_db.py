"""Offline checks for the institution database (ROR dump + OpenAlex institutions and field works, keep rules,
categories, networks, ETER, check lists). Web traffic is faked."""
import hashlib
import io
import json
import sqlite3
import sys
import tempfile
import zipfile
from pathlib import Path
from unittest.mock import patch
from urllib.parse import urlsplit

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "Professors"))
from professor_finder import config, institution_db as idb, institutions  # noqa: E402

FIX = Path(__file__).resolve().parent / "fixtures"
ANSWERS = json.loads((FIX / "openalex_inst_answers.json").read_text(encoding="utf-8"))
ROBOTS = ("User-agent: *\nDisallow: /search\nDisallow: /api\nAllow: /api/records/*/files\n"
          "Disallow: /api/records/*/files-archive\nCrawl-delay: 10\n")
TOPICS = [f"T1{n:04d}" for n in range(12)]          # 12 topics: two batches of 10 and 2


def dump_zip(folder: Path, name="v2.1-2026-11-20-ror-data.zip") -> Path:
    path = folder / name
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr(name.replace(".zip", ".json"), (FIX / "ror_mini_dump.json").read_text(encoding="utf-8"))
        zf.writestr(name.replace(".zip", ".csv"), "id,name\n")
    return path


class Resp:
    def __init__(self, url, status=200, text="", data=None, body=b""):
        self.url, self.status_code, self.text, self._data, self.body = url, status, text, data, body

    def json(self):
        return self._data

    def iter_content(self, size):
        for i in range(0, len(self.body), size):
            yield self.body[i:i + size]


class FakeSession:
    """Zenodo: robots.txt, the concept record redirecting to the newest release, its file list, the ZIP.
    Every other host gets the same robots.txt (which blocks /api, so ETER's API is refused)."""

    def __init__(self, body: bytes, record="17953395", key="v2.1-2026-11-20-ror-data.zip"):
        self.body, self.record, self.key, self.urls = body, record, key, []

    def get(self, url, **kw):
        self.urls.append(url)
        if url.endswith("/robots.txt"):
            return Resp(url, text=ROBOTS)
        if url.endswith("/records/6347574"):
            return Resp(f"https://zenodo.org/records/{self.record}", text="<html></html>")
        if url.endswith(f"/api/records/{self.record}/files"):
            return Resp(url, data={"entries": [
                {"key": self.key, "size": len(self.body), "checksum": "md5:" + hashlib.md5(self.body).hexdigest(),
                 "links": {"content": f"https://zenodo.org/api/records/{self.record}/files/{self.key}/content"}}]})
        if url.endswith("/content"):
            return Resp(url, body=self.body)
        return Resp(url, status=404)


class FakeHttp:
    """OpenAlex answers: institution lists per country, group_by (cursor pages with a key), lookups."""

    def __init__(self, cost=0.0001):
        self.calls, self.cost = [], cost
        self.stats = {"requests": 0, "cache_hits": 0, "errors": 0, "openalex_cost_usd": 0.0}

    def get_json(self, url, params=None, max_age_days=None, **kw):
        self.calls.append((urlsplit(url).path, dict(params or {})))
        self.stats["requests"] += 1
        self.stats["openalex_cost_usd"] += self.cost
        p = params or {}
        if url.endswith("/institutions") and p["filter"].startswith("country_code:"):
            assert "lineage" in p.get("select", "") and p["per-page"] == 200
            rows = ANSWERS["listing"].get(p["filter"].split(":", 1)[1], [])
            if "cursor" in p:
                return {"meta": {"next_cursor": None}, "results": rows if p["cursor"] == "*" else []}
            return {"meta": {}, "results": rows if p.get("page", 1) == 1 else []}
        if url.endswith("/institutions"):
            ids = p["filter"].removeprefix("openalex:").split("|")
            assert len(ids) <= idb.LOOKUP_BATCH
            return {"results": [ANSWERS["institutions"][i] for i in ids if i in ANSWERS["institutions"]]}
        flt = dict(part.split(":", 1) for part in p["filter"].split(","))
        assert len(flt["primary_topic.id"].split("|")) <= 10
        assert flt["primary_location.source.is_core"] == "true"
        cc = flt["authorships.institutions.country_code"]
        groups = ANSWERS["groups"].get(cc, [])
        if cc == "no" and "api_key" not in p:
            groups = [{"key": f"https://openalex.org/I9{n:05d}", "count": 1} for n in range(200)]
        if "cursor" not in p:
            return {"meta": {"groups_count": len(groups)}, "group_by": groups}
        first = p["cursor"] == "*"
        part = groups[:4] if first else groups[4:]
        return {"meta": {"next_cursor": "page2" if first and len(groups) > 4 else None}, "group_by": part}


def test_parser_and_robots():
    text = (FIX / "ror_mini_dump.json").read_text(encoding="utf-8")
    small = list(idb.iter_json_array(io.StringIO(text), chunk=7))      # chunk boundaries everywhere
    assert [r["id"] for r in small] == [r["id"] for r in json.loads(text)]
    assert list(idb.iter_json_array(io.StringIO("[]"))) == []
    tum = idb.normalize(small[0])
    assert tum["name"] == "Technical University of Munich" and tum["acronyms"] == "TUM"
    assert "Technische Universität München" in tum["other_names"]
    assert tum["domains"] == "tum.de tu-muenchen.de" and tum["city"] == "Munich" and tum["country"] == "DE"
    obs = idb.normalize(small[7])
    assert obs["parent_name"] == "University of Vienna" and json.loads(obs["parents"]) == ["https://ror.org/03prydq77"]
    old = idb.normalize({"id": "https://ror.org/x", "name": "Old Uni", "types": ["Education"], "status": "active",
                         "country": {"country_code": "AT"}, "links": ["http://old.ac.at"], "acronyms": ["OU"],
                         "relationships": [{"type": "Parent", "id": "p", "label": "Parent Uni"}]})
    assert (old["types"], old["domains"], old["parent_name"]) == ("education", "old.ac.at", "Parent Uni")
    robots = idb.Robots(ROBOTS)
    assert robots.delay == 10
    assert not robots.allowed("https://zenodo.org/api/records/1")
    assert robots.allowed("https://zenodo.org/api/records/1/files")
    assert robots.allowed("https://zenodo.org/api/records/1/files/x.zip/content")
    assert not robots.allowed("https://zenodo.org/api/records/1/files-archive")
    assert robots.allowed("https://zenodo.org/records/6347574")
    assert idb.codes(["de", False, " ch "]) == ["DE", "NO", "CH"]


def test_names_and_matcher():
    assert idb.name_tokens("Hochschule für angewandte Wissenschaften Coburg") == ["uas", "coburg"]
    assert idb.name_key("Coburg University of Applied Sciences") == idb.name_key("Hochschule Coburg")
    assert idb.name_key("Universität Münster") == idb.name_key("University of Münster")
    assert idb.name_tokens("Institut für Arbeit e.V.") == ["institute", "arbeit"]          # legal form dropped
    v = idb.variants("Institut für Genossenschaftswesen an der Philipps-Universität Marburg (IfG)")
    assert "IfG" in v and "Institut für Genossenschaftswesen" in v
    assert idb.head_variants("Klinik für Urologie, Technische Universität Dresden") == ["Klinik für Urologie"]
    rows = [
        {"org_id": "tud", "name": "Technische Universität Dresden", "other_names": "TU Dresden", "acronyms": "TUD",
         "country": "DE", "city": "Dresden", "domains": "tu-dresden.de"},
        {"org_id": "uro", "name": "Klinik für Urologie, Technische Universität Dresden", "other_names": "",
         "acronyms": "", "country": "DE", "city": "Dresden", "domains": ""},
        {"org_id": "ifg-b", "name": "Institut für Genossenschaftswesen an der Humboldt-Universität zu Berlin",
         "other_names": "", "acronyms": "IfG", "country": "DE", "city": "Berlin", "domains": ""},
        {"org_id": "imw", "name": "Institut für Markt- und Werbeforschung", "other_names": "", "acronyms": "IMW",
         "country": "DE", "city": "Kiel", "domains": ""},
        {"org_id": "cob", "name": "Coburg University of Applied Sciences", "other_names": "Hochschule Coburg",
         "acronyms": "", "country": "DE", "city": "Coburg", "domains": "hs-coburg.de"},
        {"org_id": "bb", "name": "Hochschule der Deutschen Bundesbank", "other_names": "", "acronyms": "",
         "country": "DE", "city": "Hachenburg", "domains": ""},
    ]
    m = idb.Matcher(rows)
    assert m.find("Technische Universität Dresden", "DE") == ("tud", "name")         # never the clinic
    assert m.find("Some unit", "DE", "https://www.tu-dresden.de/x")[0] == "tud"
    assert m.find("Hochschule für angewandte Wissenschaften Coburg", "DE")[0] == "cob"
    assert m.find("Hochschule der Deutschen Bundesbank Hachenburg", "DE")[0] == "bb"
    oid, how = m.find("Institut für Genossenschaftswesen an der Philipps-Universität Marburg", "DE")
    assert oid == "ifg-b" and "check" in how                                         # another university's unit
    assert m.find("Fraunhofer-Zentrum für Internationales Management (IMW)", "DE") == (None, "")  # acronym alone
    assert m.find("Technische Universität Dresden", "AT") == (None, "")
    assert m.find("Technische Universitat Dresden", "DE", strict=True) == ("tud", "name")


def write_cfg(folder: Path, key="", extra="") -> Path:
    path = folder / "professors_config.yaml"
    path.write_text(
        f"openalex_api_key: '{key}'\ncache_dir: '{(folder / 'cache').as_posix()}'\noutput_dir: '{(folder / 'out').as_posix()}'\n"
        "topics:\n  Field:\n" + "".join(f"    {t}: x\n" for t in TOPICS) +
        "from_year: 2019\nto_year: 2026\ncore_journals_only: true\n"
        "institution_search:\n  top_per_country: 2\n  database_countries: [DE, AT, CH, NO, GB]\n" + extra,
        encoding="utf-8")
    return path


def org(conn, name):
    return conn.execute("SELECT * FROM org WHERE name=?", (name,)).fetchone()


def test_build_rank_export():
    with tempfile.TemporaryDirectory() as tmp:
        folder = Path(tmp)
        cfg_path = write_cfg(folder, key="fake-key")
        body = dump_zip(folder).read_bytes()
        session = FakeSession(body)
        orig_sleep = idb.time.sleep          # skip the 10 s crawl delays in the test
        idb.time.sleep = lambda s: None
        try:
            http = FakeHttp()
            assert idb.main(["--config", str(cfg_path)], session=session, http=http) == 0
            assert not any("/api/records/6347574" in u for u in session.urls)   # robots: no /api metadata calls
            assert "https://eter-project.com/robots.txt" in session.urls          # ETER: robots.txt read first ...
            assert not any(u.startswith(idb.ETER_API) for u in session.urls)      # ... and its /api refused
            cfg = config.load(cfg_path)
            conn = idb.connect(idb.db_path(cfg))
            # all active organisations are stored; the keep rules decide
            names = {r[0] for r in conn.execute("SELECT name FROM org")}
            assert "Closed Academy" not in names and "Harvard University" not in names
            kept = {r["name"]: (r["category"], r["keep_rule"]) for r in conn.execute("SELECT * FROM org WHERE kept=1")}
            left = {r["name"]: r["keep_rule"] for r in conn.execute("SELECT * FROM org WHERE kept=0")}
            assert kept["Klinikum rechts der Isar"] == ("hospital", "university hospital or research clinic (name)")
            assert kept["Hamburg Institute of International Economics"] == ("research institute",
                                                                            "research words in the name")
            assert kept["IFH Köln"] == ("research institute", "research words in the name")
            assert kept["Zukunftsrat Hamburg gGmbH"] == ("research institute", "non-profit company form (gGmbH, gUG)")
            assert kept["Siemens"] == ("other", "at least 100 OpenAlex works")
            assert kept["The Christie NHS Foundation Trust"] == ("hospital", "at least 100 OpenAlex works")
            assert kept["The Academy at Shotton Hall"][0] == "other"            # a school, no research output
            assert kept["University of Manchester"][0] == "university"
            assert kept["Fraunhofer Institute for Industrial Engineering"][0] == "research institute"
            assert "Muster Consulting GmbH" in left and "Kreisklinik Musterstadt" in left
            assert left["Deutsche Forschungsförderung Stiftung"].endswith("is not kept")      # funders never
            # categories without a coverage target, the rule that set them, and who could supervise a doctorate
            assert kept["Deutsche Bundesbank"] == ("central bank or regulator", "at least 100 OpenAlex works")
            assert kept["Joint Research Centre"][0] == "international organisation"
            assert kept["Swiss National Science Foundation"][0] == "funder"
            assert kept["Federal Statistical Office"][0] == "government body"
            assert kept["Fraunhofer-Gesellschaft"][0] == "funder"                         # umbrella of a network
            assert kept["Bernstein Center for Computational Neuroscience Munich"][0] == "research institute"
            sup = {r["name"]: r["supervision_likely"] for r in conn.execute("SELECT * FROM org WHERE kept=1")}
            assert sup["Fraunhofer Institute for Industrial Engineering"] == "yes"            # network
            assert sup["Bernstein Center for Computational Neuroscience Munich"] == "yes"     # university link
            assert sup["IFH Köln"] == "unclear" and sup["Zukunftsrat Hamburg gGmbH"] == "no"   # company form
            assert sup["Klinikum rechts der Isar"] == "yes" and sup["The Christie NHS Foundation Trust"] == "no"
            assert sup["Deutsche Bundesbank"] == "no" and sup["Technical University of Munich"] == ""
            doc = {r["name"]: r["doctorate"] for r in conn.execute("SELECT * FROM org WHERE kept=1")}
            assert doc["Technical University of Munich"] == "own right"
            assert doc["Coburg University of Applied Sciences"] == "with a partner university"
            assert doc["Zurich University of Applied Sciences"] == "with a partner university"
            assert doc["University of Manchester"] == "unknown" and doc["IFH Köln"] == ""      # GB: no country rule
            assert org(conn, "Deutsche Bundesbank")["category_rule"] == "central bank or regulator (name)"
            # OpenAlex as second source: joined by ROR ID, by name, and added
            coburg = org(conn, "Coburg University of Applied Sciences")
            assert coburg["openalex_id"] == "I190000010" and coburg["source"] == "ROR + OpenAlex"
            assert coburg["applied"] == 1 and org(conn, "Ludwig-Maximilians-Universität München")["applied"] == 0
            iat = org(conn, "Institut Arbeit und Technik")
            assert iat["source"] == "OpenAlex" and iat["kept"] == 1 and iat["category"] == "research institute"
            assert iat["org_id"] == "https://openalex.org/I190000011" and iat["domains"] == "iat.eu"
            # parent and network
            iao = org(conn, "Fraunhofer Institute for Industrial Engineering")
            assert iao["network"] == "Fraunhofer-Gesellschaft" and iao["parent_name"] == "Fraunhofer-Gesellschaft"
            assert org(conn, "University Observatory Vienna")["network"] == "University of Vienna"
            # ranking: universities, research institutes and hospitals; companies ("other") get no rank
            tkey = idb.topic_key(TOPICS, cfg)
            de = idb.ranked_rows(conn, "DE", tkey, idb.RANK_CATEGORIES)
            assert [(r["name"][:3], r["works"], r["rank"]) for r in de[:5]] == [
                ("Kli", 600, 1), ("Tec", 240, 2), ("WHU", 190, 3), ("Lud", 160, 4), ("Ins", 8, 5)]
            assert "Siemens" not in {r["name"] for r in de}
            run = conn.execute("SELECT * FROM field_runs WHERE country='DE'").fetchone()
            assert run["complete"] == 1 and run["pages"] == 4 and run["matched"] == 6
            assert not conn.execute("SELECT 1 FROM oa_inst").fetchone()     # complete institution lists: no lookups
            # compatibility view for older readers and writers
            assert conn.execute("SELECT COUNT(*) FROM orgs").fetchone()[0] == conn.execute(
                "SELECT COUNT(*) FROM org").fetchone()[0]
            conn.close()
            cursors = [p.get("cursor") for path, p in http.calls if path == "/works"]
            assert "*" in cursors and "page2" in cursors
            out = folder / "out"
            book = load_workbook(next(out.glob("Institutions_Europe_*.xlsx")))
            rows = list(book["Institutions"].iter_rows(min_row=2, values_only=True))
            assert rows[0][:4] == ("DE", 1, "Klinikum rechts der Isar", "hospital")
            tum = next(r for r in rows if r[2] == "Technical University of Munich")
            assert tum[19:22] == (None, "own right", None)              # supervision (universities: empty), doctorate
            assert tum[1] == 2 and tum[10] == 240 and tum[13] == "ROR + OpenAlex"
            assert tum[17] == "https://ror.org/02kkvpp62" and tum[18] == "https://openalex.org/I62916508"
            countries = {r[0]: r for r in book["Countries"].iter_rows(min_row=2, values_only=True)}
            assert countries["AT"][9] == "University of Vienna" and countries["DE"][10] == "Complete"
            assert countries["NO"][7] == 0 and countries["DE"][3] == 1          # Coburg: applied sciences
            assert countries["DE"][13:17] == (1, 1, 1, 1)     # funder, government body, central bank, international
            rules = {(r[0], r[1]): r[2] for r in book["Rules"].iter_rows(min_row=2, values_only=True) if r[0]}
            assert rules[("DE", "research words in the name")] == 2
            assert rules[("GB", "at least 100 OpenAlex works")] == 1
            assert rules[("DE", "joined by name or website")] == 1 and rules[("DE", "added (only in OpenAlex)")] == 1
            official = {r[0]: r for r in book["Official counts"].iter_rows(min_row=2, values_only=True)}
            fh = next(v for k, v in official.items() if k.startswith("Fraunhofer"))
            assert fh[2] == 75 and fh[3] == "1 direct members, 1 rows in the network"
            assert [r[1] for r in book["Left out"].iter_rows(min_row=2, values_only=True)] == ["Muster Consulting GmbH"]
            book.close()
            summary = next(out.glob("Institutions_Europe_*_summary.txt")).read_text(encoding="utf-8")
            assert "1. Klinikum rechts der Isar" in summary and "% of the free daily allowance" in summary
            assert "ETER: not used (robots.txt" in summary
            audit = next(out.glob("Institutions_Europe_*_audit.txt")).read_text(encoding="utf-8")
            assert "DE: " in audit and "Official counts:" in audit

            # reclassify: no web at all; a stored category that the rules now change is listed with its rule
            conn = idb.connect(idb.db_path(cfg))
            conn.execute("UPDATE org SET category='research institute' WHERE name='Deutsche Bundesbank'")
            conn.commit()
            conn.close()
            quiet = FakeHttp()
            assert idb.main(["--config", str(cfg_path), "--reclassify", "--countries", "DE"], http=quiet) == 0
            assert quiet.calls == []
            changes = next(out.glob("Institutions_Europe_*_DE.xlsx"))
            book = load_workbook(changes)
            ch = [r[:5] for r in book["Category changes"].iter_rows(values_only=True)]
            assert next(r for r in ch if r[:2] == ("DE", "research institute"))[4] == -1
            assert ("DE", "central bank or regulator", 0, 1, 1) in ch
            assert any(r[1] == "Deutsche Bundesbank" and r[4] == "central bank or regulator" for r in ch)
            assert ("DE", "research institute", "central bank or regulator", "central bank or regulator (name)", 1) in ch
            book.close()
            audit = changes.with_name(changes.stem + "_audit.txt").read_text(encoding="utf-8")
            assert "DE Deutsche Bundesbank (0 field works): research institute -> central bank or regulator" in audit

            # second run: same dump on Zenodo, so nothing is downloaded again
            session2 = FakeSession(body)
            assert idb.main(["--config", str(cfg_path), "--countries", "AT", "--topics", "T10039"],
                            session=session2, http=FakeHttp()) == 0
            assert not any(u.endswith("/content") for u in session2.urls)
            assert next(out.glob("Institutions_Europe_*_T10039_AT.xlsx"))

            # institutions.build uses the database: top 2 per country by field works, with the category
            hit = {"link": "https://www.tum.de/research", "title": "Research"}
            with patch.object(institutions, "Http") as client:
                client.return_value.post_json.return_value = {"organic": [hit]}
                client.return_value.get_json.return_value = None
                path = institutions.build(cfg, ["DE", "FR"], ["entrepreneurship"], "", "", lambda _: None)
            book = load_workbook(path)
            cov = list(book["Coverage"].iter_rows(min_row=2, values_only=True))
            assert cov[0][0] == "DE" and cov[0][1] == 11 and cov[0][2] == 2 and cov[0][3] == 1
            assert cov[0][7].startswith("Database") and cov[1][7] == "Registry request failed"
            found = [r for r in book["Institution searches"].iter_rows(min_row=2, values_only=True)]
            assert found[0][1] == "Klinikum rechts der Isar" and found[0][5] == "No website listed"
            assert found[0][7] == "hospital"
            assert [r[1] for r in found[1:3]] == ["Technical University of Munich"] * 2 and found[1][7] == "university"
            assert found[1][3].startswith('site:tum.de "entrepreneurship"') and found[1][6] == 240
            book.close()
            # a name filter matches other-language names and acronyms
            assert [r["name"] for r in idb.ranked(cfg, "DE", "lmu")["rows"]] == ["Ludwig-Maximilians-Universität München"]
            assert idb.ranked(cfg, "CH", "Université de Genève")["rows"][0]["works"] == 140
            assert idb.ranked({**cfg, "topic_ids": ["T99999"]}, "DE") is None     # other topics: fallback
        finally:
            idb.time.sleep = orig_sleep


def test_category_rules():
    words = idb.category_words({})
    def cat(name, types, cat0="research institute", **kw):
        n = idb.fold(name)
        args = dict(words=words, research_name=bool(idb.rx(idb.RESEARCH_WORDS).search(n)), network="", umbrella="",
                    ancestor_names="")
        args.update(kw)
        return idb.refine_category(cat0, set(types), n, n, **args)[0]
    assert cat("European Central Bank", ["government", "funder"]) == "central bank or regulator"
    assert cat("Oesterreichische Nationalbank", ["other", "funder"]) == "central bank or regulator"
    assert cat("World Health Organization", ["government", "funder"]) == "international organisation"
    assert cat("International Labour Organization", ["government"]) == "international organisation"
    assert cat("European Organization for Nuclear Research", ["facility"]) == "research institute"   # CERN
    assert cat("JRC unit", ["government"], ancestor_names="european commission") == "international organisation"
    assert cat("Deutsche Forschungsgemeinschaft", ["funder", "nonprofit"]) == "funder"
    assert cat("Netherlands Organisation for Applied Scientific Research ; Nederlandse Organisatie voor Toegepast "
               "Natuurwetenschappelijk Onderzoek", ["government", "funder"]) == "research institute"     # TNO
    assert cat("Stichting Sanquin Bloedvoorziening", ["funder", "nonprofit"], oa_works=4000) != "funder"
    assert cat("Centraal Bureau voor de Statistiek", ["government"], cat0="other") == "government body"
    assert cat("Ministry of Defence", ["government"]) == "government body"
    assert cat("Seminar for Statistics", ["facility"], linked_uni=True) == "research institute"
    assert cat("Union Bank of Switzerland", ["funder", "other"]) == "other"        # kept for its papers only
    # HQ's research names (built in, the setting adds to them): ZSI Vienna and the Global Climate Forum
    opts = idb.settings({"institution_search": {"category_words": {"research institute": ["denkfabrik"]}}})
    assert opts["category_words"]["research institute"] == ["social innovation", "climate forum", "denkfabrik"]
    rxr = idb.rx(idb.RESEARCH_WORDS + opts["category_words"]["research institute"])
    for name in ("Centre for Social Innovation", "Global Climate Forum", "Denkfabrik Berlin"):
        assert cat(name, ["nonprofit"], research_name=bool(rxr.search(idb.fold(name)))) == "research institute"
    assert cat("CPB Netherlands Bureau for Economic Policy Analysis", ["government"]) == "government body"
    assert cat("Leibniz Association", ["funder", "government"], umbrella="funder") == "funder"
    assert cat("Universität Mannheim", ["education"], cat0="university") == "university"
    assert idb.doctorate_of("NL", "hogeschool utrecht", True, "") == "with a partner university"
    assert idb.doctorate_of("DE", "universitat mannheim", False, "") == "own right"
    assert idb.doctorate_of("DE", "padagogische hochschule freiburg", False, "") == "own right"
    assert idb.doctorate_of("CH", "padagogische hochschule zurich", False, "") == "with a partner university"
    assert idb.doctorate_of("FR", "universite de lyon", False, "") == "unknown"
    assert idb.doctorate_of("FR", "x", False, "yes") == "own right"
    recs = idb.eter_records([{"BAS.ETERID.v": "DE1", "BAS.INSTNAME.v": "Uni", "BAS.COUNTRY.v": "DE",
                              "BAS.DOCTORATE.v": "Yes", "STUD.ISCED8.v": "m"},
                             {"BAS.ETERID.v": "DE2", "BAS.INSTNAME.v": "FH", "BAS.COUNTRY.v": "DE",
                              "BAS.DOCTORATE.v": "No", "STUD.ISCED8.v": "0"},
                             {"BAS.ETERID.v": "DE3", "BAS.INSTNAME.v": "Uni 3", "BAS.COUNTRY.v": "DE",
                              "BAS.DOCTORATE.v": "", "STUD.ISCED8.v": "120"}])
    assert [r["doctorate"] for r in recs] == ["yes", "no", "yes"]
    assert idb.ETER_FIELDS["doctorate right"] == "BAS.DOCTORATE.v"


def test_without_key_and_manual_dump():
    with tempfile.TemporaryDirectory() as tmp:
        folder = Path(tmp)
        cfg_path = write_cfg(folder)
        dump = dump_zip(folder)
        http = FakeHttp()
        assert idb.main(["--config", str(cfg_path), "--dump", str(dump), "--no-download"], http=http) == 0
        assert not any("cursor" in p for _, p in http.calls)
        assert any(p.get("page") == 1 for path, p in http.calls if path == "/institutions")
        cfg = config.load(cfg_path)
        conn = idb.connect(idb.db_path(cfg))
        runs = {r["country"]: r["complete"] for r in conn.execute("SELECT * FROM field_runs")}
        assert runs == {"DE": 1, "AT": 1, "CH": 1, "NO": 0, "GB": 1}       # NO filled a whole first page
        conn.close()
        # Zenodo unreachable and no local file: the existing database is kept
        class Down:
            def get(self, url, **kw):
                raise idb.requests.ConnectionError("offline")
        conn = idb.connect(idb.db_path(cfg))
        status = idb.update_orgs(conn, cfg, idb.settings(cfg), lambda _: None, session=Down())
        assert status.startswith(("Kept", "Built from")), status
        conn.close()


def test_share_limit():
    with tempfile.TemporaryDirectory() as tmp:
        folder = Path(tmp)
        cfg_path = write_cfg(folder, key="fake-key", extra="  max_share_of_daily_allowance: 0.0003\n")
        http = FakeHttp(cost=0.0001)
        assert idb.main(["--config", str(cfg_path), "--dump", str(dump_zip(folder)), "--no-download"], http=http) == 0
        assert http.stats["requests"] == 3                         # stops cleanly at the limit
        summary = next((folder / "out").glob("*_summary.txt")).read_text(encoding="utf-8")
        assert "Stopped at institution list" in summary and "limit for this run 0%" in summary
        guard = idb.Guard(FakeHttp(), 0.4)
        guard.http.stats["openalex_cost_usd"] = 0.41
        try:
            guard.check()
            raise AssertionError("no stop")
        except idb.ShareLimit:
            pass


def test_check_lists_and_eter():
    with tempfile.TemporaryDirectory() as tmp:
        folder = Path(tmp)
        cfg_path = write_cfg(folder, key="fake-key")
        lst = folder / "owner_list.csv"
        lst.write_text("#;Institution;Homepage\n1;Technische Universität München;\n"
                       "2;Hamburgisches WeltWirtschaftsInstitut gGmbH (HWWI);\n3;Kreisklinik Musterstadt;\n"
                       "4;Institut für Nirgendwoforschung e.V.;https://www.nirgendwo.de\n5;Universität Wien;\n",
                       encoding="utf-8")
        eter = folder / "eter.csv"
        eter.write_text("ETER ID,Institution Name,English Institution Name,Country Code,"
                        "Institution Category standardized,Highest degree delivered,Institutional website,Reference year\n"
                        "DE0001,Technische Universität München,Technical University of Munich,DE,1,ISCED 8,www.tum.de,2022\n"
                        "DE0001,Technische Universität München,Technical University of Munich,DE,2,ISCED 7,www.tum.de,2019\n"
                        "DE0002,Hochschule Coburg,Coburg University of Applied Sciences,DE,2,ISCED 7,,2022\n",
                        encoding="utf-8")
        http = FakeHttp()
        assert idb.main(["--config", str(cfg_path), "--dump", str(dump_zip(folder)), "--no-download",
                         "--check-list", f"DE={lst}", "--add-missing", "--eter-file", str(eter)], http=http) == 0
        cfg = config.load(cfg_path)
        conn = idb.connect(idb.db_path(cfg))
        tum = org(conn, "Technical University of Munich")
        assert (tum["can_award_doctorate"], tum["applied"], tum["eter_id"]) == ("yes", 0, "DE0001")
        cob = org(conn, "Coburg University of Applied Sciences")
        assert (cob["can_award_doctorate"], cob["applied"]) == ("no", 1)
        added = org(conn, "Institut für Nirgendwoforschung e.V.")
        assert added["source"] == "list" and added["kept"] == 1 and added["category"] == "research institute"
        assert added["domains"] == "nirgendwo.de"
        assert org(conn, "Kreisklinik Musterstadt")["kept"] == 1             # on the list: kept
        conn.close()
        book = load_workbook(next((folder / "out").glob("Institutions_Europe_*.xlsx")))
        status = {r[2]: (r[3], r[5]) for r in book["Check lists"].iter_rows(min_row=2, values_only=True)}
        assert status["Technische Universität München"][0] == "in database"
        assert status["Hamburgisches WeltWirtschaftsInstitut gGmbH (HWWI)"][0] == "in database"
        assert status["Kreisklinik Musterstadt"][0] == "kept because it is on the list"
        assert status["Institut für Nirgendwoforschung e.V."][0] == "added from the list"
        assert status["Universität Wien"] == ("in database (in AT)", "AT")    # found in another country
        readme = [r[0] for r in book["Read me"].iter_rows(values_only=True)]
        assert any("Data source: ETER project" in (x or "") for x in readme)
        book.close()
        recs = idb.eter_records(idb.read_table(eter))
        assert len(recs) == 2 and {r["year"] for r in recs} == {"2022"}


def test_old_database_is_migrated():
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "institutions.sqlite"
        old = sqlite3.connect(str(path))
        old.executescript("CREATE TABLE orgs (ror_id TEXT PRIMARY KEY, name TEXT, other_names TEXT, acronyms TEXT,"
                          " types TEXT, country TEXT, city TEXT, domains TEXT, parent_ror TEXT, parent_name TEXT);"
                          "INSERT INTO orgs VALUES ('r','Old','','','education','DE','','','','');"
                          "CREATE TABLE field_works (topic_key TEXT, country TEXT, openalex_id TEXT, ror_id TEXT,"
                          " works INTEGER);")
        old.close()
        conn = idb.connect(path)
        assert conn.execute("SELECT type FROM sqlite_master WHERE name='orgs'").fetchone()[0] == "view"
        assert conn.execute("SELECT COUNT(*) FROM org").fetchone()[0] == 0      # rebuilt from the saved dump
        conn.execute("INSERT INTO orgs VALUES (?,?,?,?,?,?,?,?,?,?)",
                     ("https://ror.org/x1", "TUM", "", "TUM", "education", "DE", "Munich", "tum.de", "", ""))
        row = conn.execute("SELECT * FROM org").fetchone()
        assert (row["kept"], row["category"], row["source"]) == (1, "university", "ROR")
        conn.close()


def test_institutes_europe():
    """Chat 12: networks ROR does not link, academy institutes, ETER, offices, defence research, ministries."""
    R = "https://ror.org/"
    def row(oid, name, cc, types, parents=(), other="", acr="", works=1000, domains=""):
        return idb.org_row(org_id=R + oid, ror_id=R + oid, name=name, other_names=other, acronyms=acr, types=types,
                           country=cc, city="", domains=domains, parents=json.dumps([R + p for p in parents]),
                           source="ROR", oa_works=works)
    with tempfile.TemporaryDirectory() as tmp:
        conn = idb.connect(Path(tmp) / "db.sqlite")
        idb.insert_orgs(conn, [
            row("02gfc7t72", "Consejo Superior de Investigaciones Científicas", "ES", "funder, government"),
            row("05e9bn444", "Institute of Mathematical Sciences", "ES", "facility, funder"),   # ICMAT: no ROR parent
            row("05r0vyz12", "Ministerio de Ciencia, Innovación y Universidades", "ES", "government"),
            row("00ca2c886", "Instituto de Salud Carlos III", "ES", "funder, nonprofit", ["05r0vyz12"]),
            row("01rd4et50", "Centro Nacional de Sanidad Ambiental", "ES", "facility", ["00ca2c886"]),
            row("0vtt0min0", "Ministry of Economic Affairs and Employment", "FI", "government"),
            row("04b181w54", "VTT Technical Research Centre of Finland", "FI", "funder, nonprofit", ["0vtt0min0"]),
            row("03h7qq074", "Slovak Academy of Sciences", "SK", "funder, government"),
            row("01yjtde78", "Institute of History of the Slovak Academy of Sciences", "SK", "education", ["03h7qq074"]),
            row("056d84691", "Karolinska Institutet", "SE", "education, funder"),
            row("0470cgs30", "Swedish Defence Research Agency", "SE", "funder, government", works=5134),
            row("02feahw73", "Centre National de la Recherche Scientifique", "FR", "funder, government"),
            row("0dr11alps", "Délégation Alpes", "FR", "government", ["02feahw73"], works=61),
            row("001aqnf71", "UK Research and Innovation", "GB", "funder, government"),
            row("02b5d8509", "Natural Environment Research Council", "GB", "funder, government", ["001aqnf71"]),
            row("01rhff309", "British Antarctic Survey", "GB", "government", ["02b5d8509"], works=15170),
            row("0innovuk0", "Innovate UK", "GB", "government, funder", ["001aqnf71"]),
            row("02gm7te43", "Norwegian Computing Center", "NO", "nonprofit", other="Norsk Regnesentral", works=1799),
            row("03gnh5541", "Institute of Science and Technology Austria", "AT", "education, funder"),
        ])
        conn.execute("INSERT INTO eter (eter_id, country, name, category, doctorate, org_id) VALUES "
                     "('SE0001', 'SE', 'Karolinska Institutet', 'university', 'yes', ?)", (R + "056d84691",))
        conn.commit()
        idb.classify(conn, idb.settings({}), "", log=lambda *a: None)
        got = {r["name"]: r for r in conn.execute("SELECT * FROM org")}
        icmat = got["Institute of Mathematical Sciences"]
        assert icmat["network"] == "CSIC" and icmat["supervision_likely"] == "yes"
        assert got["Centro Nacional de Sanidad Ambiental"]["network"] == "Instituto de Salud Carlos III"
        assert got["VTT Technical Research Centre of Finland"]["network"] == ""          # a ministry is no network
        assert got["Institute of History of the Slovak Academy of Sciences"]["category"] == "research institute"
        assert got["Karolinska Institutet"]["category"] == "university"                   # ETER lists it
        assert got["Swedish Defence Research Agency"]["category"] == "research institute"
        assert got["Délégation Alpes"]["category"] == "other"
        bas = got["British Antarctic Survey"]
        assert bas["category"] == "research institute" and bas["network"] == "UK Research and Innovation"
        assert got["Innovate UK"]["category"] == "funder"
        ista = got["Institute of Science and Technology Austria"]
        assert ista["category"] == "research institute" and ista["supervision_likely"] == "yes"
        nr = got["Norwegian Computing Center"]
        assert nr["category"] == "research institute" and nr["network"].startswith("Norwegian research institutes")
        # a setting adds members without code
        opts = idb.settings({"institution_search": {"network_members": {"CSIC": ["0abcdefg1"]}}})
        assert "0abcdefg1" in opts["network_members"]["CSIC"] and "05e9bn444" in opts["network_members"]["CSIC"]
        conn.close()
    # matcher: academy suffixes, plurals, a shared acronym, a parent domain
    rows = [
        {"org_id": "ifpan", "name": "Institute of Physics, Polish Academy of Sciences",
         "other_names": "Instytut Fizyki Polskiej Akademii Nauk", "acronyms": "IFPAN", "country": "PL", "city": "Warsaw",
         "domains": ""},
        {"org_id": "ifj", "name": "Institute of Nuclear Physics, Polish Academy of Sciences", "other_names": "",
         "acronyms": "", "country": "PL", "city": "Krakow", "domains": ""},
        {"org_id": "isc", "name": "Institute for Complex Systems", "other_names": "Istituto dei Sistemi Complessi",
         "acronyms": "ISC", "country": "IT", "city": "Rome", "domains": ""},
        {"org_id": "sex", "name": "Istituto di Sessuologia Clinica", "other_names": "", "acronyms": "ISC",
         "country": "IT", "city": "Rome", "domains": ""},
        {"org_id": "cas", "name": "Czech Academy of Sciences", "other_names": "", "acronyms": "", "country": "CZ",
         "city": "Prague", "domains": "avcr.cz"},
    ]
    m = idb.Matcher(rows)
    assert m.find("Instytut Fizyki PAN", "PL")[0] == "ifpan"
    assert m.find("Institutes for complex systems (ISC)", "IT")[0] == "isc"
    assert m.find("Czech Language Institute of the CAS", "CZ", "https://ujc.avcr.cz/")[0] is None
    assert m.find("Polish Academy of Sciences", "PL") == (None, "")


if __name__ == "__main__":
    test_parser_and_robots()
    test_names_and_matcher()
    test_build_rank_export()
    test_category_rules()
    test_without_key_and_manual_dump()
    test_share_limit()
    test_check_lists_and_eter()
    test_old_database_is_migrated()
    test_institutes_europe()
    print("institution database tests passed")
