"""Offline checks for the institution database (ROR dump + OpenAlex field works). Web traffic is faked."""
import hashlib
import io
import json
import sys
import tempfile
import zipfile
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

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
    """Zenodo: robots.txt, the concept record redirecting to the newest release, its file list, the ZIP."""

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
    """OpenAlex answers for group_by (with cursor pages when a key is used) and institution lookups."""

    def __init__(self):
        self.calls, self.stats = [], {"requests": 0, "cache_hits": 0, "errors": 0, "openalex_cost_usd": 0.0}

    def get_json(self, url, params=None, max_age_days=None, **kw):
        self.calls.append((urlsplit(url).path, dict(params or {})))
        self.stats["requests"] += 1
        self.stats["openalex_cost_usd"] += 0.0001
        p = params or {}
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
    assert idb.normalize(small[7])["parent_name"] == "University of Vienna"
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


def write_cfg(folder: Path, key="") -> Path:
    path = folder / "professors_config.yaml"
    path.write_text(
        f"openalex_api_key: '{key}'\ncache_dir: '{(folder / 'cache').as_posix()}'\noutput_dir: '{(folder / 'out').as_posix()}'\n"
        "topics:\n  Field:\n" + "".join(f"    {t}: x\n" for t in TOPICS) +
        "from_year: 2019\nto_year: 2026\ncore_journals_only: true\n"
        "institution_search:\n  top_per_country: 2\n  database_countries: [DE, AT, CH, NO]\n", encoding="utf-8")
    return path


def test_build_rank_export():
    with tempfile.TemporaryDirectory() as tmp:
        folder = Path(tmp)
        cfg_path = write_cfg(folder, key="fake-key")
        body = dump_zip(folder).read_bytes()
        session = FakeSession(body)
        orig_sleep = idb.time.sleep          # skip Zenodo's 10 s crawl delay in the test
        idb.time.sleep = lambda s: None
        try:
            http = FakeHttp()
            assert idb.main(["--config", str(cfg_path)], session=session, http=http) == 0
            assert not any("/api/records/6347574" in u for u in session.urls)   # robots: no /api metadata calls
            cfg = config.load(cfg_path)
            conn = idb.connect(idb.db_path(cfg))
            names = {r[0] for r in conn.execute("SELECT name FROM orgs")}
            assert "Klinikum rechts der Isar" not in names and "Siemens" not in names
            assert "Closed Academy" not in names and "Harvard University" not in names
            assert "University of Oslo" in names and len(names) == 7
            tkey = idb.topic_key(TOPICS, cfg)
            de = idb.ranked_rows(conn, "DE", tkey)
            assert [(r["name"][:3], r["works"], r["rank"]) for r in de] == [
                ("Tec", 240, 1), ("WHU", 190, 2), ("Lud", 160, 3)]
            run = conn.execute("SELECT * FROM field_runs WHERE country='DE'").fetchone()
            assert run["complete"] == 1 and run["pages"] == 4 and run["matched"] == 3
            conn.close()
            cursors = [p.get("cursor") for path, p in http.calls if path == "/works"]
            assert "*" in cursors and "page2" in cursors
            out = folder / "out"
            book = load_workbook(next(out.glob("Institutions_Europe_*.xlsx")))
            rows = list(book["Institutions"].iter_rows(min_row=2, values_only=True))
            assert rows[0][:3] == ("DE", 1, "Technical University of Munich") and rows[0][6] == 240
            assert rows[0][10] == "https://ror.org/02kkvpp62" and rows[0][11] == "https://openalex.org/I62916508"
            countries = {r[0]: r for r in book["Countries"].iter_rows(min_row=2, values_only=True)}
            assert countries["AT"][4] == "University of Vienna" and countries["DE"][5] == "Complete"
            assert countries["NO"][2] == 0
            book.close()
            summary = next(out.glob("Institutions_Europe_*_summary.txt")).read_text(encoding="utf-8")
            assert "1. Technical University of Munich" in summary and "$0.0" in summary

            # second run: same dump on Zenodo, so nothing is downloaded again
            session2 = FakeSession(body)
            assert idb.main(["--config", str(cfg_path), "--countries", "AT", "--topics", "T10039"],
                            session=session2, http=FakeHttp()) == 0
            assert not any(u.endswith("/content") for u in session2.urls)
            assert next(out.glob("Institutions_Europe_*_T10039_AT.xlsx"))

            # institutions.build uses the database: top 2 per country by field works
            hit = {"link": "https://www.tum.de/research", "title": "Research"}
            from unittest.mock import patch
            with patch.object(institutions, "Http") as client:
                client.return_value.post_json.return_value = {"organic": [hit]}
                client.return_value.get_json.return_value = None
                path = institutions.build(cfg, ["DE", "FR"], ["entrepreneurship"], "", "", lambda _: None)
            book = load_workbook(path)
            cov = list(book["Coverage"].iter_rows(min_row=2, values_only=True))
            assert cov[0][0] == "DE" and cov[0][1] == 3 and cov[0][2] == 2 and cov[0][7].startswith("Database")
            assert cov[1][7] == "Registry request failed"            # FR is not in the database: ROR API route
            found = [r for r in book["Institution searches"].iter_rows(min_row=2, values_only=True)]
            assert [r[1] for r in found][:4] == ["Technical University of Munich"] * 2 + ["WHU – Otto Beisheim School of Management"] * 2
            assert found[0][3].startswith('site:tum.de "entrepreneurship"') and found[0][6] == 240
            book.close()
            # a name filter matches other-language names and acronyms
            assert [r["name"] for r in idb.ranked(cfg, "DE", "lmu")["rows"]] == ["Ludwig-Maximilians-Universität München"]
            assert idb.ranked(cfg, "CH", "Université de Genève")["rows"][0]["works"] == 140
            assert idb.ranked({**cfg, "topic_ids": ["T99999"]}, "DE") is None     # other topics: fallback
        finally:
            idb.time.sleep = orig_sleep


def test_without_key_and_manual_dump():
    with tempfile.TemporaryDirectory() as tmp:
        folder = Path(tmp)
        cfg_path = write_cfg(folder)
        dump = dump_zip(folder)
        http = FakeHttp()
        assert idb.main(["--config", str(cfg_path), "--dump", str(dump)], http=http) == 0
        assert not any("cursor" in p for _, p in http.calls)
        cfg = config.load(cfg_path)
        conn = idb.connect(idb.db_path(cfg))
        runs = {r["country"]: r["complete"] for r in conn.execute("SELECT * FROM field_runs")}
        assert runs == {"DE": 1, "AT": 1, "CH": 1, "NO": 0}           # NO filled a whole first page
        lookups = [p for path, p in http.calls if path == "/institutions"]
        assert all(len(p["filter"].split("|")) <= 100 for p in lookups)
        conn.close()
        # Zenodo unreachable and no local file: the existing database is kept
        class Down:
            def get(self, url, **kw):
                raise idb.requests.ConnectionError("offline")
        conn = idb.connect(idb.db_path(cfg))
        status = idb.update_orgs(conn, cfg, idb.settings(cfg), lambda _: None, session=Down())
        assert status.startswith(("Kept", "Built from")), status
        conn.close()


if __name__ == "__main__":
    test_parser_and_robots()
    test_build_rank_export()
    test_without_key_and_manual_dump()
    print("institution database tests passed")
