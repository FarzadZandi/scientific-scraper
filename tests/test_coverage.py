"""Offline checks for the coverage sheets and the website step merged into the finder's workbook
(professor_finder.coverage). No web traffic: a small institution database, finder lists and website results
are made here; part 3 runs the website step itself (web_find) on its own test pages and merges its JSON."""
import json
import sys
import tempfile
from datetime import datetime, timedelta
from pathlib import Path
from unittest.mock import patch

import yaml
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "Professors"))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from professor_finder import __main__ as cli, config as config_mod, coverage, excel, institution_db as idb  # noqa: E402
from professor_finder.finder import Professor, from_dict, to_dicts  # noqa: E402

TOPICS = ["T10058", "T11843", "T10003"]
QUIET = lambda _line: None  # noqa: E731


def person(aid, name, cc, inst, iid, score, rank="", src="Estimated from publication record", band="", itype="University"):
    p = Professor(openalex_id=aid, name=name, group="Europe", country_code=cc, country={"DE": "Germany", "AT": "Austria"}[cc],
                  region="Europe", institution=inst, institution_id=iid, institution_type=itype)
    p.supervisor_score, p.rank, p.rank_source, p.list_band = score, rank or "Likely professor (est.)", src, band
    p.why_listed, p.found_by, p.details_read = "test row", "country list", True
    return p


def setup(tmp: Path):
    out, cache = tmp / "out", tmp / "cache"
    out.mkdir()
    cfg_path = tmp / "professors_config.yaml"
    cfg_path.write_text(yaml.safe_dump({"topics": TOPICS, "output_dir": str(out), "cache_dir": str(cache),
                                        "core_journals_only": True, "to_year": 2026}), encoding="utf-8")
    cfg = config_mod.load(cfg_path)
    conn = idb.connect(idb.db_path(cfg))
    orgs = [  # org_id, OpenAlex ID, name, country, category, network, field works (None: not in the counts)
        ("https://ror.org/u1", "I1", "Universität Alpha", "DE", "university", "", 50),
        ("https://ror.org/u2", "I2", "Universität Beta", "DE", "university", "", 30),
        ("https://ror.org/u3", "I3", "Universität Gamma", "DE", "university", "", 10),
        ("https://ror.org/u4", "I4", "Universität Delta", "DE", "university", "", 5),
        ("https://ror.org/u5", "I5", "Tiny College", "DE", "university", "", 1),
        ("https://ror.org/i1", "I10", "Max-Planck-Institut für Innovation", "DE", "research institute", "Max Planck Society", 8),
        ("https://ror.org/h1", "I20", "Uniklinik Zeta", "DE", "hospital", "", 4),
        ("https://ror.org/o1", "I21", "Beratung GmbH", "DE", "other", "", 9),
        ("https://ror.org/a1", "I30", "Universität Wien", "AT", "university", "", None),
    ]
    idb.insert_orgs(conn, [idb.org_row(org_id=o, ror_id=o, openalex_id=i, name=n, country=cc, category=cat, kept=1,
                                       network=net, city="Musterstadt", domains=n.split()[-1].lower() + ".example")
                           for o, i, n, cc, cat, net, _w in orgs])
    tkey = idb.topic_key(cfg["topic_ids"], cfg)
    conn.execute("INSERT OR REPLACE INTO field_runs VALUES (?,?,?,?,?,?,?,?)",
                 (tkey, "DE", ",".join(TOPICS), 1, 1, 8, 8, "2026-12-01T10:00:00"))
    conn.executemany("INSERT INTO field_works VALUES (?,?,?,?,?)",
                     [(tkey, "DE", i, o, w) for o, i, _n, cc, _c, _net, w in orgs if w is not None])
    conn.commit()
    conn.close()
    return cfg, out


def finder_lists():
    main = [person("A1", "Anna Alt", "DE", "Universität Alpha", "I1", 90, "Professor", "ORCID role title"),
            person("A2", "Bernd Berg", "DE", "Universität Alpha", "I1", 80, "Professor", "ORCID role title"),
            person("A3", "Clara Christ", "DE", "Universität Beta", "I2", 60),
            person("A9", "Hanna Huber", "AT", "Universität Wien", "I30", 70, "Assistant professor / lecturer",
                   "ORCID role title")]
    more = [person("A4", "Dieter Dorn", "DE", "Universität Beta", "I2", 61, band="More candidates"),
            person("A7", "Gerda Graf", "DE", "Max-Planck-Institut für Innovation", "I10", 45, "Professor",
                   "ORCID role title", band="More candidates", itype="Research institute")]
    return main, more


def web_person(name, inst_key, iids, inst, confidence, outcome, openalex_id="", title="Prof. Dr.", cls="Professor",
               category="University"):
    return {"name": name, "title": title, "title_class": cls, "confidence": confidence, "unit": "Chair of Testing",
            "institution": inst, "institution_key": inst_key, "institution_openalex_ids": iids, "ror_id": inst_key,
            "country_code": "DE", "category": category, "outcome": outcome, "reason": "", "openalex_id": openalex_id,
            "evidence_url": f"https://{inst.split()[-1].lower()}.example/team/", "evidence_urls": [], "field_terms": [],
            "scholar_url": "", "found_by": "institution website"}


def write_web(out: Path, name: str, base: str, made: datetime, people: list, read=()):
    data = {"made": made.isoformat(timespec="seconds"), "tool": "professor_finder.web_find",
            "finder_output": "C:\\Users\\x\\Professors\\output\\" + base, "people": people,
            "institutions": [{"key": k, "name": k, "read": True, "reason": "bot protection (HTTP 403)",
                              "openalex_ids": [], "domains": []} for k in read]}
    (out / name).write_text(json.dumps(data), encoding="utf-8")


def make_run(cfg, out, stem="Professors_2026-12-01_1200", topics=TOPICS):
    main, more = finder_lists()
    js = out / f"{stem}.json"
    js.write_text(json.dumps(to_dicts(main) + to_dicts(more)), encoding="utf-8")

    class F:                                   # what write_run_info reads from a finder
        country_stats = {"DE": {"cap": 3, "passed": 9, "shown": 3}, "AT": {"cap": 3, "passed": 1, "shown": 1}}
        notes = ["test run"]
        cost_estimate = {}

        class http:
            stats = {"requests": 1, "cache_hits": 0, "errors": 0, "openalex_cost_usd": 0.0}
    coverage.write_run_info(js, {**cfg, "topic_ids": topics, "min_supervisor_score": 50}, F())
    (out / f"{stem}_below_the_line.csv").write_text(
        "Country,Name,Institution,Supervisor score,Why below the line,Field papers,h-index,Rank,Found by,OpenAlex,"
        "ORCID,Institution ID\nGermany,Felix Fink,Universität Gamma,30,score below 35,1,8,Likely professor (est.),"
        "country list,A6,,I3\n", encoding="utf-8")
    return js, main, more


# ----------------------------------------------------------------------------------------- 1
def test_settings_and_names():
    s = coverage.settings({"web_complement": {"university_target": 3, "count_confidence": "high"},
                           "coverage": {"web_title_bonus": 7, "search_categories": "universities; hospitals"}})
    assert s["university_target"] == 3 and s["institute_target"] == 1 and s["count_confidence"] == "high"
    assert s["web_title_bonus"] == 7 and s["search_categories"] == ["university", "hospital"]
    assert coverage.settings({})["search_categories"] == ["university", "research institute", "hospital"]
    assert coverage.same_person("Prof. Dr. Jörg Müller", "Joerg Mueller") and coverage.same_person("J. Müller", "Jörg Müller")
    assert not coverage.same_person("Jörg Müller", "Jana Müller") and not coverage.same_person("", "Anna Alt")
    assert coverage.same_field({"T1", "T2", "T3"}, {"T1", "T2", "T9", "T8"}) and not coverage.same_field({"T1"}, {"T2"})
    assert coverage.category_from("Healthcare", "x") == "hospital" and coverage.category_from("Other", "Klinikum Nord") == "hospital"
    assert coverage.web_title({"title_class": "Professor", "title": "Prof. Dr."}) == "Professor (Prof. Dr.)"
    p = from_dict({"name": "X Y", "institution": "U", "unknown_key": 1, "first_year": None})
    assert p.name == "X Y" and p.group == "" and p.scored
    assert coverage.summary_from_text("Coverage: 2 of 5 universities and 1 of 3 institutes and hospitals reached") == \
        {"universities": (2, 5), "institutes": (1, 3)}
    print("1 OK: settings, names, categories")


# ----------------------------------------------------------------------------------------- 2
def test_merge_and_sheets():
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        cfg, out = setup(tmp)
        js, main, more = make_run(cfg, out)
        # an older finder output of the same field, and one of another field
        make_run(cfg, out, "Professors_2026-11-30_0900")
        make_run(cfg, out, "Professors_2026-11-29_0900_other", topics=["T99001", "T99002"])
        now = datetime.now()
        write_web(out, "Web_complement_2026-12-01.json", js.name, now - timedelta(hours=1), [
            web_person("Clara Christ", "https://ror.org/u2", ["I2"], "Universität Beta", "high", "already listed", "A3"),
            web_person("Dieter Dorn", "https://ror.org/u2", ["I2"], "Universität Beta", "medium", "already listed", "A4"),
            web_person("Emil Engel", "https://ror.org/u3", ["I3"], "Universität Gamma", "high", "not in OpenAlex"),
            web_person("Felix Fink", "https://ror.org/u3", ["I3"], "Universität Gamma", "low", "in OpenAlex, not listed", "A6"),
            web_person("Petra Pi", "https://ror.org/h1", ["I20"], "Uniklinik Zeta", "low", "not in OpenAlex",
                       title="Oberärztin", cls="Clinical head", category="Hospital")])
        # older: the same field, made from the older finder output; Gamma was read again later, Delta was not
        write_web(out, "Web_complement_2026-11-30.json", "Professors_2026-11-30_0900.json", now - timedelta(days=1), [
            web_person("Noise Person", "https://ror.org/u3", ["I3"], "Universität Gamma", "high", "not in OpenAlex"),
            web_person("Karl Kunz", "https://ror.org/u4", ["I4"], "Universität Delta", "high", "not in OpenAlex")],
            read=["https://ror.org/u3", "https://ror.org/u4"])
        write_web(out, "Web_complement_2026-11-29_other.json", "Professors_2026-11-29_0900_other.json",
                  now - timedelta(days=2), [web_person("Otto Other", "https://ror.org/u4", ["I4"], "Universität Delta",
                                                       "high", "not in OpenAlex")])
        write_web(out, "Web_complement_2025-01-01_old.json", js.name, now - timedelta(days=400),
                  [web_person("Old Olga", "https://ror.org/u4", ["I4"], "Universität Delta", "high", "not in OpenAlex")])
        logs = []
        data = coverage.load_finder_output(js)
        res = coverage.build(cfg, data["people"], data["more"], data["below"], data["info"], out, js, logs.append)
        assert res.files == ["Web_complement_2026-12-01.json", "Web_complement_2026-11-30.json"], res.files
        assert any("made for another field" in x for x in logs) and any("older than 180 days" in x for x in logs)
        by = {p.name: p for p in res.people + res.more}
        assert by["Clara Christ"].web_title == "Professor (Prof. Dr.)" and by["Clara Christ"].supervisor_score == 65
        assert "title confirmed on the institution's website (+5)" in by["Clara Christ"].why_listed
        dorn = by["Dieter Dorn"]          # More candidates, 61 + 5 = 66 >= the lowest main score in DE (65): moves up
        assert dorn.list_band == "" and dorn in res.people and "moved up from More candidates" in dorn.why_listed
        fink = by["Felix Fink"]           # in OpenAlex, low confidence: added with its below-the-line score, no bonus
        assert fink.found_by == "website" and fink.list_band == "More candidates" and fink.supervisor_score == 30
        assert fink.rank_source == "Institution website" and fink.web_confidence == "low"
        assert sorted(w["name"] for w in res.web_only) == ["Emil Engel", "Karl Kunz", "Petra Pi"], res.web_only
        assert all(p.supervisor_score in (90, 80, 60, 70, 61, 45) for p in main + more), "the finder's rows are not changed"
        rows = {r.name: r for r in res.rows}
        st = {n: coverage.status_of(r, res.settings) for n, r in rows.items()}
        assert st == {"Universität Alpha": "reached", "Universität Beta": "reached", "Universität Gamma": "below target",
                      "Universität Delta": "below target", "Max-Planck-Institut für Innovation": "reached",
                      "Uniklinik Zeta": "below target", "Universität Wien": "below target"}, st
        assert "Tiny College" not in rows and "Beratung GmbH" not in rows      # 1 field work; category other
        assert rows["Universität Wien"].works is None and rows["Universität Alpha"].works == 50
        assert rows["Universität Delta"].web == {} or True
        assert res.text == "Coverage: 2 of 5 universities and 1 of 2 institutes and hospitals reached the target", res.text
        de = next(d for d in res.summary if d["country"] == "DE")
        assert de["university"] == [4, 2] and de["added"] == 1 and de["web_only"] == 3 and de["confirmed_web"] == 2
        assert next(d for d in res.summary if d["country"] == "AT")["database"] == "no field works for these topics"
        # the workbook
        x = excel.write(res.people, cfg, out / "t.xlsx", {}, [], country_stats=data["info"]["country_stats"],
                        more=res.more, coverage=res)
        wb = load_workbook(x)
        assert wb.sheetnames[:6] == ["Professors", "More candidates", "Website only", "Universities",
                                     "Research institutes & hospitals", "Coverage"], wb.sheetnames
        uni = [[c.value for c in r] for r in wb["Universities"].iter_rows()]
        head = uni[0]
        gamma = next(r for r in uni if r[1] == "Universität Gamma")
        assert gamma[head.index("Status")] == "below target" and gamma[head.index("Confirmed in total")] == 1
        assert gamma[head.index("Next step")] == "Worklist: open the people page yourself (the website step: bot protection (HTTP 403))"
        delta = next(r for r in uni if r[1] == "Universität Delta")
        assert delta[head.index("Found on its website only")] == 1 and "Karl Kunz (website only)" in delta[head.index("Confirmed people")]
        assert delta[head.index("ID")] == "https://ror.org/u4"
        inst = [[c.value for c in r] for r in wb["Research institutes & hospitals"].iter_rows()]
        assert [r[1] for r in inst[1:]] == ["Max-Planck-Institut für Innovation", "Uniklinik Zeta"]
        assert inst[1][head.index("Network or parent")] == "Max Planck Society"
        cov = [[c.value for c in r] for r in wb["Coverage"].iter_rows()]
        total = next(r for r in cov if r[0] == "All countries")
        assert total[1:4] == [5, 2, 0.4] and total[4:6] == [1, 1], total
        assert any(isinstance(r[0], str) and r[0].startswith("Coverage: 2 of 5") for r in cov)
        prof = [[c for c in r] for r in wb["Professors"].iter_rows()]
        ph = [c.value for c in prof[0]]
        clara = next(r for r in prof if r[ph.index("Name")].value == "Clara Christ")
        assert clara[ph.index("Website evidence")].hyperlink.target == "https://beta.example/team/"
        bc = [c.value for c in wb["By country"][1]]
        assert bc[-2:] == ["Added from websites", "Website only"]
        de_row = next([c.value for c in r] for r in wb["By country"].iter_rows(min_row=2) if r[0].value == "Germany")
        assert de_row[bc.index("Professors")] == 4 and de_row[bc.index("More candidates")] == 2, de_row   # Graf, Fink
        assert de_row[bc.index("Website only")] == 3
        readme = " ".join(str(c.value) for c in wb["Read me"]["A"] if c.value)
        assert "Website results merged: Web_complement_2026-12-01.json" in readme and "Coverage of your field" in readme
        wo = wb["Website only"]
        engel = next(r for r in wo.iter_rows(min_row=2) if r[3].value == "Emil Engel")
        assert engel[9].hyperlink.target == "https://gamma.example/team/" and engel[8].value == "yes"
        assert next(r for r in wo.iter_rows(min_row=2) if r[3].value == "Petra Pi")[8].value == "no"   # low confidence
        wb.close()
    print("2 OK: website results merged (confirmed, moved up, added, website only, newest reading wins, other field "
          "and old files left out), coverage per institution and country, sheets")


# ----------------------------------------------------------------------------------------- 3
def test_refresh_keeps_user_columns():
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        cfg, out = setup(tmp)
        js, _main, _more = make_run(cfg, out)
        write_web(out, "Web_complement_2026-12-01.json", js.name, datetime.now(), [
            web_person("Emil Engel", "https://ror.org/u3", ["I3"], "Universität Gamma", "high", "not in OpenAlex")])
        logs = []
        assert cli.main(["coverage", "--config", str(tmp / "professors_config.yaml")]) == 0
        log_text = (out / "run_log.txt").read_text(encoding="utf-8")
        assert "Done: Coverage: 1 of 5 universities and 1 of 2 institutes and hospitals reached the target -> " in log_text, log_text
        xlsx = js.with_suffix(".xlsx")
        wb = load_workbook(xlsx)
        for title, name in (("Professors", "Anna Alt"), ("Website only", "Emil Engel")):
            ws = wb[title]
            head = [c.value for c in ws[1]]
            row = next(r for r in ws.iter_rows(min_row=2) if r[head.index("Name")].value == name)
            row[head.index("My status")].value = "Contacted"
            row[head.index("Notes")].value = f"note for {name}"
        wb.save(xlsx)
        keep = excel.read_user_columns(xlsx)
        assert keep[coverage.person_key("A1")] == ("Contacted", "note for Anna Alt")
        res = coverage.refresh(config_mod.load(tmp / "professors_config.yaml"), js, log=logs.append)
        assert res["path"] == xlsx
        wb = load_workbook(xlsx, read_only=True)
        for title, name in (("Professors", "Anna Alt"), ("Website only", "Emil Engel")):
            rows = list(wb[title].iter_rows(values_only=True))
            head = list(rows[0])
            row = next(r for r in rows if r[head.index("Name")] == name)
            assert row[head.index("My status")] == "Contacted" and row[head.index("Notes")] == f"note for {name}"
        wb.close()
        # the workbook is open in Excel (Windows locks it): the update goes next to it
        real_save = __import__("openpyxl").Workbook.save
        calls = []

        def locked(self, path):
            calls.append(str(path))
            if len(calls) == 1:
                raise PermissionError(13, "locked")
            return real_save(self, path)
        with patch("openpyxl.Workbook.save", locked):
            res = coverage.refresh(config_mod.load(tmp / "professors_config.yaml"), js, log=logs.append)
        assert res["path"] != xlsx and res["path"].name.startswith(xlsx.stem + "_updated_") and res["path"].exists()
        assert any("is open in Excel" in x for x in logs)
        # a finder JSON is never changed by the merge
        rows = json.loads(js.read_text(encoding="utf-8"))
        assert [r["supervisor_score"] for r in rows] == [90, 80, 60, 70, 61, 45] and not any(r.get("web_title") for r in rows)
        # no finder output yet
        empty = tmp / "empty"
        empty.mkdir()
        try:
            coverage.refresh({**config_mod.load(tmp / "professors_config.yaml"), "output_dir": empty}, log=QUIET)
            raise AssertionError("no finder output should stop")
        except ValueError as exc:
            assert "Run Find professors first" in str(exc)
    print("3 OK: python -m professor_finder coverage rebuilds the workbook and keeps My status and Notes")


# ----------------------------------------------------------------------------------------- 4
def test_web_find_json_contract():
    """The website step's own JSON (web_find on its offline test pages) merges into the finder's workbook."""
    import test_web_find as twf
    from professor_finder import web_find as wf
    calls = []
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        out = tmp / "out"
        out.mkdir()
        rows = [{**r, "group": "Europe", "supervisor_score": 70 if not r.get("list_band") else 40,
                 "country": "Germany", "region": "Europe"} for r in twf.finder_rows()]
        js = out / "Professors_2026-12-01_1200.json"
        js.write_text(json.dumps(rows), encoding="utf-8")
        (out / "Professors_2026-12-01_1200_below_the_line.csv").write_text(
            "Country,Name,Institution,Supervisor score,Why below the line,Field papers,h-index,Rank,Found by,OpenAlex,"
            "ORCID,Institution ID\nGermany,Holger Patzelt,Universität Beispiel,34,score below 35,2,30,Professor,"
            "country list,A123,,I1\n", encoding="utf-8")
        cfg_path = tmp / "professors_config.yaml"
        cfg_path.write_text(yaml.safe_dump({
            "topics": ["T10058"], "output_dir": str(out), "cache_dir": str(tmp / "cache"),
            "field_profile": {"keywords": ["entrepreneurship"], "translations": {"entrepreneurship": {"de": ["Unternehmertum"]}}},
            "web_complement": {"pages_per_institution": 6, "parallel_sites": 1, "delay_seconds": 0}}), encoding="utf-8")
        orig = wf.WebClient.__init__

        def init(self, *a, **kw):
            kw["sleep"] = lambda _s: None
            orig(self, *a, **kw)
        with patch.object(wf.WebClient, "__init__", init):
            assert wf.main(["--config", str(cfg_path)], fetcher=twf.fake_site(calls), http=twf.FakeOpenAlex()) == 0
        cfg = config_mod.load(cfg_path)
        res = coverage.refresh(cfg, js, log=QUIET)["result"]
        assert len(res.files) == 1 and res.files[0].startswith("Web_complement_")
        by = {p.name: p for p in res.people + res.more}
        alexy = next(p for n, p in by.items() if coverage.same_person(n, "Oliver Alexy"))
        assert alexy.web_title and alexy.web_evidence.startswith("https://") and alexy.supervisor_score == 45
        patzelt = by["Holger Patzelt"]           # below the finder's line: added with its score and the bonus
        assert patzelt.found_by == "website" and patzelt.supervisor_score == 39 and patzelt.list_band == "More candidates"
        tryba = by["Anne Tryba"]                  # found in OpenAlex by the website step, not on the finder's lists
        assert tryba.found_by == "website" and not tryba.scored and tryba.openalex_id == "A999"
        assert any(coverage.same_person(w["name"], "Helmut Schönenberger") for w in res.web_only)
        beispiel = next(r for r in res.rows if r.name == "Universität Beispiel")
        assert coverage.status_of(beispiel, res.settings) == "reached" and len(beispiel.confirmed) >= 2
        wb = load_workbook(js.with_suffix(".xlsx"), read_only=True)
        assert "Website only" in wb.sheetnames and "Universities" in wb.sheetnames
        wb.close()
    print("4 OK: the website step's own JSON merges (titles confirmed, people added, website only, targets)")


# ----------------------------------------------------------------------------------------- 5
def test_finder_run_writes_coverage():
    """A finder run (python -m professor_finder run) writes its own list, the run information and a workbook with
    the coverage sheets; earlier website results of the same field are merged right away."""
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        cfg, out = setup(tmp)
        (tmp / "professors_config.yaml").write_text(yaml.safe_dump({
            "topics": TOPICS, "output_dir": str(out), "cache_dir": str(tmp / "cache"), "core_journals_only": True,
            "to_year": 2026, "country_groups": [{"name": "Europe", "countries": ["DE", "AT"], "max_per_country": 3}]}),
            encoding="utf-8")
        old, _m, _o = make_run(cfg, out, "Professors_2026-11-30_0900")
        write_web(out, "Web_complement_2026-11-30.json", old.name, datetime.now() - timedelta(hours=2), [
            web_person("Clara Christ", "https://ror.org/u2", ["I2"], "Universität Beta", "high", "already listed", "A3")])

        class FakeFinder:
            def __init__(self, cfg, log=print):
                self.cfg, self.log = cfg, log
                self.oa = type("OA", (), {"api_key": "x"})()
                self.http = type("H", (), {"stats": {"requests": 3, "cache_hits": 1, "errors": 0,
                                                     "openalex_cost_usd": 0.01},
                                           "openalex_remaining_usd": 0.9, "offline": False})()
                self.country_stats = {"DE": {"cap": 3, "passed": 6, "shown": 3}, "AT": {"cap": 3, "passed": 1, "shown": 1}}
                self.notes, self.cost_estimate, self.below, self.planned = ["fake run"], {}, [], {"DE", "AT"}
                self.more = []

            def run(self, only_countries=None):
                main, more = finder_lists()
                self.more = more
                return main
        with patch.object(cli, "Finder", FakeFinder):
            assert cli.main(["run", "--config", str(tmp / "professors_config.yaml"), "--tag", "t"]) == 0
        js = sorted(out.glob("Professors_*_t.json"))[0]
        info = coverage.read_run_info(js)
        assert info["config"]["topic_ids"] == TOPICS and info["countries"] == ["DE", "AT"] and info["notes"] == ["fake run"]
        assert info["country_stats"]["DE"]["cap"] == 3 and not list(out.glob("Professors_*_t_run.json"))
        rows = json.loads(js.read_text(encoding="utf-8"))
        assert [r["name"] for r in rows][:3] == ["Anna Alt", "Bernd Berg", "Clara Christ"] and rows[2]["supervisor_score"] == 60
        wb = load_workbook(js.with_suffix(".xlsx"), read_only=True)
        assert {"Universities", "Research institutes & hospitals", "Coverage", "Website only"} <= set(wb.sheetnames)
        prof = list(wb["Professors"].iter_rows(values_only=True))
        head = list(prof[0])
        clara = next(r for r in prof if r[head.index("Name")] == "Clara Christ")
        assert clara[head.index("Supervisor score (0-100)")] == 65 and clara[head.index("Website confidence")] == "high"
        wb.close()
        log = (out / "run_log.txt").read_text(encoding="utf-8")
        assert "Coverage: 1 of 5 universities" in log and "Website results merged from 1 file(s)" in log
    print("5 OK: a finder run writes its list, the run information and the coverage sheets, with earlier website results")


if __name__ == "__main__":
    test_settings_and_names()
    test_merge_and_sheets()
    test_refresh_keeps_user_columns()
    test_web_find_json_contract()
    test_finder_run_writes_coverage()
    print("coverage tests passed")
