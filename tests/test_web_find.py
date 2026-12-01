"""Offline checks for the web complement (professor_finder.web_find). Every web request is faked.

The fixtures web_*.html copy the layout of real university and institute pages (checked 1 Dec 2026):
a team page with professors, researchers, visiting lecturers, administration and alumni; chair headings
with the name in brackets and an "Ehemalige" list; a Polish department list; an Italian page with one
heading per person; a group page with tabs, adjunct and honorary members and seminar guests; a Dutch
"Last, initials: title" directory with PhD candidates; an Austrian team list with assistants, a
praedoc, an office assistant and tutors; a French lab with a CNRS director, doctorants and an emeritus;
a news page and a job advert. E-mail addresses and phone numbers in them are made up.
"""
import json
import re
import sys
import tempfile
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

import yaml
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "Professors"))
from professor_finder import web_find as wf  # noqa: E402

FIX = Path(__file__).resolve().parent / "fixtures"
EMAIL = re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+")
MGMT = wf.FieldTerms.build(["entrepreneurship", "family business", "innovation management", "Unternehmertum",
                            "Familienunternehmen", "ondernemerschap"], ["strategy"])
MEDIEVAL = wf.FieldTerms.build(["medieval history", "Mittelaltergeschichte", "storia medievale", "historia średniowiecza",
                                "geschiedenis van de middeleeuwen", "histoire médiévale"], [])


def fixture(name):
    return (FIX / name).read_text(encoding="utf-8")


def inst(name, cc, domain, category="University", key="k"):
    i = wf.Inst(key=key, name=name, country=cc, category=category, domains=[domain])
    i.stop_words = {t for t in re.findall(r"[^\W\d_]+", wf.fold(name)) if len(t) >= 3}
    return i


def people(fn, url, cc, terms, name, domain, category="University"):
    page = wf.parse_page(fixture(fn), url)
    hits, entries = wf.extract_people(page, inst(name, cc, domain, category), terms, wf.people_regex(cc))
    return {h.name: h for h in hits}, entries, page


def same_names(got: dict, expected: set):
    missing = {e for e in expected if not any(wf.same_person(e, g) for g in got)}
    extra = {g for g in got if not any(wf.same_person(e, g) for e in expected)}
    assert not missing and not extra, f"missing {sorted(missing)}, not expected {sorted(extra)}"


# ----------------------------------------------------------------------------------------- 1
def test_text_rules():
    s = wf.scrub('<a href="mailto:jane.doe@uni.example.de">jane.doe@uni.example.de</a> j.doe (at) uni.example.de '
                 'Tel. +49 (89) 289 25180, 089 289-25181, room 2.03, 2019-2023, ISBN 978')
    assert "@" not in s and "(at)" not in s and "25180" not in s and "25181" not in s, s
    assert "2019-2023" in s and "2.03" in s
    assert wf.reg_domain("www.ie.mgt.tum.de") == "tum.de" and wf.reg_domain("historia.uw.edu.pl") == "uw.edu.pl"
    assert wf.reg_domain("www.ox.ac.uk") == "ox.ac.uk"
    keep = {"Prof. Dr.": "Professor", "Univ. Prof. Dr.": "Professor", "Assoc. Prof. Dr.": "Associate professor",
            "Ass.Prof. Dr.": "Assistant professor", "Jun.-Prof. Dr.": "Junior professor",
            "dr hab., prof. ucz.": "Associate professor", "dr hab.": "Habilitated", "PD Dr.": "Habilitated",
            "Professoressa ordinaria": "Professor", "Professore associato": "Associate professor",
            "Universitair hoofddocent": "Associate professor", "Hoogleraar": "Professor",
            "Maître de conférences": "Associate professor", "Directrice de recherche CNRS": "Director of research",
            "Head of Institute for Family Business": "Chair or head", "Research group leader": "Group leader or PI",
            "Principal Investigator": "Group leader or PI", "Reader in Economic History": "Reader or senior lecturer",
            "Chefarzt der Klinik für Kardiologie": "Chair or head", "Senior assistant professor (fixed-term)":
            "Assistant professor", "Catedrático de Universidad": "Professor"}
    for text, cls in keep.items():
        assert wf.classify(text, "DE") == ("keep", cls), (text, wf.classify(text, "DE"))
    for text in ["Postdoctoral researcher", "PhD Candidate", "Doktorand", "Wissenschaftlicher Mitarbeiter",
                 "Research Assistant", "Lecturer", "Office Assistant", "Univ.-Ass. Dr.", "Tutor", "dottoranda",
                 "Visiting Professor", "Professor Emeritus", "Honorarprofessor", "Adjunct Professor",
                 "Guest professor", "Team assistant of Prof. Muster", "Managing Director", "Sekretariat",
                 "Lehrbeauftragter", "Former member", "Prof. em. Dr."]:
        d = wf.classify(text, "DE")
        assert d and d[0] == "reject", (text, d)
    assert wf.classify("Docent", "SE") == ("keep", "Associate professor")
    assert wf.classify("docent", "NL") is None
    assert wf.classify("Director", "FR", "Research institute") == ("keep", "Chair or head")
    assert wf.classify("Director", "FR", "University") is None
    assert wf.same_person("Isabell M. Welpe", "Isabell Welpe") and wf.same_person("P. M. M. de Faria", "Pedro de Faria")
    assert wf.same_person("Reinhard Prügl", "Reinhard Pruegl") and wf.same_person("S. Asad", "Sara Asad")
    assert not wf.same_person("Anna Braun", "Manuel Braun") and not wf.same_person("A. Braun", "M. Braun")
    assert wf.find_names("Professur für die Geschichte (Prof. Dr. Jan Keupp)", wf.NAME_STOP)[-1][2] == "Jan Keupp"
    assert [n for *_, n in wf.find_names("Faria, P.M.M. de, Prof: Professor", wf.NAME_STOP)] == ["P. M. M. de Faria"]
    assert wf.find_names('Professor of "Entrepreneurial Behavior"', wf.NAME_STOP) == []
    ok, labels = MEDIEVAL.relevant("Zakład Historii Średniowiecznej")
    assert ok and labels == ["historia średniowiecza"], labels
    assert MEDIEVAL.relevant("Abteilungen und Professuren für Mittelalterliche Geschichte")[0]
    assert not MEDIEVAL.relevant("Institut für Chemie")[0]
    assert not MGMT.relevant("Our strategy 2030")[0]                  # one supporting term is not enough
    print("1 OK: scrubbing, title rules, names, field terms")


# ----------------------------------------------------------------------------------------- 2
def test_pages():
    got, n, page = people("web_team_tum_de.html", "https://www.ie.mgt.tum.de/en/ent/team/", "DE", MGMT,
                          "Technical University of Munich", "tum.de")
    same_names(got, {"Oliver Alexy", "Nicola Breugst", "Hana Milanov", "Holger Patzelt", "Helmut Schönenberger",
                     "Anne Tryba"})
    assert all(h.confidence == "high" for h in got.values()) and n >= 20      # researchers, alumni ... seen, not kept
    assert "@" not in page.text and "25180" not in page.text

    got, _, _ = people("web_lehrstuehle_muenster_de.html", "https://www.uni-muenster.de/Geschichte/histsem/institut/"
                       "lehrstuehle/lehrstuehle.html", "DE", MEDIEVAL, "University of Münster", "uni-muenster.de")
    same_names(got, {"Ralf Gleser", "Michael Grünbart", "Wolfram Drews", "Ulla Kypta", "Jan Keupp",
                     "Wolfgang Eric Wagner", "Ulrike Ludwig", "Olaf Blaschke", "Sarah Albiez-Wieck", "Thilo Albers",
                     "Felix Brahm", "Carla Meyer-Schlenkrich"})           # nobody from "Ehemalige / Emeriti"
    assert got["Thilo Albers"].title_class == "Junior professor" and got["Felix Brahm"].title_class == "Habilitated"
    assert "Mittelalter" in got["Wolfram Drews"].unit

    got, _, _ = people("web_zaklad_uw_pl.html", "https://historia.uw.edu.pl/department/historii-sredniowiecznej/", "PL",
                       MEDIEVAL, "University of Warsaw", "uw.edu.pl")
    same_names(got, {"Grzegorz Myśliwski", "Piotr Okniński", "Grzegorz Pac", "Marcin Pauk", "Aneta Pieniądz"})

    got, _, _ = people("web_medieval_unibo_it.html", "https://disci.unibo.it/en/research/research-areas/medieval-history",
                       "IT", MEDIEVAL, "University of Bologna", "unibo.it")
    same_names(got, {"Caterina Bori", "Irene Bueno", "Antonella Campanini", "Marco Cavalazzi", "Enrico Cirelli",
                     "Maria Elena Cortese", "Pietro Delcorno", "Tommaso Duranti", "Tiziana Lazzari", "Riccardo Parmeggiani",
                     "Laura Pasquini", "Berardo Pio", "Francesca Roversi Monaco", "Giacomo Vignodelli"})
    assert got["Tiziana Lazzari"].how == "next line" and got["Tiziana Lazzari"].title == "Full Professor"

    got, _, _ = people("web_group_whu_en.html", "https://www.whu.edu/en/faculty-research/entrepreneurship-and-innovation-group/",
                       "DE", MGMT, "WHU – Otto Beisheim School of Management", "whu.edu")
    same_names(got, {"Dries Faems", "Holger Ernst", "Christoph Hienerth", "Nadine Kammerlander", "Priscilla Kraft",
                     "Serden Ozcan", "Sascha L. Schmidt", "Malte Brettel", "Franz W. Kellermanns",
                     "Julian Enrik Schenkenhofer", "Dominik Schreyer"})     # not adjunct, honorary or seminar guests

    got, _, _ = people("web_department_rug_nl.html", "https://www.rug.nl/staff/departments/11310?lang=en", "NL",
                       wf.FieldTerms.build(["innovation management"], []), "University of Groningen", "rug.nl")
    same_names(got, {"S. Asad", "A. Ayvazyan", "H. J. M. Bastiaansen", "O. Belousova", "E. W. Berghout",
                     "W. G. Biemans", "A. Boonstra", "M. J. Brand", "T. L. J. Broekhuizen",
                     "S. M. Dos Santos Fernandes Costa", "J. Duijsters", "I. Estrada Vaquero", "A. Fakha",
                     "P. M. M. de Faria", "M. L. Hage", "M. Hanisch", "P. M. Infantes Sanchez"})

    got, _, _ = people("web_team_wu_at.html", "https://www.wu.ac.at/en/fb/team", "AT", MGMT,
                       "WU Vienna University of Economics and Business", "wu.ac.at")
    same_names(got, {"Reinhard Prügl", "Alexander Kessler", "Julia Süss-Reyes"})

    got, _, _ = people("web_labo_fr.html", "https://www.cihm.example.fr/membres/", "FR", MEDIEVAL,
                       "Centre d'histoire médiévale", "example.fr", category="Research institute")
    same_names(got, {"Marie Lefebvre-Dupont", "Claire Moreau", "Paul Durand"})

    for fn, kind in (("web_news_de.html", "news"), ("web_job_de.html", "job advert")):
        page = wf.parse_page(fixture(fn), "https://www.uni.example.de/lehrstuhl/" + fn)
        assert wf.page_kind(page) == kind, (fn, wf.page_kind(page))
    print("2 OK: people pages in German, English, Polish, Italian, Dutch, French; news and job adverts skipped")


# ----------------------------------------------------------------------------------------- 3
SITE = "https://www.uni-example.de"
ROBOTS = "User-agent: *\nDisallow: /intern/\nCrawl-delay: 3\nSitemap: https://www.uni-example.de/sitemap.xml\n"
HOME = """<html><head><title>Universität Beispiel</title></head><body>
<nav><a href="/fakultaeten/">Fakultäten</a> <a href="/intern/personal/">Team (intern)</a> <a href="/news/">News</a>
<a href="https://www.google.com/search?q=professor">Search</a> <a href="mailto:info@uni-example.de">Mail</a></nav>
<p>Willkommen. Strategie 2030.</p></body></html>"""
FAK = """<html><head><title>Fakultäten</title></head><body><ul>
<li><a href="/wirtschaft/entrepreneurship/">Lehrstuhl für Entrepreneurship</a></li>
<li><a href="/chemie/team/">Chemie: Team</a></li></ul></body></html>"""
CHEM = """<html><head><title>Team - Chemie</title></head><body><h1>Team</h1><ul>
<li>Prof. Dr. Karl Kolben, Professor für Organische Chemie</li></ul></body></html>"""
INTERN = "<html><body><h1>Team</h1><p>Prof. Dr. Secret Person, Professor of Entrepreneurship</p></body></html>"
SITEMAP = f"""<?xml version="1.0"?><urlset><url><loc>{SITE}/wirtschaft/entrepreneurship/team/</loc></url>
<url><loc>{SITE}/news/2026/03/preis/</loc></url><url><loc>{SITE}/chemie/team/</loc></url>
<url><loc>https://other-site.example.com/team/</loc></url></urlset>"""
INST_ROBOTS = "User-agent: *\nDisallow:\n"
INST_HOME = "<html><head><title>Institut Beispiel</title></head><body><p>Physik.</p></body></html>"
INST_DIRECTORS = """<html><head><title>Direktorium - Institut Beispiel</title></head><body><h1>Direktorium</h1>
<p>Prof. Dr. Maria Muster, Direktorin des Instituts</p><p>Dr. Paul Probe, Postdoc</p></body></html>"""


def fake_site(calls: list):
    team = fixture("web_team_tum_de.html")
    pages = {SITE + "/robots.txt": ROBOTS, SITE + "/": HOME, SITE + "/sitemap.xml": SITEMAP, SITE + "/fakultaeten/": FAK,
             SITE + "/wirtschaft/entrepreneurship/": "<html><head><title>Lehrstuhl für Entrepreneurship</title></head>"
                                                      "<body><a href='team/'>Team</a></body></html>",
             SITE + "/wirtschaft/entrepreneurship/team/": team, SITE + "/chemie/team/": CHEM,
             SITE + "/intern/personal/": INTERN, SITE + "/news/": "<html><body>News</body></html>",
             "https://www.institute-example.org/robots.txt": INST_ROBOTS,
             "https://www.institute-example.org/": INST_HOME,
             "https://www.institute-example.org/people/directors.html": INST_DIRECTORS,
             "https://www.blocked-example.org/robots.txt": (503, "busy"),
             "https://blocked-example.org/robots.txt": (503, "busy")}

    def fetch(url):
        calls.append(url)
        host = urlsplit(url).hostname or ""
        assert not any(b in host for b in ("google.", "bing.", "duckduckgo.", "scholar.")), f"search engine requested: {url}"
        v = pages.get(url)
        if v is None:
            return 404, ""
        return v if isinstance(v, tuple) else (200, v, "text/xml" if url.endswith(".xml") else "text/html")
    return fetch


def test_crawl():
    calls, sleeps = [], []
    with tempfile.TemporaryDirectory() as tmp:
        client = wf.WebClient(Path(tmp) / "pages", "test", delay=2, fetcher=fake_site(calls), sleep=sleeps.append)
        uni = inst("Universität Beispiel", "DE", "uni-example.de")
        res = wf.crawl_institution(uni, client, MGMT, dict(wf.DEFAULTS), budget=6)
        names = {h.name for h in res.hits}
        assert {"Oliver Alexy", "Holger Patzelt"} <= names, names
        assert "Karl Kolben" not in names                          # chemistry: no field terms on the page
        assert not any("/intern/" in c for c in calls), calls         # robots.txt
        assert not any("/news/" in c for c in calls)                 # news pages are never followed
        assert not any("other-site.example.com" in c for c in calls)
        read = [p for p in res.pages if p[1] != "not read"]
        assert len(read) <= 6, read
        assert sleeps and min(sleeps) > 0 and max(sleeps) <= 3.01      # crawl-delay 3 s (2 s minimum)
        for f in (Path(tmp) / "pages").rglob("*.json"):
            assert not EMAIL.search(f.read_text(encoding="utf-8")), f   # the cache holds no e-mail address
        blocked = inst("Blocked Institute", "DE", "blocked-example.org", "Research institute")
        res = wf.crawl_institution(blocked, client, MGMT, dict(wf.DEFAULTS), budget=5)
        assert not res.hits and any("robots.txt not readable" in n for n in res.notes), res.notes
    print("3 OK: crawl follows people and unit links, respects robots.txt and the delay, skips news and other sites")


# ----------------------------------------------------------------------------------------- 4
class FakeOpenAlex:
    def __init__(self):
        self.stats = {"openalex_cost_usd": 0.0, "requests": 0}
        self.queries = []

    def get_json(self, url, params=None, **kw):
        assert "api.openalex.org/authors" in url
        self.queries.append(params["search"])
        self.stats["openalex_cost_usd"] += 0.001
        if params["search"] == "Anne Tryba":
            return {"results": [{"id": "https://openalex.org/A999", "display_name": "Anne Tryba", "works_count": 7}]}
        return {"results": []}


def finder_rows():
    def row(name, inst_id, inst_name, home, rank, src, band="", cc="DE"):
        return {"name": name, "institution_id": inst_id, "institution": inst_name, "institution_homepage": home,
                "institution_type": "University" if "Univ" in inst_name else "Research institute", "country_code": cc,
                "rank": rank, "rank_source": src, "list_band": band, "openalex_id": "A" + str(abs(hash(name)) % 10**6),
                "scholar_url": "https://scholar.google.com/citations?user=abc" if name == "Oliver T. Alexy" else "",
                "scholar_source": "Wikidata" if name == "Oliver T. Alexy" else "Search link", "website": home}
    return [row("Nicola Breugst", "I1", "Universität Beispiel", SITE, "Professor", "ORCID role title"),
            row("Oliver T. Alexy", "I1", "Universität Beispiel", SITE, "Likely professor (est.)",
                "Estimated from publication record", band="More candidates"),
            row("Ada Lovelace", "I2", "Universität Zwei", "https://www.zwei-example.de", "Professor", "ORCID role title"),
            row("Alan Turing", "I2", "Universität Zwei", "https://www.zwei-example.de", "Professor", "ORCID role title"),
            row("Erwin Schrödinger", "I3", "Institut Beispiel", "https://www.institute-example.org",
                "Likely professor (est.)", "Estimated from publication record"),
            row("Lise Meitner", "I4", "Blocked Institute", "https://www.blocked-example.org",
                "Likely professor (est.)", "Estimated from publication record")]


def test_full_run_and_worklist():
    calls = []
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        out = tmp / "out"
        out.mkdir()
        (out / "Professors_2026-12-01_1200.json").write_text(json.dumps(finder_rows()), encoding="utf-8")
        (out / "Professors_2026-12-01_1200_below_the_line.csv").write_text(
            "Country,Name,Institution,Supervisor score,Why below the line,Field papers,h-index,Rank,Found by,OpenAlex,"
            "ORCID,Institution ID\nGermany,Holger Patzelt,Universität Beispiel,34,score below 35,2,30,Professor,"
            "country list,A123,,I1\n", encoding="utf-8")
        cfg_path = tmp / "professors_config.yaml"
        cfg_path.write_text(yaml.safe_dump({
            "topics": ["T10058"], "output_dir": str(out), "cache_dir": str(tmp / "cache"),
            "field_profile": {"keywords": ["entrepreneurship"], "translations": {"entrepreneurship": {"de": ["Unternehmertum"]}}},
            "web_complement": {"pages_per_institution": 6, "parallel_sites": 1, "delay_seconds": 0}}), encoding="utf-8")
        oa = FakeOpenAlex()
        sleeps = []
        orig = wf.WebClient.__init__

        def init(self, *a, **kw):
            kw["sleep"] = sleeps.append
            orig(self, *a, **kw)
        wf.WebClient.__init__ = init
        try:
            assert wf.main(["--config", str(cfg_path)], fetcher=fake_site(calls), http=oa) == 0
        finally:
            wf.WebClient.__init__ = orig
        xlsx = sorted(out.glob("Web_complement_*.xlsx"))[-1]
        data = json.loads(xlsx.with_suffix(".json").read_text(encoding="utf-8"))
        book = load_workbook(xlsx)
        assert book.sheetnames == ["Read me", "New people", "Confirmed titles", "Universities below target",
                                   "Institutes below target", "Worklist (your turn)", "No field activity"], book.sheetnames
        by = {p["name"]: p for p in data["people"]}
        assert by["Oliver Alexy"]["outcome"] == "already listed" and by["Oliver Alexy"]["list_band"] == "More candidates"
        assert by["Oliver Alexy"]["scholar_source"].startswith("profile")
        assert by["Holger Patzelt"]["outcome"] == "in OpenAlex, not listed" and "score below 35" in by["Holger Patzelt"]["reason"]
        assert by["Anne Tryba"]["outcome"] == "in OpenAlex, not listed" and by["Anne Tryba"]["openalex_id"] == "A999"
        assert by["Helmut Schönenberger"]["outcome"] == "not in OpenAlex"
        assert "Holger Patzelt" not in oa.queries and "Nicola Breugst" not in oa.queries   # known people cost nothing
        assert not any("zwei-example.de" in c for c in calls)           # at target: not read
        assert not any("institute-example.org/people/" in c for c in calls)
        assert min(sleeps) >= 1.9                                  # never faster than 2 s per site
        unis = [[c.value for c in r] for r in book["Universities below target"].iter_rows(min_row=2)]
        beispiel = next(r for r in unis if r[1] == "Universität Beispiel")
        assert beispiel[6] == 1 and beispiel[7] >= 2 and beispiel[9] == "reached after the web step", beispiel
        inst_rows = [[c.value for c in r] for r in book["Institutes below target"].iter_rows(min_row=2)]
        assert {r[1] for r in inst_rows} == {"Institut Beispiel", "Blocked Institute"}, inst_rows
        wl = book["Worklist (your turn)"]
        head = [c.value for c in wl[1]]
        rows = [[c for c in r] for r in wl.iter_rows(min_row=2)]
        names = [r[1].value for r in rows]
        assert "Institut Beispiel" in names and "Blocked Institute" in names
        k = names.index("Institut Beispiel")
        assert "site:institute-example.org" in rows[k][head.index("Search used")].value
        assert rows[k][head.index("Search on Google")].hyperlink.target.startswith("https://www.google.com/search?q=site%3A")
        assert wl.column_dimensions["L"].hidden
        for f in list(out.rglob("*")) + list((tmp / "cache").rglob("*.json")):
            if f.suffix in (".json", ".txt", ".csv"):
                assert not EMAIL.search(f.read_text(encoding="utf-8")), f
        for ws in book.worksheets:
            for r in ws.iter_rows(values_only=True):
                assert not any(isinstance(v, str) and EMAIL.search(v) for v in r), r
        # the user pastes the people page of the institute and runs --from-worklist
        rows[k][head.index("Paste the right page address here")].value = \
            "https://www.institute-example.org/people/directors.html"
        book.save(xlsx)
        n_before = len(calls)
        assert wf.main(["--config", str(cfg_path), "--from-worklist", str(xlsx)], fetcher=fake_site(calls), http=oa) == 0
        assert calls[n_before:] and all("institute-example.org" in c for c in calls[n_before:]), calls[n_before:]
        wl2 = sorted(out.glob("Web_complement_*_worklist*.json"))[-1]
        d2 = json.loads(wl2.read_text(encoding="utf-8"))
        got = {p["name"]: p for p in d2["people"]}
        assert "Maria Muster" in got and got["Maria Muster"]["title_class"] == "Professor", list(got)
        assert "Paul Probe" not in got and "Holger Patzelt" in got     # earlier people are kept in the new file
    print("4 OK: full run (targets, matching, OpenAlex only for unknown people, sheets, no e-mail) and --from-worklist")


# ----------------------------------------------------------------------------------------- 5
def test_institutions_from_database_rows():
    cfg = {"cache_dir": tempfile.gettempdir() + "/wf_none", "topic_ids": [], "output_dir": "."}
    db_rows = {"DE": [
        {"org_id": "R1", "ror_id": "https://ror.org/1", "name": "Universität Eins", "types": "education", "domains": "eins.de",
         "works": 40, "openalex_ids": "I10", "category": "university"},
        {"org_id": "R2", "ror_id": "https://ror.org/2", "name": "Klinikum Zwei", "types": "healthcare", "domains": "klinikum-zwei.de",
         "works": 3, "openalex_ids": "I20"},
        {"ror_id": "https://ror.org/3", "name": "Leibniz-Institut Drei", "types": "nonprofit, facility", "domains": "drei.de",
         "works": 0, "openalex_ids": ""}]}
    rows = [{"name": "X Y", "institution_id": "I10", "institution": "Universität Eins", "country_code": "DE",
             "rank": "Professor", "rank_source": "ORCID role title"}]
    insts, notes = wf.build_institutions(cfg, dict(wf.DEFAULTS), rows, ["DE"], db_rows=db_rows)
    assert insts["R1"].category == "University" and insts["R1"].category_source == "institution database category"
    assert insts["R2"].category == "Hospital" and insts["R2"].active and "ROR type" in insts["R2"].category_source
    assert insts["https://ror.org/3"].category == "Research institute" and not insts["https://ror.org/3"].active
    assert len(insts["R1"].confirmed) == 1 and any("category column" in n for n in notes) is False
    insts2, notes2 = wf.build_institutions(cfg, dict(wf.DEFAULTS), rows, ["DE"],
                                           db_rows={"DE": [{k: v for k, v in r.items()
                                                                                                if k != "category"}
                                                           for r in db_rows["DE"]]})
    assert any("category column" in n for n in notes2)
    print("5 OK: universities, hospitals and institutes from the database; activity from field works")


def test_bat_file():
    bat = (ROOT / "Professors" / "find_on_websites.bat").read_bytes()
    assert b"\r\n" in bat and bat.count(b"\n") == bat.count(b"\r\n"), "find_on_websites.bat needs CRLF line endings"
    assert b"professor_finder.web_find" in bat and b"--from-worklist" in bat
    print("6 OK: find_on_websites.bat")


# ----------------------------------------------------------------------------------------- 7
def test_precision_rules():
    """HQ's live check (1 Dec): chair or course names taken for people, off-field people on a department page,
    a challenge page answered with HTTP 200, script-built staff lists."""
    tum = inst("Technical University of Munich", "DE", "tum.de")
    mgmt = wf.FieldTerms.build(["entrepreneurship", "family business", "innovation management"], ["strategy", "innovation"])
    tum.known = ["Holger Patzelt", "Nicola Breugst", "Melanie Richards", "Joachim Henkel", "Christoph Ann",
                 "Hanna Hottenrott", "Andreas Pondorfer", "Klaus Menrad"]
    page = wf.parse_page(fixture("web_thesis_tum_de.html"), "https://www.mgt.tum.de/campuses/munich/student-thesis")
    hits, _ = wf.extract_people(page, tum, mgmt, wf.people_regex("DE"))
    got = {h.name: h for h in hits}
    assert not ({"Big Data", "Decision Making", "Value Chain", "Value Chain Analytics", "Sustainable Economic Policy",
                 "Intellectual Property Law", "Biogenic Resources"} & set(got)), sorted(got)
    assert {"Holger Patzelt", "Nicola Breugst", "Melanie Richards", "Joachim Henkel"} <= set(got), sorted(got)
    assert got["Holger Patzelt"].field_ok and got["Holger Patzelt"].note.startswith("family name completed")
    assert not got["Christoph Ann"].field_ok and not got["Andreas Pondorfer"].field_ok      # their own chair is not the field
    assert "Unknownname" not in " ".join(got)                       # not in the finder's lists: no full name, not kept
    page = wf.parse_page(fixture("web_department_tum_de.html"),
                         "https://www.mgt.tum.de/faculty-research/academic-departments/innovation-entrepreneurship")
    hits, _ = wf.extract_people(page, tum, mgmt, wf.people_regex("DE"))
    ok = {h.name for h in hits if h.field_ok}
    off = {h.name for h in hits if not h.field_ok}
    assert {"Oliver Alexy", "Miriam Bird", "Joachim Henkel", "Melanie Richards"} <= ok, (ok, off)
    assert {"Christoph Ann", "Ali Sunyaev", "Chiara Manfletti", "Frank-Martin Belz"} <= off, (ok, off)
    assert "Klaus Muster" not in ok | off and "Thomas F. Hofmann" not in ok | off      # honorary; a quotation
    # people only the page names, outside the field, are left out; the finder's own people stay (OpenAlex papers)
    runner = wf.Runner.__new__(wf.Runner)
    runner.log = lambda m: None
    persons = wf.merge_hits(hits, {tum.key: tum})
    for p in persons:
        if p.name == "Frank-Martin Belz":
            p.finder_row = {"name": "Frank-Martin Belz", "list_band": "More candidates"}
    kept = {p.name for p in runner._field_filter(persons)}
    assert "Frank-Martin Belz" in kept and "Chiara Manfletti" not in kept and "Christoph Ann" not in kept, kept
    # a challenge page with HTTP 200 is bot protection; a script-built list is reported, not read
    calls = []
    pages = {"https://www.aau.example/robots.txt": (200, "User-agent: *\nDisallow:\n"),
             "https://www.aau.example/": (200, fixture("web_challenge.html")),
             "https://www.uu.example/robots.txt": (200, "User-agent: *\nDisallow:\n"),
             "https://www.uu.example/": (200, '<html><body><a href="/staff/">Staff</a> <a href="/medewerkers/">Medewerkers</a>'
                                               ' entrepreneurship</body></html>'),
             "https://www.uu.example/staff/": (200, fixture("web_script_list.html")),
             "https://www.uu.example/medewerkers/": (200, fixture("web_script_list.html"))}

    def fetch(url):
        calls.append(url)
        v = pages.get(url, (404, ""))
        return v[0], v[1], "text/html"
    with tempfile.TemporaryDirectory() as tmp:
        client = wf.WebClient(Path(tmp), "test", fetcher=fetch, sleep=lambda s: None)
        res = wf.crawl_institution(inst("Klagenfurt", "AT", "aau.example"), client, MGMT, dict(wf.DEFAULTS), budget=5)
        assert any("bot protection" in n for n in res.notes) and not res.hits, res.notes
        assert sum(1 for c in calls if "aau.example" in c and not c.endswith("robots.txt")) <= 2   # stops at once
        res = wf.crawl_institution(inst("Utrecht", "NL", "uu.example"), client, MGMT, dict(wf.DEFAULTS), budget=5)
        assert res.js_pages == 2, res.pages
    got, _, _ = people("web_cards_uw_en.html", "https://historia.uw.edu.pl/en/department/medieval-history/", "PL",
                       MEDIEVAL, "University of Warsaw", "uw.edu.pl")
    same_names(got, {"Konrad Bobiatyński", "Grzegorz Pac", "Piotr Okniński"})     # title on the line before the name
    assert all(h.field_ok for h in got.values()) and got["Piotr Okniński"].title_class == "Habilitated"
    print("7 OK: chair names, family names in brackets, own-field rule, challenge pages, script-built lists, "
          "title before the name")


if __name__ == "__main__":
    test_text_rules()
    test_pages()
    test_crawl()
    test_full_run_and_worklist()
    test_institutions_from_database_rows()
    test_bat_file()
    test_precision_rules()
    print("web complement tests passed")
