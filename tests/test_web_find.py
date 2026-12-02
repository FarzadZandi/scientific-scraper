"""Offline checks for the web complement (professor_finder.web_find). Every web request is faked.

The fixtures web_*.html copy the layout of real university and institute pages (checked 1 Dec 2026):
a team page with professors, researchers, visiting lecturers, administration and alumni; chair headings
with the name in brackets and an "Ehemalige" list; a Polish department list; an Italian page with one
heading per person; two group pages with tabs (WHU: group speaker, full, assistant, adjunct, apl., honorary and
retired professors, associate members) and a link list of chairs, and seminar guests; a Dutch
"Last, initials: title" directory with PhD candidates; an Austrian team list with assistants, a
praedoc, an office assistant and tutors; a French lab with a CNRS director, doctorants and an emeritus;
a news page and a job advert; a Dutch staff list split into two pages whose people link to their own pages
(title in the page header), a team page saved in a browser ("saved from url"). E-mail addresses and phone numbers in
them are made up.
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
            "Maître de conférences HDR": "Associate professor", "Directrice de recherche CNRS": "Director of research",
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
    # the same word means different ranks in different countries; ranks that cannot supervise are not kept
    per_country = [("docent", "NL", None), ("Docent", "BE", "Assistant professor"), ("Lecturer", "GB", "Assistant professor"),
                   ("Senior Lecturer", "GB", "Reader or senior lecturer"), ("Senior Lecturer", "AT", None),
                   ("Lektor", "DK", "Associate professor"), ("Lektor", "PL", None), ("Universitetslektor", "NO", None),
                   ("adiunkt", "PL", None), ("dr hab.", "PL", "Habilitated"), ("prof. UW", "PL", "Associate professor"),
                   ("Maître de conférences", "FR", None), ("Chargé de recherche CNRS", "FR", None),
                   ("Chargée de recherche, responsable d'équipe", "FR", "Group leader or PI"),
                   ("Professeur associé", "FR", None), ("Professeur associé", "CH", "Associate professor"),
                   ("Chargé de cours", "BE", "Associate professor"), ("Profesor asociado", "ES", None),
                   ("Profesor ayudante doctor", "ES", "Assistant professor"), ("Profesora titular", "ES", "Associate professor"),
                   ("Professora auxiliar", "PT", "Assistant professor"), ("Ricercatore a tempo determinato tipo B", "IT",
                   "Assistant professor"), ("RTD-A", "IT", None), ("Prof.ssa", "IT", "Professor"),
                   ("UD", "NL", "Assistant professor"), ("UHD", "NL", "Associate professor"), ("Universitair docent", "NL", "Assistant professor"),
                   ("Akademischer Oberrat", "DE", None), ("Vertretungsprofessur", "DE", None),
                   ("Førsteamanuensis", "NO", "Associate professor"), ("Yliopistonlehtori", "FI", "Associate professor"),
                   ("doc. PhDr.", "CZ", "Associate professor"), ("odborný asistent", "CZ", None),
                   ("Dr. Öğr. Üyesi", "TR", "Assistant professor"), ("Επίκουρος Καθηγητής", "GR", "Assistant professor"),
                   ("Senior Researcher, Head of Group", "DE", "Chair or head"),
                   ("Coordinator external relations, Assistant Professor Innovation Management", "NL", "Assistant professor"),
                   ("Secretary, Chair of Entrepreneurship", "DE", None), ("Research assistant to Professor Muster", "DE", None)]
    for text, cc, cls in per_country:
        d = wf.classify(text, cc, "University")
        assert (d == ("keep", cls)) if cls else (d is None or d[0] == "reject"), (text, cc, d)
    assert len(wf.RANK_TABLE) >= 12 and all(len(r) == 3 for r in wf.RANK_TABLE)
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
    assert got["Ulrike Ludwig"].unit == "Professur für die Geschichte der Frühen Neuzeit"     # her own heading
    assert got["Wolfgang Eric Wagner"].field_how == "own line"           # "Spätmittelalter": a compound counts
    assert got["Olaf Blaschke"].field_how == "page only"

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
                     "Serden Ozcan", "Sascha L. Schmidt", "Julian Enrik Schenkenhofer", "Dominik Schreyer"})
    # not the adjunct professors, the external lecturers and associate members (each a tab) or the seminar guests
    assert {h.unit for h in got.values()} == {"The Entrepreneurship & Innovation Group"}     # not a tab label
    assert got["Dries Faems"].field_how == "own line" and got["Julian Enrik Schenkenhofer"].field_how == "unit"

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
                                   "Institutes below target", "Worklist (your turn)", "Left out (other field)",
                                   "No field activity"], book.sheetnames
        readme = " ".join(str(r[0]) for r in book["Read me"].iter_rows(values_only=True))
        assert "finds people at some institutions; the worklist covers the rest" in readme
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
        key_col = wl.cell(row=1, column=head.index("Institution key") + 1).column_letter
        assert wl.column_dimensions[key_col].hidden
        assert rows[k][head.index("Why the tool stopped")].value and rows[k][head.index("What to do")].value
        papers = [r[head.index("Field papers")].value for r in rows]
        assert papers == sorted(papers, reverse=True), papers            # most field papers first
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
    assert b"professor_finder.web_find" in bat and b"--from-worklist" in bat and b"--from-saved" in bat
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
    assert {"Miriam Bird", "Joachim Henkel", "Melanie Richards"} <= ok, (ok, off)
    assert {"Christoph Ann", "Ali Sunyaev", "Chiara Manfletti", "Frank-Martin Belz"} <= off, (ok, off)
    assert "Oliver Alexy" in off           # "Innovation and Organization Design": a broad word alone is not the field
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


# ----------------------------------------------------------------------------------------- 8
VB = "https://www.uu.example"
CHALLENGE_URL = "https://www.aau.example/management/innovationsmanagement-entrepreneurship/team/"
CZ_TABLE = """<html><head><title>Katedra dějin středověku - Pracovníci</title></head><body><h1>Pracovníci</h1>
<table><tr><th>Funkce</th><th>Jméno</th></tr><tr><td>Profesor</td><td>Jan Novák</td></tr>
<tr><td>Odborný asistent</td><td>Petr Svoboda</td></tr><tr><td>Docentka</td><td>Eva Dvořáková</td></tr></table></body></html>"""
DL_PROFILE = """<html><head><title>Dr. David Napolitano - Universiteit Voorbeeld</title></head><body>
<h1>dr. mr. David Napolitano</h1><dl><dt>Position</dt><dd>Assistant Professor</dd><dt>Unit</dt><dd>Medieval History</dd></dl>
<p>Mail: d.napolitano@uu.example, phone +31 30 253 9911</p></body></html>"""
POSTDOC_PROFILE = """<html><head><title>Dr. Lola Digard</title></head><body><h1>Dr. Lola Digard</h1>
<div>Postdoc</div><div>Medieval History</div></body></html>"""


def fake_pasted_sites(calls: list):
    pages = {VB + "/robots.txt": "User-agent: *\nDisallow: /*?*ordering=\n",
             VB + "/en/research/medieval-history/staff": fixture("web_staff_uu_en.html"),
             VB + "/en/research/medieval-history/staff?page=2": fixture("web_staff_uu_en_p2.html"),
             VB + "/staff/ACvanRhijn": fixture("web_profile_uu_en.html"),
             VB + "/staff/DPHNapolitano": DL_PROFILE, VB + "/staff/LDigard": POSTDOC_PROFILE,
             VB + "/staff/MMostert": "<html><h1>Prof. dr. Marco Mostert</h1><div>Professor</div></html>",
             "https://www.aau.example/robots.txt": "User-agent: *\nCrawl-Delay: 4\nDisallow: /wp-admin/\n",
             CHALLENGE_URL: fixture("web_challenge.html"),
             "https://www.cuni.example/robots.txt": "User-agent: *\nDisallow:\n",
             "https://www.cuni.example/katedra/pracovnici": CZ_TABLE}

    def fetch(url):
        calls.append(url)
        v = pages.get(url)
        return (404, "", "text/html") if v is None else (200, v, "text/plain" if url.endswith(".txt") else "text/html")
    return fetch


def test_pasted_and_saved_pages():
    """The worklist path: pages you paste (profile headers, definition lists, tables, a list split into pages,
    the own pages of people listed without a title), a page behind a bot check, pages you saved in your browser
    (.html and .mhtml, no request made), a worklist workbook without the earlier JSON; and no e-mail address or
    phone number in any file the tool writes."""
    # titles in a profile header, a definition list and a table cell before the name
    nl = inst("Universiteit Voorbeeld", "NL", "uu.example")
    page = wf.parse_page(fixture("web_profile_uu_en.html"), VB + "/staff/ACvanRhijn")
    hits, _ = wf.extract_people(page, nl, MEDIEVAL, wf.people_regex("NL"), pasted=True)
    assert {(h.name, h.title_class, h.how, h.confidence) for h in hits} == {("Carine van Rhijn", "Associate professor",
                                                                             "profile header", "high")}, hits
    hits, _ = wf.extract_people(wf.parse_page(DL_PROFILE, VB + "/staff/DPHNapolitano"), nl, MEDIEVAL, wf.people_regex("NL"),
                                pasted=True)
    assert {(h.name, h.title_class) for h in hits} == {("David Napolitano", "Assistant professor")}, hits
    assert [n for *_, n in wf.find_names("Van Dijk, A.: Professor", wf.NAME_STOP)] == ["A. Van Dijk"]
    assert [n for *_, n in wf.find_names("dr. Carine van Rhijn", wf.NAME_STOP)] == ["Carine van Rhijn"]
    cz = inst("Univerzita Příklad", "CZ", "cuni.example")
    hits, _ = wf.extract_people(wf.parse_page(CZ_TABLE, "https://www.cuni.example/katedra/pracovnici"), cz, MEDIEVAL,
                                wf.people_regex("CZ"), pasted=True)
    assert {(h.name, h.title_class) for h in hits} == {("Jan Novák", "Professor"), ("Eva Dvořáková", "Associate professor")}, hits
    calls = []
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        out, cache = tmp / "out", tmp / "cache"
        out.mkdir()
        rows = [{"name": "Marco Mostert", "institution_id": "I77", "institution": "Universiteit Voorbeeld", "country_code": "NL",
                 "institution_homepage": VB, "institution_type": "University", "rank": "Professor",
                 "rank_source": "ORCID role title", "list_band": "", "openalex_id": "A77", "field_works": 40},
                {"name": "Erich Muster", "institution_id": "I88", "institution": "Universität Klagenbeispiel",
                 "country_code": "AT", "institution_homepage": "https://www.aau.example", "institution_type": "University",
                 "rank": "Likely professor (est.)", "rank_source": "Estimated", "list_band": "", "openalex_id": "A88",
                 "field_works": 12}]
        (out / "Professors_2026-12-01_1200.json").write_text(json.dumps(rows), encoding="utf-8")
        cfg_path = tmp / "professors_config.yaml"
        cfg_path.write_text(yaml.safe_dump({
            "topics": ["T10058"], "output_dir": str(out), "cache_dir": str(cache),
            "field_profile": {"keywords": ["medieval history", "innovation management"],
                              "translations": {"medieval history": {"cs": ["dějiny středověku"]},
                                               "innovation management": {"de": ["Innovationsmanagement"]}}},
            "web_complement": {"parallel_sites": 1, "delay_seconds": 0, "profile_pages": 10}}), encoding="utf-8")
        saved = tmp / "worklist" / "saved"
        saved.mkdir(parents=True)
        (saved / "aau_team.html").write_text(fixture("web_saved_aau.html"), encoding="utf-8")
        # a worklist the user filled in by hand: no JSON next to it; institutions by key, name or address
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "Worklist (your turn)"
        ws.append(["Country", "Institution", "Category", "Paste the right page address here", "Saved page file (Ctrl+S)",
                   "Checked on", "Institution key"])
        ws.append(["NL", "Universiteit Voorbeeld", "University", VB + "/en/research/medieval-history/staff", "", "2026-12-01",
                   "I77"])
        ws.append(["AT", "Universität Klagenbeispiel", "University", CHALLENGE_URL, "saved/aau_team.html", "2026-12-01", ""])
        ws.append(["CZ", "Univerzita Příklad", "University", "https://www.cuni.example/katedra/pracovnici", "", "2026-12-01", ""])
        ws.append(["DE", "Not filled in", "University", "", "", "", ""])
        wl_path = tmp / "worklist" / "my_worklist.xlsx"
        wb.save(wl_path)
        oa = FakeOpenAlex()
        orig = wf.WebClient.__init__

        def init(self, *a, **kw):
            kw["sleep"] = lambda s: None
            orig(self, *a, **kw)
        wf.WebClient.__init__ = init
        try:
            assert wf.main(["--config", str(cfg_path), "--from-worklist", str(wl_path)], fetcher=fake_pasted_sites(calls),
                           http=oa) == 0
        finally:
            wf.WebClient.__init__ = orig
        res = json.loads(sorted(out.glob("Web_complement_*_worklist*.json"))[-1].read_text(encoding="utf-8"))
        got = {p["name"]: p for p in res["people"]}
        # the JSON the merge step reads: its format, every field described, the field match per person
        assert res["format"] == "web_complement/2", res.get("format")
        assert all(set(p) <= set(res["fields"]) for p in res["people"])
        assert {p["field_match"] for p in res["people"]} <= {"own line", "unit", "page only"}
        assert got["Marco Mostert"]["field_match"] == "own line" and got["Jan Novák"]["field_match"] == FIELD_MATCH_NOVAK
        assert got["Jan Novák"]["unit"] == "Katedra dějin středověku - Pracovníci"    # "Pracovníci" (staff) is no unit
        assert {"Marco Mostert", "Carine van Rhijn", "David Napolitano", "Erich Muster", "Rita Beispiel", "Dietfried Probe",
                "Jan Novák", "Eva Dvořáková"} <= set(got), sorted(got)
        assert not {"Lola Digard", "Rutger Kramer", "Anna Beispielfrau", "Max Muster-Huber", "Petr Svoboda",
                    "Sabine Sekretär"} & set(got), sorted(got)
        assert got["Carine van Rhijn"]["how"].startswith("own page") and got["Carine van Rhijn"]["confidence"] == "high"
        assert got["David Napolitano"]["title_class"] == "Assistant professor"            # page 2 of the list
        assert got["Dietfried Probe"]["title_class"] == "Habilitated" and "saved page" in got["Erich Muster"]["how"]
        assert got["Erich Muster"]["evidence_url"] == CHALLENGE_URL                   # the address the page was saved from
        insts = {i["name"]: i for i in res["institutions"]}
        notes = " ".join(str(p) for p in insts["Universität Klagenbeispiel"]["pasted"])
        assert "Bot check" in notes and "Ctrl+S" in notes, notes
        assert sum(1 for c in calls if c == CHALLENGE_URL) == 1                       # never asked twice, never bypassed
        assert not any("aau_team" in c for c in calls)
        assert VB + "/en/research/medieval-history/staff?page=2" in calls and VB + "/staff/RKramer" in calls
        assert "Not filled in" not in insts
        # saved pages alone: a folder with an .mhtml file ("Webpage, single file"); no request at all
        import email.mime.multipart
        import email.mime.text
        msg = email.mime.multipart.MIMEMultipart("related")
        msg["Snapshot-Content-Location"] = CHALLENGE_URL
        part = email.mime.text.MIMEText(fixture("web_saved_aau.html").replace("Erich Muster", "Erika Musterfrau"), "html", "utf-8")
        part["Content-Location"] = CHALLENGE_URL
        msg.attach(part)
        folder = tmp / "saved_only"
        folder.mkdir()
        (folder / "Team.mhtml").write_bytes(msg.as_bytes())

        def no_request(url):
            raise AssertionError("a request for a saved page: " + url)
        assert wf.main(["--config", str(cfg_path), "--from-saved", str(folder), "--institution", "Universität Klagenbeispiel"],
                       fetcher=no_request, http=oa) == 0
        res2 = json.loads(sorted(out.glob("Web_complement_*_saved*.json"))[-1].read_text(encoding="utf-8"))
        assert {"Erika Musterfrau", "Rita Beispiel", "Dietfried Probe"} <= {p["name"] for p in res2["people"]}, res2["people"]
        assert {p["institution"] for p in res2["people"]} == {"Universität Klagenbeispiel"}
        # no e-mail address and no phone number anywhere in what the tool wrote (workbooks, JSON, logs, cache)
        import zipfile
        phone = re.compile(r"\+?\d{2,4}[ (]+\d{2,4}\)?[ ]\d{3,4}[ ]\d{3,4}")
        for f in list(out.rglob("*")) + list(cache.rglob("*")):
            if not f.is_file():
                continue
            if f.suffix == ".xlsx":
                with zipfile.ZipFile(f) as z:
                    text = " ".join(z.read(n).decode("utf-8", "ignore") for n in z.namelist() if n.endswith(".xml"))
            else:
                text = f.read_text(encoding="utf-8", errors="ignore")
            assert not EMAIL.search(text), (f.name, EMAIL.search(text).group(0))
            assert not phone.search(text), (f.name, phone.search(text).group(0))
            for number in ("2700 4711", "253 7788", "253 6644", "253 9911", "2700 4710"):
                assert number not in text, (f.name, number)
    print("8 OK: pasted pages (profile headers, definition lists, tables, next pages, own pages of untitled people), "
          "bot check reported, saved .html and .mhtml pages without requests, a hand-made worklist, no e-mail or phone "
          "number in any output")


# ----------------------------------------------------------------------------------------- 9
FIELD_MATCH_NOVAK = "page only"     # "dějin středověku" on the page, "dějiny středověku" in the field's terms
LEITUNG = """<html><head><title>Team | Innovation und Technologiemanagement</title></head><body><h1>Team</h1>
<h2>Leitung</h2><p>Univ.-Prof. MMag. Dr. Rita Muster</p><p>Dr. Hans Beispiel</p>
<h2>Wissenschaftliche Mitarbeiter*innen</h2><p>Mag. Eva Probe</p><p>Assoc.-Prof. Mag.a Dr.in Lisa Probst</p>
</body></html>"""
RUG_BLOCKS = """<html><head><title>Innovation management &amp; Strategy - University of Groningen</title></head><body>
<h1>Employees</h1>
<div class="rug-layout__item"><a href="/staff/d.speldekamp/">Speldekamp, D., PhD</a> <br>Coordinator external relations FEB
Career Services &amp; Corporate Relations, Assistant Professor Innovation Management &amp; Strategy</div>
<div class="rug-layout__item"><a href="/staff/i.estrada.vaquero/">Estrada Vaquero, prof. dr. I.</a> <br>Aletta Jacobs
Professor Collaboration Strategy; Director MSc BA - Business Administration</div>
<div class="rug-layout__item"><a href="/staff/x.example/">Example, X.Y., MSc</a> <br>PhD candidate Innovation Management</div>
</body></html>"""
WU = "https://www.wu.example"
WU_TEAM = """<html><head><title>Team - Institute for Entrepreneurship and Innovation</title></head><body><h1>Team</h1>
<ul><li>Univ.Prof. Dr. Nikolaus Muster, Professor of Entrepreneurship</li>
<li><a href="/en/people/beispiel/">Dorothea Beispiel</a></li></ul></body></html>"""
WU_OWN = """<html><head><title>Dorothea Beispiel</title></head><body><h1>Dorothea Beispiel</h1><div>Assistant Professor</div>
<div>Entrepreneurship and Innovation</div></body></html>"""


def fake_slow_site(calls: list):
    """Pages that give no answer at first (timeout): two answer on the second try, one never does."""
    answers = {WU + "/en/entrep/team": [0, 200], WU + "/en/people/beispiel/": [0, 200], WU + "/en/fb/team": [0, 0]}
    pages = {WU + "/robots.txt": "User-agent: *\nDisallow:\n", WU + "/en/entrep/team": WU_TEAM,
             WU + "/en/people/beispiel/": WU_OWN}

    def fetch(url):
        calls.append(url)
        if url in answers and (answers[url].pop(0) if answers[url] else 0) == 0:
            return wf.Resp(0, url, "", "", "network error: ReadTimeout")
        v = pages.get(url)
        return (404, "", "text/html") if v is None else (200, v, "text/plain" if url.endswith(".txt") else "text/html")
    return fetch


def test_close_fixes():
    """HQ's last checks (2 Dec 2026): chair names in a link list, tabs with honorary and retired professors, the
    leadership heading, Austrian degrees, the page's character set, e-mail links hidden in attributes, full names
    for initials, the field match, pages that do not answer."""
    import base64
    # a link list of chairs ("Chair of Organizational Behavior" over "Chair of Strategic Management") is not a person;
    # honorary, retired and associated members (tabs) are not kept; a tab label is not the unit
    got, _, _ = people("web_group_whu_mgmt_en.html", "https://www.whu.edu/en/faculty-research/management-group/", "DE",
                       MGMT, "WHU – Otto Beisheim School of Management", "whu.edu")
    same_names(got, {"Lukas Löhlein", "Fabiola Gerpott", "Yuval Kalish", "Ayse Karaevli", "Jane Lê", "Miriam Müthel",
                     "Marko Reimer", "Pisitta Vongswasdi", "Anna Gründerin", "Roman Briker", "Saskia Opitz"})
    assert {h.unit for h in got.values()} == {"The Management Group"}
    assert (got["Anna Gründerin"].field_how, got["Fabiola Gerpott"].field_how) == ("own line", "page only")
    raw = fixture("web_group_whu_mgmt_en.html")
    assert "data-mailto-token" in raw and "data-cfemail" in raw and "email-protection#" in raw
    s = wf.scrub(raw)
    assert "data-mailto" not in s and "cfemail" not in s and "email-protection#" not in s
    # under "Leitung": the person's own title counts (Austrian degrees read)
    page = wf.parse_page(LEITUNG, "https://www.aau.example/management/innovation-technologiemanagement/team/")
    hits, _ = wf.extract_people(page, inst("Universität Klagenbeispiel", "AT", "aau.example"), MGMT, wf.people_regex("AT"),
                                pasted=True)
    got = {h.name: h for h in hits}
    assert set(got) == {"Rita Muster", "Hans Beispiel", "Lisa Probst"}, sorted(got)
    assert (got["Rita Muster"].title_class, got["Rita Muster"].title) == ("Professor", "Univ.-Prof. MMag. Dr.")
    assert got["Hans Beispiel"].title_class == wf.RM_CLASS and not got["Hans Beispiel"].field_ok   # a head without
    # a professor title or a research group of their own: listed as a research manager, not kept (HQ, 2 Dec 02:00)
    assert got["Lisa Probst"].title_class == "Associate professor"
    # Groningen's directory: "Last, F., PhD" and the position on the next line; one person per block
    page = wf.parse_page(RUG_BLOCKS, "https://www.rug.nl/staff/departments/11310?lang=en")
    hits, _ = wf.extract_people(page, inst("University of Groningen", "NL", "rug.nl"), wf.FieldTerms.build(
        ["innovation management"], []), wf.people_regex("NL"), pasted=True)
    got = {h.name: h for h in hits}
    assert {(n, h.title_class) for n, h in got.items()} == {("D. Speldekamp", "Assistant professor"),
                                                           ("I. Estrada Vaquero", "Professor")}, got
    assert {h.unit for h in hits} == {"Innovation management & Strategy - University of Groningen"}
    # initials on the page: the full name from the finder's lists or OpenAlex, the page's form kept
    rug = inst("University of Groningen", "NL", "rug.nl")
    ps = [wf.Person(name="A. Boonstra", institution=rug, finder_row={"name": "Albert Boonstra"}),
          wf.Person(name="D. J. Langley", institution=rug, openalex_name="David J. Langley"),
          wf.Person(name="I. Estrada Vaquero", institution=rug, below_row={"name": "Isabel Estrada"}),
          wf.Person(name="M. Braun", institution=rug, finder_row={"name": "Anna Braun"})]
    wf.Runner._full_names(ps)
    assert [(p.name, p.name_on_page) for p in ps] == [("Albert Boonstra", "A. Boonstra"), ("David J. Langley", "D. J. Langley"),
                                                    ("Isabel Estrada", "I. Estrada Vaquero"), ("M. Braun", "")]
    # the page's character set: the server names none, the page says UTF-8 ("Grünbart", not "GrÃ¼nbart")
    body = '<html><head><meta charset="utf-8"></head><body>Prof. Dr. Michael Grünbart</body></html>'.encode("utf-8")
    assert "Grünbart" in wf.decode_body(body, "text/html") and "Grünbart" in wf.decode_body(body, "")
    assert "Grünbart" in wf.decode_body(body.replace(b'<meta charset="utf-8">', b""), "text/html")
    assert "Grünbart" in wf.decode_body("Prof. Dr. Michael Grünbart".encode("cp1252"), "text/html")
    assert wf.fix_mojibake("Michael GrÃ¼nbart, MÃ¼nster") == "Michael Grünbart, Münster"
    assert wf.fix_mojibake("Grünbart, Žižek") == "Grünbart, Žižek"
    # a page stored by an older version: read repaired; the e-mail links hidden in it leave the cache file
    hidden = base64.b64encode(b'<a href="mailto:m.gruenbart@uni.example">Mail</a>').decode()
    with tempfile.TemporaryDirectory() as tmp:
        client = wf.WebClient(Path(tmp), "test", offline=True, sleep=lambda s: None)
        url = "https://www.uni-muenster.example/lehrstuehle.html"
        p = client._cache_path(url)
        p.parent.mkdir(parents=True)
        p.write_text(json.dumps({"url": url, "final_url": url, "fetched": 0, "status": 200, "ctype": "text/html",
                                 "text": '<p>Prof. Dr. Michael GrÃ¼nbart <a data-mailto-token="pdlowr-pjuxhqedwCxql" '
                                         'href="#">Mail</a><span data-encoded="' + hidden + '"></span></p>'}),
                     encoding="utf-8")
        r = client.get(url)
        assert r.status == 200 and "Grünbart" in r.text and "mailto" not in r.text and hidden not in r.text, r.text
        stored = p.read_text(encoding="utf-8")
        assert "data-mailto-token" not in stored and hidden not in stored
    # a pasted page without an answer: once more after the other pages, then on the worklist ("No answer, try
    # again") with the institution's addresses filled in; an own page without an answer: once more
    calls = []
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        out = tmp / "out"
        out.mkdir()
        (out / "Professors_2026-12-01_1200.json").write_text(json.dumps([]), encoding="utf-8")
        cfg_path = tmp / "professors_config.yaml"
        cfg_path.write_text(yaml.safe_dump({
            "topics": ["T10058"], "output_dir": str(out), "cache_dir": str(tmp / "cache"),
            "field_profile": {"keywords": ["entrepreneurship"], "translations": {}},
            "web_complement": {"parallel_sites": 1, "delay_seconds": 0, "profile_pages": 10}}), encoding="utf-8")
        from openpyxl import Workbook
        wb = Workbook()
        ws = wb.active
        ws.title = "Worklist (your turn)"
        ws.append(["Country", "Institution", "Category", "Paste the right page address here", "Saved page file (Ctrl+S)"])
        ws.append(["AT", "Wirtschaftsuniversität Musterstadt", "University", WU + "/en/entrep/team\n" + WU + "/en/fb/team", ""])
        wl_path = tmp / "worklist.xlsx"
        wb.save(wl_path)
        orig = wf.WebClient.__init__

        def init(self, *a, **kw):
            kw["sleep"] = lambda s: None
            orig(self, *a, **kw)
        wf.WebClient.__init__ = init
        try:
            assert wf.main(["--config", str(cfg_path), "--from-worklist", str(wl_path)], fetcher=fake_slow_site(calls),
                           http=FakeOpenAlex()) == 0
        finally:
            wf.WebClient.__init__ = orig
        team, fb, own = WU + "/en/entrep/team", WU + "/en/fb/team", WU + "/en/people/beispiel/"
        assert calls.count(team) == 2 and calls.count(fb) == 2 and calls.count(own) == 2, calls
        assert calls.index(team) < calls.index(fb) < len(calls) - 1 - calls[::-1].index(team)    # after the other page
        res = json.loads(sorted(out.glob("Web_complement_*_worklist*.json"))[-1].read_text(encoding="utf-8"))
        assert {"Nikolaus Muster", "Dorothea Beispiel"} <= {p["name"] for p in res["people"]}, res["people"]
        wu = next(i for i in res["institutions"] if i["name"] == "Wirtschaftsuniversität Musterstadt")
        assert wu["retry_urls"] == [fb] and wu["reason_code"] == "noanswer", wu
        wb = load_workbook(sorted(out.glob("Web_complement_*_worklist*.xlsx"))[-1], read_only=True)
        rows = list(wb["Worklist (your turn)"].iter_rows(values_only=True))
        wb.close()
        head = list(rows[0])
        row = next(r for r in rows[1:] if r[head.index("Institution")] == "Wirtschaftsuniversität Musterstadt")
        assert str(row[head.index("Why the tool stopped")]).startswith("No answer, try again"), row
        assert set(str(row[head.index("Paste the right page address here")]).split()) == {team, fb}, row
    print("9 OK: link lists of chairs, tabs with honorary and retired professors, leadership headings, Austrian degrees, "
          "character sets, e-mail links hidden in attributes, full names for initials, field match, pages without an answer")


# ----------------------------------------------------------------------------------------- 10
EVENT = """<html><head><title>Innovation in Health Sciences 2023</title></head><body><h1>Innovation in Health Sciences</h1>
<h2>Day 2 – Friday, 3 November 2023</h2><p>08:30-09:00 Coffee</p>
<p>09:00-10:30 Session III – Cardiology: Prof. Dr. Gemma Beispiel – Novel targets</p>
<p>10:30-11:00 Coffee break</p><p>11:00-12:30 Session IV – Prof. Dr. Paul Probe – Entrepreneurship in health</p></body></html>"""
HOURS = """<html><head><title>Team &amp; contact - Startup Center</title></head><body><h1>Team</h1>
<p>Office hours: Mon 09:00-12:00, Tue 09:00-12:00, Wed 13:00-15:00</p>
<p>Jun.-Prof. Dr. Theresa Muster, Entrepreneurship</p></body></html>"""
FELLOWS = """<html><head><title>Staff - Policy and Entrepreneurship</title></head><body><h1>Staff</h1>
<h2>Head of department</h2><p>Prof. Dr. Ralf Lehner, Entrepreneurship policy</p>
<h2>Research Fellows</h2><p>Prof. Dr. Emma Gast</p><p>Dr. Sybille Hinz</p></body></html>"""
DIRECTORY = "<html><head><title>Members of the research area</title></head><body><h1>Members of the research area</h1>" + \
    "<h2>Entrepreneurship and innovation management</h2>" + "".join(
        f"<p>Prof. Dr. Name{chr(65 + k)} Person{chr(65 + k)}</p>" for k in range(22)) + "</body></html>"


def test_unseen_rules():
    """HQ's check of the first run on institutions never tuned on (2 Dec, 120 institutions in DE, AT, CH, NL):
    broad field words, heads of hubs and business units, press, event, governance and service pages, words that
    are not names, one person at two institutes of one organisation, a department of another field."""
    ft = wf.FieldTerms.build(["entrepreneurship", "family business", "innovation management", "Innovationsmanagement",
                              "Unternehmertum"],
                             ["strategy", "Strategie", "Innovation", "Digital Transformation", "Economic Development",
                              "Sustainable Development", "Strategic Management"], ["strategy", "Strategie"])
    yes = ["Institute for Digital Transformation and Strategy", "Chair of Technology and Innovation Management",
           "Lehrstuhl für Innovationsmanagement", "Unternehmerisches Handeln", "Family-Business Research"]
    no = ["Team Health Innovation", "Strategy & Transformation Management", "Health Innovation, Management of care",
          "Economic Development and Sustainable Development", "Kooperationen mit Unternehmen",
          "Kommission Forschung und Innovation", "Strategic Interactions"]
    for t in yes + no:
        assert ft.any_hit(t)[0] == (t in yes), t
    # a head counts for a research unit only (a professor title, a research group, an institute of a university)
    heads = [("Head, BIS Innovation Hub", "Research institute", False),
             ("Head of Strategy / Deputy Head, Innovation Hub", "Research institute", False),
             ("Stellvertretende Direktorin, zuständig für Forschung", "Research institute", False),
             ("Leiterin Forschungsbereich Responsible Research and Innovation", "Research institute", False),
             ("Leiter Team Mobility Transformation", "Research institute", False),
             ("Leiter des Geschäftsfelds Industrieller Wandel", "Research institute", False),
             ("Leiter der Abteilung Innovations- und Wissensökonomie", "Research institute", False),
             ("Head of Digital Innovation School", "Research institute", False),
             ("Director a.i.", "University", False),
             ("Head of the Research Group Governance and Finance", "Research institute", True),
             ("Head of institute", "University", True),
             ("FH-Prof. DI Dr. Head of Research / Head of Institute for Digital Transformation", "University", True)]
    for text, cat, ok in heads:
        assert wf.head_counts(text, cat) == ok, text
    # press, event, governance, member-list, service and contact pages are not read for people
    kinds = [("https://www.iao.fraunhofer.de/de/presseservice/themen/arbeitswelten.html", "<title>Expertin</title>", "news"),
             ("https://uni.example/en/organization-and-management/university-management/",
              "<title>University management | Uni</title>", "governance"),
             ("https://www.snf.example/de/seite/ueberuns/organisation/delegiertenversammlung",
              "<title>Delegiertenversammlung</title>", "governance"),
             ("https://www.uni.example/de/forschungsbereiche/modelling/mitglieder.html", "<title>Mitgliederverzeichnis</title>",
              "member list"),
             ("https://www.hok.example/service/unternehmen", "<title>Services für Unternehmen</title>", "service or contact"),
             ("https://www.uni.example/kontakt/", "<title>Kontakt</title>", "service or contact"),
             ("https://lbg.example/hsmeeting2023/", EVENT, "events"),
             ("https://uni.example/en/research/startup-center/team-contact/", HOURS, "")]
    for url, html, kind in kinds:
        assert wf.page_kind(wf.parse_page(html if "<html" in html else f"<html><head>{html}</head><body><p>x</p></body></html>",
                                          url)) == kind, (url, wf.page_kind(wf.parse_page(html, url)))
    # not names; a nickname, a verb, a role word, the family name first
    assert wf.find_names("Overzicht Onderzoek Onze kennis Ons team", wf.NAME_STOP) == []
    assert [n for *_, n in wf.find_names("Ask Diederik P. de Boer", wf.NAME_STOP)] == ["Diederik P. de Boer"]
    assert [n for *_, n in wf.find_names("Dr. Bernhard Truffer Gruppenleiter, Gruppe: ITD", wf.NAME_STOP)] == ["Bernhard Truffer"]
    assert [n for *_, n in wf.find_names("Obenaus-Emler Robert", wf.NAME_STOP)] == ["Robert Obenaus-Emler"]
    assert [n for *_, n in wf.find_names("Juniorprofessor Karam Jo, Ph.D.", wf.NAME_STOP)] == ["Karam Jo"]
    assert wf.find_names("Cirus E-Mail", wf.NAME_STOP) == []
    # research fellows (professors elsewhere) are not this institute's; a head without a professor title is listed
    page = wf.parse_page(FELLOWS, "https://www.isi.example.de/staff.html")
    i = inst("Institut Beispiel", "DE", "isi.example.de", category="Research institute")
    hits, _ = wf.extract_people(page, i, ft, wf.people_regex("DE"))
    assert {h.name for h in hits} == {"Ralf Lehner"}, hits
    # a member list of a research area: a heading alone does not make 22 people the field's
    hits, _ = wf.extract_people(wf.parse_page(DIRECTORY, "https://www.uni.example/members.html"), inst("Uni", "DE", "uni.example"),
                                ft, wf.people_regex("DE"))
    assert len(hits) == 22 and not any(h.field_ok for h in hits)
    # one organisation, many institutes on one domain: a page counts only on the institute's own host
    isi = wf.Inst(key="isi", name="Fraunhofer ISI", country="DE", category="Research institute", domains=["fraunhofer.de"],
                  homepage="https://www.isi.fraunhofer.de/")
    fit = wf.Inst(key="fit", name="Fraunhofer FIT", country="DE", category="Research institute", domains=["fraunhofer.de"])
    insts = {"isi": isi, "fit": fit}

    def person(name, inst_, url, cls="Professor"):
        h = wf.Hit(name=name, title="Prof. Dr.", title_class=cls, confidence="high", unit="", url=url,
                   institution_key=inst_.key, field_terms=[], how="before", field_how="own line")
        return wf.Person(name=name, institution=inst_, hits=[h])
    central = "https://www.fraunhofer.de/en/institutes/institutes-and-research-establishments-in-germany.html"
    ps = [person("Gunnar Grün", isi, central), person("Gunnar Grün", fit, central),
          person("Knut Blind", isi, "https://www.isi.fraunhofer.de/de/mitarbeiter.html"),
          person("Rita Leiterin", isi, "https://www.isi.fraunhofer.de/de/team.html", wf.RM_CLASS)]
    runner = wf.Runner.__new__(wf.Runner)
    runner.log = lambda m: None
    kept = runner._field_filter(runner._one_institution(ps, insts))
    assert [p.name for p in kept] == ["Knut Blind"], kept
    why = {(p.name, p.institution.key): getattr(p, "left_out_why", "") for p in runner.dropped}
    assert why[("Rita Leiterin", "isi")] == wf.RM_CLASS and "another institution" in why[("Gunnar Grün", "fit")]
    # the field goes into the JSON; an institution an earlier run for the same field read is not read again
    cfg = {"topic_ids": ["T10058", "T11843"], "field_profile": {"keywords": ["entrepreneurship", "family business"]}}
    sig = wf.field_signature(cfg)
    assert sig["topic_ids"] == ["T10058", "T11843"] and sig["keywords"] == ["entrepreneurship", "family business"]
    with tempfile.TemporaryDirectory() as tmp:
        (Path(tmp) / "Web_complement_2026-12-02.json").write_text(json.dumps({"field": sig, "people": [], "institutions": [
            {"key": "done", "read": True, "pages_read": 12, "retry_urls": [], "reason_code": "few"},
            {"key": "timeout", "read": True, "pages_read": 3, "retry_urls": ["https://x.example/"], "reason_code": "noanswer"},
            {"key": "notread", "read": False, "pages_read": 0}]}), encoding="utf-8")
        assert set(wf.done_elsewhere(Path(tmp), sig, 7)) == {"done"}
        assert wf.done_elsewhere(Path(tmp), wf.field_signature({"topic_ids": ["T1"]}), 7) == {}
    print("10 OK: broad field words, heads of research units only, press, event, governance and service pages, "
          "names, research fellows, a department of another field, one institute per page, the field in the JSON, "
          "institutions read before")


if __name__ == "__main__":
    test_text_rules()
    test_pages()
    test_crawl()
    test_full_run_and_worklist()
    test_institutions_from_database_rows()
    test_bat_file()
    test_precision_rules()
    test_pasted_and_saved_pages()
    test_close_fixes()
    test_unseen_rules()
    print("web complement tests passed")
