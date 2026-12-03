import re, sys, json, tempfile, shutil
from datetime import date
from pathlib import Path
HERE = Path(__file__).resolve().parent
ROOT = HERE.parent / "Positions websites"
FX = HERE / "fixtures"
sys.path.insert(0, str(ROOT))
from position_scraper.robots import Robots
from position_scraper.profile import Profile, find_deadline, parse_date, classify, detect_language
from position_scraper.models import Position
from position_scraper.adapters.euraxess import parse_list, list_url
from position_scraper.jsonld import job_postings, normalize
from position_scraper import registry, runner, excel_out
from position_scraper.http import Http

# robots
eu = Robots("User-agent: *\nDisallow: /admin/\nDisallow: /*?\nAllow: /jobs\nDisallow: */api/*\n")
assert eu.allowed("https://euraxess.ec.europa.eu/jobs/search?f%5B0%5D=x", "PhDPositionScraper/1.0")
assert not eu.allowed("https://euraxess.ec.europa.eu/admin/x", "PhDPositionScraper/1.0")
assert not eu.allowed("https://euraxess.ec.europa.eu/search?x=1", "PhDPositionScraper/1.0")
ap = Robots("User-agent: *\nAllow: /\nUser-agent: ClaudeBot\nDisallow: /\nUser-agent: GPTBot\nDisallow: /\n")
assert ap.allowed("https://academicpositions.com/ad/x", "PhDPositionScraper/1.0 (personal academic job search)")
assert not ap.allowed("https://academicpositions.com/ad/x", "Mozilla/5.0 (compatible; ClaudeBot/1.0)")
print("robots ok")

# dates
assert parse_date("15 January 2027") == date(2027, 1, 15)
assert parse_date("15.01.2027") == date(2027, 1, 15)
assert parse_date("6. januar 2027") == date(2027, 1, 6)
assert find_deadline("Application deadline: 15 January 2027. Start 1 March") == date(2027, 1, 15)
assert find_deadline("Bewerbungsfrist: 15.01.2027") == date(2027, 1, 15)
assert find_deadline("Søknadsfrist: 6. januar 2027") == date(2027, 1, 6)
assert find_deadline("Sista ansökningsdag: 15 januari 2027.") == date(2027, 1, 15)
print("dates ok")

prof = Profile(FX / "management_profile.yaml")
def P(title, desc="", **kw):
    p = Position(source_id="t", source_name="T", title=title, url="https://x/" + title[:20], description=desc, **kw)
    return prof.evaluate(p)
cases = [
 ("PhD Research Scholar positions - Department of Strategy and Management", "", True),
 ("Stipendiat i innovasjon, ledelse og markedsføring", "", True),
 ("PhD Candidate in Experimental Microfluidics and Flotation", "Department of Chemical Engineering", False),
 ("Postdoctoral fellow in entrepreneurship", "", False),
 ("Full Professor of Entrepreneurship (1.0 FTE)", "", False),
 ("Promotion Manager - Aktionsplanung & -steuerung (m/w/d)", "Betriebswirt/in", False),
 ("Wissenschaftliche/r Mitarbeiter/in (m/w/d) am Lehrstuhl für Entrepreneurship und Familienunternehmen", "", True),
 ("Doktorand i Företagsekonomi", "doktorandprojekt inom företagsekonomi med fokus på ledning och organisation", True),
 ("Fully funded PhD position in Strategy and Entrepreneurship", "", True),
 ("PhD position: Digital transformation of SMEs", "Fluent German (C1) is required.", True),
]
for t, d, exp in cases:
    p = P(t, d)
    print(f"{p.position_type:22s} {p.score:5.1f} keep={prof.keep(p)!s:5} flags={p.flags} | {t[:60]}")
    assert prof.keep(p) == exp, t
p = P("PhD position: Digital transformation of SMEs", "Fluent German (C1) is required.")
assert "German required" in p.flags
p = P("Stipendiat i samfunnsvitenskap", "Stillingen krever at søker kan norsk. Subject to export control regulations (eksportkontroll).")
assert any("Export" in f for f in p.flags), p.flags
print("profile ok")

# Minimal examples of EURAXESS list markup.
eu_page = "".join(
    f'<article class="ecl-content-item"><h3><a href="/jobs/{i}">Doctoral researcher {i}</a></h3>'
    '<div class="ecl-content-block__primary-meta-item">Example University</div>'
    '<div class="ecl-content-block__primary-meta-item">Posted on: 20.11.2026</div>'
    '<div class="id-Work-Locations">Work locations: Number of offers: 1, Germany, Berlin, 10115</div>'
    '<div class="id-Application-Deadline">Application Deadline: 15.01.2027</div>'
    '<div class="id-Researcher-Profile">Researcher Profile: First Stage Researcher</div></article>'
    for i in range(10)
)
rows = parse_list(eu_page)
print(len(rows), rows[0]["title"][:50], "|", rows[0]["employer"], "|", rows[0]["country"], "|", rows[0]["city"], "|", rows[0]["deadline"], "|", rows[0]["posted"], "|", rows[0]["profile"])
assert len(rows) == 10 and all(r["url"].startswith("https://euraxess.ec.europa.eu/jobs/") for r in rows)
assert all(r["country"] for r in rows)
assert rows[0]["city"] == "Berlin" and rows[0]["deadline"] == date(2027, 1, 15)
print(list_url({"positions": "php_positions", "countries": ["Germany"]}, 2))

# JSON-LD
j = normalize(job_postings((FX / "ap_ad_rsm.html").read_text(encoding="utf-8"))[0])
assert j["title"].startswith("Fully funded") and j["deadline"] == date(2027, 1, 15) and j["employer"] == "Erasmus University Rotterdam"
j2 = normalize(job_postings((FX / "at_ad.html").read_text(encoding="utf-8"))[0])
assert j2["country"] == "NL" and j2["city"] == "Rotterdam", j2
print("jsonld ok")


# position types: staff and postdoc ads that mention PhDs must not count as PhD posts
from position_scraper.profile import classify
from position_scraper.models import Position as _P
def _c(t, d=""): return classify(_P("x", "x", t, "u", description=d))
assert _c("Academic Advisor to the Stockholm School of Economics", "support students across our BSc, MSc, and PhD programs.") == "Other"
assert _c("Research assistant in empirical trade economics", "temporary five-month contract") == "Research assistant/associate"
assert _c("Research Assistant (m/f/d)", "You will have the opportunity to pursue a PhD.") == "WiMi (PhD possible)"
assert _c("Vikarierande universitetsadjunkt i reglerteknik", "bestående av doktorander, postdoktorer") == "Faculty"
assert _c("Postdoktor i allmän rättslära") == "Postdoc"
assert _c("Graduate position", "This PhD position is funded for four years.") == "PhD (from text)"
print("classify ok")

# the same ad on two sites with differently written employers is merged
from position_scraper.dedup import dedupe
_a = Position("jobtech_platsbanken", "Platsbanken", "Doktorand inom Organisatoriska implikationer av artificiell intelligens",
              "https://arbetsformedlingen.se/x", employer="Kungliga Tekniska Hogskolan", country="Sweden")
_b = Position("varbi_universities", "Varbi", "Doktorand inom Organisatoriska implikationer av artificiell intelligens",
              "https://kth.varbi.com/y", employer="KTH Royal Institute of Technology", country="Sweden",
              deadline=date(2027, 1, 4))
_c = Position("x", "X", "PhD in Economics", "https://u1", employer="Lancaster University", country="United Kingdom")
_d = Position("y", "Y", "PhD in Economics", "https://u2", employer="Bocconi University", country="Italy")
_out = dedupe([_a, _b, _c, _d], {"jobtech_platsbanken": "jobtech", "varbi_universities": "rss"})
assert len(_out) == 3 and _out[0].deadline == date(2027, 1, 4), [(p.title, p.employer) for p in _out]
print("dedupe ok")

# Full run with a fake HTTP layer
class FakeHttp(Http):
    def get(self, url, params=None, headers=None, max_age_hours=12, check_robots=True, retries=3):
        from urllib.parse import urlencode
        if params: url = url + ("&" if "?" in url else "?") + urlencode(params, doseq=True)
        self.stats["requests"] += 1
        if "euraxess.ec.europa.eu/jobs/search" in url:
            return (200, eu_page, url) if "page=" not in url else (200, "<html></html>", url)
        if "euraxess.ec.europa.eu/jobs/" in url:
            return 200, "<html><main><dl><dt>Languages</dt><dd>ENGLISH</dd><dt>Level</dt><dd>Excellent</dd></dl>Offer Description text</main></html>", url
        if "publicapi.jobbnorge.no" in url:
            return 200, (FX / "jobbnorge.json").read_text(encoding="utf-8"), url
        if "jobsearch.api.jobtechdev.se" in url:
            return 200, (FX / "jobtech.json").read_text(encoding="utf-8"), url
        assert "arbeitsagentur.de" not in url, "AfA must stay manual-only"
        if "varbi.com" in url:
            return (200, (FX / "varbi_lu.xml").read_text(encoding="utf-8"), url) if "lu.varbi" in url else (404, "", url)
        if "jobportal.ku.dk" in url:
            return 404, "", url
        if "academicpositions.com/jobs/position/phd" in url:
            return (200, (FX / "ap_list.html").read_text(encoding="utf-8"), url) if "page=1" in url else (200, "<html></html>", url)
        if "academicpositions.com/ad/rsm" in url:
            return 200, (FX / "ap_ad_rsm.html").read_text(encoding="utf-8"), url
        if "academictransfer.com/en/jobs/?q=" in url:
            return 200, '<a href="/en/jobs/365352/fully-funded-phd-position-in-strategy-and-entrepreneurship-at-rsm/">Fully funded PhD position in Strategy and Entrepreneurship at RSM</a>', url
        if "academictransfer.com/en/jobs/365352" in url:
            return 200, (FX / "at_ad.html").read_text(encoding="utf-8"), url
        if url == "https://jobs.ethz.ch/":
            return 200, ('<li class="job-ad__item__wrapper">'
                         '<a class="job-ad__item__link" href="/job/view/example">'
                         '<h3 class="job-ad__item__title">Doctoral Position in Technology Transfer</h3>'
                         '<div class="job-ad__item__company">ETH Zurich</div></a></li>'), url
        if "jobs.ac.uk/sitemap.xml" in url:
            slugs = ["DTS675/phd-studentship-understanding-digital-adoption-through-entrepreneurial-ecosystems",
                     "DTS722/lecturer-in-pharmacy-practice", "DTS724/doctoral-studentship",
                     "DTS725/phd-scholarship", "DTK395/phd-in-business-administration-and-management",
                     "DTS723/phd-in-entrepreneurship"]
            links = "".join(f"<url><loc>https://www.jobs.ac.uk/job/{slug}</loc></url>" for slug in slugs)
            return 200, f"<urlset>{links}</urlset>", url
        if "jobs.ac.uk/job/DTS722" in url:
            raise AssertionError("A lecturer title should not use the generic PhD allowance")
        if "jobs.ac.uk/job/DTS724" in url:
            return 200, '<script type="application/ld+json">{"@type":"JobPosting","title":"Doctoral Studentship","description":"The project studies entrepreneurship and family businesses.","jobLocation":{"address":{"addressCountry":"GB"}}}</script>', url
        if "jobs.ac.uk/job/DTS725" in url:
            return 200, '<script type="application/ld+json">{"@type":"JobPosting","title":"PhD Scholarship","description":"The project studies experimental chemistry.","jobLocation":{"address":{"addressCountry":"GB"}}}</script>', url
        if "jobs.ac.uk/job/DTS723" in url:
            return 200, '<script type="application/ld+json">{"@type":"JobPosting","title":"PhD in Entrepreneurship","description":"Includes a visit to Berlin.","jobLocation":{"address":{"addressCountry":"US","addressRegion":"California"}}}</script>', url
        if "jobs.ac.uk/job/DTK395" in url:
            return 200, '<script type="application/ld+json">{"@type":"JobPosting","title":"PhD in Business Administration and Management","description":"Doctoral programme in entrepreneurship and strategy.","hiringOrganization":{"name":"Bocconi University"},"jobLocation":[{"@type":"Place","address":{"@type":"PostalAddress","addressRegion":"Europe","addressCountry":"United Kingdom"}}],"validThrough":"2027-01-18"}</script>', url
        if "jobs.ac.uk/job/DTS675" in url:
            return 200, '<script type="application/ld+json">{"@type":"JobPosting","title":"PhD Studentship: Understanding Digital Adoption Through Entrepreneurial Ecosystems","description":"Loughborough Business School","hiringOrganization":{"name":"Loughborough University"},"jobLocation":{"address":{"addressLocality":"Loughborough","addressCountry":"GB"}},"validThrough":"2027-02-27"}</script>', url
        if "academics.de" in url:
            self.stats["blocked"] += 1
            self.last_block = "www.academics.de refuses automated access (bot protection, HTTP 403)"
            raise Blocked(self.last_block)
        return 404, "", url

from position_scraper.http import Blocked
import position_scraper.runner as R
orig = R.Http
R.Http = FakeHttp
tmp = Path(tempfile.mkdtemp())
settings = {"cache_dir": str(tmp / "cache"), "request_delay_seconds": 0, "max_details_per_source": 20,
            "country_scope": "europe"}
sources = registry.load_sources(ROOT / "sources.yaml")
by_id = {s["id"]: s for s in sources}
assert by_id["euraxess"]["adapter"] == "link_only" and by_id["academicpositions"]["adapter"] == "link_only"
assert by_id["ba_jobsuche"]["adapter"] == "link_only"
assert "{query}" in by_id["ba_jobsuche"]["search_url"]
assert by_id["euraxess"].get("why_not") and by_id["academicpositions"].get("why_not")
assert len(by_id["varbi_universities"]["params"]["subdomains"]) == 13
# the AP reader still works when a site allows it: switch it on here to test merging across sites
by_id["academicpositions"]["adapter"] = "jsonld_listing"
positions, status, stats = runner.run(sources, prof, settings, tmp, log=lambda m: None)
worldwide, _, _ = runner.run(sources, prof, {**settings, "country_scope": "all"}, tmp,
                             only=["jobs_ac_uk"], log=lambda m: None)
jobs = by_id["jobs_ac_uk"]
limited_params = {**jobs["params"], "max_details": 4, "generic_detail_limit": 1}
_, limited, _ = runner.run([{**jobs, "params": limited_params}], prof, settings, tmp, log=lambda m: None)
R.Http = orig
for st in status:
    print(f"  {st['source'][:45]:45s} {st['status']:6s} read={st['read']:3d} kept={st['kept']:2d} {st['note'][:80]}")
print("kept:", len(positions))
for p in positions:
    print(f"  {p.score:5.1f} {p.position_type:20s} {p.title[:70]:70s} | {p.country} | {p.deadline} | also={len(p.also_on)} | {p.flags[:2]}")
titles = [p.title for p in positions]
assert any("Strategy and Management" in t for t in titles)
assert any("innovasjon" in t for t in titles)
assert not any("Microfluidics" in t for t in titles)
assert not any("Promotion Manager" in t for t in titles)
assert "Doctoral Studentship" in titles
assert "PhD Scholarship" not in titles
assert limited[0]["status"] == "ok" and limited[0]["read"] == 4
assert not any(p.country == "US" for p in positions)
assert any(p.country == "US" for p in worldwide)
eth = next(p for p in positions if p.source_id == "ethz_jobs")
assert eth.country == "Switzerland" and eth.employer == "ETH Zurich"
assert eth.url == "https://jobs.ethz.ch/job/view/example"
rsm = [p for p in positions if "Strategy and Entrepreneurship" in p.title]
assert len(rsm) == 1 and rsm[0].also_on, "RSM ad from AP and AcademicTransfer must be merged"
boc = [p for p in positions if p.employer == "Bocconi University"]
assert boc and boc[0].country == "Italy", [(p.employer, p.country) for p in boc]
st = {x["source"]: x for x in status}
assert st["academics.de (ZEIT and Deutscher Hochschulverband)"]["status"] == "blocked", st["academics.de (ZEIT and Deutscher Hochschulverband)"]
assert "HTTP 404" in st["Swedish universities on Varbi (RSS)"]["note"]
out = excel_out.write(positions, status, sources, prof, stats, tmp / "out.xlsx")
reg = registry.build_workbook(sources, prof.queries, tmp / "reg.xlsx")
from openpyxl import load_workbook
wb = load_workbook(out); print(wb.sheetnames, wb["Positions"].max_row, wb["Search links"].max_row)
wr = load_workbook(reg); print(wr.sheetnames, wr["Sites by country"].max_row, wr["Search links"].max_row)
cov = wr["Coverage"]
low = [(cov.cell(r,1).value, cov.cell(r,2).value) for r in range(2, cov.max_row+1) if (cov.cell(r,2).value or 0) < 2]
print("countries with <2 sites:", low)
# ---------------------------------------------------------------- the field, described once
# The professor finder's saved field (keywords and translations) is added to the position profile at run time.
from position_scraper import field as field_link
import yaml as _yaml
_tmpf = Path(tempfile.mkdtemp())
(_tmpf / "professors_config.yaml").write_text(_yaml.safe_dump({"field_profile": {
    "keywords": ["Pharmacology", "Pharmacy"], "broad_keywords": ["Pharmacology"],
    "translations": {"Pharmacology": {"de": ["Pharmakologie"], "fr": ["pharmacologie"], False: ["farmakologi"]},
                     "Pharmacy": {"de": ["Pharmazie"], "it": ["farmacia"]}}}}, allow_unicode=True), encoding="utf-8")
_field = field_link.load_field(field_link.config_path({"field_from": str(_tmpf / "professors_config.yaml")}, ROOT))
assert _field["keywords"] == ["Pharmacology", "Pharmacy"] and "farmakologi" in _field["translations"]["Pharmacology"]
assert field_link.load_field(_tmpf / "missing.yaml") == {}
_tpl = _yaml.safe_load((ROOT / "profiles/_template.yaml").read_text(encoding="utf-8"))
_tpl.update(keywords={}, negative_keywords={}, search_queries=[], require_any=[])
_fp = Profile(_tmpf / "none.yaml", _tpl)
_added = field_link.apply(_fp, _field)
assert _added["keywords"] == ["Pharmacology", "Pharmacy"] and "Pharmakologie" in _added["translations"]
assert _fp.queries == ["PhD Pharmacology", "PhD Pharmacy"], _fp.queries
_ok = _fp.evaluate(Position("s", "S", "Doktorand (m/w/d) in der Pharmakologie", "https://x/1"))
assert _fp.keep(_ok), (_ok.score, _ok.position_type)
_no = _fp.evaluate(Position("s", "S", "PhD position in medieval history", "https://x/2"))
assert not _fp.keep(_no)
# a profile's own term that already matches a translation is not doubled; own queries stay first
_own = Profile(FX / "management_profile.yaml")
_n_terms = len(_own.terms)
field_link.apply(_own, {"keywords": ["entrepreneurship"], "translations": {"entrepreneurship": ["Entrepreneurship"]}})
assert len(_own.terms) == _n_terms and _own.queries[0] == prof.queries[0]
assert "PhD entrepreneurship" in _own.queries or len(_own.queries) == field_link.MAX_QUERIES
print("field link ok")

# site labels: the site's own position type counts when the title names none
assert classify(_P("x", "x", "Data-driven simulation of digital twins", "u")) == "Other"
assert classify(_P("x", "x", "Data-driven simulation of digital twins", "u", site_type="PHD Thesis")) == "PhD"
assert classify(_P("x", "x", "Neutron spectroscopy", "u", site_type="Scientific / postdoctoral posts")) != "PhD"
assert classify(_P("x", "x", "Simulation moleculaire", "u", site_type="CDD Doctorant")) == "PhD"
print("site labels ok")

# ---------------------------------------------------------------- new sources (Chat 11), on saved pages
# Each new source reads its saved page; every kept position has title, institution, country, link, source and
# the day it was found; the same ad from two sources is merged.
FX2 = ROOT / "test_fixtures"
SAVED = {
    "https://www.mpg.de/feeds/jobs.rss": "mpg_jobs.rss",
    "https://www.helmholtz.de/helmholtzdatensaetze/news-und-presseinformationen/stellenangebote/nature-export/xml-export-nature/": "helmholtz_nature.xml",
    "https://www.helmholtz.de/en/hochschul-jobde/": "helmholtz_hochschuljob.xml",
    "https://emploi.cnrs.fr/Rss/Offres.ashx": "cnrs_offres.rss",
    "https://www.jobs.cam.ac.uk/job/?format=rss": "cam_jobs.rss",
    "https://jobrxiv.org/feed/?post_type=job_listing": "jobrxiv.rss",
    "https://jobs.univie.ac.at/sitemap.xml": "sf_sitemap.xml",
    "https://jobs.univie.ac.at/job/University-assistant-predoctoral/1452464233/": "sf_job_predoc.html",
    "https://jobs.univie.ac.at/job/Prae-Doc-Pharmakologie-%26-Toxikologie/1452119833/": "sf_job_pharma.html",
    "https://jobs.tum.de/stellen?category=doctoral": "tum_list.html",
    "https://jobs.tum.de/stellen/201-doktorandin-pharmakologie-mwd": "tum_job_201.html",
    "https://www2.ncn.gov.pl/baza-ofert/": "ncn_list.html",
    "https://www2.ncn.gov.pl/baza-ofert/?akcja=wyswietl&id=234828": "ncn_offer_234828.html",
    "https://www2.ncn.gov.pl/baza-ofert/?akcja=wyswietl&id=234830": "ncn_offer_234830.html",
    # Chat 11, round 2: pages saved by the source check on the owner's PC (cut down)
    "https://werkenbij.uva.nl/en/vacancies": "uva_list.html",
    "https://werkenbij.uva.nl/en/vacancies/postdoctoral-researcher-in-molecular-plant-pathology-netherlands-15695": "uva_job.html",
    "https://www.uu.nl/en/organisation/working-at-utrecht-university/jobs": "uu_list.html",
    "https://www.uu.nl/en/organisation/working-at-utrecht-university/jobs/phd-position-in-number-theory": "uu_job.html",
    "https://choisirleservicepublic.gouv.fr/nos-offres/filtres/mot-cles/doctorant/": "csp_list.html",
    "https://choisirleservicepublic.gouv.fr/offre-emploi/doctorant-hf-etude-de-differentes-technologies-pcb-pour-lelectronique-de-puissance-modulaire-plus-sou-reference-UMR5269-CATPIC-010/": "csp_job.html",
    "https://jobs.inria.fr/public/classic/fr/offres": "inria_list.html",
    "https://jobs.inria.fr/public/classic/fr/offres/2026-10501": "inria_job.html",
    "https://www.muni.cz/en/about-us/careers/vacancies": "muni_list.html",
    "https://www.muni.cz/en/about-us/careers/vacancies/82175": "muni_job.html",
    "https://www.aalto.fi/en/open-positions": "aalto_list.html",
    "https://www.aalto.fi/en/open-positions/doctoral-researcher-textile-chemistry-0": "aalto_job.html",
    "https://www.myscience.ch/jobs&mode=rss": "myscience_ch.rss",
    "https://www.myscience.ch/jobs/id70755-phd_candidate_position_in_immunology_100-ck-care_ag-davos_wolfgang": "myscience_job.html",
    "https://www.leibniz-gemeinschaft.de/karriere/stellenportal": "leibniz_list.html",
}


class SavedHttp(Http):
    seen = []

    def get(self, url, params=None, headers=None, max_age_hours=12, check_robots=True, retries=3):
        self.seen.append(url)
        self.stats["requests"] += 1
        if url in SAVED:
            return 200, (FX2 / SAVED[url]).read_text(encoding="utf-8"), url
        return 404, "", url


_new_ids = ["maxplanck_jobs", "helmholtz_jobs", "cnrs_emploi", "cam_jobs", "jobrxiv", "univie_jobs", "tum_jobs"]
_srcs = [by_id[i] for i in _new_ids]
assert all(s["adapter"] != "link_only" for s in _srcs)
# NCN stays a link (bot protection); its reader settings are tested here in case that changes
assert by_id["ncn_offers"]["adapter"] == "link_only" and by_id["ncn_offers"]["why_not"]
_srcs.append({**by_id["ncn_offers"], "adapter": "jsonld_listing"})
_jobrxiv_plain = dict(by_id["jobrxiv"], params={k: v for k, v in by_id["jobrxiv"]["params"].items() if k != "detail_jsonld"})
_srcs[_new_ids.index("jobrxiv")] = _jobrxiv_plain
R.Http = SavedHttp
_fp2 = Profile(_tmpf / "none.yaml", dict(_tpl))
field_link.apply(_fp2, _field)
_pos, _st, _ = runner.run(_srcs, _fp2, {**settings, "cache_dir": str(_tmpf / "c")}, _tmpf, log=lambda m: None)
R.Http = orig
_stat = {x["source"]: x for x in _st}
for x in _st:
    print(f"  {x['source'][:45]:45s} {x['status']:6s} read={x['read']:3d} kept={x['kept']:2d} {x['note'][:60]}")
assert all(x["status"] == "ok" for x in _st), _st
_by_src = {}
for p in _pos:
    _by_src.setdefault(p.source_id, []).append(p)
    # (jobRxiv names the employer only on the ad page, which this run does not open; see below)
    assert p.title and p.url.startswith("https://") and p.source_name and p.country, p
    assert p.employer or p.source_id == "jobrxiv", p
    assert p.first_seen, "date found"
# Max Planck: the PhD offers are kept, the postdoc is not
assert {p.title for p in _by_src["maxplanck_jobs"]} == {"PhD positions (m/f/d) | Pharmacology of ion channels"}
# ... and the same ad on jobRxiv is merged into it (direct source first, the other under "Also on")
assert _by_src["maxplanck_jobs"][0].also_on and "jobRxiv" in _by_src["maxplanck_jobs"][0].also_on[0]
# Helmholtz: the export's own type label and deadline are used; the ad in both exports is merged
_hz = _by_src["helmholtz_jobs"]
assert len(_hz) == 1 and _hz[0].deadline == date(2026, 12, 31) and _hz[0].employer == "Helmholtz Munich", _hz
assert _hz[0].country == "Germany" and _hz[0].site_type == "PhD"
# CNRS: title split into title, city and type; post-docs and offers abroad are left out
_cn = _by_src["cnrs_emploi"]
assert [(p.title, p.city, p.position_type) for p in _cn] == [
    ("Doctorant(e) en pharmacologie des canaux ioniques (H/F)", "BORDEAUX", "PhD")], _cn
# Cambridge: the studentship, not the accounts assistant
assert [p.title for p in _by_src["cam_jobs"]] == [
    "AZ funded PhD Studentship (Fixed Term) in clinical pharmacology"]
assert _by_src["cam_jobs"][0].deadline == date(2027, 1, 18)
# jobRxiv: the country is read from the ad (Lund, Sweden); the US postdoc is dropped
assert [(p.title, p.country) for p in _by_src["jobrxiv"]] == [("Doctoral student in Pharmacology and Biochemistry", "Sweden")]
# University of Vienna (SuccessFactors sitemap): microdata page and a plain page; the IT job is never opened
_uv_read = next(x for x in _st if x["source"] == by_id["univie_jobs"]["name"])["read"]
assert _uv_read == 2 and not any("IT-Technikerin" in u for u in SavedHttp.seen), _uv_read
assert [(p.title, p.country, p.employer) for p in _by_src["univie_jobs"]] == [
    ("Prae Doc Pharmakologie & Toxikologie", "Austria", "University of Vienna")]
from position_scraper.adapters.jsonld_sites import SitemapJsonLd
_micro = {p.title: p for p in SitemapJsonLd(by_id["univie_jobs"], SavedHttp(_tmpf / "c3", "t"), _fp2, settings).fetch()}
_m = _fp2.evaluate(_micro["University assistant predoctoral"])
assert _m.employer == "Universität Wien" and _m.deadline == date(2026, 12, 31) and _m.city == "Wien", _m
# TUM: list page -> job page with JobPosting data
_tu = _by_src["tum_jobs"]
assert [p.title for p in _tu] == ["Doktorand*in in der Pharmakologie (m/w/d)"] and _tu[0].deadline == date(2027, 1, 20)
assert _tu[0].employer == "Technische Universität München" and _tu[0].country == "Germany"
# NCN: offers found by their query-string links; institution, title and deadline read from the offer page
_nc = _by_src["ncn_offers"]
assert [(p.title, p.employer, p.country, p.deadline) for p in _nc] == [
    ("PhD Students (2 positions) in pharmacology - SONATA BIS programme (2 stanowiska)",
     "Instytut Medycyny Doświadczalnej i Klinicznej PAN / Mossakowski Medical Research Institute PAS, Warszawa",
     "Poland", date(2026, 12, 30))], _nc
assert "https://www2.ncn.gov.pl/baza-ofert/?akcja=lista&miasto=Warszawa" not in SavedHttp.seen
print("new sources ok:", len(_pos), "positions from", len(_by_src), "sources")

from position_scraper.adapters.jsonld_sites import JsonLdListing
# Round 2: sources found by the source check (pages saved on the owner's PC, cut down). A broad test field.
_ids2 = ["uva_jobs", "uu_jobs", "csp_doctorat", "inria_jobs", "muni_jobs", "aalto_jobs", "myscience_ch", "leibniz_jobs"]
_srcs2 = [by_id[i] for i in _ids2]
assert all(s["adapter"] != "link_only" for s in _srcs2)
_fp3 = Profile(_tmpf / "none.yaml", dict(_tpl))
field_link.apply(_fp3, {"keywords": ["plant pathology", "number theory", "electronics", "visualization",
                                     "risk assessment", "exposure", "textile chemistry", "immunology", "history"],
                        "translations": {"electronics": ["électronique"], "history": ["Geschichtswissenschaft"]}})
SavedHttp.seen = []
R.Http = SavedHttp
_pos2, _st2, _ = runner.run(_srcs2, _fp3, {**settings, "cache_dir": str(_tmpf / "c4")}, _tmpf, log=lambda m: None)
R.Http = orig
for x in _st2:
    print(f"  {x['source'][:45]:45s} {x['status']:6s} read={x['read']:3d} kept={x['kept']:2d} {x['note'][:60]}")
assert all(x["status"] == "ok" for x in _st2), _st2
_b2 = {}
for p in _pos2:
    _b2.setdefault(p.source_id, []).append(p)
    assert p.title and p.url.startswith("https://") and p.employer and p.country and p.first_seen, p
assert set(_b2) == set(_ids2) - {"uva_jobs"}, sorted(_b2)        # the UvA page read is a postdoc: not kept
_uva = next(x for x in _st2 if x["source"] == by_id["uva_jobs"]["name"])
assert _uva["read"] == 1, _uva
assert not any("assistant-professor" in u or "favorites" in u for u in SavedHttp.seen)
_t = lambda sid: [(p.title, p.employer, p.country, p.deadline) for p in _b2[sid]]
assert _t("uu_jobs") == [("PhD Position in Number Theory", "Universiteit Utrecht", "Netherlands", date(2027, 1, 11))], _t("uu_jobs")
assert not any("participation-act" in u or "privacy-statement" in u for u in SavedHttp.seen), "UU pages that are not jobs"
_uvp = JsonLdListing(by_id["uva_jobs"], SavedHttp(_tmpf / "c6", "t"), _fp3, settings).fetch()
assert [(p.title, p.country, p.deadline) for p in _uvp] == [
    ("Postdoctoral researcher in Molecular Plant Pathology", "Netherlands", date(2027, 1, 8))], _uvp
_cs = _b2["csp_doctorat"][0]
assert _cs.employer == "CNRS" and _cs.country == "France" and _cs.posted == date(2026, 12, 1) and _cs.description, _cs
assert [(p.employer, p.country, p.deadline) for p in _b2["inria_jobs"]] == [("Inria", "France", date(2027, 4, 30))], [(p.title, p.deadline, p.description[-300:]) for p in _b2["inria_jobs"]]
assert [(p.title, p.employer, p.country) for p in _b2["muni_jobs"]] == [("Ph.D. Fellowship", "Masaryk University", "Czechia")]
assert _b2["muni_jobs"][0].deadline == date(2026, 12, 16)
assert [(p.title, p.employer, p.deadline) for p in _b2["aalto_jobs"]] == [
    ("Doctoral Researcher, Textile Chemistry", "Aalto University", _b2["aalto_jobs"][0].deadline)] and _b2["aalto_jobs"][0].deadline
_ms = _b2["myscience_ch"][0]
assert _ms.employer == "CK-CARE AG Schenk Research Group" and _ms.country == "Switzerland", _ms
# myScience RSS: the date is cut from the title, employer and fields come from the description; only the PhD
# ad's page is opened (the postdoc and the other jobs keep their feed data)
assert [p.title for p in _b2["myscience_ch"]] == ["PhD Candidate Position in Immunology (100%)"], _b2["myscience_ch"]
assert _ms.site_fields == "Life Sciences, Health" and _ms.posted == date(2026, 11, 26), _ms
_opened = [u for u in SavedHttp.seen if "myscience.ch/jobs/id" in u]
assert len(_opened) == 1 and "id70755" in _opened[0], _opened
from position_scraper.adapters.feeds import Rss
_msall = {p.title: p for p in Rss(by_id["myscience_ch"], SavedHttp(_tmpf / "c7", "t"), _fp3, settings).fetch()}
assert len(_msall) == 4 and _msall["Fachexpertin oder Fachexperte Bodenkartierung"].employer == "Berner Fachhochschule, BFH"
assert _msall["Postdoctoral Researcher - Experimental immunology (80'100%)"].employer == "CK-CARE AG"
for _ed in ("ch", "de", "at", "be", "fr", "uk"):
    _pp = by_id[f"myscience_{_ed}"]["params"]
    assert by_id[f"myscience_{_ed}"]["adapter"] == "rss" and _pp["feeds"] == [f"https://www.myscience.{_ed}/jobs&mode=rss"]
    for _raw in ("3. Dez. 2026 - Doktorand/in (m/w/d)", "3 déc. 2026  - Doktorand/in (m/w/d)", "03.12.2026 - Doktorand/in (m/w/d)"):
        assert re.match(_pp["title_pattern"], _raw).group("title") == "Doktorand/in (m/w/d)", (_ed, _raw)
assert "myscience_nl" not in by_id, "there is no Dutch edition (HTTP 404)"
_lb = _b2["leibniz_jobs"][0]
assert "Geschichtswissenschaft" in _lb.title and "Leibniz-Institut für Europäische Geschichte" in _lb.employer, _lb
print("round 2 sources ok:", len(_pos2), "positions from", len(_b2), "sources")

# jobs.ac.uk moved its sitemap (404 on 4 Dec 2026): the sitemaps named in robots.txt are tried instead
_MOVED = {
    "https://www.jobs.ac.uk/sitemaps/index.xml":
        "<sitemapindex><sitemap><loc>https://www.jobs.ac.uk/sitemaps/jobs-1.xml</loc></sitemap></sitemapindex>",
    "https://www.jobs.ac.uk/sitemaps/jobs-1.xml":
        "<urlset><url><loc>https://www.jobs.ac.uk/job/DTS900/phd-studentship-in-immunology</loc></url>"
        "<url><loc>https://www.jobs.ac.uk/job/DTS901/finance-assistant</loc></url></urlset>",
    "https://www.jobs.ac.uk/job/DTS900/phd-studentship-in-immunology":
        '<script type="application/ld+json">{"@type":"JobPosting","title":"PhD Studentship in Immunology",'
        '"hiringOrganization":{"name":"University of Leeds"},"jobLocation":{"address":{"addressLocality":"Leeds",'
        '"addressCountry":"United Kingdom"}},"validThrough":"2027-01-31"}</script>',
}


class MovedSitemapHttp(Http):
    seen = []
    robots_txt = "User-agent: *\nDisallow: /search\nSitemap: https://www.jobs.ac.uk/sitemaps/index.xml\n"

    def robots(self, base):
        return Robots(self.robots_txt)

    def get(self, url, params=None, headers=None, max_age_hours=12, check_robots=True, retries=3):
        self.seen.append(url)
        return (200, _MOVED[url], url) if url in _MOVED else (404, "", url)


_ja = SitemapJsonLd(by_id["jobs_ac_uk"], MovedSitemapHttp(_tmpf / "c8", "t"), _fp3, settings).fetch()
assert [(p.title, p.employer, p.country, p.deadline) for p in _ja] == [
    ("PhD Studentship in Immunology", "University of Leeds", "United Kingdom", date(2027, 1, 31))], _ja
assert MovedSitemapHttp.seen[0] == "https://www.jobs.ac.uk/sitemap.xml" and not any("DTS901" in u for u in MovedSitemapHttp.seen)
MovedSitemapHttp.seen, MovedSitemapHttp.robots_txt = [], "User-agent: *\nDisallow: /search\n"
assert SitemapJsonLd(by_id["jobs_ac_uk"], MovedSitemapHttp(_tmpf / "c9", "t"), _fp3, settings).fetch() == []
assert MovedSitemapHttp.seen == ["https://www.jobs.ac.uk/sitemap.xml"], MovedSitemapHttp.seen
print("sitemap from robots.txt ok")

# jobRxiv with ad pages: employer and place come from the ad's JobPosting data
SAVED["https://jobrxiv.org/job/lund-university-27001-doctoral-student-in-biochemistry/"] = "jobrxiv_ad.html"
(FX2 / "jobrxiv_ad.html").exists()
from position_scraper.adapters.feeds import Rss
_jr = {p.title: p for p in Rss(by_id["jobrxiv"], SavedHttp(_tmpf / "c5", "t"), _fp2, settings).fetch()}
_lund = _jr["Doctoral student in Pharmacology and Biochemistry"]
assert _lund.employer == "Lund University" and _lund.deadline == date(2027, 1, 15) and _lund.country == "SE", _lund
assert _jr["PhD positions (m/f/d) | Pharmacology of ion channels"].employer == ""       # page not saved: feed data stays
print("jobRxiv ad pages ok")

shutil.rmtree(tmp, ignore_errors=True)
print("ALL OK")
