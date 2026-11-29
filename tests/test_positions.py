import sys, json, tempfile, shutil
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
shutil.rmtree(tmp, ignore_errors=True)
print("ALL OK")
