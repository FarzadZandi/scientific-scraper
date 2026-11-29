# HANDOFF: Scientific Scraper

Status as of 29 November 2026. Everything needed to continue this tool in its own project or
repository. No other context is required.

## Layout

```
Scientific Scraper/
  Setup.bat                   installs dependencies and opens the Windows app
  scraper_app/                Tkinter interface, local YAML settings, topic search, subprocess progress
  requirements.txt            requests, openpyxl, PyYAML, beautifulsoup4, feedparser, python-dateutil
  _tools/ensure_env.bat       creates %USERPROFILE%\.scientific_scraper\venv once, installs requirements
                              (not AppData: Microsoft Store Python redirects AppData writes)
  Professors/
    professor_finder/         package: python -m professor_finder [run|topics|check|get-key]
      http.py                 disk cache (api_key stripped from cache keys), throttle, retries, OpenAlex cost tracking
      openalex.py             topics, grouped counts (topic chunks of 10), authors, institutions, works
      orcid.py                public API record: current employment, researcher URLs, keywords
      wikidata.py             SPARQL by ORCID (P496) and OpenAlex ID (P10283): LinkedIn P6634, Scholar P1960, website P856
      linkedin.py             LinkedIn / Google / Scholar search links; optional Brave or Serper lookup
      scoring.py              role-title classifier, seniority estimate, fit score
      finder.py               pipeline
      excel.py                workbook
    professors_config.yaml    all settings
  Positions websites/
    position_scraper/         package: python -m position_scraper [run|check|registry]
      http.py robots.py       polite client; robots.txt with Google semantics (longest match wins)
      profile.py              position type, score, gates, deadline and ad-language detection
      jsonld.py               schema.org JobPosting extraction (also inside @graph or mainEntity)
      adapters/               euraxess, jsonld_listing, sitemap_jsonld, rss, html_css, jobbnorge,
                              jobtech, link_only
      dedup.py store.py       merge duplicates; SQLite memory of seen ads ("New" column)
      registry.py             sources.yaml -> European_PhD_Position_Sites.xlsx (+ generated per-country rows)
      geo.py                  country names, ISO codes, country inference (employer, city, school names)
      runner.py excel_out.py  run and workbook
    sources.yaml              120 curated sites; per-country EURAXESS, Academic Positions, LinkedIn and
                              Indeed rows are generated in code (registry.generated_rows)
    profiles/*.yaml           local field profiles and the public _template.yaml
    settings.yaml             delay, max detail pages, contact e-mail, default profile
```

  tests/                      offline tests (all web traffic faked): run_tests.bat or `python tests/run_all.py`
    fixtures/                 small Jobbnorge JSON, Varbi RSS, JobTech JSON and JobPosting samples
  run_tests.bat               double-click: runs the tests with the tool's own Python environment
  AGENTS.md                   instructions for an AI coding agent (Codex / GPT) taking over
  ROOMS_FOR_IMPROVEMENT.md    prioritized backlog with acceptance criteria
  GPT_START_HERE.md           how to hand the project to ChatGPT or Codex, with a paste-ready first prompt

Caches and the Python environment live outside OneDrive, in %USERPROFILE%\.scientific_scraper
(venv, cache\positions, cache\professors). `cache_dir: auto` in the configs means that place; an old
`cache` folder next to a tool is moved there on the first run (done on 29 Nov 2026 for both tools).

Status on 29 Nov 2026: both tools ran on the user's Windows PC (Python 3.12 from the Microsoft Store).
Professors, DE/AT/CH without a key: 240 researchers, 553 requests, OpenAlex cost $0.0265, 0 errors.
Positions, all automated sources: 41 relevant ads after the fixes; every source "ok".

## Verified facts (29 Nov 2026)

OpenAlex
- An API key is required since 13 Feb 2026 for real use. Free key: $1/day. No key: $0.10/day shared per IP,
  and cursor paging beyond page 1 is refused. Costs: singleton GET $0, list/filter/group_by $0.0001,
  search $0.001. Max 10 req/s without key, 30 with a free key.
- Response headers X-RateLimit-Cost-USD and X-RateLimit-Remaining-USD are read; the run stops cleanly when the
  budget is gone and resumes from cache the next day.
- OR-lists of more than 10 `primary_topic.id` values are limited to 1 request/second (HTTP 429 with a message).
  The code therefore splits topics into chunks of 10 and sums counts (exact, one primary topic per work).
  The per-author citation search keeps field papers locally. The separate latest-paper lookup
  sorts by publication date and applies the same topic batches, year window and core-journal setting.
  It can be turned off with `enrich.latest_paper` to save API requests.
- `primary_location.source.is_core:true` (CWTS core journals) removes most predatory and local outlets
  (Indonesia drops from first to eighth place on the field topics).
- `group_by` returns the top 200 groups per request; the tool uses page 1 only.
- Author `topics` holds the person's top 5 topics with counts; field share is computed from these.
- `POST https://api.openalex.org/api-keys {"email": ...}` creates a key that works after the user clicks the
  e-mailed link (get_openalex_key.bat).

ORCID / Wikidata
- `https://pub.orcid.org/v3.0/{id}/record` with Accept: application/json, anonymous, works.
  Role title example: Kammerlander "Chairholder, Director".
- Wikidata SPARQL by ORCID works; LinkedIn IDs (P6634) are rare for management scholars, so most rows get a
  search link unless a search API is configured.

Search APIs for LinkedIn URLs
- Google Custom Search JSON API is closed to new customers and ends on 1 Jan 2027: not supported.
- Brave Search API and Serper are implemented (`search_api.provider`). Results are accepted only when the
  last name and first name (or initial) appear in the result title; institution match raises confidence.

Job sites
- First live run on Windows, 29 Nov 2026, 8.5 minutes: jobs.ac.uk 62 ads read / 34 kept, academics.de 34 / 4,
  Arbeitsagentur 306 / 3, AcademicTransfer 18 / 9 (robots.txt crawl delay makes it the slowest), Platsbanken
  212 / 7, Varbi 448 / 0 (no business PhD open that day), Jobbnorge 1,147 / 7. After the fixes below the
  profile keeps about two thirds of those, without the engineering and natural-science false positives.
- EURAXESS: NOT readable by a script. robots.txt has `Disallow: /*?` (any query string) and, after
  `Allow: /jobs`, `Disallow: /jobs/*`, which wins by longest match for every job page and search. An earlier
  note here said robots.txt allows /jobs; that was a misreading, found when the first live run was refused.
  The reader (adapters/euraxess.py, tested on real HTML) is kept for the day this changes. Page facts, for
  that day: list `/jobs/search?f[0]=positions:php_positions&sort[name]=created&sort[direction]=DESC&page=N`
  (10 per page, about 1,030 PhD offers); the `keywords` parameter is ignored; facet ids job_country (Germany
  794, Norway 768, Sweden 770; full map in adapters/euraxess.py) and job_research_field (Management sciences
  3485, Management studies 147, Business economics 122, Economics 117); detail pages have dt/dd pairs incl.
  "Languages" + "Level". The registry workbook still builds per-country EURAXESS search links from the facets.
- Academic Positions: NOT readable by a script. robots.txt allows `*`, but the Cloudflare firewall answers
  Python requests with HTTP 403 (cf-ray header). Bypassing it is out of scope. Page facts: list
  `/jobs/position/phd?page=N` (30 per page, 13 pages); ad pages carry JobPosting JSON-LD with validThrough.
- jobs.ac.uk: redesigned in 2026; search is client-side and old RSS/search URLs are gone. `sitemap.xml` lists
  every ad with its slug; ad pages carry JobPosting JSON-LD. The JSON-LD says addressCountry "United Kingdom"
  for every ad and puts "Europe" in addressRegion for ads elsewhere in Europe (Bocconi, Lund, DTU, Frankfurt
  School); with `infer_country: true` the country is then read from employer, city and text (geo.py).
- academics.de: category pages `/stellenanzeigen/position-doktorand/UQ==` (25 ads, paging parameter not found)
  and search `/stellenanzeigen?q=`; job pages carry JobPosting JSON-LD.
  Both academics.de and jobs.ac.uk now use part of their existing detail-page limit to check ads
  with a doctoral title whose keywords may appear only in the description.
- AcademicTransfer: search pages are server-rendered (`/en/jobs/?q=`); the JSON API (api.academictransfer.com)
  needs a private token (HTTP 401) and is not used. Job JSON-LD sits in WebPage.mainEntity.
- ETH Zurich: the public jobs page lists titles and links in server-rendered HTML. The
  `html_css` adapter read 138 vacancies and kept one with a robotics profile on 29 Nov 2026.
  The adapter reads listing metadata. Open the vacancy link for the full ad and deadline.
- Bundesagentur für Arbeit Jobsuche (AfA): manual search links only. The original live run checked
  search results, but a further review found that the [Jobsuche terms](https://www.arbeitsagentur.de/nutzungsbedingungen-jobboerse)
  prohibit robots and unauthorized API access. The Daily PhD tool has fuller detail parsing.
  Keep the site manual unless AfA documents an authorized interface for this purpose.
- Jobbnorge: `https://publicapi.jobbnorge.no/v1/jobs` returns every current ad (1,147 on 29 Nov) in one list:
  title, employer, summary, deadline (dd.mm.yyyy), link, location.
- JobTech JobSearch (Sweden): `https://jobsearch.api.jobtechdev.se/search?q=...&limit=100`, open, no key, CC0.
  Ads from universities without Varbi appear here too (seen on 29 Nov for Linkoping, Gothenburg, Gavle,
  Skovde and SLU in the live run, and for Orebro, Malardalen and Malmo in web search results).
- Varbi: `https://{employer}.varbi.com/en/what:rssfeed/` is RSS 2.0. 13 subdomains answer (lu, su, uu, umu, kau,
  kth, ki, miun, ltu, hh, ju, hkr, hv); Lulea and Jonkoping returned empty feeds on 29 Nov. slu, mau, oru, lnu,
  mdu, his, hb, hig, bth, du and sh return 404 (not Varbi customers) and were removed.
- Times Higher Education Unijobs: an RSS feed exists (`/unijobs/jobsrss/?keywords=...`, RSS 2.0, title
  "EMPLOYER: Title", location at the end of the description), but robots.txt disallows `/unijobs/jobsrss/*`
  and `/*?*keywords=`, so it is not used. robots.txt points to `/unijobs/sitemapindex.xml` and does not
  disallow `/unijobs/listing/<id>/<slug>/`; reading listings from the sitemap is an open item (check bot
  protection and JobPosting data first). Nature Careers runs on the same job-board software (Madgex).
- University of Copenhagen: the job portal no longer lists vacancies (it points to Jobnet.dk); the old
  `?get_rss=1` address returns the plain page. Link only. jobnet.dk/robots.txt redirected to a MitID login
  when checked, so Jobnet was not built either.
- FindAPhD: Cloudflare bot challenge (HTTP 403): link only.
- LinkedIn, Indeed, StepStone, XING, Glassdoor: terms forbid automated access: link only.
- France: doctorat.gouv.fr (national doctoral platform, beta since 9 Feb 2026). Portugal: ERACareers was replaced
  by EURAXESS Portugal in 2021. Italy: bandi.mur.gov.it holds the national database of PhD calls.

## Open items (in order of value)

1. Run `check_sources.bat` once and fix or drop entries whose link fails.
1a. Europe-wide automated coverage is thin without EURAXESS and Academic Positions. Candidates to check
   (robots.txt first, then whether they offer RSS or JobPosting data; none checked yet): Nature Careers,
   Times Higher Education jobs, Euroscience Jobs, EURES. For the user, e-mail alerts on EURAXESS and
   Academic Positions fill the gap today.
2. Adapters still to write for sites that publish data: Jobindex RSS (Denmark, research category),
   doctorat.gouv.fr offers, ABG, bandi.mur.gov.it, ETH Zurich and myScience feeds, Tyomarkkinatori API (Finland),
   Leibniz and Max Planck job portals. Most need only a sources.yaml entry with `jsonld_listing` or `rss`.
3. academics.de paging: find the paging parameter to read beyond the first 25 ads per category.
4. Learning from labels: the "My status" column (Interesting / Not relevant) could train a simple text classifier
   that replaces or adjusts the keyword score.
5. Scheduling: Windows Task Scheduler can run `run_positions.bat` weekly; the "New" column then shows the week's ads.
6. Professors: an optional second pass that reads institution staff pages for e-mail and title is deliberately
   not built (data protection and site terms); ORCID and the links cover outreach.

## Design rules kept so far

- Open APIs first, then feeds, then JSON-LD pages, then CSS-selector pages; never sites that forbid automation.
- robots.txt respected, per-host delay (2 s default), honest User-Agent with optional contact e-mail.
- Duplicates: same URL, or similar title and employer, or an identical title of 30+ characters in the same
  country (employers are often written differently on national boards).
- One site failing never stops a run; each site's status (ok, blocked, partly blocked, error) is reported in
  the workbook and at the end of the run log.
- A site is marked automated only after a live run from the user's computer has read it.
- Everything user-tunable lives in YAML; adding a site or a profile needs no code.

## Institution discovery pilot, 29 November 2026

Live Windows checks read ROR v2 records and generated workbooks for Technical University of Munich, University of Vienna and University of Geneva. The first ranked registry record had the expected website for all three. Name search also returned other organizations. ROR is paginated, with a one-page default. The optional Serper route was tested offline; the live pilot reviewed search-engine results separately.

Comparison used the existing finder with its usual eligibility rules, one OpenAlex topic per field, ORCID rank enrichment and a quick-run cap of five per country. Germany used T10058 (entrepreneurship), Austria and Switzerland T10039 (stellar, planetary and galactic studies). Both runs finished without API errors. Publication and Wikidata enrichment were disabled since they follow selection. This is a comparison with the capped shortlist, not a measure of absence from OpenAlex.

For each institution, reviewed the first three results returned for one generated title-and-subject query. Counted only current roles supported by institutional evidence, conservatively leaving incidental names in vacancy announcements uncounted.

| Site and search | Three results reviewed | Additional people confirmed |
|---|---|---|
| tum.de, entrepreneurship with professor / Professur | Two recruitment pages and an older vacancy naming a chair. One extra targeted check confirmed her present role. | [Miriam Bird](https://www.mgt.tum.de/global-center-for-family-enterprise/prof-dr-miriam-bird) |
| univie.ac.at, stellar astrophysics with professor / Professur | Three pages identified the same professor. | [João Alves](https://galaxia-proxima.univie.ac.at/about-us/) |
| unige.ch, astrophysique with English, German, French and Italian titles | An alumni event, an emeritus editorial and an old thesis did not establish a current Geneva professor in the selected subject. | 0 |

Across nine discovery results and one targeted confirmation, two additional professors were established beyond the 15 baseline names. Other exploratory searches were excluded from this tally. Rankings vary by provider and date. This small check does not estimate national coverage.
