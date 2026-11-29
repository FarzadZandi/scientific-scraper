# Rooms for improvement

State on 29 Nov 2026, after the first live runs on the owner's PC. Ordered by value to the owner.
Every item says what "done" means. Follow `AGENTS.md` (robots.txt, no bot-protection bypass, live
check before a source counts as automated, tests offline).

## Known limits today

| Area | Limit | Why |
|---|---|---|
| Europe-wide ads | EURAXESS and Academic Positions are links only | EURAXESS robots.txt disallows `/jobs/*` and `/*?`; Academic Positions answers scripts with HTTP 403 (Cloudflare) |
| Countries with local sources read automatically | UK (jobs.ac.uk, which also carries some European ads), Germany (academics.de), Netherlands (AcademicTransfer), Switzerland (ETH Zurich), Sweden (Platsbanken, 13 Varbi feeds), Norway (Jobbnorge) | the other countries have search links |
| Arbeitsagentur | manual search links | Jobsuche terms restrict automated access |
| academics.de | first page of each category plus 9 searches | the paging parameter was not found |
| Professors, LinkedIn | 21 of 240 verified profile URLs in the DE/AT/CH test | LinkedIn is never scraped; ORCID and Wikidata rarely hold it |
| Professors, rank | 109 of 240 from ORCID, 131 estimated "(est.)" | many researchers have no ORCID employment entry |
| Professors, scale | a worldwide run needs a free OpenAlex key | without a key the budget is $0.10 per day (about 10 countries) |

## 1. Coverage of positions (highest value)

1.1 Europe-wide replacement for EURAXESS and Academic Positions.
- Times Higher Education Unijobs: robots.txt disallows its RSS and keyword searches but points to
  `https://www.timeshighereducation.com/unijobs/sitemapindex.xml` and does not disallow
  `/unijobs/listing/<id>/<slug>/`. Try `adapter: sitemap_jsonld` with `url_regex: '/unijobs/listing/\d+/'`
  and the slug pre-filter. Check from a script first: HTTP status (bot protection?) and whether listing
  pages carry JobPosting JSON-LD.
- Nature Careers (same job-board software, mostly natural sciences): same check, lower priority.
- EURES (European job mobility portal, public employment services of all EU countries): check whether
  a documented public API exists and what its terms allow.
- Euroscience Jobs: check robots.txt, feeds and terms.
Done when: at least one Europe-wide source returns ads in a live run from the owner's PC, with
`verified:` filled in.

1.2 Country sources that publish data (each is a `sources.yaml` entry when an adapter fits).
- Denmark: Jobindex research category (check robots.txt and RSS); university systems (Emply,
  HR-Manager) often have XML feeds for AU, DTU, CBS, SDU, AAU. KU's own page no longer lists jobs.
- Finland: the public Tyomarkkinatori service (check for an open API).
- Switzerland: ETH Zurich is live with a listing reader. Check myScience feeds.
- Austria: university job portals (Vienna, WU, JKU, Innsbruck) for prae-doc posts.
- Belgium: KU Leuven and Ghent University job sites.
- France: doctorat.gouv.fr (national doctoral platform, beta since 9 Feb 2026) and ABG.
- Italy: bandi.mur.gov.it (national database of PhD calls).
- Germany: Leibniz, Max Planck, Helmholtz and Fraunhofer job portals; many show JobPosting data.
Done when: each added source has a live-run status "ok" and a fixture-based test.

1.3 Arbeitsagentur has been reviewed against the second tool. Keep the source manual unless an
authorized interface becomes available.

1.4 academics.de paging. Find the page parameter on the category pages so more than the first 25 ads
per category are read. Done when: the live run reads more than one page per category.

## 2. Relevance and quality

2.1 Learn from the owner's labels. The Excel files have a "My status" column (Interesting, Not
relevant, Applied, ...). Collect labelled rows from past outputs, train a small text classifier
(TF-IDF plus logistic regression, scikit-learn) and blend its probability with the keyword score.
Keep the keyword score as the fallback when there are fewer than about 50 labels.

2.2 Deadlines. Some feeds (Varbi) cut the description before "Sista ansokningsdag"; fetch the ad
page only for kept ads without a deadline.

2.3 Country inference. `geo.infer_country` is used for jobs.ac.uk ads labelled "Europe". Use it for any
source whose country field is empty, and add cities and schools when a run shows "(country not stated)".

2.4 Duplicates across languages (the same ad in English and in the local language) are not merged yet.

2.5 Profile tuning. `profiles/farzad.yaml` now uses min_score 5, low weights for generic words and
engineering and natural-science negatives. Review the first weeks of results with the owner and adjust.

2.6 jobs.ac.uk and academics.de now check a small number of doctoral or research titles whose
keywords might only appear in the description. The checks share the existing detail-page limits.

## 3. Professors

3.1 Full worldwide run: the owner requests a free OpenAlex key (`get_openalex_key.bat`, he clicks the
link in the e-mail) and pastes it into `professors_config.yaml`; then `run_professors.bat`.

3.2 More verified LinkedIn URLs: an optional Brave Search or Serper key in `search_api` (already
implemented, accepts a result only when first and last name are in the title). Measure the hit rate
on the DE/AT/CH set before a worldwide run.

3.3 Warm channels: flag researchers within one or two co-authorship steps of a seed list of
OpenAlex author IDs (for example the owner's supervisor and co-authors), from OpenAlex works.
Done when: a "Co-author link" column names the shared co-author and paper.

3.4 Rank without ORCID: use the institution's ROR type, OpenAlex `last_known_institutions` history
and the first year of publication more carefully; report the share of "(est.)" ranks per country.

3.5 Journal signals for fit: weight papers in the field's core outlets (for example Family Business
Review, Journal of Family Business Strategy, Entrepreneurship Theory and Practice, Journal of Business
Venturing, Strategic Management Journal, Research Policy, Journal of International Business Studies).

3.6 The newest paper now has a separate date-sorted OpenAlex lookup. It is enabled by default.

## 4. Usability

4.1 Weekly schedule: a `schedule_weekly.bat` that registers a Windows Task Scheduler job for
`run_positions.bat` (the owner runs it himself, once; nothing registers tasks silently). The "New"
column then shows the week's ads.

4.2 One summary per run: a short `.md` file next to the Excel listing new ads with deadlines in the
next 30 days. No e-mail sending.

4.3 The AfA comparison with Daily PhD Positions Scrape is complete. The second folder was read-only.

## 5. Engineering

5.1 Turn each tool into a package with `pyproject.toml`, move the tests to pytest, add ruff.
5.2 A script that refreshes the fixtures from live pages (respecting robots.txt) and shows diffs, so
site redesigns are caught early. jobs.ac.uk was redesigned in 2026; academics.de and AcademicTransfer
can change without notice.
5.3 `check_sources.bat` writes `output/link_check.json`; show stale `verified:` dates (older than
90 days) in the registry workbook.
