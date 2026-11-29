# Scientific Scraper

Two Windows tools for finding researchers and PhD positions in the field you choose.

## Setup

1. Download and extract the ZIP. Install [Python for Windows](https://www.python.org/downloads/windows/)
   if needed (3.10 or newer). Microsoft Store Python also works.
2. Double-click `Setup.bat`. It installs the Python packages and asks for your research field
   and comma-separated keywords. Include translations where useful, such as “medieval history,
   Mittelalter, Medieval Studies.” Press Enter at the country prompt to use the Europe list for
   professors. Setup keeps existing settings if run again.
3. For positions, double-click `Positions websites\run_positions.bat`. For professors, if you
   skipped topic IDs during setup, double-click `Professors\find_topics.bat` and search your
   field. Add the matching IDs under `topics` in `Professors\professors_config.yaml`, for
   example `topics: [T12345]` with the actual IDs you selected. Then run a professor batch file.
4. For a broad professor run, get a key at [OpenAlex settings](https://openalex.org/settings/api)
   and paste it into `openalex_api_key` in your local professor config.

The example YAML files document additional settings. To change field keywords later, edit
`fit_terms` in the professor config and `keywords` and `search_queries` in the position profile.
New installs keep European vacancies. Change `country_scope` to `all` in position settings for
worldwide results.

## 1. Professors

Finds researchers by topic, country and institution, and writes them to Excel with
clickable LinkedIn, ORCID, Google Scholar and website links.

| File | What it does |
|---|---|
| `run_professors_test.bat` | Germany, Austria and Switzerland only. Works without a key. A few minutes. |
| `run_professors.bat` | Every country in `professors_config.yaml`. |
| `find_topics.bat` | Find OpenAlex topic IDs in your discipline. |
| `get_openalex_key.bat` | Requests a free OpenAlex key by e-mail. With the key the daily budget is $1 instead of $0.10. |
| `professors_config.yaml` | Field topics, countries, limits, fit keywords, optional search API. |
| `known_contacts.csv` | Names you already know or contacted; they get "Yes" in "Already known". |

Output: `Professors\output\Professors_<date>.xlsx`. The sheet "Read me" explains every column.

How it works: OpenAlex lists who published most in the configured topics, publication years and sources
at institutions in each country. Each person is checked (current institution, field share, h-index),
then ORCID gives the role title and any LinkedIn link the person declared, and Wikidata adds more
links. Rank comes from ORCID when available, otherwise it is estimated and marked "(est.)".

LinkedIn is never scraped, because its terms forbid it. "Profile" in the LinkedIn column is a verified
URL; "Search" opens a LinkedIn people search for the name and institution (sign in first). To find
more profile URLs automatically, add a Brave Search or Serper API key under `search_api`.

If the daily budget runs out, run again the next day: everything already fetched is cached and free.

## 2. Positions websites

| File | What it does |
|---|---|
| `European_PhD_Position_Sites.xlsx` | The list of sites: 254 entries for 45 countries plus Europe-wide sites, with one-click searches. |
| `run_positions.bat` | Reads the sites that can be read automatically and writes the ads that fit your profile. |
| `check_sources.bat` | Checks eligible links from your computer and fills the "Link check" column. |
| `build_registry.bat` | Rebuilds the list after you edit `sources.yaml`. |
| `profiles\my_field.yaml` | Your field: keywords, position types, language and security warnings. |
| `profiles\_template.yaml` | Starting point for another person's field. |
| `sources.yaml` | One entry per site; add a site here. |

Read automatically (tested in a live run on 29 Nov 2026): jobs.ac.uk (UK plus European ads),
academics.de, AcademicTransfer, ETH Zurich, Jobbnorge,
Arbetsformedlingen Platsbanken, and 13 Swedish university feeds on Varbi.

Not readable by a script, so they get search links in the workbook instead:
- EURAXESS: its robots.txt forbids automated access to searches and job pages.
- Academic Positions: its firewall refuses scripts (HTTP 403).
- Arbeitsagentur (AfA): its Jobsuche terms restrict automated access. Use its search links.
- LinkedIn, Indeed, StepStone, XING, Glassdoor: their terms forbid scraping. FindAPhD blocks scripts.

For EURAXESS and Academic Positions, a free account on each site lets you save a search and get
e-mail alerts; together with this tool that covers the Europe-wide boards.

Output: `Positions websites\output\PhD_positions_<date>.xlsx`, best matches first, with deadline,
days left, flags (for example "German required", "Ad written in German", export-control screening)
and a "New" mark for ads that were not there on the previous run.

The scraper respects robots.txt, waits between requests to the same site, and identifies itself.
Put your e-mail in `settings.yaml` (`contact_email`) so site owners can reach you.

## Where the private files live

The Python environment and both caches are in `%USERPROFILE%\.scientific_scraper`, outside OneDrive,
so thousands of small cache files are not synced. Delete that folder to start from scratch (the next
run rebuilds it). The Excel results stay in each tool's `output` folder.
Local YAML settings, results, contacts and caches are excluded from GitHub and the release ZIP.

## Tests

`run_tests.bat` runs the offline tests of both tools (no internet needed). Run it after any change.

For maintainers, run the tests after each major change, commit and push the change, then
double-click `build_zip.bat` to refresh `Scientific_Scraper_for_GPT.zip` from the commit.

## Moving the project to GPT or Codex

`GPT_START_HERE.md` says how to hand the folder over, with a first prompt to paste. `AGENTS.md` holds
the rules an AI coding agent must follow, `HANDOFF.md` the design, every data source and what was
verified, and `ROOMS_FOR_IMPROVEMENT.md` the backlog in order of value.
