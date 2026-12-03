# AGENTS.md: Scientific Scraper

Instructions for an AI coding agent (Codex, ChatGPT, or any other) that takes over this folder.
Read this file, then `HANDOFF.md` (design and verified facts per data source), then
`ROOMS_FOR_IMPROVEMENT.md` (the backlog, in order of value).

## What this is

Two tools for a doctoral applicant in management research (entrepreneurship, family business,
strategy, innovation, international business, digitalization and SMEs). Both run on Windows by
double-click and write Excel files.

1. `Professors/` (package `professor_finder`): finds researchers in the field worldwide through
   OpenAlex, adds ORCID and Wikidata details, and writes one row per person with country,
   institution, estimated or declared rank, fit to the owner's profile, key papers and clickable
   LinkedIn, ORCID, Google Scholar and website links.
2. `Positions websites/` (package `position_scraper`): reads PhD-position sites that allow automated
   reading, scores each ad against a field profile, flags gates (required local language, security
   screening, self-funding) and writes the matches to Excel. It also builds
   `European_PhD_Position_Sites.xlsx`, a registry of 254 European sites with one-click searches.

Built and live-tested on 29 Nov 2026. `Setup.bat` creates local settings and a field profile from
the public templates. The original owner's profile, if present, stays local.

## Environment you must respect

- Windows 11, Python 3.12 from the Microsoft Store, project folder inside OneDrive.
- The owner does not use a command line. Every feature needs a `.bat` entry point or a YAML switch.
  `.bat` files must have CRLF line endings.
- `_tools/ensure_env.bat` creates the virtual environment once in `%USERPROFILE%\.scientific_scraper\venv`.
  Not in AppData: Store Python silently redirects AppData writes and the venv check then fails.
- Caches live in `%USERPROFILE%\.scientific_scraper\cache\<tool>` (`cache_dir: auto`), so OneDrive does
  not sync thousands of small files. Keep SQLite and caches out of OneDrive.
- YAML 1.1 reads an unquoted `NO` (Norway) as `false`. Quote ISO codes; `config.py` also repairs it.

## Hard rules

1. Never scrape LinkedIn, Indeed, StepStone, XING or Glassdoor: their terms forbid it. They stay
   `link_only` with ready-made search links. LinkedIn URLs come only from ORCID, Wikidata or an
   optional search API (Brave or Serper) that the owner configures.
2. Respect robots.txt (Google semantics: longest matching rule wins, `*` and `$` wildcards). Never
   bypass bot protection (Cloudflare 403, challenges, CAPTCHAs). A site that refuses becomes
   `adapter: link_only` with a short `why_not`.
3. Mark a source as automated only after a live run from the owner's computer has read it, and write
   what was checked and when into its `verified:` field. A browser check is not enough: EURAXESS and
   Academic Positions both looked readable in a browser and both refuse scripts.
4. Honest User-Agent (optional contact e-mail from `settings.yaml`), at least 2 s between requests to
   the same host (a robots.txt crawl-delay wins), cache everything, and never let one failing site stop
   a run. Every source reports ok, partly blocked, blocked or error.
5. Public research metadata only. Never collect e-mail addresses or phone numbers. Public university and
   institute pages (department, chair, team and staff pages) may be read where robots.txt allows it, at
   the usual polite rate, to find and confirm professors and group leaders. Keep only name, title, unit,
   institution and the page link. (Owner's decision, 1 Dec 2026.)
   Free only: every feature must work with free sources, without a payment card. A full run must fit
   in the free daily OpenAlex allowance or continue cleanly the next day. Paid keys are never required.
6. Everything a user may want to change lives in YAML: `sources.yaml`, `profiles/*.yaml`,
   `settings.yaml`, `professors_config.yaml`. A new site or a new profile should need no code when
   an existing adapter fits.
7. Run the tests before you hand anything back (`run_tests.bat`, or `python tests/run_all.py` with the
   requirements installed). Add a test with every fix. Tests stay offline: web traffic is faked.
8. For anything written for the owner: plain, short English. No e-mail automation: his Gmail is never
   used, and Outlook only with his explicit consent each time. Results are files he can open (Excel, .md).
   Job-alert e-mails that a user saves as files (.eml or .msg) into the tool's alert folder may be read
   for title, institution, country, deadline and link. The tool never opens a mailbox and never keeps
   sender or recipient addresses. (Owner's decision, 4 Dec 2026.)
9. After each major change, test, commit, push to GitHub and rebuild the ZIP from the commit with
   `build_zip.bat`. Keep personal settings, keys, contacts, drafts and outputs out of both.
   When the work is split across chats, workers commit locally only. The coordinating chat (HQ)
   accepts the work, then has it pushed to https://github.com/FarzadZandi/scientific-scraper and the
   ZIP rebuilt. The `HQ/` and `claude/` folders are local and git-ignored.

## Layout

```
Scientific Scraper/
  Setup.bat                   installs dependencies and opens the Windows app
  scraper_app/                desktop forms, local settings and run progress
  build_zip.bat               rebuilds the handoff ZIP from the current Git commit
  README.md                   for the owner: what each .bat does
  HANDOFF.md                  design, verified facts per source, open items
  ROOMS_FOR_IMPROVEMENT.md    backlog with acceptance criteria
  GPT_START_HERE.md           how this folder was handed over, first prompt
  requirements.txt            requests, openpyxl, PyYAML, beautifulsoup4, feedparser, python-dateutil
  run_tests.bat               offline tests for both tools
  _tools/ensure_env.bat       venv outside OneDrive, installs requirements once
  tests/                      test_professors.py, test_positions.py, test_cache_dir.py, run_all.py, fixtures/
  Professors/
    professor_finder/         http, openalex, orcid, wikidata, linkedin, scoring, finder, excel, config, countries
    professors_config.yaml    topics, countries, limits, fit terms, optional keys
    run_professors_test.bat   quick run for the first three configured countries
    run_professors.bat        every country in the config
    get_openalex_key.bat      requests a free OpenAlex key by e-mail (the owner clicks the link himself)
    known_contacts.csv        names he already knows; marked "Already known"
  Positions websites/
    position_scraper/         http, robots, profile, jsonld, geo, dedup, store, registry, runner, excel_out, adapters/
    sources.yaml              120 curated sites (per-country EURAXESS, Academic Positions, LinkedIn and
                              Indeed rows are generated in registry.generated_rows)
    profiles/                 my_field.yaml (local), _template.yaml
    settings.yaml             delay, detail-page limit, contact e-mail, default profile, cache_dir
    run_positions.bat, check_sources.bat, build_registry.bat
```

## Command line (what the .bat files call)

```
python -m professor_finder check | run [--countries DE,AT,CH] [--offline] | topics | get-key --email ...
python -m position_scraper run [--profile profiles/x.yaml] [--only id1,id2] | check | registry
```

## Pipelines in one paragraph each

Professors: OpenAlex `group_by=authorships.author.id` per country over the field topics (core
journals, 2019 to 2026, topic OR-lists in chunks of 10) gives the most active authors; each author
is checked (current institution in the country, field share of their top topics, h-index); ORCID
gives role title, department and self-declared links; Wikidata adds LinkedIn, Scholar and website
IDs; per-author works give the key and latest field papers and a 0 to 100 fit score; rank comes from
the ORCID role title or is estimated from career length and output and marked "(est.)". The run
stops cleanly when the OpenAlex budget is used up and resumes from the cache the next day.

Positions: each enabled source's adapter returns `Position` objects; `Profile.evaluate` sets the
position type (title first, ad text only when it explicitly offers a doctorate), the score (keyword
weights, title hits doubled, negative topics subtracted and damped when the title holds a strong field
term), the gates and the deadline; `Profile.keep` drops expired ads, unwanted types and low scores;
`dedup.dedupe` merges the same ad from several sites; `store.Store` remembers what was seen for the
"New" column; `excel_out.write` builds the workbook (Positions, Search links, Sources this run, Read me).
