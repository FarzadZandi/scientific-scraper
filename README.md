# Scientific Scraper

Two Windows tools for finding researchers and PhD positions in the field you choose.

## Setup

1. Download and extract the ZIP. Install [Python for Windows](https://www.python.org/downloads/windows/)
   if needed (3.10 or newer). Microsoft Store Python also works.
2. Double-click `Setup.bat`. It installs the packages when needed and opens the Windows app.
3. In **Professors**, under **Describe your field**, type a few keywords separated by commas (phrases of two
   or three words work best, for example `family business, innovation management`) and choose **Build my
   field**. In about a minute the app shows the OpenAlex topics of your field in three groups (core,
   adjacent and subfield) with their weights. Click a topic that does not fit to leave it out. Check the
   translations of your keywords: each one is marked "check" until you edit it, remove it or choose **Looks
   right**. Then choose **Save my field**. A copy of your previous settings goes to `Professors\output`
   first (keys left out).
4. Under **Countries and settings**, choose the countries, the people per country on the main list (default
   300), the journals (**Automatic** decides per country) and the search length: **Finish in one day** fits
   a search of all of Europe into one day's free allowance; **Full search** may continue the next day.
5. Add an OpenAlex key with **Get a free key**. The key is free and needs no payment card. The dollar figures
   in the activity log count a free daily allowance ($1 a day with the key), not a charge; the app shows how
   much of it the last search used.
6. Choose **Quick run** to test the first three countries, or **Find professors**. When the run finishes,
   the app shows how many people each country has on the main list and on "More candidates", and opens
   the workbook.
7. Under **Complete the list**, finish the list institution by institution. Every university active in your field
   should have at least 2 confirmed professors, every research institute or hospital at least 1 PI. Tick what to
   search (universities, research institutes, hospitals), then:
   - **Build institution list**: every university, institute and hospital of your countries, with its papers in
     your topics and in your core topics. The app shows how much of the day's free allowance it used.
   - **Search institution websites**: reads the websites of the institutions active in your field and still below
     target (never a search engine) and adds the professors and PIs it finds.
   - **Your worklist** (shown in the app): the 20 most active institutions below target per country, with a
     counter ("Germany 1-20 of 54") and **Next 20** for the next ones. **Open my worklist** opens it in Excel,
     each institution with search links you open in your own browser. Paste the address of the right people page
     in the yellow column (or save the page with Ctrl+S), save the file, then choose **Read the pages I pasted**
     (or **Read pages I saved**). What you typed stays when you show the next 20.
   After each of these the workbook and the worklist are updated and the app shows "X of Y universities and X of Y
   institutes and hospitals reached the target".
8. **Do everything** runs it all in this order: Build my field (when your keywords changed), Find professors, Build
   institution list, Search institution websites, update the workbook, then opens your worklist. Each step can be run again on its own.
   A step that stops at the daily allowance keeps what it found; run it again the next day.
9. In **PhD positions**, enter your field name and keywords (the app fills them from your field when they
   are empty), then choose **Find PhD positions**. The reviewed translations of your field keywords are
   matched too, unless you untick that box.
10. Use **Activity log** to follow a run and **Open workbook** to open the latest result.

**Advanced: choose topics by hand** still searches OpenAlex topics by name; topics added there count fully.
The app saves only the settings you change, so the comments in the YAML files stay. The example YAML files
document advanced settings. New installs keep European vacancies by default.

## 1. Professors

Finds researchers by topic, country and institution, and writes them to Excel with
clickable LinkedIn, ORCID, Google Scholar and website links.

| File | What it does |
|---|---|
| `run_professors_test.bat` | Quick run for up to your first three configured countries. |
| `run_professors.bat` | Every country in `professors_config.yaml`. |
| `find_topics.bat` | Find OpenAlex topic IDs in your discipline. |
| `get_openalex_key.bat` | Requests a free OpenAlex key by e-mail. With the key the daily budget is $1 instead of $0.10. |
| `professors_config.yaml` | Field topics, countries, limits, fit keywords, optional search API. |
| `known_contacts.csv` | Names you already know or contacted; they get "Yes" in "Already known". |

Output: `Professors\output\Professors_<date>.xlsx`. The sheet "Read me" explains every column.

**Coverage and the website step in the workbook.** Each workbook also has:
- **Universities** and **Research institutes & hospitals** (Excel allows 31 characters in a sheet name): one row
  per institution active in your field, with its category, network, city and website, its papers in your topics
  (from the institution database), the people on the main list and on "More candidates", how many of them are
  confirmed, the target (2 per university, 1 per institute or hospital), the status (reached, below target, nobody
  found), the names, and the next step. **Active in your field** means at least 10 works in your core topics
  there in the period (`coverage: active_min_works`; in a big country more: `active_share_of_country`, 0.2% of
  the country's core-topic works), or at least 3 people there on the finder's lists (`active_min_people`). Only
  places that can supervise doctorates count: funders, government bodies, central banks and international
  organisations get no target, nor do institutes the institution database marks "supervision likely: no", nor
  names that are plainly banks, ministries, UN bodies or funders (`exclude_names`; they are listed at the end of
  the Coverage sheet). Confirmed means a rank stated in ORCID (professor, associate or assistant professor) or a
  professor title on the institution's own website. Most core-topic works first, per country.
- **Coverage**: per country, how many universities, institutes and hospitals are active in your field, how many
  reached the target, how many are below it, how many were left out, and the works needed to count as active.
- **Website only**: professors and PIs found only on websites (not in OpenAlex), with the page they are on.
- **Website - to check**: website people that are not merged yet (see below); they do not count toward targets.

Next to the workbook, **Worklist_<date>.xlsx** lists the institutions below target: 20 per country at a time, the
most active first, with search links and a yellow column for the page address. The app's **Next 20** (or
`find_on_websites.bat`, choice 4) shows the next ones.

When the website step (`find_on_websites.bat` or the app) has run for the same field, its results are merged.
By default (`coverage: web_merge: strict`) only people with a professor title whose own line or unit names a
specific term of your field (one of your keywords or its translation, not a broad word) are merged; everyone else
goes to "Website - to check". Merged people already listed get the title from their institution's page ("Title on
the institution's website", with the page in "Website evidence") and 5 extra points (`coverage: web_title_bonus`);
people OpenAlex knows but the finder did not list are added to "More candidates" with "Found by: website"; the
others go to "Website only". Nobody moves to the main list on a website result alone: someone on "More candidates"
moves up only when their own institution's website confirms the title (two sources: the finder and the website) and
the new score reaches the main list. With `web_merge: all` every website person is merged, and anyone confirmed whose
new score reaches the main list moves up. Every website result of the same
field is used, and for each institution the newest reading counts, so nothing is lost when a website run stops early.
The finder's own `.json` list is never changed. To update a workbook after a website run without searching again,
the app does it for you, and so does every choice of `find_on_websites.bat`; on the command line:
`python -m professor_finder coverage`. What you typed in "My status"
and "Notes" stays. If the workbook is open in Excel, the update goes to a copy named `..._updated_<time>.xlsx`.

How it works: the tool collects wide, then scores and ranks.
- **Collect.** For each country OpenAlex lists every author of recent papers in your topics with an
  author there (with a free key every page is read; without one only the 200 most active authors per
  batch of topics). It also takes authors whose OpenAlex profile lists one of your topics (with expanded
  topics: a core topic) and whose last known institution is in the country, and, when the institution database exists and a list could not be
  read in full, the authors at the country's most active institutions. "Found by" says which list.
- **Place.** Each person is listed at their current institution in the country. If OpenAlex only knows a
  last institution abroad but their 2025-26 papers name an institution in the country, they are listed
  there with the note "Institution from recent papers".
- **Score.** The Supervisor score (0-100) is mostly the share of the person's main topics in the field,
  then rank evidence (ORCID role title, else an estimate; universities of applied sciences count less),
  field papers, fit to your keywords, h-index and recent papers. In the fit, terms that field expansion took
  from OpenAlex keyword lists count 1 (`fit_related_weight`); your own keywords keep the weight of their theme
  (2). With expanded topics from `expand_field.bat` every topic finds people, but core topics carry the score: adjacent and subfield
  topics count little, and less again for people without a single core-topic paper. A first paper 45 or
  more years ago gives the estimate "Likely emeritus". "Why listed" shows the numbers. Each country's
  list is sorted by this score.
- **Floors and targets.** Only the floors remove people (`floor_field_works: 1`, `floor_field_share: 0`,
  `floor_h_index: 0`). `min_field_works`, `min_field_share` and `min_h_index` are targets: missing one
  lowers the score. A rank removes a person only when ORCID states it (`exclude_ranks`).
- **Details and lists.** For each country's best-scored people the tool reads their papers (key paper,
  latest field paper, exact count) and ORCID; Wikidata adds links. The sheet "Professors" shows people
  with a score of at least `min_supervisor_score` (default 50), at most `max_per_country` (default 300,
  0 = no limit). The sheet "More candidates" holds the next band (`more_candidates`: score 35 and up, at
  most 1,000 per country). Everyone else who passed the floors is "below the line": counted on "By
  country" and listed, with the reason, in `<workbook>_below_the_line.csv`. ORCID (free) is read for
  everyone who can reach either sheet; a visiting or adjunct role in ORCID does not count as a rank.
- **Journals.** `core_journals_only: true` keeps CWTS core journals, `false` uses all journals (needed for
  history and similar fields), `auto` decides per country: all journals when core journals hold less than
  25% of the field's works there (with expanded topics: of the works in the top-weight core topics).

Before it starts, every run logs its estimated OpenAlex cost (an upper estimate) and its allowance mode.
`allowance_mode: one_day` (default) fits a full Europe run with expanded topics into one day of the free
OpenAlex allowance ($1 a day with a free key; estimate about 80%): it leaves out authors with a single
field paper in the lists unless their profile lists a field topic, profiles with fewer than 5 works, the
lists of topic batches with only adjacent or subfield topics, and the papers of people outside the best
`max_per_country`. `allowance_mode: full` reads everything (estimate 125-150% of a day). With `max_run_cost_usd` it stops cleanly at that amount; it always stops cleanly when the daily
allowance is used up. Run it again the next day to continue: everything already fetched is cached and free.

LinkedIn is never scraped, because its terms forbid it. "Profile" in the LinkedIn column is a verified
URL; "Search" opens a LinkedIn people search for the name and institution (sign in first). To find
more profile URLs automatically, add a Brave Search or Serper API key under `search_api`.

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

## Search through institutions

On the Professors page, under **Search through universities and research institutions**, the research terms start with your field keywords; edit them freely (**Fill from my field** fills them in again). With **Also search each country in its own languages** ticked, each country is also searched with the first reviewed translation of every field keyword into its languages (German for Germany and Austria; German, French and Italian for Switzerland), and everything ends up in one workbook. You can enter an institution name to narrow the registry search. Click **Search institutions**, then **Open workbook**. Once the institution database below exists, this search uses your OpenAlex topics to pick each country's most active institutions; without it, it reads the registry pages.

The Coverage sheet shows how much of the active ROR registry matched and how much the app read. ROR covers many types of research organizations. Its name search ranks matches and can also return related organizations. Each institution with a listed website gets clickable Google searches with and without a professor title, which you open yourself. The tool never needs a paid key. Under **Advanced, optional** you can enter a Serper key (a paid search service with free trial credits); it is used for this run only, and the app then collects up to five on-domain result pages per query for human review. Check the person's current role and subject before counting them. This search does not open staff pages; **Complete the list** (above) reads institution websites. The default pilot reads one registry page per country and allows 12 automatic queries per run.

## Institution database

Double-click `Professors\build_institution_db.bat`. It builds one list of Europe's research institutions in 41 countries from three free sources:

- the open ROR registry (downloaded again only when a newer release exists),
- every institution OpenAlex lists per country (joined to ROR by ROR ID, else by website or exact name; institutions only OpenAlex knows are added),
- ETER, the European Tertiary Education Register, for "university of applied sciences" and "can award doctorate", when its data can be read (or from an ETER export you set as `eter_file`).

Kept are universities, research institutes (also institutes run as a GmbH or gGmbH, Fraunhofer, Max Planck, Leibniz, Helmholtz, CNRS, CSIC, CNR and similar), and university hospitals, teaching hospitals and research clinics. Hospitals, companies, archives and "other" organisations are kept only with research evidence: research words in the name, a university hospital name or a link to a university, membership of a research network, or enough papers in OpenAlex. Every row has a **category**, its **parent** and **network**, its **source** (ROR, OpenAlex or list) and the rules that kept it and set its category. Categories: university, research institute (research is its main purpose: Fraunhofer, Max Planck, Leibniz, Helmholtz, academies' institutes, CNRS units, national labs, economic research institutes), hospital, and, with no coverage target, funder, government body, central bank or regulator, international organisation and other. **Supervision likely** (yes, unclear, no) says for research institutes and hospitals whether a doctoral researcher could be supervised there (yes: a research network, a university parent or link; hospitals: university hospitals only). **Doctorate** says for universities whether they award doctorates in their own right or with a partner university (by law in DE, AT, CH, NL, BE, FI and DK; ETER where it says so; otherwise unknown). The rules are settings under `institution_search` in `professors_config.yaml`.

The result is `Professors\output\Institutions_Europe_<date>.xlsx`: one row per institution with its rank in the country by papers in your topics, plus the sheets Countries, Rules (what each rule adds per country), Category changes (counts before and after, and every institution whose category changed), Official counts (Fraunhofer, Max Planck, Leibniz, Helmholtz, CNRS, CSIC, CNR, UK providers), Left out (organisations with papers that the rules did not keep) and Read me. A `_summary.txt` and an `_audit.txt` come with it. A run uses a few percent of the free daily OpenAlex allowance and stops cleanly at 40% (`max_share_of_daily_allowance`).

To check your own list of institutions, drag the Excel or CSV file onto `build_institution_db.bat`, or name it under `check_lists`. The sheet "Check lists" then says for every name whether it is in the database, a possible match to check, left out (and why) or not found. With `add_missing_from_lists: true` missing names are added (source "list").

Once the database exists, **Search institutions** in the app uses it: for each country it searches the universities, research institutes and hospitals with the most papers in your topics (`top_per_country`, default 20). Run the .bat again after you change topics. Countries without data, or topics without counts, still use the registry pages as before. Without an OpenAlex key only the 200 most active institutions per country are counted, so small ones may show 0 field works.

## Field expansion

Double-click `Professors\expand_field.bat` and type a few keywords for your field, separated by commas, for
example `entrepreneurship, family business, innovation management, strategy` or `medieval history`. The tool looks
them up in OpenAlex and Wikidata and opens `Professors\output\Field_<date>_<keywords>.xlsx`:

- **Topics** in three tiers, each with a weight and the reason it was chosen: **core** topics (what your keywords
  are about, weight 0.75 to 1), **adjacent** topics (where the most active authors in the core topics also publish,
  0.5 to 0.75) and **subfield** topics (other topics of the OpenAlex subfields that hold several core topics, when
  those authors publish there and your keywords appear there more often than usual, 0.5). Candidates that were left
  out, and topics in your settings that the keywords did not find, are listed too.
- A keyword that is too broad (a single word such as "strategy") never adds topics on its own: it is used only inside
  the subfields of your other keywords, and the workbook says so. Use phrases of two or three words where you can.
- **Keywords**: related English keywords from OpenAlex.
- **Translations**: your keywords in other European languages from Wikidata. Wikidata often lists other meanings first
  (a song called "Family Business", a company called "Strategy"), so an item is used only when its description reads
  like a concept and Wikidata classes it as a concept or field of study. Every translation is marked "check".
- **Journals**: whether to keep `core_journals_only` on. History and similar fields need it off.

Back in the window, type **Y** to save the result in `professors_config.yaml` (your current topics are replaced),
**K** to keep your current topics and add the new ones, or press Enter to change nothing. Saving keeps a copy of the
old file in the output folder (`professors_config_<date>.yaml.bak`) with the keys left out (paste your OpenAlex key
again if you ever restore it). It writes the topics, their weights and tiers (`topic_weights`), one fit-term theme per
keyword (your own themes stay), `core_journals_only` and a record of the run (`field_profile`). Countries, keys and
other settings stay as they are. A run costs about two US cents of the OpenAlex budget; running it again with the same
keywords within 30 days is free.

Optional settings under `field_expansion:` in `professors_config.yaml`, with their defaults: `min_share: 0.01`
(share of a keyword's works a core topic needs), `min_lift: 3` (times its usual share), `broad_below: 0.10`,
`max_core: 40`, `max_adjacent: 40`, `adjacent_min_author_share: 0.02`, `subfield_min_core: 2`,
`subfield_min_authors: 2`, `subfield_min_lift: 2`, `max_subfield: 40`, `fit_weight: 2`, `languages` (30 European
languages) and `max_cost_usd: 0.10`. Command line:
`python -m professor_finder.field_expand --keywords "..." [--write] [--keep-current] [--core-only]`.

## Web complement

The professor finder finds most professors through OpenAlex, but not all: new hires, people without a proper
OpenAlex record at their current institution, and PIs at hospitals and institutes who publish little in your
topics. The web complement looks for them on the institutions' own websites. **Its automatic step finds people
at some institutions; the worklist covers the rest.** Many university sites cannot be read by a program within
the rules (bot checks, staff lists built by JavaScript, staff in a separate research portal, departments deep
in the site), so the worklist is the main path: you find the right page in your own browser, the tool reads it.

**Step 1, automatic.** Double-click `Professors\find_on_websites.bat` and choose **1**. It reads the finder's
newest output (main list and "More candidates") and counts, per institution, the professors whose rank ORCID
states. A university needs at least 2, a research institute or hospital at least 1, but only when the
institution is active in your field (field works in the institution database, people on the finder's lists, or
your field's terms on its website). For every institution below that target it reads the institution's own
website: robots.txt, the sitemap, the homepage and links that look like people, team, staff, chair or department
pages in the country's languages, at most 15 pages per institution. It never uses a search engine, waits 2
seconds between requests to the same site (or the site's crawl-delay), never bypasses a bot check, and keeps only
name, title, unit, institution and page link: e-mail addresses and phone numbers are removed from every page
before it is read or saved.

A person is kept when their title says they can supervise a doctorate there (table below) and your field's terms
stand in their own line or block (chair, group, the text next to the name) or, when that line names no topic, in
their unit's heading; people the finder lists are kept anyway. People with a title whose own line names another
topic go to the sheet **Left out (other field)**. Chair names such as "Entrepreneurship (Prof. Patzelt)" give
the person in the brackets.

**Step 2, the worklist (your turn).** The sheet **Worklist (your turn)** lists every institution still below
target, most field papers first, with one plain reason (bot check, script-built staff lists, staff in a separate
portal, closed by robots.txt, no field unit found in N pages, too few professors on the pages read, not read
this run), what to do, and ready-made Google, Bing and DuckDuckGo searches that you open in your own browser.

- Paste the address of the department's or chair's people page in the yellow column (several addresses may
  share a cell; "Checked on" is for your own note).
- Where the tool cannot read the site (bot check, script-built list, robots.txt), open the page in your
  browser, save it with **Ctrl+S** (".html" or "Webpage, single file" ".mhtml") next to the workbook and write
  the file's name in **Saved page file**. The tool reads the saved file and makes no request to the site.
- Save the workbook, run `find_on_websites.bat` and choose **2** (or drop the workbook onto it). The result is
  `Web_complement_<date>_worklist.xlsx`; the earlier people stay in it.

A page you paste or save counts as your field's people page: everyone with a professor or PI title on it is
kept unless their own line names another topic. Titles are read next to the name, in table cells, in
definition lists ("Position: Professor") and in a person's page header. For people listed without a title (for
example "dr. Carine van Rhijn"), the tool opens their own page linked from yours (same site, at most
`profile_pages` per page) and reads the title under the name. When a list is split into pages (2, 3, next), the
next pages are read too. Tabs count as headings: people under a tab such as "Adjunct professors" or "Honorary
professors" are not kept. A page that gives no answer (timeout, server error) is tried once more after the other
pages; if it still gives none, the institution goes back on the worklist as "No answer, try again", with its
addresses already filled in.

**What counts as your field, and who is kept** (checked on 120 institutions the tool was never tuned on). One of
your keywords as a phrase ("innovation management") or its translation counts next to a person; broad words
("innovation", "strategy", "management") count only when two different ones stand together, one of them from your
own keywords. A head counts only for a research unit: with a professor title, as the leader of a research group,
lab or chair, or as the head of an institute, department or centre of a university; deputies and heads of hubs,
schools, teams, business units, research areas, services or commissions are listed as "Research manager (not kept)"
on the sheet Left out. Press, event, newsletter, governance, member-list, service and contact pages are not read
for people; research fellows and consortium partners are not the institution's own staff; a page of the parent
organisation (fraunhofer.de) does not count for one of its institutes. An institution that an earlier run for the
same field read to the end is not read again (`web_complement.reread_done: true` reads it again).

**Field match and names.** For every person the workbook and the JSON say where your field shows: *own line*
(their chair, group or the text next to the name), *unit* (the heading of their unit, or of the page you chose)
or *page only* (a neighbouring field on a page you chose: kept, but rank them lower). When a page gives initials
only ("A. Boonstra"), the full name comes from the finder's lists or OpenAlex when they match the same person;
**Name on the page** keeps the page's form.

**Saved pages without a worklist.** Choose **3** in `find_on_websites.bat`, or drop a saved page (or a folder of
them) onto it, and type the institution's name. No request is made. Save the people pages of the people listed
without a title into the same folder to have their titles read as well.

The workbook `Professors\output\Web_complement_<date>.xlsx` (and a `.json` the finder's workbook can merge later):

- **New people**: people the finder did not list, with the title as written, a confidence (high: title next to
  the name on a people page of the right unit or in the person's own page header), the evidence link, and
  whether OpenAlex knows them. Each person is matched to the finder's lists, then to its below-the-line list,
  then (only when still unknown) to OpenAlex with an author search, within 20% of the free daily allowance.
- **Confirmed titles**: people the finder already lists, with the title their institution's page gives.
- **Universities below target** and **Institutes below target**: before and after the web step, with the reason.
- **Worklist (your turn)** and **Left out (other field)**: see above.
- **No field activity**: institutions without field works or field terms.
- Google Scholar: a profile link when Wikidata has one, otherwise a search link you click. Scholar is never read.

**Which titles count.** People who can supervise a doctorate there, as the supervisor of record or as the
regular second supervisor in a permanent or tenure-track post. Where the right to supervise comes with the
habilitation (Germany, Austria, Poland, Czechia, Slovakia; France with the HDR), the habilitation or a
professorship is what counts; elsewhere the assistant professor level does. The same word can mean different
things: "docent" is an assistant professor in Belgium and Slovenia, an associate professor in Sweden and
Czechia, and a teaching post in the Netherlands; "lektor" is an associate professor in Denmark and Sweden and a
language teacher in Germany and Poland; "lecturer" counts in the UK and Ireland only; "profesor asociado" is a
part-time post in Spain. Status words (emeritus, visiting, guest, adjunct, honorary, former) never count.

| Language | Counts (can supervise) | Does not count |
|---|---|---|
| English | professor, associate and assistant professor, reader, senior lecturer and lecturer (UK, Ireland, Malta, Cyprus), chair, head of institute or department, group leader, PI, director of research | postdocs, research fellows and scientists, senior researchers, teaching fellows, lecturers outside the UK and Ireland, visiting, adjunct, honorary, emeritus, professors of practice |
| German | Univ.-Prof., Professor(in), W3, W2, apl. Prof., Jun.-Prof., W1, Tenure-Track- and Assistenzprofessur, assoz. Prof., ao. Univ.-Prof., PD, Priv.-Doz., Dr. habil., Lehrstuhlinhaber(in), Institutsleiter(in), (Nachwuchs-)Gruppenleiter(in), Arbeitsgruppenleiter(in), Chefarzt/-ärztin | wissenschaftliche(r) Mitarbeiter(in), Akademische(r) (Ober-)Rat/Rätin, Lehrkraft, Dozent(in), Lektor(in), Senior Lecturer, Oberassistent(in), Universitätsassistent(in), Honorar-, Gast-, Senior- and Vertretungsprofessur, emeritus |
| Dutch | hoogleraar (also bijzonder), universitair hoofddocent (UHD), universitair docent (UD), docent in Belgium (the first permanent rank), afdelingshoofd, groepsleider | docent and lector in the Netherlands (teaching posts), onderzoeker, postdoc, promovendus, gastmedewerker, emeritus |
| French | professeur des universités, professeur (ordinaire, associé and assistant in Switzerland and Belgium), maître de conférences HDR, directeur de recherche, chargé de recherche with HDR or leading a team, chargé de cours in Belgium, privat-docent, chef d'équipe, directeur d'unité | maître de conférences without HDR and chargé de recherche not leading a team (co-supervisors only), professeur associé in France (part-time), chargé de cours in France, ATER, ingénieur de recherche, doctorant, post-doctorant, émérite, invité |
| Italian | professore/professoressa ordinario/a, associato/a, ricercatore a tempo determinato tipo B (RTD-B), ricercatore in tenure track (RTT), ricercatore a tempo indeterminato, professore aggregato, direttore, responsabile scientifico | RTD-A, assegnista, borsista, dottorando, professore/docente a contratto, cultore della materia, tecnico, emerito |
| Spanish and Catalan | catedrático/a, profesor/a titular, contratado/a doctor/a, permanente laboral, agregado/a, ayudante doctor/a, lector/a (Catalonia), investigador/a principal, profesor/a de investigación, investigador/a científico/a, Ramón y Cajal | profesor/a asociado/a (part-time), colaborador/a, sustituto/a, interino/a, ayudante without doctorate, investigador/a predoctoral or postdoctoral, becario/a, Juan de la Cierva, emérito/a, visitante |
| Portuguese | professor catedrático, associado, auxiliar, coordenador, adjunto, investigador coordenador, principal and auxiliar | assistente, bolseiro, doutorando, pós-doc, investigador júnior, professor convidado |
| Polish | prof. dr hab., profesor, profesor uczelni (prof. ucz., prof. UW and similar), dr hab., kierownik zakładu or katedry | dr without habilitation (adiunkt), asystent, wykładowca, lektor, doktorant |
| Czech and Slovak | prof., doc. (docent), vedoucí katedry | odborný asistent, asistent, lektor, vědecký pracovník, doktorand |
| Swedish | professor, biträdande professor, universitetslektor, lektor, docent, forskarassistent, prefekt, forskargruppsledare | adjunkt, postdoktor, doktorand, adjungerad, gästprofessor, emeritus |
| Danish | professor (also MSO), lektor, adjunkt, institutleder, forskningsleder, gruppeleder | postdoc, ph.d.-studerende, videnskabelig assistent, undervisningsassistent |
| Norwegian | professor, førsteamanuensis, instituttleder, gruppeleder | universitetslektor, førstelektor, dosent (teaching posts), stipendiat, postdoktor, professor II |
| Finnish | professori, apulaisprofessori, yliopistonlehtori, dosentti, akatemiatutkija, tutkimusjohtaja, ryhmänjohtaja | tutkijatohtori, väitöskirjatutkija, yliopisto-opettaja, lehtori |
| Icelandic and Estonian | prófessor, dósent, lektor (Iceland); professor, kaasprofessor, dotsent (Estonia) | nýdoktor, doktorsnemi, stundakennari; järeldoktor, nooremteadur, lektor (Estonia) |
| Other languages | full, associate and assistant professor ranks (redni, izredni profesor and docent; egyetemi tanár, docens and adjunktus; profesor and conferențiar universitar; Prof. Dr., Doç. Dr. and Dr. Öğr. Üyesi; καθηγητής, αναπληρωτής and επίκουρος καθηγητής; професор and доцент), conducător de doctorat | asistent, lektor, lector universitar, Öğr. Gör., Arş. Gör., λέκτορας, асистент, викладач, tanársegéd |

Settings are under `web_complement` in `professors_config.yaml` (targets, pages per institution, own pages per
pasted page, institutions per country, extra field terms, the OpenAlex share). Command line:
`python -m professor_finder.web_find [--countries DE,AT] [--institutions "name or ID; ..."] [--from-worklist [file]] [--from-saved <file or folder> --institution "<name>"] [--estimate-only] [--offline]`.
