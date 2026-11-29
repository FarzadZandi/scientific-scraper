# Handing this project to GPT

This folder is complete and self-contained: code, settings, tests, documentation and the backlog.
Nothing else is needed from the chat where it was built.

## Option A: Codex (best for changing code)

The folder already sits in `Codex Projects`. Open `Scientific Scraper` as a Codex project. Codex
reads `AGENTS.md` automatically. Then paste the first prompt below.

## Option B: ChatGPT

Upload `Scientific_Scraper_for_GPT.zip` (source and templates from the latest Git commit) to a ChatGPT
project or chat, then paste the first prompt below. ChatGPT cannot run the tools on your PC; it
returns changed files, which you copy into the folder and test with `run_tests.bat`.

## First prompt (copy and paste)

```
You are taking over "Scientific Scraper", two Windows double-click tools I use for my PhD search:
a professor finder (OpenAlex, ORCID, Wikidata -> Excel with LinkedIn links) and a PhD-position
scraper for European job sites (-> Excel, plus a registry of 254 sites with search links).

Read AGENTS.md first and follow its hard rules (robots.txt, no scraping of LinkedIn or sites that
block scripts, a source counts as automated only after a live run on my PC, offline tests with
every change). Then read HANDOFF.md and ROOMS_FOR_IMPROVEMENT.md.

Step 1: run the tests (python tests/run_all.py) and tell me the result in two lines.
Step 2: propose the next three backlog items you would do, one line each, with what I would get.
Wait for my choice before you change code. Keep explanations short and plain; I run everything
by double-click, so every new feature needs a .bat file or a setting in a YAML file.
```

## What I (the owner) still do myself

- Request the free OpenAlex key (`Professors\get_openalex_key.bat`, then click the link in the
  e-mail and paste the key into `professors_config.yaml`). Needed for a broad professor run.
- Save searches with e-mail alerts on EURAXESS and Academic Positions (free accounts): the two
  largest Europe-wide boards cannot be read by a script.
- Optional: a Brave Search or Serper API key for more verified LinkedIn URLs.
