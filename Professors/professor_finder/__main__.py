"""Command line: python -m professor_finder [run|topics|check|get-key|coverage] [options]

coverage rebuilds the newest workbook with the sheets "Universities", "Research institutes and hospitals",
"Coverage" and "Website only", merging every website result (Web_complement_*.json) of the same field."""
from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime
from pathlib import Path

import requests

from . import config as config_mod
from . import countries, coverage, excel
from .finder import Finder, to_dicts
from .http import Http
from .openalex import OpenAlex

HERE = Path(__file__).resolve().parent.parent


class Logger:
    def __init__(self, path: Path):
        path.parent.mkdir(parents=True, exist_ok=True)
        self.fh = path.open("a", encoding="utf-8")

    def __call__(self, msg: str):
        line = f"{datetime.now():%H:%M:%S} {msg}"
        try:
            print(line, flush=True)
        except UnicodeEncodeError:
            print(line.encode("ascii", "replace").decode(), flush=True)
        self.fh.write(line + "\n")
        self.fh.flush()


def cmd_run(cfg, args, log):
    if not cfg["topic_ids"]:
        log("Choose OpenAlex topics before running. Use find_topics.bat and add the IDs to professors_config.yaml.")
        return 1
    only = [c.strip().upper() for c in args.countries.split(",")] if args.countries else None
    if args.quick:
        groups = cfg["country_groups"]
        if not only:
            only = list(dict.fromkeys(c for group in groups if isinstance(group.get("countries"), list)
                                      for c in group["countries"]))[:3]
        if not only:
            log("Set at least one explicit country in professors_config.yaml for a quick run.")
            return 1
        cfg = {**cfg, "country_groups": [
            {**group, "max_per_country": min(5, int(group.get("max_per_country", 300) or 5))}
            for group in groups
        ]}
    if getattr(args, "no_cap", False):
        cfg = {**cfg, "country_groups": [{**group, "max_per_country": 0} for group in cfg["country_groups"]],
               "min_supervisor_score": 0, "more_candidates": {"max_per_country": 0}}
        log("No cap: every person who passes the floors is listed, best Supervisor score first.")
    finder = Finder(cfg, log=log)
    if finder.oa.api_key:
        log("OpenAlex key found: full daily budget ($1); every page of the author lists is read.")
    else:
        log("No OpenAlex key: small shared budget ($0.10/day) and only the first page of each author list "
            "(the 200 most active authors per topic batch). Fine for a test run of a few countries.")
    if args.offline:
        finder.http.offline = True
    if getattr(args, "estimate_only", False):
        est = finder.estimate(only_countries=only)
        log(f"Estimate only: {est.get('countries', 0)} countries, up to about ${(est.get('usd') or {}).get('total', 0):.2f}"
            f" of OpenAlex budget before cached answers. Nothing else was read.")
        return 0
    people = finder.run(only_countries=only)
    stamp = datetime.now().strftime("%Y-%m-%d_%H%M")
    tag = "".join(c for c in (getattr(args, "tag", "") or "") if c.isalnum() or c in "-_")
    name = f"Professors_{stamp}" + (f"_{tag}" if tag else "")
    out_dir = Path(cfg["output_dir"])
    out_dir.mkdir(parents=True, exist_ok=True)
    json_path = out_dir / f"{name}.json"
    json_path.write_text(       # the finder's own list: main list first, then 'More candidates' (field list_band)
        json.dumps(to_dicts(people) + to_dicts(finder.more), ensure_ascii=False, indent=1), encoding="utf-8")
    # the countries the finder searched (a country it did not reach before a stop is left out of the coverage)
    info = coverage.write_run_info(json_path, cfg, finder, list(finder.country_stats))
    if finder.below:
        excel.write_below(finder.below, out_dir / f"{name}_below_the_line.csv")
    merged = None
    try:                    # coverage sheets and earlier website results; never stops the run
        merged = coverage.build(cfg, people, finder.more, finder.below, info, out_dir, json_path, log)
    except Exception as exc:
        log(f"Coverage sheets left out ({exc.__class__.__name__}: {exc})")
    xlsx = excel.write(merged.people if merged else people, cfg, out_dir / f"{name}.xlsx", finder.http.stats,
                       finder.notes, country_stats=finder.country_stats, estimate=finder.cost_estimate,
                       more=merged.more if merged else finder.more, coverage=merged)
    if merged is not None:
        coverage.save_worklist(merged, cfg, json_path, log)
    s = finder.http.stats
    log(f"Done: {len(people)} professors" + (f" and {len(finder.more)} more candidates" if finder.more else "")
        + (f"; {len(finder.below):,} more below the line ({name}_below_the_line.csv)" if finder.below else "")
        + f" -> {xlsx}")
    log(f"Requests {s['requests']}, from cache {s['cache_hits']}, errors {s['errors']}, "
        f"OpenAlex cost ${s['openalex_cost_usd']:.4f}"
        + (f", budget left ${finder.http.openalex_remaining_usd:.4f}" if finder.http.openalex_remaining_usd is not None else ""))
    for n in finder.notes:
        log("NOTE: " + n)
    return 0


def cmd_coverage(cfg, args, log):
    """Rebuild the newest workbook (or --finder-output) with the coverage sheets and every website result of the
    same field. Nothing is asked from OpenAlex."""
    try:
        res = coverage.refresh(cfg, getattr(args, "finder_output", None), log=log, merge_web=not args.no_web)
    except ValueError as exc:            # no professor list yet, or not a finder output
        log(str(exc))
        return 1
    log(f"Done: {res['result'].text} -> {res['path']}")
    return 0


def cmd_worklist(cfg, args, log):
    """The worklist of the newest professor list (Worklist_<date>.xlsx): say what it shows; --next shows the next
    20 institutions of every country, --first the first 20; --read reads the pages pasted (and the files saved) in
    it with the website step, then updates the workbook and the worklist."""
    js = coverage.newest_finder_output(Path(cfg["output_dir"]))
    if js is None:
        log("No professor list yet (Professors_*.json in the output folder). Run Find professors first.")
        return 1
    path = Path(args.file) if getattr(args, "file", None) else coverage.worklist_path(js)
    if not path.exists():
        coverage.refresh(cfg, js, log=log)
    if not path.exists():
        log(f"No worklist yet: {path.name} was not written.")
        return 1
    if args.read:
        from . import web_find
        code = web_find.main(["--config", args.config, "--from-worklist", str(path)])
        if code:
            log("The website step stopped; output\\web_find_log.txt says why.")
            return code
        res = coverage.refresh(cfg, js, log=log)
        log(f"Done: {res['result'].text} -> {res['path']}")
        return 0
    size = coverage.settings(cfg)["worklist_size"]
    try:
        if args.next or args.first:
            coverage.page_worklist(path, 0 if args.first else 1, size)
    except ValueError as exc:            # open in Excel
        log(str(exc))
        return 1
    view = coverage.worklist_view(path)
    log(f"Worklist {path.name}: {view['shown']} of {view['total']} institutions below target shown")
    for cc, (a, b, n) in sorted(view["counters"].items()):
        log(f"  {countries.name(cc)}: {a}-{b} of {n}" if a else f"  {countries.name(cc)}: none below target")
    log(f"Done: worklist -> {path}")
    return 0


def cmd_websites(cfg, args, log):
    """The website step for the institutions active in your field and below target (the coverage sheets' list,
    the kinds in coverage.search_categories, at most web_complement.institutions_per_country universities and
    institutes_per_country institutes per country, the most active first), then the workbook and the worklist
    updated. find_on_websites.bat, choice 1."""
    from collections import Counter
    from . import web_find
    out_dir = Path(cfg["output_dir"])
    js = coverage.newest_finder_output(out_dir)
    if js is None:
        log("No professor list yet (Professors_*.json in the output folder). Run Find professors first.")
        return 1
    data = coverage.load_finder_output(js)
    rcfg = coverage.run_config(cfg, data["info"])
    res = coverage.build(rcfg, data["people"], data["more"], data["below"], data["info"], out_dir, js, log)
    s = res.settings
    web = cfg.get("web_complement") if isinstance(cfg.get("web_complement"), dict) else {}
    caps = {True: int(web.get("institutions_per_country", 40) or 0), False: int(web.get("institutes_per_country", 40) or 0)}
    ids, per = [], Counter()
    for place in res.rows:
        if place.category not in s["search_categories"] or coverage.status_of(place, s) == "reached":
            continue
        uni = place.category == "university"
        if caps[uni] and per[(place.country, uni)] >= caps[uni]:
            continue
        per[(place.country, uni)] += 1
        ids.append(place.ident)
    if not ids:
        log("Every institution active in your field reached its target: no website to read.")
        return 0
    log(f"Website step for {len(ids)} institutions below target ({', '.join(s['search_categories'])})")
    code = web_find.main(["--config", args.config, "--institutions", "; ".join(ids)])
    if code:
        log("The website step stopped; output\\web_find_log.txt says why. Pages already read are kept.")
        return code
    done = coverage.refresh(cfg, js, log=log)
    log(f"Done: {done['result'].text} -> {done['path']}")
    return 0


def cmd_core_works(cfg, args, log):
    """Count, per institution, the works in the field's core topics (institution database), for the coverage
    sheets: an institution is active in the field by its core-topic works. Skipped when every topic is core."""
    from . import institution_db as idb
    core = coverage.core_topics(cfg)
    if not core or set(core) == set(cfg["topic_ids"]):
        log("Every topic of the field is a core topic: the field works of the institution list are used as they are.")
        return 0
    path = idb.db_path(cfg)
    if not path.exists():
        log("No institution database yet: build the institution list first.")
        return 1
    opts = idb.settings(cfg)
    countries = idb.codes(args.countries) or opts["countries"]
    conn = idb.connect(path)
    http = Http(cfg["cache_dir"], idb.user_agent(cfg), cache_days=float(cfg.get("cache_days", 30)),
                offline=bool(args.offline), log=log)
    guard = idb.Guard(http, opts["max_share"])
    try:
        res = idb.field_activity(conn, cfg, http, countries, core, log, opts["max_pages"], False, guard)
    finally:
        conn.close()
    cost = float(http.stats.get("openalex_cost_usd", 0) or 0)
    log(f"Core-topic works: {len(core)} core topics in {res['countries']} countries. OpenAlex: {http.stats['requests']} "
        f"requests, cost ${cost:.4f} = {cost / 1.0:.1%} of the free daily allowance"
        + (f". Stopped at {res['stopped']}: run it again tomorrow." if res.get("stopped") else "."))
    return 0


def cmd_topics(cfg, args, log):
    query = (input("Search OpenAlex topics (e.g. medieval history): ") if args.prompt else args.query or "").strip()
    if not query:
        log("Enter a topic search in find_topics.bat or pass --query.")
        return 1
    http = Http(cfg["cache_dir"], "ProfessorFinder/1.0", log=log)
    oa = OpenAlex(http, cfg.get("openalex_api_key"))
    rows = []
    for t in oa.search_topics(query):
        topic_id = t["id"].split("/")[-1]
        rows.append((topic_id, t["display_name"], (t.get("subfield") or {}).get("display_name", ""),
                     (t.get("field") or {}).get("display_name", ""), t.get("works_count", 0)))
        log(f"{topic_id}  {t['display_name']}")
    path = Path(cfg["output_dir"]) / "openalex_topics.csv"
    path.parent.mkdir(parents=True, exist_ok=True)
    import csv
    with path.open("w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow(["topic_id", "name", "subfield", "field", "works_count", "in_my_config"])
        for r in rows:
            w.writerow(list(r) + ["yes" if r[0] in cfg["topic_ids"] else ""])
    log(f"{len(rows)} topics written to {path}")
    if rows:
        log("Add the relevant IDs under topics in professors_config.yaml, for example: topics: [T12345]")
    return 0


def cmd_check(cfg, args, log):
    tests = {
        "OpenAlex": "https://api.openalex.org/works?per-page=1"
                    + (f"&api_key={cfg['openalex_api_key']}" if cfg.get("openalex_api_key") else ""),
        "ORCID": "https://pub.orcid.org/v3.0/0000-0002-7838-8792/person",
        "Wikidata": "https://query.wikidata.org/sparql?format=json&query=ASK%7B%7D",
    }
    ok = True
    for name, url in tests.items():
        try:
            r = requests.get(url, timeout=30, headers={"Accept": "application/json",
                                                       "User-Agent": "ProfessorFinder/1.0 (check)"})
            extra = ""
            if name == "OpenAlex":
                extra = f" | budget left today: ${r.headers.get('X-RateLimit-Remaining-USD', '?')}"
            log(f"{name}: HTTP {r.status_code}{extra}")
            ok &= r.status_code == 200
        except requests.RequestException as exc:
            log(f"{name}: FAILED ({exc})")
            ok = False
    return 0 if ok else 1


def cmd_get_key(cfg, args, log):
    if not args.email:
        log("Give your e-mail: python -m professor_finder get-key --email you@example.com")
        return 1
    r = requests.post("https://api.openalex.org/api-keys", json={"email": args.email}, timeout=30)
    log(f"HTTP {r.status_code}: {r.text[:500]}")
    log("Open the activation e-mail from OpenAlex, click the link, then paste the key into "
        "professors_config.yaml (openalex_api_key).")
    return 0 if r.ok else 1


def main(argv=None):
    ap = argparse.ArgumentParser(prog="professor_finder", description=__doc__)
    ap.add_argument("command", nargs="?", default="run", choices=["run", "topics", "check", "get-key", "coverage",
                                                                    "core-works", "worklist", "websites"])
    ap.add_argument("--config", default=str(HERE / "professors_config.yaml"))
    ap.add_argument("--countries", help="comma-separated ISO codes, e.g. DE,AT,CH (default: all in config)")
    ap.add_argument("--quick", action="store_true", help="test up to three configured countries with a small limit")
    ap.add_argument("--offline", action="store_true", help="use cached responses only")
    ap.add_argument("--no-cap", action="store_true", help="list everyone who passes the floors (no max_per_country)")
    ap.add_argument("--tag", help="added to the output file names, e.g. Professors_<date>_<tag>.xlsx")
    ap.add_argument("--estimate-only", action="store_true", help="log the run's estimated OpenAlex cost and stop")
    ap.add_argument("--finder-output", help="coverage: the Professors_*.json to rebuild (default: the newest)")
    ap.add_argument("--no-web", action="store_true", help="coverage: leave the website results out")
    ap.add_argument("--next", action="store_true", help="worklist: show the next 20 institutions of every country")
    ap.add_argument("--first", action="store_true", help="worklist: show the first 20 institutions again")
    ap.add_argument("--read", action="store_true", help="worklist: read the pages pasted (or saved) in it, then "
                                                        "update the workbook")
    ap.add_argument("--file", help="worklist: the worklist file (default: the one of the newest professor list)")
    ap.add_argument("--email", help="for get-key")
    ap.add_argument("--query", help="search OpenAlex topics in any discipline")
    ap.add_argument("--prompt", action="store_true", help="prompt for an OpenAlex topic search")
    args = ap.parse_args(argv)
    cfg = config_mod.load(Path(args.config))
    log = Logger(Path(cfg["output_dir"]) / "run_log.txt")
    log(f"--- professor_finder {args.command} ---")
    if cfg.get("cache_note"):
        log(cfg["cache_note"])
    handler = {"run": cmd_run, "topics": cmd_topics, "check": cmd_check, "get-key": cmd_get_key,
               "coverage": cmd_coverage, "core-works": cmd_core_works, "worklist": cmd_worklist,
               "websites": cmd_websites}[args.command]
    try:
        return handler(cfg, args, log)
    except KeyboardInterrupt:
        log("Stopped by user.")
        return 130
    except Exception:
        import traceback
        log("ERROR, the run stopped:\n" + traceback.format_exc())
        return 1


if __name__ == "__main__":
    sys.exit(main())
