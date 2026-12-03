"""Command line: python -m position_scraper [run|check|registry] [options]

run       read every automated site, keep the ads that fit the profile, write the workbook
check     test every site link from this computer and rebuild the registry workbook with the result
registry  rebuild the registry workbook (European_PhD_Position_Sites.xlsx) from sources.yaml
"""
from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime
from pathlib import Path

import requests
import yaml

from . import excel_out, field as field_link, registry, runner
from .http import Blocked, Http, resolve_cache_dir
from .profile import Profile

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


def load_settings(path: Path) -> dict:
    return (yaml.safe_load(path.read_text(encoding="utf-8")) or {}) if path.exists() else {}


def selected_profile(args, settings, *, required=False, log=None):
    """The position profile, with the field saved by the professor finder added (settings: use_saved_field).
    Without a profile file the template's defaults are used when a saved field exists."""
    path = HERE / (args.profile or settings.get("profile", "profiles/my_field.yaml"))
    use_field = bool(settings.get("use_saved_field", True))
    saved = field_link.load_field(field_link.config_path(settings, HERE)) if use_field else {}
    if path.is_file():
        profile = Profile(path)
    elif saved and (HERE / "profiles/_template.yaml").is_file():
        data = yaml.safe_load((HERE / "profiles/_template.yaml").read_text(encoding="utf-8")) or {}
        data.update(name=", ".join(saved["keywords"]), keywords={}, negative_keywords={}, search_queries=[],
                    require_any=[])
        profile = Profile(path, data)
    elif required or args.profile or settings.get("profile"):
        raise ValueError("Position profile missing. Run Setup.bat and check the profile in settings.yaml.")
    else:
        return None
    if saved:
        field_link.apply(profile, saved)
        if log and profile.field_note:
            log(profile.field_note)
    return profile


def cmd_run(args, settings, log):
    profile = selected_profile(args, settings, required=True, log=log)
    sources = registry.load_sources(HERE / args.sources)
    only = [x.strip() for x in args.only.split(",")] if args.only else None
    log(f"Profile: {profile.name}")
    positions, status, stats = runner.run(sources, profile, settings, HERE, only=only, log=log)
    stamp = datetime.now().strftime("%Y-%m-%d_%H%M")
    out = HERE / settings.get("output_dir", "output")
    path = excel_out.write(positions, status, sources, profile, stats, out / f"PhD_positions_{stamp}.xlsx")
    rows = [{k: (str(v) if k in ("posted", "deadline") else v) for k, v in p.__dict__.items()} for p in positions]
    (out / f"PhD_positions_{stamp}.json").write_text(json.dumps(rows, ensure_ascii=False, indent=1, default=str),
                                                     encoding="utf-8")
    log(f"Done: {len(positions)} relevant positions -> {path}")
    return 0


def _check_one(http: Http, url: str) -> str:
    try:
        status, _, _ = http.get(url, retries=0)
        return f"OK {status}" if 200 <= status < 400 else f"HTTP {status}"
    except Blocked as exc:
        return f"blocked: {exc}"
    except requests.RequestException as exc:
        return f"error: {exc.__class__.__name__}"


def cmd_check(args, settings, log):
    sources = registry.load_sources(HERE / args.sources)
    email = (settings.get("contact_email") or "").strip()
    ua = "PhDPositionScraper/1.0 (link check" + (f"; {email}" if email else "") + ")"
    http = Http(HERE / settings.get("cache_dir", "cache") / "http", ua,
                default_delay=float(settings.get("request_delay_seconds", 2.0)), log=log)
    result = {}
    for s in sources:
        if s.get("adapter") == "link_only" and s.get("why_not"):
            res = f"manual only: {s['why_not']}"
        else:
            res = _check_one(http, s["url"])
        if s.get("adapter") == "rss":
            feeds = list((s.get("params") or {}).get("feeds", []))
            tpl = (s.get("params") or {}).get("feed_template")
            for sub in ((s.get("params") or {}).get("subdomains") or {}):
                feeds.append(tpl.replace("{sub}", sub))
            ok = sum(1 for f in feeds if _check_one(http, f).startswith("OK"))
            res += f"; feeds ok {ok}/{len(feeds)}"
        result[s["id"]] = f"{datetime.now():%Y-%m-%d}: {res}"
        log(f"{s['name'][:50]:50s} {res}")
    profile = selected_profile(args, settings)
    path = registry.build_workbook(sources, profile.queries if profile else ["PhD"],
                                   HERE / "European_PhD_Position_Sites.xlsx", check=result)
    (HERE / settings.get("output_dir", "output")).mkdir(parents=True, exist_ok=True)
    (HERE / settings.get("output_dir", "output") / "link_check.json").write_text(json.dumps(result, indent=1),
                                                                                encoding="utf-8")
    log(f"Registry with link check -> {path}")
    return 0


def cmd_registry(args, settings, log):
    sources = registry.load_sources(HERE / args.sources)
    profile = selected_profile(args, settings)
    check_file = HERE / settings.get("output_dir", "output") / "link_check.json"
    check = json.loads(check_file.read_text(encoding="utf-8")) if check_file.exists() else None
    path = registry.build_workbook(sources, profile.queries if profile else ["PhD"],
                                   HERE / "European_PhD_Position_Sites.xlsx", check=check)
    log(f"Registry -> {path}")
    return 0


def main(argv=None):
    ap = argparse.ArgumentParser(prog="position_scraper", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("command", nargs="?", default="run", choices=["run", "check", "registry"])
    ap.add_argument("--profile", help="profile file, e.g. profiles/my_field.yaml")
    ap.add_argument("--sources", default="sources.yaml")
    ap.add_argument("--only", help="comma-separated source ids, e.g. euraxess,jobbnorge")
    args = ap.parse_args(argv)
    settings = load_settings(HERE / "settings.yaml")
    log = Logger(HERE / settings.get("output_dir", "output") / "run_log.txt")
    log(f"--- position_scraper {args.command} ---")
    try:
        cache, note = resolve_cache_dir(settings.get("cache_dir"), HERE, "positions")
        settings["cache_dir"] = str(cache)
        if note:
            log(note)
        return {"run": cmd_run, "check": cmd_check, "registry": cmd_registry}[args.command](args, settings, log)
    except KeyboardInterrupt:
        log("Stopped by user.")
        return 130
    except Exception:
        import traceback
        log("ERROR, the run stopped:\n" + traceback.format_exc())
        return 1


if __name__ == "__main__":
    sys.exit(main())
