"""Europe's research institutions from the ROR data dump, ranked by field activity in OpenAlex.

Run:  python -m professor_finder.institution_db [--countries AT,CH] [--topics T10039]

1. Downloads the newest ROR data dump from Zenodo when there is a newer one, and keeps active
   organisations of the configured types in the configured countries.
2. Counts OpenAlex field works per institution and country (same topics, years and core-journal
   setting as the finder, topic batches of 10). With an OpenAlex key every page of groups is read;
   without one only the first page (the 200 most active institutions per batch).
3. Writes output/Institutions_Europe_<date>.xlsx and a short summary text file.

The database is one SQLite file in the cache folder (outside OneDrive). institutions.build reads it
to choose the most active institutions per country.
"""
from __future__ import annotations

import argparse
import hashlib
import io
import json
import re
import sqlite3
import sys
import time
import unicodedata
import zipfile
from datetime import date, datetime
from pathlib import Path
from urllib.parse import urlsplit

import requests
from openpyxl import Workbook
from openpyxl.styles import Font

from . import config as config_mod
from .http import BudgetExhausted, Http

HERE = Path(__file__).resolve().parent.parent
# EU, EEA, UK, Switzerland, Western Balkans, Ukraine, Moldova, Turkey (GeoNames codes: GB, GR, XK)
EUROPE = ["AT", "BE", "BG", "HR", "CY", "CZ", "DK", "EE", "FI", "FR", "DE", "GR", "HU", "IE", "IT",
          "LV", "LT", "LU", "MT", "NL", "PL", "PT", "RO", "SK", "SI", "ES", "SE", "IS", "LI", "NO",
          "GB", "CH", "AL", "BA", "ME", "MK", "RS", "XK", "UA", "MD", "TR"]
RESEARCH_TYPES = ["education", "facility", "government", "nonprofit"]
ZENODO = "https://zenodo.org"
ROR_CONCEPT = "6347574"      # Zenodo concept record of the ROR data dump; resolves to the newest release
OPENALEX = "https://api.openalex.org"
TOPIC_CHUNK = 10             # same batches as the finder (OpenAlex slows OR-lists above 10)
GROUP_PAGE = 200             # most groups OpenAlex returns per page
LOOKUP_BATCH = 100           # OpenAlex accepts up to 100 OR-values per filter

SCHEMA = """
CREATE TABLE IF NOT EXISTS meta (key TEXT PRIMARY KEY, value TEXT);
CREATE TABLE IF NOT EXISTS orgs (ror_id TEXT PRIMARY KEY, name TEXT, other_names TEXT, acronyms TEXT,
    types TEXT, country TEXT, city TEXT, domains TEXT, parent_ror TEXT, parent_name TEXT);
CREATE INDEX IF NOT EXISTS orgs_country ON orgs(country);
CREATE TABLE IF NOT EXISTS oa_inst (openalex_id TEXT PRIMARY KEY, ror_id TEXT, country TEXT, name TEXT,
    type TEXT, fetched TEXT);
CREATE TABLE IF NOT EXISTS field_runs (topic_key TEXT, country TEXT, topics TEXT, complete INTEGER,
    pages INTEGER, groups_read INTEGER, matched INTEGER, fetched TEXT, PRIMARY KEY (topic_key, country));
CREATE TABLE IF NOT EXISTS field_works (topic_key TEXT, country TEXT, openalex_id TEXT, ror_id TEXT,
    works INTEGER, PRIMARY KEY (topic_key, country, openalex_id));
"""


# ---------------------------------------------------------------- settings and database
def codes(values) -> list[str]:
    if isinstance(values, str):
        values = values.split(",")
    out = []
    for v in values or []:
        if v is False:          # YAML reads a bare NO (Norway) as false
            out.append("NO")
        elif v is not None and str(v).strip():
            out.append(str(v).strip().upper())
    return out


def settings(cfg: dict) -> dict:
    opts = cfg.get("institution_search") or {}
    return {"countries": codes(opts.get("database_countries")) or list(EUROPE),
            "types": [str(t).strip().lower() for t in (opts.get("database_types") or RESEARCH_TYPES)],
            "top": max(1, int(opts.get("top_per_country", 20))),
            "max_pages": max(1, int(opts.get("max_openalex_pages", 50)))}


def db_folder(cfg: dict) -> Path:
    return Path(cfg["cache_dir"]) / "institution_db"


def db_path(cfg: dict) -> Path:
    return db_folder(cfg) / "institutions.sqlite"


def connect(path: Path) -> sqlite3.Connection:
    path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(path))
    conn.row_factory = sqlite3.Row
    conn.executescript(SCHEMA)
    return conn


def get_meta(conn, key, default=""):
    row = conn.execute("SELECT value FROM meta WHERE key=?", (key,)).fetchone()
    return row[0] if row else default


def set_meta(conn, key, value):
    conn.execute("INSERT OR REPLACE INTO meta VALUES (?, ?)", (key, str(value)))


def topic_key(topic_ids, cfg: dict) -> str:
    years = f"{cfg.get('from_year', 2019)}-{cfg.get('to_year', date.today().year)}"
    return f"{','.join(sorted(topic_ids))}|{years}|core={int(bool(cfg.get('core_journals_only', True)))}"


def fold(text: str) -> str:
    text = unicodedata.normalize("NFKD", text or "")
    return "".join(c for c in text if not unicodedata.combining(c)).lower()


# ---------------------------------------------------------------- robots.txt and Zenodo
class Robots:
    """Rules for user-agent * with Google semantics: the longest matching rule wins, * and $ wildcards."""

    def __init__(self, text: str):
        self.rules: list[tuple[bool, str]] = []
        self.delay = 0.0
        active = after_rules = False
        for raw in (text or "").splitlines():
            key, _, value = raw.split("#", 1)[0].partition(":")
            key, value = key.strip().lower(), value.strip()
            if key == "user-agent":
                if after_rules:
                    active = after_rules = False
                active = active or value == "*"
            elif key in ("allow", "disallow"):
                after_rules = True
                if active and (value or key == "allow"):
                    self.rules.append((key == "allow", value))
            elif key == "crawl-delay" and active:
                try:
                    self.delay = float(value)
                except ValueError:
                    pass

    def allowed(self, url: str) -> bool:
        parts = urlsplit(url)
        path = (parts.path or "/") + ("?" + parts.query if parts.query else "")
        best, verdict = -1, True
        for allow, pattern in self.rules:
            rx = "^" + re.escape(pattern).replace(r"\*", ".*")
            if rx.endswith(r"\$"):
                rx = rx[:-2] + "$"
            if re.match(rx, path) and (len(pattern) > best or (len(pattern) == best and allow)):
                best, verdict = len(pattern), allow
        return verdict


class Zenodo:
    """Finds and downloads the newest ROR dump. Zenodo's robots.txt (checked 29 Nov 2026) blocks /api
    except /api/records/*/files, so the newest record is found through the public record page."""

    def __init__(self, session: requests.Session, log=print, sleep=None):
        self.session, self.log = session, log
        self.sleep = sleep or time.sleep
        self.robots: Robots | None = None
        self.last = 0.0

    def get(self, url: str, **kw) -> requests.Response:
        if self.robots is None:
            r = self.session.get(ZENODO + "/robots.txt", timeout=60)
            self.last = time.time()
            if r.status_code >= 500:
                raise RuntimeError("Zenodo's robots.txt could not be read; try again later.")
            self.robots = Robots(r.text if r.status_code < 400 else "")
        if urlsplit(url).hostname == "zenodo.org" and not self.robots.allowed(url):
            raise RuntimeError(f"Zenodo's robots.txt does not allow {url}")
        wait = max(self.robots.delay, 2.0) - (time.time() - self.last)
        if wait > 0:
            self.sleep(wait)
        try:
            r = self.session.get(url, timeout=120, **kw)
        finally:
            self.last = time.time()
        if r.status_code >= 400:
            raise RuntimeError(f"HTTP {r.status_code} from {url}")
        if urlsplit(r.url).hostname == "zenodo.org" and not self.robots.allowed(r.url):
            raise RuntimeError(f"Zenodo's robots.txt does not allow {r.url}")
        return r

    def latest(self) -> dict:
        record = ""
        for start in (f"{ZENODO}/records/{ROR_CONCEPT}", f"https://doi.org/10.5281/zenodo.{ROR_CONCEPT}"):
            try:
                r = self.get(start, allow_redirects=True)
            except (RuntimeError, requests.RequestException) as exc:
                self.log(f"  could not open {start}: {exc}")
                continue
            m = re.search(r"zenodo\.org/records/(\d+)", r.url)
            if m:
                record = m.group(1)
                if record != ROR_CONCEPT:
                    break
        if not record:
            raise RuntimeError("Could not find the newest ROR release on Zenodo.")
        data = self.get(f"{ZENODO}/api/records/{record}/files").json()
        entries = data.get("entries", []) if isinstance(data, dict) else data
        zips = [e for e in entries or [] if str(e.get("key", "")).lower().endswith(".zip")]
        if not zips:
            raise RuntimeError(f"Zenodo record {record} lists no ZIP file.")
        e = zips[0]
        key = e["key"]
        url = (e.get("links") or {}).get("content") or f"{ZENODO}/api/records/{record}/files/{key}/content"
        return {"record": record, "key": key, "url": url, "size": int(e.get("size") or 0),
                "checksum": str(e.get("checksum") or "")}

    def download(self, info: dict, folder: Path) -> Path:
        folder.mkdir(parents=True, exist_ok=True)
        target = folder / Path(info["key"]).name
        part = target.with_name(target.name + ".part")
        md5 = hashlib.md5()
        self.log(f"Downloading {info['key']} ({info['size'] / 1e6:.0f} MB) from Zenodo")
        r = self.get(info["url"], stream=True)
        done, step = 0, 20_000_000
        with part.open("wb") as fh:
            for block in r.iter_content(1 << 20):
                fh.write(block)
                md5.update(block)
                done += len(block)
                if done >= step:
                    self.log(f"  {done / 1e6:.0f} MB")
                    step += 20_000_000
        expected = info["checksum"].removeprefix("md5:")
        if expected and md5.hexdigest() != expected:
            part.unlink(missing_ok=True)
            raise RuntimeError("The downloaded ROR file is damaged (checksum mismatch); run again.")
        part.replace(target)
        return target


# ---------------------------------------------------------------- ROR dump
def iter_json_array(fh, chunk: int = 1 << 20):
    """Yield the objects of a large JSON array one by one, without loading the whole file."""
    dec = json.JSONDecoder()
    buf, pos, eof = "", 0, False
    while True:
        while pos < len(buf) and buf[pos] in " \t\r\n,[]﻿":
            pos += 1
        if pos >= len(buf):
            if eof:
                return
            buf, pos = fh.read(chunk), 0
            eof = not buf
            continue
        try:
            obj, end = dec.raw_decode(buf, pos)
        except json.JSONDecodeError:
            if eof:
                raise
            more = fh.read(chunk)
            eof = not more
            buf, pos = buf[pos:] + more, 0
            continue
        yield obj
        pos = end


def _host(url: str) -> str:
    url = (url or "").strip()
    if url and "://" not in url:
        url = "http://" + url
    return (urlsplit(url).hostname or "").lower().removeprefix("www.")


def normalize(rec: dict) -> dict:
    """One ROR record (schema 2, or schema 1 for older dumps) as a flat row."""
    if "names" in rec:
        names = rec.get("names") or []
        name = next((n["value"] for n in names if "ror_display" in (n.get("types") or [])),
                    names[0]["value"] if names else rec.get("id", ""))
        acronyms = [n["value"] for n in names if "acronym" in (n.get("types") or [])]
        others = [n["value"] for n in names if n["value"] != name and n["value"] not in acronyms]
        loc = ((rec.get("locations") or [{}])[0] or {}).get("geonames_details") or {}
        country, city = loc.get("country_code") or "", loc.get("name") or ""
        websites = [x.get("value", "") for x in rec.get("links") or []
                    if isinstance(x, dict) and x.get("type") == "website"]
    else:
        name = rec.get("name", "")
        acronyms = list(rec.get("acronyms") or [])
        others = list(rec.get("aliases") or []) + [x.get("label", "") for x in rec.get("labels") or []]
        country = (rec.get("country") or {}).get("country_code") or ""
        city = ((rec.get("addresses") or [{}])[0] or {}).get("city") or ""
        websites = [x for x in rec.get("links") or [] if isinstance(x, str)]
    hosts = []
    for h in [_host(w) for w in websites] + [_host(d) for d in rec.get("domains") or []]:
        if h and h not in hosts:
            hosts.append(h)
    parent = next((r for r in rec.get("relationships") or [] if str(r.get("type", "")).lower() == "parent"), {})
    return {"ror_id": rec.get("id", ""), "name": name, "other_names": "; ".join(o for o in others if o),
            "acronyms": "; ".join(acronyms), "types": ", ".join(str(t).lower() for t in rec.get("types") or []),
            "country": str(country).upper(), "city": city, "domains": " ".join(hosts),
            "parent_ror": parent.get("id", ""), "parent_name": parent.get("label", ""),
            "status": str(rec.get("status", "active")).lower()}


def dump_member(zf: zipfile.ZipFile) -> str:
    names = [n for n in zf.namelist() if n.lower().endswith(".json")]
    v2 = [n for n in names if "schema_v2" in n.lower()]
    if v2 or names:
        return (v2 or names)[0]
    raise RuntimeError("The ROR ZIP contains no JSON file.")


def load_dump(conn, zip_path: Path, countries, types, log=print) -> dict:
    keep_c, keep_t = set(countries), set(types)
    stats = {"read": 0, "kept": 0}
    rows = []
    with zipfile.ZipFile(zip_path) as zf:
        member = dump_member(zf)
        log(f"Reading {member}")
        with zf.open(member) as raw:
            for rec in iter_json_array(io.TextIOWrapper(raw, encoding="utf-8")):
                stats["read"] += 1
                row = normalize(rec)
                if row["status"] != "active" or row["country"] not in keep_c:
                    continue
                if not keep_t & {t.strip() for t in row["types"].split(",")}:
                    continue
                rows.append(row)
    cols = ["ror_id", "name", "other_names", "acronyms", "types", "country", "city", "domains",
            "parent_ror", "parent_name"]
    with conn:
        conn.execute("DELETE FROM orgs")
        conn.executemany(f"INSERT OR REPLACE INTO orgs VALUES ({','.join('?' * len(cols))})",
                         [[r[c] for c in cols] for r in rows])
        set_meta(conn, "dump_file", zip_path.name)
        set_meta(conn, "filter", json.dumps([sorted(keep_c), sorted(keep_t)]))
        set_meta(conn, "built", datetime.now().isoformat(timespec="seconds"))
    stats["kept"] = len(rows)
    log(f"ROR records read: {stats['read']:,}; kept for the database: {stats['kept']:,}")
    return stats


def manual_dumps() -> list[Path]:
    """ZIPs the owner downloaded by hand and put into the Professors folder."""
    return sorted(HERE.glob("*ror-data*.zip"), key=lambda p: p.name, reverse=True)


def update_orgs(conn, cfg, opts, log=print, dump=None, download=True, session=None) -> str:
    """Make sure the organisation table is current. Returns a short status line."""
    folder = db_folder(cfg)
    wanted = json.dumps([sorted(set(opts["countries"])), sorted(set(opts["types"]))])
    have = conn.execute("SELECT COUNT(*) FROM orgs").fetchone()[0]
    stored = get_meta(conn, "dump_file")
    same_filter = get_meta(conn, "filter") == wanted
    if dump:
        load_dump(conn, Path(dump), opts["countries"], opts["types"], log)
        return f"Built from {Path(dump).name}"
    if download:
        try:
            z = Zenodo(session or _session(cfg), log)
            info = z.latest()
            if info["key"] == stored and have and same_filter:
                log(f"ROR dump {stored} is the newest; no download needed.")
                return f"Up to date ({stored})"
            path = folder / Path(info["key"]).name
            if not path.exists():
                path = z.download(info, folder)
            load_dump(conn, path, opts["countries"], opts["types"], log)
            set_meta(conn, "dump_record", info["record"])
            conn.commit()
            for old in folder.glob("*.zip"):
                if old.name != path.name:
                    old.unlink(missing_ok=True)
            return f"Built from {path.name} (Zenodo record {info['record']})"
        except (RuntimeError, requests.RequestException, OSError, ValueError) as exc:
            log(f"ROR download did not work: {exc}")
    local = manual_dumps() + sorted(folder.glob("*.zip"), key=lambda p: p.name, reverse=True)
    if local and (local[0].name != stored or not have or not same_filter):
        load_dump(conn, local[0], opts["countries"], opts["types"], log)
        return f"Built from {local[0].name} (local file)"
    if have:
        return f"Kept the existing database ({stored})"
    raise RuntimeError("No ROR data. Download the newest ZIP from https://doi.org/10.5281/zenodo.6347574 , "
                       "put it in the Professors folder and run build_institution_db.bat again.")


def _session(cfg) -> requests.Session:
    s = requests.Session()
    s.headers["User-Agent"] = user_agent(cfg)
    return s


def user_agent(cfg) -> str:
    email = (cfg.get("contact_email") or "").strip()
    return "ScientificScraper/1.0 (institution database" + (f"; mailto:{email}" if email else "") + ")"


# ---------------------------------------------------------------- OpenAlex field activity
def _get(http, key, path, max_age=None, **params):
    if key:
        params["api_key"] = key
    return http.get_json(OPENALEX + path, params=params, max_age_days=max_age)


def works_filter(topic_ids, cfg, country) -> str:
    parts = ["primary_topic.id:" + "|".join(topic_ids),
             f"publication_year:{cfg.get('from_year', 2019)}-{cfg.get('to_year', date.today().year)}"]
    if cfg.get("core_journals_only", True):
        parts.append("primary_location.source.is_core:true")
    parts.append(f"authorships.institutions.country_code:{country.lower()}")
    return ",".join(parts)


def short(url_or_id) -> str:
    return str(url_or_id or "").rstrip("/").split("/")[-1]


def resolve(conn, http, key, ids, log=print) -> None:
    """Store country and ROR ID for OpenAlex institutions not yet in the database (kept for good)."""
    ids = list(dict.fromkeys(ids))
    known = set()
    for i in range(0, len(ids), 500):
        part = ids[i:i + 500]
        known |= {r[0] for r in conn.execute(
            f"SELECT openalex_id FROM oa_inst WHERE openalex_id IN ({','.join('?' * len(part))})", part)}
    missing = [i for i in ids if i not in known]
    if missing:
        log(f"  looking up {len(missing)} OpenAlex institutions")
    for i in range(0, len(missing), LOOKUP_BATCH):
        batch = missing[i:i + LOOKUP_BATCH]
        data = _get(http, key, "/institutions", filter="openalex:" + "|".join(batch),
                    select="id,display_name,ror,country_code,type", **{"per-page": LOOKUP_BATCH})
        if data is None:
            continue
        now = datetime.now().isoformat(timespec="seconds")
        found = {short(r.get("id")): r for r in data.get("results") or []}
        conn.executemany("INSERT OR REPLACE INTO oa_inst VALUES (?,?,?,?,?,?)",
                         [(b, (found.get(b) or {}).get("ror") or "",
                           str((found.get(b) or {}).get("country_code") or "").upper(),
                           (found.get(b) or {}).get("display_name") or "", (found.get(b) or {}).get("type") or "",
                           now) for b in batch])
        conn.commit()


def count_country(http, key, topic_ids, cfg, country, max_pages, max_age=None):
    """Field works per OpenAlex institution for works with an author in `country`."""
    counts: dict[str, int] = {}
    complete, pages = True, 0
    for start in range(0, len(topic_ids), TOPIC_CHUNK):
        flt = works_filter(topic_ids[start:start + TOPIC_CHUNK], cfg, country)
        cursor, chunk_pages = ("*" if key else None), 0
        while True:
            params = {"filter": flt, "group_by": "authorships.institutions.id", "per-page": GROUP_PAGE}
            if cursor:
                params["cursor"] = cursor
            data = _get(http, key, "/works", max_age=max_age, **params)
            pages += 1
            chunk_pages += 1
            if data is None:
                complete = False
                break
            groups = data.get("group_by") or []
            for g in groups:
                k = short(g.get("key"))
                if k.startswith("I"):
                    counts[k] = counts.get(k, 0) + int(g.get("count") or 0)
            if not key:
                complete = complete and len(groups) < GROUP_PAGE
                break
            cursor = (data.get("meta") or {}).get("next_cursor")
            if not cursor or not groups:
                break
            if chunk_pages >= max_pages:
                complete = False
                break
    return counts, complete, pages


def field_activity(conn, cfg, http, countries, topic_ids, log=print, max_pages=50, refresh=False) -> dict:
    key = (cfg.get("openalex_api_key") or "").strip() or None
    tkey = topic_key(topic_ids, cfg)
    log(f"Counting field works for {len(topic_ids)} topics in {len(countries)} countries "
        + ("(all pages, OpenAlex key)" if key else "(first page only, no OpenAlex key)"))
    summary = {"countries": 0, "stopped": ""}
    for cc in countries:
        try:
            counts, complete, pages = count_country(http, key, topic_ids, cfg, cc, max_pages,
                                                    max_age=0 if refresh else None)
            resolve(conn, http, key, counts, log)
        except BudgetExhausted:
            summary["stopped"] = cc
            log(f"OpenAlex budget used up at {cc}. Run again tomorrow; finished countries are kept.")
            break
        if not counts and not complete:
            log(f"  {cc}: no answer from OpenAlex; kept earlier counts if any")
            continue
        prev = conn.execute("SELECT complete FROM field_runs WHERE topic_key=? AND country=?", (tkey, cc)).fetchone()
        if prev and prev["complete"] and not complete:
            log(f"  {cc}: this run read less than an earlier complete run; kept the earlier counts")
            continue
        ids, rows = list(counts), []
        for i in range(0, len(ids), 500):
            part = ids[i:i + 500]
            rows += conn.execute(
                "SELECT i.openalex_id, o.ror_id FROM oa_inst i JOIN orgs o ON o.ror_id = i.ror_id "
                "WHERE o.country = ? AND i.openalex_id IN (%s)" % ",".join("?" * len(part)), [cc, *part]).fetchall()
        with conn:
            conn.execute("DELETE FROM field_works WHERE topic_key=? AND country=?", (tkey, cc))
            conn.executemany("INSERT INTO field_works VALUES (?,?,?,?,?)",
                             [(tkey, cc, r["openalex_id"], r["ror_id"], counts[r["openalex_id"]]) for r in rows])
            conn.execute("INSERT OR REPLACE INTO field_runs VALUES (?,?,?,?,?,?,?,?)",
                         (tkey, cc, ",".join(topic_ids), int(complete), pages, len(counts), len(rows),
                          datetime.now().isoformat(timespec="seconds")))
        summary["countries"] += 1
        log(f"  {cc}: {len(counts)} institutions in the results, {len(rows)} in the database for {cc}"
            + ("" if complete else " (first page only)"))
    return summary


# ---------------------------------------------------------------- ranking and export
def ranked_rows(conn, country: str, tkey: str) -> list[dict]:
    q = ("SELECT o.*, COALESCE(SUM(f.works), 0) AS works, GROUP_CONCAT(f.openalex_id) AS openalex_ids "
         "FROM orgs o LEFT JOIN field_works f ON f.ror_id = o.ror_id AND f.topic_key = ? AND f.country = o.country "
         "WHERE o.country = ? GROUP BY o.ror_id ORDER BY works DESC, o.name COLLATE NOCASE")
    rows, rank = [], 0
    for r in conn.execute(q, (tkey, country)):
        r = dict(r)
        if r["works"] > 0:
            rank += 1
            r["rank"] = rank
        else:
            r["rank"] = None
        rows.append(r)
    return rows


def ranked(cfg: dict, country: str, name: str = "") -> dict | None:
    """Institutions of `country` ranked by field works for cfg's topics, or None when the database or the
    counts for these topics are missing (institutions.build then falls back to the ROR API)."""
    path = db_path(cfg)
    topics = cfg.get("topic_ids") or []
    if not topics or not path.exists():
        return None
    conn = connect(path)
    try:
        tkey = topic_key(topics, cfg)
        run = conn.execute("SELECT complete FROM field_runs WHERE topic_key=? AND country=?",
                           (tkey, country)).fetchone()
        if run is None:
            return None
        rows = ranked_rows(conn, country, tkey)
    finally:
        conn.close()
    if name:
        want = fold(name)
        rows = [r for r in rows if want in fold(" ".join([r["name"], r["other_names"], r["acronyms"]]))]
    return {"rows": rows, "complete": bool(run["complete"])}


def _row(sheet, values, bold=False):
    sheet.append(values)
    for cell in sheet[sheet.max_row]:
        if bold:
            cell.font = Font(bold=True)
        if isinstance(cell.value, str):
            cell.data_type = "s"            # a name such as "=School" must not become a formula
            if cell.value.startswith(("https://", "http://")):
                cell.hyperlink = cell.value
                cell.style = "Hyperlink"


def country_report(conn, countries, tkey):
    out = []
    for cc in countries:
        rows = ranked_rows(conn, cc, tkey)
        run = conn.execute("SELECT * FROM field_runs WHERE topic_key=? AND country=?", (tkey, cc)).fetchone()
        status = ("Not counted" if run is None else "Complete" if run["complete"] else "First page only")
        out.append({"country": cc, "rows": rows, "status": status, "pages": run["pages"] if run else 0,
                    "with_works": sum(1 for r in rows if r["works"]), "works": sum(r["works"] for r in rows)})
    return out


def export(report, path: Path, notes: list[str]) -> Path:
    book = Workbook()
    inst = book.active
    inst.title = "Institutions"
    _row(inst, ["Country", "Rank in country", "Institution", "Type", "City", "Domain", "Field works",
                "Other names", "Acronyms", "Parent organisation", "ROR", "OpenAlex"], bold=True)
    summary = book.create_sheet("Countries")
    _row(summary, ["Country", "Institutions in database", "With field works", "Field works (sum)",
                   "Top institution", "Field data", "OpenAlex pages read"], bold=True)
    for c in report:
        for r in c["rows"]:
            oa = (r.get("openalex_ids") or "").split(",")[0]
            _row(inst, [c["country"], r["rank"], r["name"], r["types"], r["city"],
                        ", ".join(r["domains"].split()), r["works"], r["other_names"], r["acronyms"],
                        r["parent_name"], r["ror_id"], f"https://openalex.org/{oa}" if oa else ""])
        top = c["rows"][0]["name"] if c["rows"] and c["rows"][0]["works"] else ""
        _row(summary, [c["country"], len(c["rows"]), c["with_works"], c["works"], top, c["status"], c["pages"]])
    readme = book.create_sheet("Read me")
    for line in notes:
        _row(readme, [line])
    readme.column_dimensions["A"].width = 120
    for sheet, widths in [(inst, [9, 10, 55, 22, 18, 28, 11, 45, 14, 40, 30, 32]),
                          (summary, [9, 14, 14, 14, 55, 16, 14])]:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell, width in zip(sheet[1], widths):
            sheet.column_dimensions[cell.column_letter].width = width
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        book.save(path)
    except PermissionError:                 # the file is open in Excel
        path = path.with_name(f"{path.stem}_{datetime.now():%H%M%S}{path.suffix}")
        book.save(path)
    return path


def summary_text(report, notes, top=10) -> str:
    lines = list(notes) + [""]
    for c in report:
        lines.append(f"{c['country']}: {len(c['rows'])} institutions, {c['with_works']} with field works, "
                     f"{c['works']} field works in total ({c['status']})")
        for r in [r for r in c["rows"] if r["works"]][:top]:
            lines.append(f"  {r['rank']:>2}. {r['name']} [{r['types']}] {r['works']}")
    return "\n".join(lines) + "\n"


# ---------------------------------------------------------------- command line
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


def main(argv=None, session=None, http=None) -> int:
    ap = argparse.ArgumentParser(prog="professor_finder.institution_db", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    default_cfg = HERE / "professors_config.yaml"
    if not default_cfg.exists():
        default_cfg = HERE / "professors_config.example.yaml"
    ap.add_argument("--config", default=str(default_cfg))
    ap.add_argument("--countries", help="comma-separated ISO codes (default: institution_search.database_countries)")
    ap.add_argument("--topics", help="comma-separated OpenAlex topic IDs instead of the configured topics")
    ap.add_argument("--dump", help="build from this ROR ZIP instead of downloading")
    ap.add_argument("--no-download", action="store_true", help="do not look for a newer ROR dump")
    ap.add_argument("--offline", action="store_true", help="no web access: cached OpenAlex answers only")
    ap.add_argument("--refresh", action="store_true", help="ask OpenAlex again even when answers are cached")
    ap.add_argument("--top-list", type=int, default=10, help="institutions per country in the summary text")
    ap.add_argument("--append-summary", help="also append the summary to this text file")
    args = ap.parse_args(argv)

    cfg = config_mod.load(Path(args.config))
    opts = settings(cfg)
    log = Logger(Path(cfg["output_dir"]) / "institution_db_log.txt")
    log("--- institution database ---")
    try:
        countries = codes(args.countries) or opts["countries"]
        topics = [t.strip() for t in args.topics.split(",") if t.strip()] if args.topics else list(cfg["topic_ids"])
        conn = connect(db_path(cfg))
        dump_status = update_orgs(conn, cfg, opts, log, dump=args.dump,
                                  download=not (args.no_download or args.offline), session=session)
        http = http or Http(cfg["cache_dir"], user_agent(cfg), cache_days=float(cfg.get("cache_days", 30)),
                            offline=args.offline, log=log)
        stopped = ""
        if topics:
            res = field_activity(conn, cfg, http, countries, topics, log, opts["max_pages"], args.refresh)
            stopped = res["stopped"]
        else:
            log("No OpenAlex topics configured: the export lists institutions without field works.")
        tkey = topic_key(topics, cfg)
        report = country_report(conn, countries, tkey)
        conn.close()
        st = http.stats
        keyed = bool((cfg.get("openalex_api_key") or "").strip())
        notes = [f"Institution database, {datetime.now():%Y-%m-%d %H:%M}",
                 f"ROR data: {dump_status}. Active organisations of type {', '.join(opts['types'])}.",
                 f"Topics: {', '.join(topics) or 'none'}; years {cfg.get('from_year')}-{cfg.get('to_year')}; "
                 f"core journals only: {bool(cfg.get('core_journals_only', True))}.",
                 "Field works: works in these topics with an author at the institution (OpenAlex). "
                 + ("All result pages read (OpenAlex key)." if keyed else
                    "No OpenAlex key: first page only, so smaller institutions can show 0."),
                 f"OpenAlex: {st['requests']} requests, {st['cache_hits']} answered from the cache, "
                 f"cost ${st['openalex_cost_usd']:.4f} (response headers; list queries cost $0.0001 each)."
                 + (f" Stopped at {stopped}: daily budget used up." if stopped else ""),
                 "Rank in country counts only institutions with field works. Hospitals, companies and "
                 "institutions outside the country are not in the database, so they never rank."]
        suffix = ("_" + "-".join(topics) if args.topics else "") + ("_" + "-".join(countries) if args.countries else "")
        out = export(report, Path(cfg["output_dir"]) / f"Institutions_Europe_{date.today():%Y-%m-%d}{suffix}.xlsx",
                     notes)
        text = summary_text(report, notes + [f"Workbook: {out.name}"], args.top_list)
        out.with_name(out.stem + "_summary.txt").write_text(text, encoding="utf-8")
        if args.append_summary:
            with open(args.append_summary, "a", encoding="utf-8") as fh:
                fh.write("\n" + text)
        log(notes[4])
        log(f"Workbook ready: {out}")
        return 0
    except KeyboardInterrupt:
        log("Stopped by user.")
        return 130
    except Exception:
        import traceback
        log("ERROR, the build stopped:\n" + traceback.format_exc())
        return 1


if __name__ == "__main__":
    sys.exit(main())
