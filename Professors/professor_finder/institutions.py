"""Institution-first discovery using ROR records and public search results.

When the institution database exists (build_institution_db.bat) and holds field counts for the
configured topics, each country's most active institutions are searched (top_per_country under
institution_search): universities, research institutes and hospitals (rank_categories), with their
category in the sheet. Otherwise the first ROR API pages per country are read, as before.
"""
from datetime import datetime
from pathlib import Path
import re
import sqlite3
from urllib.parse import quote_plus, urlsplit

from openpyxl import Workbook

from . import institution_db
from .http import Http

ROR = "https://api.ror.org/v2/organizations"
ROLE = {"DE": "Professur", "AT": "Professur", "CH": "Professur OR professeur OR professore",
        "FR": "professeur", "IT": "professore", "ES": "catedrático", "NL": "hoogleraar",
        "PT": "professor", "PL": "profesor"}
EMAIL = re.compile(r"[\w.+-]+@[\w.-]+\.[a-zA-Z]{2,}")


def add_row(sheet, values):
    sheet.append(values)
    for cell in sheet[sheet.max_row]:
        if isinstance(cell.value, str):
            cell.data_type = "s"
            if cell.value.startswith(("https://", "http://")):
                cell.hyperlink = cell.value
                cell.style = "Hyperlink"


def from_database(cfg, cc, institution, log):
    try:
        return institution_db.ranked(cfg, cc, institution)
    except (sqlite3.Error, OSError) as exc:
        log(f"Institution database not usable ({exc}); reading the ROR registry instead.")
        return None


def build(cfg, countries, keywords, institution, key, log=print):
    if not countries or not keywords:
        raise ValueError("Choose countries and enter at least one research keyword.")
    options = cfg.get("institution_search") or {}
    pages = max(1, int(options.get("pages_per_country", 1)))
    top = max(1, int(options.get("top_per_country", 20)))
    budget = [max(0, int(options.get("max_queries", 12)))]
    http = Http(cfg["cache_dir"], "ScientificScraper/1.0 (institution discovery)",
                min_interval={"default": 2}, log=log)
    book = Workbook()
    coverage = book.active
    coverage.title = "Coverage"
    searches = book.create_sheet("Institution searches")
    leads = book.create_sheet("Pages to review")
    add_row(coverage, ["Country", "Matching registry records", "Records read", "With website",
                       "Queries completed", "Queries failed", "Manual queries", "Registry status"])
    add_row(searches, ["Country", "Institution", "ROR record", "Search", "Open Google", "Status", "Field works",
                       "Category"])
    add_row(leads, ["Country", "Institution", "Search result title", "Source page", "Review"])
    seen = set()

    def search(cc, name, ror_id, hosts, n, works="", category=""):
        if not hosts:
            add_row(searches, [cc, name, ror_id, "", "", "No website listed", works, category])
            return
        n["websites"] += 1
        for host in hosts:
            for word in keywords:
                base = f'site:{host} "{word.strip("*? ")}"'
                role = ROLE.get(cc)
                for q in (base, base + (" (professor OR " + role + ")" if role else " professor")):
                    state = "Open Google to review"
                    if key and budget[0]:
                        budget[0] -= 1
                        result = http.post_json("https://google.serper.dev/search", {"q": q, "num": 5},
                                                headers={"X-API-KEY": key})
                        if isinstance(result, dict) and isinstance(result.get("organic"), list):
                            n["completed"] += 1
                            state = "Searched"
                            for hit in result["organic"]:
                                url = hit.get("link") or ""
                                domain = urlsplit(url).hostname or ""
                                if not (domain == host or domain.endswith("." + host)):
                                    continue
                                if (ror_id, url) in seen:
                                    continue
                                seen.add((ror_id, url))
                                add_row(leads, [cc, name, EMAIL.sub("", hit.get("title") or ""),
                                                url, "Check name, current role and field"])
                        else:
                            n["failed"] += 1
                            state = "Search failed; open Google"
                    else:
                        n["manual"] += 1
                    add_row(searches, [cc, name, ror_id, q, "https://www.google.com/search?q=" + quote_plus(q),
                                       state, works, category])

    for cc in countries:
        n = dict(read=0, websites=0, completed=0, failed=0, manual=0)
        db = from_database(cfg, cc, institution, log)
        if db and db["rows"]:
            chosen = db["rows"][:top]
            log(f"{cc}: searching the {len(chosen)} most active of {len(db['rows'])} institutions in the database")
            for r in chosen:
                n["read"] += 1
                hosts = r["domains"].split()[:1]    # the main website; extra domains repeat the same pages
                search(cc, r["name"], r.get("ror_id") or "", hosts, n, r["works"], r.get("category") or "")
            status = "Database: top by field works" + ("" if db["complete"] else " (OpenAlex first page only)")
            add_row(coverage, [cc, len(db["rows"]), n["read"], n["websites"], n["completed"], n["failed"],
                               n["manual"], status])
            continue
        total = None
        status = "Complete"
        for page in range(1, pages + 1):
            params = {"filter": f"locations.geonames_details.country_code:{cc},status:active",
                      "page": page}
            if institution:
                params["query"] = institution
            log(f"Reading institutions in {cc}, page {page}")
            data = http.get_json(ROR, params)
            if not isinstance(data, dict) or "items" not in data:
                status = "Registry request failed"
                break
            total = data["number_of_results"]
            for org in data["items"]:
                n["read"] += 1
                name = next((x["value"] for x in org["names"] if "ror_display" in x["types"]), org["id"])
                domains = {urlsplit(link["value"]).hostname for link in org["links"]
                           if link["type"] == "website"}
                domains.discard(None)
                search(cc, name, org["id"], sorted({d.removeprefix("www.") for d in domains}), n)
            if n["read"] >= total or not data["items"]:
                break
        if status == "Complete" and n["read"] < total:
            status = "Page limit reached"
        add_row(coverage, [cc, total, n["read"], n["websites"], n["completed"], n["failed"], n["manual"], status])
    for sheet, widths in [(coverage, [12, 26, 16, 16, 20, 16, 18, 38]),
                          (searches, [12, 46, 36, 65, 32, 32, 12, 18]), (leads, [12, 46, 65, 55, 40])]:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell, width in zip(sheet[1], widths):
            sheet.column_dimensions[cell.column_letter].width = width
    folder = Path(cfg["output_dir"])
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / f"Institutions_{datetime.now():%Y%m%d_%H%M%S_%f}.xlsx"
    book.save(path)
    return path
