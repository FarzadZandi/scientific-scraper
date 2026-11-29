"""Institution-first discovery using ROR records and public search results."""
from datetime import datetime
from pathlib import Path
import re
from urllib.parse import quote_plus, urlsplit

from openpyxl import Workbook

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


def build(cfg, countries, keywords, institution, key, log=print):
    if not countries or not keywords:
        raise ValueError("Choose countries and enter at least one research keyword.")
    options = cfg.get("institution_search") or {}
    pages = max(1, int(options.get("pages_per_country", 1)))
    budget = max(0, int(options.get("max_queries", 12)))
    http = Http(cfg["cache_dir"], "ScientificScraper/1.0 (institution discovery)",
                min_interval={"default": 2}, log=log)
    book = Workbook()
    coverage = book.active
    coverage.title = "Coverage"
    searches = book.create_sheet("Institution searches")
    leads = book.create_sheet("Pages to review")
    add_row(coverage, ["Country", "Matching registry records", "Records read", "With website",
                       "Queries completed", "Queries failed", "Manual queries", "Registry status"])
    add_row(searches, ["Country", "Institution", "ROR record", "Search", "Open Google", "Status"])
    add_row(leads, ["Country", "Institution", "Search result title", "Source page", "Review"])
    seen = set()
    for cc in countries:
        total = None
        read = websites = completed = failed = manual = 0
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
                read += 1
                name = next((n["value"] for n in org["names"] if "ror_display" in n["types"]), org["id"])
                domains = {urlsplit(link["value"]).hostname for link in org["links"]
                           if link["type"] == "website"}
                domains.discard(None)
                if not domains:
                    add_row(searches, [cc, name, org["id"], "", "", "No website listed"])
                    continue
                websites += 1
                for host in sorted({d.removeprefix("www.") for d in domains}):
                    for word in keywords:
                        base = f'site:{host} "{word.strip("*? ")}"'
                        role = ROLE.get(cc)
                        for q in (base, base + (" (professor OR " + role + ")" if role else " professor")):
                            state = "Open Google to review"
                            if key and budget:
                                budget -= 1
                                result = http.post_json("https://google.serper.dev/search", {"q": q, "num": 5},
                                                        headers={"X-API-KEY": key})
                                if isinstance(result, dict) and isinstance(result.get("organic"), list):
                                    completed += 1
                                    state = "Searched"
                                    for hit in result["organic"]:
                                        url = hit.get("link") or ""
                                        domain = urlsplit(url).hostname or ""
                                        if not (domain == host or domain.endswith("." + host)):
                                            continue
                                        if (org["id"], url) in seen:
                                            continue
                                        seen.add((org["id"], url))
                                        add_row(leads, [cc, name, EMAIL.sub("", hit.get("title") or ""),
                                                        url, "Check name, current role and field"])
                                else:
                                    failed += 1
                                    state = "Search failed; open Google"
                            else:
                                manual += 1
                            add_row(searches, [cc, name, org["id"], q,
                                               "https://www.google.com/search?q=" + quote_plus(q), state])
            if read >= total or not data["items"]:
                break
        if status == "Complete" and read < total:
            status = "Page limit reached"
        add_row(coverage, [cc, total, read, websites, completed, failed, manual, status])
    for sheet, widths in [(coverage, [12, 26, 16, 16, 20, 16, 18, 25]),
                          (searches, [12, 46, 36, 65, 32, 32]), (leads, [12, 46, 65, 55, 40])]:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell, width in zip(sheet[1], widths):
            sheet.column_dimensions[cell.column_letter].width = width
    folder = Path(cfg["output_dir"])
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / f"Institutions_{datetime.now():%Y%m%d_%H%M%S_%f}.xlsx"
    book.save(path)
    return path
