"""Registry of sites (sources.yaml) and the registry workbook with per-country search links."""
from __future__ import annotations

from collections import defaultdict
from datetime import date
from pathlib import Path
from urllib.parse import quote, quote_plus

import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .adapters.euraxess import COUNTRY_IDS
from .geo import ALIASES, COUNTRY_ORDER, EUROPE, infer_country, normalize_country  # noqa: F401

HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(bold=True, color="FFFFFF")
LINK = Font(color="0563C1", underline="single")


def load_sources(path: Path) -> list[dict]:
    data = yaml.safe_load(Path(path).read_text(encoding="utf-8")) or {}
    out = []
    for s in data.get("sources", []):
        s.setdefault("enabled", True)
        s.setdefault("adapter", "link_only")
        s["country_name"] = "" if s.get("country", "").startswith("Europe") else s.get("country", "")
        out.append(s)
    return out


def euraxess_country_url(country: str) -> str:
    cid = COUNTRY_IDS.get(country)
    if not cid:
        return ""
    return ("https://euraxess.ec.europa.eu/jobs/search?f%5B0%5D=positions%3Aphp_positions"
            f"&f%5B1%5D=job_country%3A{cid}&sort%5Bname%5D=created&sort%5Bdirection%5D=DESC")


def generated_rows() -> list[dict]:
    """Per-country rows for the big multi-country sites."""
    rows = []
    for country, cc, indeed, ap in EUROPE:
        eu = euraxess_country_url(country)
        if eu:
            rows.append({"id": f"euraxess_{cc.lower()}", "name": f"EURAXESS, {country} filter", "country": country,
                         "type": "EURAXESS country view (PhD offers, newest first)", "url": eu, "search_url": "",
                         "adapter": "link_only", "why_not": "robots.txt disallows searches and job pages",
                         "verified": "2026-11-29: country facet id read from the EURAXESS form"})
        if ap:
            rows.append({"id": f"ap_{cc.lower()}", "name": f"Academic Positions, {country}", "country": country,
                         "type": "Academic Positions country view",
                         "url": f"https://academicpositions.com/jobs/position/phd/country/{ap}",
                         "adapter": "link_only", "why_not": "bot protection refuses scripts (HTTP 403)",
                         "verified": "URL pattern seen for Poland and Finland; others follow it"})
        rows.append({"id": f"linkedin_{cc.lower()}", "name": f"LinkedIn Jobs, {country}", "country": country,
                     "type": "General professional network", "url": "https://www.linkedin.com/jobs/",
                     "search_url": "https://www.linkedin.com/jobs/search/?keywords={query}&location="
                                   + quote(country) + "&f_TPR=r2592000",
                     "adapter": "link_only", "why_not": "terms of use forbid scraping",
                     "verified": "Terms of use: links only"})
        if indeed:
            rows.append({"id": f"indeed_{cc.lower()}", "name": f"Indeed {country}", "country": country,
                         "type": "General job aggregator", "url": f"https://{indeed}.indeed.com/",
                         "search_url": f"https://{indeed}.indeed.com/jobs?q={{query}}",
                         "adapter": "link_only", "why_not": "terms of use forbid scraping",
                         "verified": "Terms of use: links only"})
    return rows


def search_link(src: dict, query: str) -> str:
    tpl = src.get("search_url") or ""
    if not tpl:
        return ""
    if "{query}" not in tpl:
        return tpl
    q = quote(query) if "/jobs/{query}" in tpl or tpl.endswith("/{query}") else quote_plus(query)
    return tpl.replace("{query}", q)


def _header(ws, headers, widths):
    for c, (h, w) in enumerate(zip(headers, widths), 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 30


def _set_link(cell, url, text):
    if url:
        cell.value, cell.hyperlink, cell.font = text, url, LINK


def adapter_label(src: dict) -> str:
    a = src.get("adapter", "link_only")
    if a == "covered":
        return f"Yes, through {src.get('covered_by')}"
    if a == "link_only" or not src.get("enabled", True):
        return "No: " + (src.get("why_not") or "no reader built yet (use the link)")
    return f"Yes ({a})"


def build_workbook(sources: list[dict], queries: list[str], path: Path, check: dict | None = None) -> Path:
    rows = sources + generated_rows()

    def order(s):
        c = s.get("country", "")
        if c.startswith("Europe"):
            return (-1, 0 if s.get("adapter") != "link_only" else 1, s.get("name", ""))
        return (COUNTRY_ORDER.get(c, 999), 0 if s.get("adapter") not in ("link_only",) else 1, s.get("name", ""))
    rows.sort(key=order)
    wb = Workbook()
    ws = wb.active
    ws.title = "Sites by country"
    headers = ["Country", "Site", "Website", f"Search: {queries[0] if queries else ''}", "Type",
               "Coverage", "Read automatically", "How it is read / access", "Checked", "Link check", "Notes"]
    _header(ws, headers, [16, 40, 10, 12, 34, 44, 26, 40, 36, 14, 40])
    for r, s in enumerate(rows, 2):
        ws.cell(row=r, column=1, value=s.get("country", ""))
        ws.cell(row=r, column=2, value=s.get("name", ""))
        _set_link(ws.cell(row=r, column=3), s.get("url", ""), "Open")
        _set_link(ws.cell(row=r, column=4), search_link(s, queries[0]) if queries else "", "Search")
        ws.cell(row=r, column=5, value=s.get("type", ""))
        ws.cell(row=r, column=6, value=s.get("coverage", ""))
        ws.cell(row=r, column=7, value=adapter_label(s))
        ws.cell(row=r, column=8, value=s.get("access", ""))
        ws.cell(row=r, column=9, value=s.get("verified", ""))
        ws.cell(row=r, column=10, value=(check or {}).get(s.get("id"), ""))
        ws.cell(row=r, column=11, value=s.get("notes", ""))
        for c in (2, 5, 6, 8, 9, 11):
            ws.cell(row=r, column=c).alignment = Alignment(wrap_text=True, vertical="top")
    ws.auto_filter.ref = f"A1:K{len(rows) + 1}"

    # search-link matrix
    wl = wb.create_sheet("Search links")
    _header(wl, ["Country", "Site"] + queries, [16, 36] + [16] * len(queries))
    r = 2
    for s in rows:
        if not s.get("search_url"):
            continue
        wl.cell(row=r, column=1, value=s.get("country", ""))
        wl.cell(row=r, column=2, value=s.get("name", ""))
        for c, q in enumerate(queries, 3):
            _set_link(wl.cell(row=r, column=c), search_link(s, q), "Open")
        r += 1
    wl.auto_filter.ref = f"A1:{get_column_letter(2 + len(queries))}{max(2, r - 1)}"

    # coverage summary
    wc = wb.create_sheet("Coverage")
    _header(wc, ["Country", "Sites listed", "Read automatically", "Site names"], [18, 10, 14, 120])
    per = defaultdict(list)
    for s in rows:
        per[s.get("country", "")].append(s)
    for r, (c, lst) in enumerate(sorted(per.items(), key=lambda kv: COUNTRY_ORDER.get(kv[0], -1)), 2):
        wc.cell(row=r, column=1, value=c)
        wc.cell(row=r, column=2, value=len(lst))
        wc.cell(row=r, column=3, value=sum(1 for s in lst if s.get("adapter") != "link_only"
                                           and s.get("enabled", True)))
        wc.cell(row=r, column=4, value="; ".join(s["name"] for s in lst))

    # notes
    wn = wb.create_sheet("Read me")
    wn.column_dimensions["A"].width = 120
    lines = [
        f"European PhD position sites, generated {date.today().isoformat()} from sources.yaml",
        "",
        "Sites by country: every site, with a link and a ready-made search for the first query of your profile.",
        "Search links: the same search for every query of your profile (profiles/*.yaml, 'search_queries').",
        "Read automatically: 'Yes' means run_positions.bat collects its ads; 'No: ...' gives the reason: robots.txt "
        "or the terms of use forbid automated access, the site blocks scripts, or no reader has been built yet.",
        "EURAXESS and Academic Positions are the two largest Europe-wide boards, and neither can be read by a "
        "script (robots.txt and bot protection, checked 29 Nov 2026). Use their search links here, or their "
        "e-mail alerts: both let you save a search with a free account.",
        "Checked: what was verified and when. Run check_sources.bat to test every link from your computer; the "
        "result fills the 'Link check' column.",
        "",
        "To add a site: copy an entry in sources.yaml, change the fields, and choose an adapter. Sites that show "
        "schema.org JobPosting data on their ad pages usually work with jsonld_listing and no code.",
    ]
    for i, line in enumerate(lines, 1):
        cell = wn.cell(row=i, column=1, value=line)
        cell.alignment = Alignment(wrap_text=True)
        if i == 1:
            cell.font = Font(bold=True)
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path
