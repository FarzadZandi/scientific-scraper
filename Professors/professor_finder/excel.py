"""Write the professor workbook (clickable links, filters, frozen header, summary sheets)."""
from __future__ import annotations

from collections import Counter, defaultdict
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(bold=True, color="FFFFFF")
LINK_FONT = Font(color="0563C1", underline="single")
WRAP = Alignment(wrap_text=True, vertical="top")
TOP = Alignment(vertical="top")

REGION_ORDER = ["Europe", "North America", "Oceania", "Asia", "Middle East and North Africa",
                "Latin America", "Sub-Saharan Africa", "Other"]

COLUMNS = [
    # header, width, key
    ("Country", 14, "country"),
    ("Region", 12, "region"),
    ("Institution", 34, "institution"),
    ("Institution type", 16, "institution_type"),
    ("City", 14, "city"),
    ("Name", 26, "name"),
    ("Rank", 30, "rank"),
    ("Rank source", 18, "rank_source"),
    ("Role title (ORCID)", 30, "role_title"),
    ("Department (ORCID)", 30, "department"),
    ("LinkedIn", 11, "linkedin"),
    ("LinkedIn source", 22, "linkedin_source"),
    ("LinkedIn via Google", 12, "google_linkedin"),
    ("Fit to my profile (0-100)", 12, "fit"),
    ("Fit themes", 30, "fit_themes"),
    ("Field themes", 30, "field_themes"),
    ("Field papers since {from_year}", 11, "field_works"),
    ("h-index", 8, "h_index"),
    ("Citations", 10, "cited_by"),
    ("Career start", 9, "first_year"),
    ("Key recent field paper", 55, "key_paper"),
    ("Latest field paper", 55, "latest_paper"),
    ("ORCID", 11, "orcid"),
    ("Google Scholar", 12, "scholar"),
    ("Website", 12, "website"),
    ("Already known", 9, "known"),
    ("New since last run", 9, "new"),
    ("My status", 14, "status"),
    ("Notes", 30, "notes"),
    ("OpenAlex ID", 13, "openalex_id"),
]


def _header(ws, headers, widths):
    for c, (h, w) in enumerate(zip(headers, widths), 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "A2"


def _link(cell, url: str, text: str):
    if url:
        cell.value = text
        cell.hyperlink = url
        cell.font = LINK_FONT
    else:
        cell.value = ""


def _paper_text(p: dict) -> str:
    if not p or not p.get("title"):
        return ""
    bits = [str(p.get("year") or ""), p.get("venue") or "", f"{p.get('cites', 0)} cites"]
    return f"{p['title']} ({', '.join(b for b in bits if b)})"


def write(people: list, cfg: dict, path: Path, stats: dict, notes: list[str]) -> Path:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Professors"
    from_year = cfg.get("from_year", 2019)
    headers = [h.format(from_year=from_year) for h, _, _ in COLUMNS]
    _header(ws, headers, [w for _, w, _ in COLUMNS])

    def sort_key(p):
        r = REGION_ORDER.index(p.region) if p.region in REGION_ORDER else len(REGION_ORDER)
        return (r, p.country, -p.fit, -p.field_works, -p.h_index)

    people = sorted(people, key=sort_key)
    status_dv = DataValidation(type="list", formula1='"To read,Interesting,Contacted,Replied,Not relevant"',
                               allow_blank=True)
    ws.add_data_validation(status_dv)
    for r, p in enumerate(people, 2):
        for c, (_, _, key) in enumerate(COLUMNS, 1):
            cell = ws.cell(row=r, column=c)
            cell.alignment = TOP
            if key == "name":
                _link(cell, f"https://openalex.org/{p.openalex_id}", p.name)
            elif key == "linkedin":
                if p.linkedin_url:
                    _link(cell, p.linkedin_url, "Profile")
                else:
                    _link(cell, p.linkedin_search, "Search")
            elif key == "google_linkedin":
                _link(cell, p.google_linkedin, "Google")
            elif key == "key_paper":
                _link(cell, (p.key_paper or {}).get("url", ""), _paper_text(p.key_paper))
                cell.alignment = WRAP
            elif key == "latest_paper":
                _link(cell, (p.latest_paper or {}).get("url", ""), _paper_text(p.latest_paper))
                cell.alignment = WRAP
            elif key == "orcid":
                _link(cell, f"https://orcid.org/{p.orcid}" if p.orcid else "", "ORCID")
            elif key == "scholar":
                _link(cell, p.scholar_url, "Profile" if p.scholar_source == "Wikidata" else "Search")
            elif key == "website":
                _link(cell, p.website, "Website")
            elif key in ("status", "notes"):
                cell.value = ""
            else:
                v = getattr(p, key, "")
                cell.value = v if v is not None else ""
        status_dv.add(ws.cell(row=r, column=[k for _, _, k in COLUMNS].index("status") + 1))
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}{max(2, len(people) + 1)}"

    # By country
    wc = wb.create_sheet("By country")
    _header(wc, ["Country", "Region", "Professors", "Verified LinkedIn", "Top institutions (count)"],
            [18, 14, 11, 11, 90])
    by_country = defaultdict(list)
    for p in people:
        by_country[(p.region, p.country)].append(p)
    rows = sorted(by_country.items(), key=lambda kv: (REGION_ORDER.index(kv[0][0])
                                                      if kv[0][0] in REGION_ORDER else 99, -len(kv[1])))
    for r, ((reg, ctry), lst) in enumerate(rows, 2):
        top = Counter(p.institution for p in lst).most_common(6)
        vals = [ctry, reg, len(lst), sum(1 for p in lst if p.linkedin_url),
                "; ".join(f"{i} ({n})" for i, n in top)]
        for c, v in enumerate(vals, 1):
            wc.cell(row=r, column=c, value=v).alignment = TOP
    wc.auto_filter.ref = f"A1:E{max(2, len(rows) + 1)}"

    # Institutions
    wi = wb.create_sheet("Institutions")
    _header(wi, ["Institution", "Type", "Country", "City", "Professors", "Website"], [44, 22, 16, 16, 11, 12])
    insts = defaultdict(list)
    for p in people:
        insts[(p.institution, p.institution_type, p.country, p.city, p.institution_homepage)].append(p)
    for r, (k, lst) in enumerate(sorted(insts.items(), key=lambda kv: -len(kv[1])), 2):
        for c, v in enumerate(k[:4], 1):
            wi.cell(row=r, column=c, value=v)
        wi.cell(row=r, column=5, value=len(lst))
        _link(wi.cell(row=r, column=6), k[4], "Website")
    wi.auto_filter.ref = f"A1:F{max(2, len(insts) + 1)}"

    # Topics
    wt = wb.create_sheet("Topics used")
    _header(wt, ["Theme", "OpenAlex topic", "Topic name"], [22, 14, 60])
    for r, tid in enumerate(cfg["topic_ids"], 2):
        wt.cell(row=r, column=1, value=cfg["topic_groups"].get(tid, ""))
        _link(wt.cell(row=r, column=2), f"https://openalex.org/topics/{tid}", tid)
        wt.cell(row=r, column=3, value=cfg["topic_names"].get(tid, ""))

    # Read me
    wr = wb.create_sheet("Read me")
    wr.column_dimensions["A"].width = 120
    lines = [
        f"Professor finder output, created {date.today().isoformat()}",
        "",
        "What this is: researchers whose recent journal papers (OpenAlex primary topic) fall in the field topics "
        "listed on the 'Topics used' sheet, grouped by the country of their current institution.",
        f"Window: papers published {cfg.get('from_year')}-{cfg.get('to_year')}; "
        f"core journals only: {'yes' if cfg.get('core_journals_only') else 'no'}; "
        f"minimum field papers: {cfg.get('min_field_works')}; minimum h-index: {cfg.get('min_h_index')}.",
        "",
        "How to read the columns",
        "Rank: from the ORCID role title when the person keeps ORCID up to date; otherwise an estimate from "
        "career length and h-index, marked (est.). Treat estimates as a hint, not a fact.",
        "LinkedIn: 'Profile' is a verified profile URL (from ORCID, Wikidata or a checked web-search match; see "
        "'LinkedIn source'). 'Search' opens a LinkedIn people search for the name and institution; sign in to "
        "LinkedIn first. 'LinkedIn via Google' runs the same search on Google, which often finds the profile directly.",
        "Fit to my profile: keyword hits of your 'fit_terms' in the person's field-paper titles, scaled 0-100.",
        "Key recent field paper: the highest-cited field paper found in the citation search.",
        "Latest field paper: the newest dated work found in the selected topics and year range. "
        "If the dedicated lookup is disabled or the budget runs out, the tool uses papers already found.",
        "Already known: the name or ID is in known_contacts.csv. New since last run: first time in the list.",
        "My status: a drop-down you can use to track outreach.",
        "",
        "Sources: OpenAlex (CC0), ORCID public API, Wikidata. LinkedIn is not scraped.",
        "",
        "Run statistics",
        f"Professors listed: {len(people)}",
        f"HTTP requests: {stats.get('requests', 0)}; served from cache: {stats.get('cache_hits', 0)}; "
        f"errors: {stats.get('errors', 0)}",
        f"OpenAlex cost of this run: ${stats.get('openalex_cost_usd', 0):.4f}",
    ] + ([""] + ["Note: " + n for n in notes] if notes else [])
    for r, line in enumerate(lines, 1):
        cell = wr.cell(row=r, column=1, value=line)
        cell.alignment = Alignment(wrap_text=True)
        if line in ("How to read the columns", "Run statistics") or r == 1:
            cell.font = Font(bold=True)

    wb.active = wb.sheetnames.index("Professors")
    wb.save(path)
    return path
