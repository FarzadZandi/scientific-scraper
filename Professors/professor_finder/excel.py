"""Write the professor workbook (clickable links, filters, frozen header, summary sheets)."""
from __future__ import annotations

from collections import Counter, defaultdict
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from . import countries as country_names
from .coverage import person_key
from .finder import RECENT_PLACEMENT, REGION_ORDER, order_people

HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(bold=True, color="FFFFFF")
LINK_FONT = Font(color="0563C1", underline="single")
WRAP = Alignment(wrap_text=True, vertical="top")
TOP = Alignment(vertical="top")


COLUMNS = [
    # header, width, key
    ("Country", 14, "country"),
    ("Region", 12, "region"),
    ("Institution", 34, "institution"),
    ("Institution type", 16, "institution_type"),
    ("City", 14, "city"),
    ("Name", 26, "name"),
    ("Supervisor score (0-100)", 11, "supervisor_score"),
    ("Rank", 30, "rank"),
    ("Rank source", 18, "rank_source"),
    ("Role title (ORCID)", 30, "role_title"),
    ("Department (ORCID)", 30, "department"),
    ("Title on the institution's website", 26, "web_title"),
    ("Website evidence", 10, "web_evidence"),
    ("Website confidence", 10, "web_confidence"),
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
    ("Why listed", 60, "why_listed"),
    ("Found by", 18, "found_by"),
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


def _people_sheet(ws, people: list, from_year, keep: dict | None = None):
    keep = keep or {}
    headers = [h.format(from_year=from_year) for h, _, _ in COLUMNS]
    _header(ws, headers, [w for _, w, _ in COLUMNS])
    status_dv = DataValidation(type="list", formula1='"To read,Interesting,Contacted,Replied,Not relevant"',
                               allow_blank=True)
    ws.add_data_validation(status_dv)
    for r, p in enumerate(people, 2):
        mine = keep.get(person_key(p.openalex_id, p.name, p.institution), ("", ""))
        for c, (_, _, key) in enumerate(COLUMNS, 1):
            cell = ws.cell(row=r, column=c)
            cell.alignment = TOP
            if key == "name":
                _link(cell, f"https://openalex.org/{p.openalex_id}" if p.openalex_id else "", p.name)
                if not p.openalex_id:
                    cell.value = p.name
            elif key == "supervisor_score":
                cell.value = p.supervisor_score if getattr(p, "scored", True) else ""
            elif key == "web_evidence":
                _link(cell, getattr(p, "web_evidence", ""), "Page")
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
            elif key == "why_listed":
                cell.value = p.why_listed or ""
                cell.alignment = WRAP
            elif key == "orcid":
                _link(cell, f"https://orcid.org/{p.orcid}" if p.orcid else "", "ORCID")
            elif key == "scholar":
                _link(cell, p.scholar_url, "Profile" if p.scholar_source == "Wikidata" else "Search")
            elif key == "website":
                _link(cell, p.website, "Website")
            elif key == "status":
                cell.value = mine[0] or ""
            elif key == "notes":
                cell.value = mine[1] or ""
            else:
                v = getattr(p, key, "")
                cell.value = v if v is not None else ""
    status_col = get_column_letter([k for _, _, k in COLUMNS].index("status") + 1)
    status_dv.add(f"{status_col}2:{status_col}{max(2, len(people) + 1)}")    # one range: fast for long lists
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLUMNS))}{max(2, len(people) + 1)}"


BELOW_COLUMNS = [("Country", "country"), ("Name", "name"), ("Institution", "institution"),
                 ("Supervisor score", "supervisor_score"), ("Why below the line", "why_below"),
                 ("Field papers", "field_works"), ("h-index", "h_index"), ("Rank", "rank"), ("Found by", "found_by"),
                 ("OpenAlex", "openalex_id"), ("ORCID", "orcid"), ("Institution ID", "institution_id")]


def write_below(rows: list[dict], path: Path) -> Path:
    """Everyone who passed the floors but is on neither sheet, as a light CSV (opens in Excel)."""
    import csv
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    rows = sorted(rows, key=lambda r: (r.get("country") or "", -int(r.get("supervisor_score") or 0), r.get("name") or ""))
    with path.open("w", encoding="utf-8-sig", newline="") as fh:
        w = csv.writer(fh)
        w.writerow([h for h, _k in BELOW_COLUMNS])
        for r in rows:
            w.writerow([r.get(k, "") for _h, k in BELOW_COLUMNS])
    return path


def read_user_columns(path: Path) -> dict:
    """What the user typed in "My status" and "Notes" of a workbook (people sheets and "Website only"), by
    person, so that a rebuilt workbook keeps it."""
    from openpyxl import load_workbook
    out: dict = {}
    try:
        book = load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return out
    try:
        for title in ("Professors", "More candidates", "Website only"):
            if title not in book.sheetnames:
                continue
            rows = book[title].iter_rows(values_only=True)
            head = [str(h or "").strip() for h in next(rows, ())]
            if "My status" not in head:
                continue
            col = {h: i for i, h in enumerate(head)}

            def get(row, name):
                i = col.get(name)
                return row[i] if i is not None and i < len(row) and row[i] is not None else ""
            for row in rows:
                status, note = get(row, "My status"), get(row, "Notes")
                if status or note:
                    out[person_key(get(row, "OpenAlex ID"), get(row, "Name"), get(row, "Institution"))] = (status, note)
    except Exception:
        pass
    finally:
        book.close()
    return out


def write(people: list, cfg: dict, path: Path, stats: dict, notes: list[str],
          country_stats: dict | None = None, estimate: dict | None = None, more: list | None = None,
          coverage=None, keep: dict | None = None) -> Path:
    """The workbook. coverage: a coverage.Result (website results merged into people and more, and the coverage
    sheets); keep: "My status" and "Notes" by person from an earlier version of this workbook."""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Professors"
    from_year = cfg.get("from_year", 2019)
    people = order_people(people)
    more = order_people(more or [])
    country_stats = country_stats or {}
    _people_sheet(ws, people, from_year, keep)
    # the next band: same columns; details (papers, ORCID) were read only for the best-scored
    _people_sheet(wb.create_sheet("More candidates"), more, from_year, keep)
    if coverage is not None:
        from . import coverage as coverage_mod
        coverage_mod.write_sheets(wb, coverage, keep, _header, _link)

    # By country
    wc = wb.create_sheet("By country")
    by_heads = ["Country", "Region", "Professors", "Verified LinkedIn", "Top institutions (count)",
                "Passed the floors", "Shown (after the cap)", "Cap per country", "Journals used",
                "Author lists read in full", "Found by (people who passed)", "More candidates", "Below the line"]
    by_widths = [18, 14, 11, 11, 90, 11, 11, 10, 22, 11, 40, 11, 11]
    if coverage is not None:
        by_heads += ["Added from websites", "Website only"]
        by_widths += [11, 10]
    _header(wc, by_heads, by_widths)
    more_by = Counter(p.country_code for p in more)
    added_by = Counter(p.country_code for p in list(people) + list(more) if getattr(p, "found_by", "") == "website")
    web_only_by = Counter(str(w.get("country_code") or "").upper() for w in (coverage.web_only if coverage else []))
    by_country = defaultdict(list)
    for p in people:
        by_country[(p.region, p.country, p.country_code)].append(p)
    listed = {k[2] for k in by_country}
    for cc in list(country_stats) + [c for c in more_by if c not in country_stats]:
        if cc not in listed:
            by_country[(country_names.region(cc), country_names.name(cc), cc)] = []
    rows = sorted(by_country.items(), key=lambda kv: (REGION_ORDER.index(kv[0][0])
                                                      if kv[0][0] in REGION_ORDER else 99, -len(kv[1])))
    for r, ((reg, ctry, cc), lst) in enumerate(rows, 2):
        top = Counter(p.institution for p in lst).most_common(6)
        st = country_stats.get(cc) or {}
        journals, share = st.get("journals", ""), st.get("anchor_core_share", st.get("core_share"))
        if journals and share is not None:
            journals += (f" ({100 * share:.0f}% of field works in core journals"
                         + (", anchor topics)" if "anchor_core_share" in st else ")"))
        cap = st.get("cap")
        vals = [ctry, reg, len(lst), sum(1 for p in lst if p.linkedin_url),
                "; ".join(f"{i} ({n})" for i, n in top),
                st.get("passed_final", st.get("passed", "")), st.get("shown", len(lst)),
                ("no cap" if cap == 0 else cap) if cap is not None else "", journals,
                ("yes" if st.get("complete") else "no") if "complete" in st else "",
                "; ".join(f"{k} {v}" for k, v in (st.get("found_by") or {}).items()),
                more_by.get(cc, 0), st.get("below_line", "")]
        if coverage is not None:
            vals += [added_by.get(cc, 0), web_only_by.get(cc, 0)]
        for c, v in enumerate(vals, 1):
            wc.cell(row=r, column=c, value=v).alignment = TOP
    wc.auto_filter.ref = f"A1:{get_column_letter(len(by_heads))}{max(2, len(rows) + 1)}"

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
    weights, tiers = cfg.get("topic_weight") or {}, cfg.get("topic_tier") or {}
    _header(wt, ["Theme", "OpenAlex topic", "Topic name", "Weight", "Tier"], [22, 14, 60, 9, 11])
    for r, tid in enumerate(cfg["topic_ids"], 2):
        wt.cell(row=r, column=1, value=(cfg.get("topic_groups") or {}).get(tid, ""))
        _link(wt.cell(row=r, column=2), f"https://openalex.org/topics/{tid}", tid)
        wt.cell(row=r, column=3, value=(cfg.get("topic_names") or {}).get(tid, ""))
        wt.cell(row=r, column=4, value=weights.get(tid, 1.0))
        wt.cell(row=r, column=5, value=tiers.get(tid, ""))

    # Read me
    wr = wb.create_sheet("Read me")
    wr.column_dimensions["A"].width = 120
    mode = cfg.get("core_journals_only")
    mode_text = {True: "core journals only", False: "all journals"}.get(mode, "auto (per country, see 'By country')")
    est = (estimate or {}).get("usd") or {}
    lines = [
        f"Professor finder output, created {date.today().isoformat()}",
        "",
        "What this is: researchers whose recent papers (OpenAlex primary topic) fall in the field topics "
        "listed on the 'Topics used' sheet, grouped by the country of their current institution and sorted by "
        "Supervisor score within each country.",
        f"Window: papers published {cfg.get('from_year')}-{cfg.get('to_year')}; journals: {mode_text}. "
        f"Hard floors: at least {float(cfg.get('floor_field_works', 1)):g} field paper(s), field share "
        f"{float(cfg.get('floor_field_share', 0)):g}, h-index {float(cfg.get('floor_h_index', 0)):g}. "
        f"Targets (missing one costs points, nobody is removed): {cfg.get('min_field_works')} field papers, "
        f"field share {cfg.get('min_field_share')}, h-index {cfg.get('min_h_index')}.",
        "",
        "How to read the columns",
        "Supervisor score (0-100): how likely the person can supervise a PhD in your field. Most of it is the "
        "share of the person's main topics in the field; then rank evidence (ORCID role title, else an estimate; "
        "universities of applied sciences and non-academic employers count less), field papers, fit to your "
        "profile, h-index and papers in the last three years. With expanded topics, core topics count most; "
        "adjacent and subfield topics count little, and less again for people without core-topic papers. "
        "'Why listed' gives the numbers.",
        f"Lists: 'Professors' shows each country's best people with a score of at least "
        f"{float(cfg.get('min_supervisor_score', 50) or 0):g} (at most max_per_country). 'More candidates' is the "
        f"next band (score {float((cfg.get('more_candidates') or {}).get('min_score', 35) or 0):g} and up, at most "
        f"{int((cfg.get('more_candidates') or {}).get('max_per_country', 1000) or 0)} per country); papers and ORCID "
        "were read only for the best-scored, so check these by hand. Everyone else who passed the floors is "
        "counted on 'By country' as 'Below the line' and listed, with the reason, in the file "
        "<this file's name>_below_the_line.csv next to this workbook.",
        "Found by: 'country list' = among all authors of the field's papers with an author in the country; "
        "'institution list' = among the authors at the country's most active institutions (institution database); "
        "'author profiles' = the OpenAlex profile lists a field topic and a last known institution in the country.",
        "Rank: from the ORCID role title when the person keeps ORCID up to date; otherwise an estimate from "
        "career length and h-index, marked (est.). Treat estimates as a hint, not a fact. Only a rank stated in "
        "ORCID removes a person (exclude_ranks); an estimated one lowers the score.",
        f"'{RECENT_PLACEMENT}' in 'Why listed': OpenAlex gives a last known institution in another country, but "
        "the person's 2025-26 papers name an institution in this country. Please check.",
        "LinkedIn: 'Profile' is a verified profile URL (from ORCID, Wikidata or a checked web-search match; see "
        "'LinkedIn source'). 'Search' opens a LinkedIn people search for the name and institution; sign in to "
        "LinkedIn first. 'LinkedIn via Google' runs the same search on Google, which often finds the profile directly.",
        "Fit to my profile: keyword hits of your 'fit_terms' in the person's field-paper titles, scaled 0-100. "
        f"Terms that field expansion took from OpenAlex keyword lists count {cfg.get('fit_related_weight', 1)}; "
        "your own keywords keep the weight of their theme.",
        "Key recent field paper: the most cited field paper in the window. Latest field paper: the newest one. "
        "Both, and the exact field-paper count, are read for each country's best-scored people; for the others "
        "the count comes from the country lists (or is estimated from the profile, see 'Why listed').",
        "Already known: the name or ID is in known_contacts.csv. New since last run: first time in the list.",
        "My status: a drop-down you can use to track outreach.",
        "By country: how many people passed the floors, how many are shown after the cap (max_per_country), "
        "which journals were used and whether every page of the author lists was read.",
        "",
        "Sources: OpenAlex (CC0), ORCID public API, Wikidata. LinkedIn is not scraped.",
        "",
        "Run statistics",
        f"Professors listed: {len(people)}; more candidates: {len(more)}",
        f"HTTP requests: {stats.get('requests', 0)}; served from cache: {stats.get('cache_hits', 0)}; "
        f"errors: {stats.get('errors', 0)}",
        f"OpenAlex cost of this run: ${stats.get('openalex_cost_usd', 0):.4f}"
        + (f" (estimated before the run: up to ${est['total']:.2f} before cached answers)"
           if est.get("total") is not None else ""),
    ] + ([""] + ["Note: " + n for n in notes] if notes else [])
    if coverage is not None:
        from . import coverage as coverage_mod
        lines += coverage_mod.readme_lines(coverage)
    for r, line in enumerate(lines, 1):
        cell = wr.cell(row=r, column=1, value=line)
        cell.alignment = Alignment(wrap_text=True)
        if line in ("How to read the columns", "Run statistics") or r == 1 or line.startswith("Coverage of your field ("):
            cell.font = Font(bold=True)

    wb.active = wb.sheetnames.index("Professors")
    try:
        wb.save(path)
    except PermissionError:            # open in Excel (Windows locks it): write next to it instead
        path = path.with_name(f"{path.stem}_updated_{datetime.now():%H%M%S}.xlsx")
        wb.save(path)
    return path
