"""Write the positions workbook."""
from __future__ import annotations

from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from .registry import generated_rows, search_link

HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(bold=True, color="FFFFFF")
LINK = Font(color="0563C1", underline="single")
SOON = PatternFill("solid", fgColor="FCE4D6")
NEW = PatternFill("solid", fgColor="E2EFDA")
TOP = Alignment(vertical="top")
WRAP = Alignment(wrap_text=True, vertical="top")

COLS = [("Score", 7), ("Type", 14), ("Title", 60), ("Employer", 34), ("City", 14), ("Country", 13),
        ("Deadline", 11), ("Days left", 8), ("Posted", 11), ("Source", 22), ("Also on", 22),
        ("Matched keywords", 34), ("Flags", 40), ("Ad language", 9), ("New", 6), ("Date found", 11),
        ("My status", 14), ("Notes", 30)]


def _header(ws, cols):
    for c, (h, w) in enumerate(cols, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.fill, cell.font = HEADER_FILL, HEADER_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center")
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 30


def _link(cell, url, text):
    cell.value = text
    if url:
        cell.hyperlink, cell.font = url, LINK


def write(positions, status, sources, profile, stats, path: Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Positions"
    _header(ws, COLS)
    positions = sorted(positions, key=lambda p: (-p.score, p.days_left if p.days_left is not None else 999))
    dv = DataValidation(type="list", formula1='"To read,Interesting,Contact professor,Applied,Not relevant"',
                        allow_blank=True)
    ws.add_data_validation(dv)
    for r, p in enumerate(positions, 2):
        also = [x.split("|", 1) for x in p.also_on]
        vals = [p.score, p.position_type, None, p.employer, p.city, p.country,
                p.deadline.isoformat() if p.deadline else "", p.days_left if p.days_left is not None else "",
                p.posted.isoformat() if p.posted else "", p.source_name, None,
                ", ".join(p.matched), "; ".join(p.flags), p.ad_language, "Yes" if p.is_new else "",
                p.first_seen, "", ""]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.alignment = WRAP if c in (3, 4, 12, 13) else TOP
        _link(ws.cell(row=r, column=3), p.url, p.title)
        ws.cell(row=r, column=3).alignment = WRAP
        if also:
            name, url = also[0][0], (also[0][1] if len(also[0]) > 1 else "")
            _link(ws.cell(row=r, column=11), url, name + (f" (+{len(also) - 1})" if len(also) > 1 else ""))
        if p.days_left is not None and p.days_left <= 14:
            ws.cell(row=r, column=8).fill = SOON
        if p.is_new:
            ws.cell(row=r, column=15).fill = NEW
        dv.add(ws.cell(row=r, column=17))
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLS))}{max(2, len(positions) + 1)}"

    # search links for the sites that are not read automatically
    wl = wb.create_sheet("Search links")
    queries = profile.queries
    _header(wl, [("Country", 16), ("Site", 36)] + [(q, 16) for q in queries])
    r = 2
    for s in sources + generated_rows():
        if not s.get("search_url"):
            continue
        wl.cell(row=r, column=1, value=s.get("country", ""))
        wl.cell(row=r, column=2, value=s.get("name", ""))
        for c, q in enumerate(queries, 3):
            _link(wl.cell(row=r, column=c), search_link(s, q), "Open")
        r += 1
    wl.auto_filter.ref = f"A1:{get_column_letter(2 + len(queries))}{max(2, r - 1)}"

    # source status
    wsrc = wb.create_sheet("Sources this run")
    cols = [("Source", 40), ("Country", 16), ("Adapter", 16), ("Status", 10), ("Ads read", 9),
            ("Relevant", 9), ("Seconds", 9), ("Note", 80)]
    _header(wsrc, cols)
    for r, st in enumerate(status, 2):
        for c, k in enumerate(["source", "country", "adapter", "status", "read", "kept", "seconds", "note"], 1):
            wsrc.cell(row=r, column=c, value=st.get(k, "")).alignment = WRAP if k == "note" else TOP

    wr = wb.create_sheet("Read me")
    wr.column_dimensions["A"].width = 120
    lines = [
        f"PhD positions, {date.today().isoformat()}, profile: {profile.name}",
        getattr(profile, "field_note", "") or "",
        "",
        "Positions: relevant ads from every site that is read automatically, best match first. Duplicates found on "
        "several sites are merged ('Also on'). Expired ads are dropped.",
        "Score: keyword weights from the profile; a keyword in the title counts twice, unwanted fields subtract.",
        "Type: PhD, Predoc, or WiMi (German research-assistant post that usually allows a doctorate). "
        "'(from text)' means the type was found in the ad text rather than the title.",
        "Flags: language requirements, ads written in a local language, export-control or security screening, "
        "self-funding. Always read the ad itself before deciding.",
        "Days left is orange when 14 days or fewer remain. New is green for ads first seen in this run. "
        "Date found: the day an ad was first found by this tool.",
        "Search links: one-click searches on sites that are not read automatically (LinkedIn, Indeed, FindAPhD, "
        "national portals).",
        "",
        f"Requests: {stats.get('requests', 0)}, from cache: {stats.get('cache_hits', 0)}, "
        f"blocked by robots.txt or bot protection: {stats.get('blocked', 0)}, errors: {stats.get('errors', 0)}",
    ]
    for i, line in enumerate(lines, 1):
        cell = wr.cell(row=i, column=1, value=line)
        cell.alignment = Alignment(wrap_text=True)
        if i == 1:
            cell.font = Font(bold=True)
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    return path
