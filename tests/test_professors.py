"""Offline tests for the professor finder. All web traffic is faked.

Part 1 is the original end-to-end check (Kammerlander, Kraus in IT, low field share, key and latest paper,
workbook). Part 2 uses a small fake OpenAlex that answers from a corpus of works and authors: cursor pages,
the auto journals rule, soft floors and targets, the cap after scoring, topic weights, placement by recent
papers, ORCID-only rank exclusion, institution lists, author profiles, the run budget and the workbook."""
import json
import re
import shutil
import sys
import tempfile
from pathlib import Path
from urllib.parse import parse_qs, urlsplit

ROOT = Path(__file__).resolve().parent.parent / "Professors"
sys.path.insert(0, str(ROOT))
from openpyxl import load_workbook  # noqa: E402

from professor_finder import config as config_mod, excel, institution_db, openalex as oa_mod  # noqa: E402
from professor_finder.finder import Finder, order_people, to_dicts  # noqa: E402
from professor_finder.http import Http  # noqa: E402


# ============================================================================ part 1: original scenario
def author(aid, name, orcid, inst, cc, h, works, topics, aff_years):
    return {"id": f"https://openalex.org/{aid}", "display_name": name, "orcid": f"https://orcid.org/{orcid}" if orcid else None,
            "works_count": works, "cited_by_count": h*60, "summary_stats": {"h_index": h, "i10_index": h*2},
            "last_known_institutions": [{"id": f"https://openalex.org/{inst[0]}", "display_name": inst[1], "country_code": cc, "type": "education"}],
            "affiliations": [{"institution": {"id": "https://openalex.org/I1", "display_name": "X"}, "years": aff_years}],
            "topics": [{"id": f"https://openalex.org/{t}", "display_name": n, "count": c} for t, n, c in topics],
            "counts_by_year": [{"year": 2024, "works_count": 5}]}

A = {
 "A5019707290": author("A5019707290", "Nadine H. Kammerlander", "0000-0002-7838-8792", ("I84340266", "WHU – Otto Beisheim School of Management"), "DE", 44, 205,
      [("T11843", "Family Business Performance and Succession", 167), ("T10058", "Entrepreneurship Studies and Influences", 86), ("T10003", "Innovation and Knowledge Management", 70)], [2010, 2026]),
 "A5055158022": author("A5055158022", "Sascha Kraus", "0000-0003-4886-7482", ("I999", "Free University of Bozen-Bolzano"), "IT", 80, 600,
      [("T10058", "Entrepreneurship Studies and Influences", 300)], [2005, 2026]),
 "A5010884800": author("A5010884800", "Holger Patzelt", "", ("I62916508", "Technical University of Munich"), "DE", 50, 180,
      [("T10058", "Entrepreneurship Studies and Influences", 120), ("T99999", "Psychology of something", 30)], [1998, 2026]),
 "A5036332361": author("A5036332361", "Dominik Kurt Kanbach", "", ("I84340266", "HHL Leipzig"), "DE", 25, 120,
      [("T13151", "Corporate Strategy", 40), ("T12885", "Digital Innovation", 30)], [2016, 2026]),
 "A5000000001": author("A5000000001", "Med Person", "", ("I5", "Charite"), "DE", 60, 500,
      [("T88888", "Oncology", 400), ("T10058", "Entrepreneurship Studies and Influences", 5)], [2000, 2026]),
}

PAPERS = [
    {"id": "https://openalex.org/W1", "doi": "https://doi.org/10.1/x", "display_name": "Digital transformation in family firms and SMEs",
     "publication_year": 2021, "publication_date": "2021-03-01", "cited_by_count": 300, "primary_topic": {"id": "https://openalex.org/T11843"},
     "primary_location": {"source": {"display_name": "Journal of Business Venturing"}}},
    {"id": "https://openalex.org/W2", "doi": None, "display_name": "Startup incubators and entrepreneurial ecosystems",
     "publication_year": 2025, "publication_date": "2025-01-10", "cited_by_count": 10, "primary_topic": {"id": "https://openalex.org/T10058"},
     "primary_location": {"source": {"display_name": "Research Policy"}}},
    {"id": "https://openalex.org/W3", "display_name": "Off-field paper", "publication_year": 2026, "publication_date": "2026-11-01",
     "cited_by_count": 999, "primary_topic": {"id": "https://openalex.org/T99999"}},
    {"id": "https://openalex.org/W9", "display_name": "New field paper", "publication_year": 2026, "publication_date": "2026-06-08",
     "cited_by_count": 30, "primary_topic": {"id": "https://openalex.org/T11843"}},
    {"id": "https://openalex.org/W10", "display_name": "Newest field paper", "publication_year": 2026, "publication_date": "2026-10-06",
     "cited_by_count": 0, "primary_topic": {"id": "https://openalex.org/T10910"}},
]


class FakeHttp(Http):
    def get_json(self, url, params=None, headers=None, max_age_days=None, retries=4):
        full = self.build_url(url, params)
        self.stats["requests"] += 1
        if "group_by=authorships.countries" in full:
            return {"group_by": [{"key": "https://openalex.org/countries/DE", "count": 500}]}
        if "group_by=authorships.author.id" in full:
            assert "authorships.institutions.country_code:de" in full
            n_topics = full.split("primary_topic.id:")[1].split(",")[0].count("|") + 1
            assert n_topics <= 10, n_topics
            assert "cursor" not in full, "no key: first page only"
            return {"group_by": [{"key": f"https://openalex.org/{k}", "key_display_name": v["display_name"], "count": c}
                                 for (k, v), c in zip(A.items(), [82, 78, 66, 63, 40])]}
        if "/authors?" in full and "openalex:" in full:
            ids = re.search(r"openalex:([A0-9|]+)", full).group(1).split("|")
            assert len(ids) <= 100
            return {"results": [A[i] for i in ids if i in A]}
        if "/authors?" in full and "last_known_institutions.country_code:de" in full:
            assert "topics.id:" in full
            return {"results": []}
        if "/institutions?" in full:
            return {"results": [{"id": "https://openalex.org/I84340266", "display_name": "WHU", "type": "education",
                                  "homepage_url": "https://www.whu.edu/", "geo": {"city": "Vallendar"}}]}
        if "/works?" in full and "author.id:" in full:
            # one date-sorted query per group of authors, filtered locally by the finder
            assert params["sort"].startswith("publication_date") and "authorships" in params["select"]
            assert "primary_topic.id" not in full and "primary_location.source.is_core:true" in full
            ids = re.search(r"author\.id:([A0-9|]+)", full).group(1).split("|")
            out = []
            for w in sorted(PAPERS, key=lambda w: w["publication_date"], reverse=True):
                out.append({**w, "authorships": [{"author": {"id": f"https://openalex.org/{i}"}, "institutions": []} for i in ids]})
            return {"results": out, "meta": {"count": len(out)}}
        if "pub.orcid.org" in full:
            return {"person": {"researcher-urls": {"researcher-url": [{"url-name": "LinkedIn", "url": {"value": "https://www.linkedin.com/in/nadine-kammerlander"}}]}, "keywords": {"keyword": []}},
                    "activities-summary": {"employments": {"affiliation-group": [{"summaries": [{"employment-summary": {"role-title": "Chairholder, Director", "department-name": "Chair of Family Business", "organization": {"name": "WHU"}, "start-date": {"year": {"value": "2016"}}, "end-date": None}}]}]}}}
        if "wikidata" in full:
            return {"results": {"bindings": []}}
        raise AssertionError("unexpected url " + full)


def use(finder, http):
    finder.http = http
    finder.oa.http = http
    finder.orcid.http = http
    finder.wikidata.http = http
    finder.search.http = http
    return finder


tmp = Path(tempfile.mkdtemp())
test_config = tmp / "professors_config.yaml"
test_config.write_text(
    "cache_dir: cache\n"
    "topics: [T11843, T10058, T10003, T13151, T12885, T13276, "
    "T11903, T11995, T13402, T12225, T10910]\n"
    "fit_terms:\n  Digital: {weight: 3, terms: [digital*]}\n",
    encoding="utf-8",
)
cfg = config_mod.load(test_config)
cfg["cache_dir"] = tmp / "cache"; cfg["output_dir"] = tmp / "out"
cfg["country_groups"] = [{"name": "Europe", "countries": ["DE"], "max_per_country": 3}]
f = use(Finder(cfg, log=print), FakeHttp(cfg["cache_dir"], "test"))
people = f.run()
for p in people:
    print(p.name, "|", p.institution, "|", p.rank, "|", p.supervisor_score, "|", p.linkedin_source, "|", p.fit, p.fit_themes, "|", p.key_paper.get("title"), "|", p.latest_paper.get("year"))
names = [p.name for p in people]
assert "Sascha Kraus" not in names, "Kraus is in IT, must not appear under DE"
assert "Med Person" not in names, "a low field share ranks last and falls under the cap of 3"
assert len(people) <= 3
k = [p for p in people if p.name.startswith("Nadine")][0]
assert k.rank == "Professor" and k.linkedin_source.startswith("ORCID") and k.linkedin_url.endswith("kammerlander")
assert k.city == "Vallendar" and k.first_year == 2010
assert k.key_paper["title"] == "Digital transformation in family firms and SMEs"
assert k.latest_paper["title"] == "Newest field paper"
assert people == order_people(people) and people[0].supervisor_score >= people[-1].supervisor_score
assert f.country_stats["DE"]["passed"] == 4 and f.country_stats["DE"]["shown"] == 3
x = excel.write(people, cfg, tmp / "out" / "test.xlsx", f.http.stats, f.notes, country_stats=f.country_stats,
                estimate=f.cost_estimate)
wb = load_workbook(x)
print(wb.sheetnames)
ws = wb["Professors"]
hdr = [c.value for c in ws[1]]
print(hdr)
for col in ("Supervisor score (0-100)", "Why listed", "Found by", "Name", "Rank", "Fit to my profile (0-100)"):
    assert col in hdr, col
li_col = hdr.index("LinkedIn") + 1
print("LinkedIn cell:", ws.cell(row=2, column=li_col).value, ws.cell(row=2, column=li_col).hyperlink.target)
bc = [c.value for c in wb["By country"][1]]
assert "Passed the floors" in bc and "Shown (after the cap)" in bc
row = [c.value for c in wb["By country"][2]]
assert row[bc.index("Passed the floors")] == 4 and row[bc.index("Shown (after the cap)")] == 3
# a first paper 45+ years ago: likely retired (an estimate, so it costs points; ORCID wins)
from professor_finder import scoring  # noqa: E402
assert scoring.seniority("", 40, 1970, 300)[0] == "Likely emeritus (est.)"
assert scoring.seniority("Professor of History", 40, 1970, 300)[0] == "Professor"
# a visiting or adjunct post says little about the main post: the rank stays an estimate
assert scoring.seniority("Visiting Professor", 25, 2000, 100) == ("Likely professor (est.) | ORCID: Visiting Professor",
                                                                 "Estimated + ORCID")
_s, _parts, _pen = scoring.supervisor_score({"rank": "Likely emeritus (est.)", "rank_source": "Estimated from publication record",
                                             "excluded": ["Emeritus / retired"], "share_w": 1, "wfw": 20, "h": 40},
                                            scoring.score_settings({}))
assert _pen == ["estimated rank Likely emeritus (est.)"], _pen
# fit terms that field expansion took from OpenAlex keyword lists count less than your own keyword; junk is skipped
_c = scoring.compile_fit({"entrepreneurship (field expansion)": {"weight": 2, "terms": ["entrepreneurship*", "innovation*",
                                                                                       "a", ";"]},
                          "Mine": {"weight": 3, "terms": ["AI"]}},
                         {"fit_themes": ["entrepreneurship (field expansion)"], "keywords": ["entrepreneurship"]})
assert [(t, w, p.pattern) for t, w, p in _c] == [("entrepreneurship (field expansion)", 2.0, r"\bentrepreneurship\w*"),
                                                 ("entrepreneurship (field expansion)", 1.0, r"\binnovation\w*"),
                                                 ("Mine", 3.0, r"\bai\b")], _c
assert scoring.fit_score(["Innovation in firms"], _c)[0] < scoring.fit_score(["Entrepreneurship in firms"], _c)[0]
assert [w for _t, w, _p in scoring.compile_fit({"x": {"weight": 2, "terms": ["innovation*"]}}, {}, 1)] == [2.0]
print("part 1 OK")


# ============================================================================ part 2: fake OpenAlex corpus
def short(x):
    return str(x or "").rstrip("/").split("/")[-1]


def parse_filter(flt):
    out = {}
    for part in (flt or "").split(","):
        k, _, v = part.partition(":")
        if k:
            out[k] = v
    return out


class World:
    """Institutions, authors and works; answers the OpenAlex queries the finder makes."""

    def __init__(self):
        self.inst, self.authors, self.works, self.roles = {}, {}, [], {}
        self.group_page, self.list_page, self.works_page = 2, 2, 10
        self.calls = []

    def dehydrate(self, iid):
        i = self.inst[iid]
        return {k: i[k] for k in ("id", "display_name", "country_code", "type")}

    def add_inst(self, iid, name, cc, typ="education", city="City"):
        self.inst[iid] = {"id": f"https://openalex.org/{iid}", "display_name": name, "country_code": cc, "type": typ,
                          "geo": {"city": city}, "homepage_url": f"https://{iid.lower()}.example.org"}

    def add_author(self, aid, name, lki, h, works_count, topics, aff=(), orcid=None, counts=None):
        self.authors[aid] = {
            "id": f"https://openalex.org/{aid}", "display_name": name,
            "orcid": f"https://orcid.org/{orcid}" if orcid else None, "works_count": works_count,
            "cited_by_count": h * 50, "summary_stats": {"h_index": h},
            "last_known_institutions": [self.dehydrate(i) for i in lki],
            "affiliations": [{"institution": self.dehydrate(i), "years": list(ys)} for i, ys in aff],
            "topics": [{"id": f"https://openalex.org/{t}", "display_name": f"Topic {t}", "count": c} for t, c in topics],
            "counts_by_year": counts if counts is not None else [{"year": y, "works_count": 3} for y in range(2017, 2027)]}

    def add_work(self, wid, title, date, topic, authors, cites=0, core=True):
        self.works.append({
            "id": f"https://openalex.org/{wid}", "doi": None, "display_name": title,
            "publication_year": int(date[:4]), "publication_date": date, "cited_by_count": cites,
            "primary_topic": {"id": f"https://openalex.org/{topic}"},
            "primary_location": {"source": {"display_name": "Journal", "is_core": core}},
            "authorships": [{"author": {"id": f"https://openalex.org/{a}"},
                             "author_position": "first" if k == 0 else ("last" if k == len(authors) - 1 else "middle"),
                             "institutions": [self.dehydrate(i)] if i else []} for k, (a, i) in enumerate(authors)]})

    # -------------------------------------------------------------- matching
    def match(self, w, f):
        if "primary_topic.id" in f and short(w["primary_topic"]["id"]) not in f["primary_topic.id"].split("|"):
            return False
        if "publication_year" in f:
            y0, y1 = map(int, f["publication_year"].split("-"))
            if not y0 <= w["publication_year"] <= y1:
                return False
        if f.get("primary_location.source.is_core") == "true" and not w["primary_location"]["source"]["is_core"]:
            return False
        insts = [i for a in w["authorships"] for i in a["institutions"]]
        if "authorships.institutions.country_code" in f:
            if not any(i["country_code"].lower() == f["authorships.institutions.country_code"] for i in insts):
                return False
        if "authorships.institutions.id" in f:
            want = set(f["authorships.institutions.id"].split("|"))
            if not any(short(i["id"]) in want for i in insts):
                return False
        if "author.id" in f:
            want = set(f["author.id"].split("|"))
            if not any(short(a["author"]["id"]) in want for a in w["authorships"]):
                return False
        return True

    def page(self, items, p, size, keyed):
        """(slice, next cursor) for cursor paging, or the first page without a cursor."""
        if "cursor" in p:
            start = 0 if p["cursor"] == "*" else int(p["cursor"][1:])
            end = start + size
            return items[start:end], (f"o{end}" if end < len(items) else None)
        if "page" in p:
            start = (int(p["page"]) - 1) * size
            return items[start:start + size], None
        return items[:size], None

    def answer(self, url, params):
        p = dict(params or {})
        path = urlsplit(url).path
        self.calls.append((path, {k: v for k, v in p.items() if k != "api_key"}))
        f = parse_filter(p.get("filter"))
        per = int(p.get("per-page", 25))
        if path == "/works" and p.get("group_by") == "authorships.countries":
            counts = {}
            for w in self.works:
                if self.match(w, f):
                    for cc in {i["country_code"] for a in w["authorships"] for i in a["institutions"]}:
                        counts[cc] = counts.get(cc, 0) + 1
            groups = [{"key": f"https://openalex.org/countries/{cc}", "key_display_name": cc, "count": n}
                      for cc, n in sorted(counts.items(), key=lambda kv: -kv[1])]
            return {"meta": {"count": sum(1 for w in self.works if self.match(w, f))}, "group_by": groups}
        if path == "/works" and p.get("group_by") == "authorships.author.id":
            counts, names = {}, {}
            hits = [w for w in self.works if self.match(w, f)]
            for w in hits:
                for a in {short(x["author"]["id"]) for x in w["authorships"]}:
                    counts[a] = counts.get(a, 0) + 1
                    names[a] = self.authors.get(a, {}).get("display_name", a)
            keyed = "cursor" in p
            order = sorted(counts, key=(lambda a: a) if keyed else (lambda a: (-counts[a], a)))
            groups = [{"key": f"https://openalex.org/{a}", "key_display_name": names[a], "count": counts[a]} for a in order]
            chunk, nxt = self.page(groups, p, min(per, self.group_page), keyed)
            return {"meta": {"count": len(hits), "next_cursor": nxt, "groups_count": len(chunk)}, "group_by": chunk}
        if path == "/authors" and "openalex" in f:
            ids = f["openalex"].split("|")
            assert len(ids) <= oa_mod.LOOKUP_BATCH
            return {"results": [self.authors[i] for i in ids if i in self.authors]}
        if path == "/authors" and "last_known_institutions.country_code" in f:
            cc, tids = f["last_known_institutions.country_code"], set(f["topics.id"].split("|"))
            assert len(tids) <= 10
            minw = int(f["works_count"][1:]) + 1 if "works_count" in f else 0
            res = [a for aid, a in sorted(self.authors.items())
                   if any(i["country_code"].lower() == cc for i in a["last_known_institutions"])
                   and any(short(t["id"]) in tids for t in a["topics"]) and a["works_count"] >= minw]
            chunk, nxt = self.page(res, p, min(per, self.list_page), True)
            return {"meta": {"count": len(res), "next_cursor": nxt}, "results": chunk}
        if path == "/works" and "author.id" in f:
            assert p.get("sort", "").startswith("publication_date")
            hits = sorted((w for w in self.works if self.match(w, f)), key=lambda w: w["publication_date"], reverse=True)
            if "authorships" not in p.get("select", ""):       # one person at a time: light pages
                assert "|" not in f["author.id"] and "page" in p
                hits = [{k: v for k, v in x.items() if k != "authorships"} for x in hits]
            chunk, nxt = self.page(hits, p, min(per, self.works_page), True)
            return {"meta": {"count": len(hits), "next_cursor": nxt}, "results": chunk}
        if path == "/institutions":
            return {"results": [self.inst[i] for i in f["openalex"].split("|") if i in self.inst]}
        if "pub.orcid.org" in url:
            oid = url.rstrip("/").split("/")[-2]
            role = self.roles.get(oid, "")
            return {"person": {"researcher-urls": {"researcher-url": []}, "keywords": {"keyword": []}},
                    "activities-summary": {"employments": {"affiliation-group": [{"summaries": [{"employment-summary": {
                        "role-title": role, "department-name": "", "organization": {"name": "Org"},
                        "start-date": {"year": {"value": "2020"}}, "end-date": None}}]}]}}}
        if "wikidata" in url:
            return {"results": {"bindings": []}}
        raise AssertionError(f"unexpected request {path} {p}")


class WorldHttp(Http):
    def __init__(self, world, *a, cost=0.0001, **kw):
        super().__init__(*a, **kw)
        self.world, self.cost = world, cost

    def get_json(self, url, params=None, headers=None, max_age_days=None, retries=4):
        self.stats["requests"] += 1
        if "api.openalex.org" in url:
            self.stats["openalex_cost_usd"] += self.cost
        return self.world.answer(url, params)


F = [f"T1{n:04d}" for n in range(1, 13)]            # 12 field topics: batches of 10 and 2
w = World()
w.add_inst("I1", "Technical University of Munich", "DE")
w.add_inst("I2", "University of Münster", "DE")
w.add_inst("I3", "Sorbonne University", "FR")
w.add_inst("I4", "Munich University of Applied Sciences", "DE")
w.add_inst("I5", "University of Vienna", "AT")
w.add_inst("I6", "Leibniz Institute", "DE", "facility")
w.add_inst("I9", "Stanford University", "US")
w.add_inst("I7", "University of Bologna", "IT")
# authors
w.add_author("A1", "Paula Professor", ["I1"], 30, 120, [(F[0], 40), (F[1], 20)], aff=[("I1", [2024, 2025, 2026])],
             orcid="0000-0000-0000-0001")
w.add_author("A2", "Peter Phd", ["I1"], 3, 10, [(F[0], 6)], aff=[("I1", [2024, 2025, 2026])], orcid="0000-0000-0000-0002")
w.add_author("A3", "Eva Early", ["I1"], 2, 9, [(F[0], 7)], aff=[("I1", [2025, 2026])],
             counts=[{"year": 2025, "works_count": 4}, {"year": 2026, "works_count": 5}])
w.add_author("A4", "Max Mover", ["I9"], 20, 60, [(F[2], 5)], aff=[("I1", [2025]), ("I9", [2026])])
w.add_author("A5", "Hanna Humanist", ["I2"], 8, 20, [(F[2], 10)], aff=[("I2", [2024, 2025, 2026])])
w.add_author("A6", "Fritz Foreign", ["I3"], 25, 80, [(F[0], 10)], aff=[("I3", [2024, 2025, 2026])])
w.add_author("A7", "Ursula Applied", ["I4"], 25, 80, [(F[0], 30)], aff=[("I4", [2024, 2025, 2026])])
w.add_author("A8", "Lars Lowshare", ["I6"], 40, 300, [("T99999", 300), (F[0], 5)], aff=[("I6", [2024, 2025, 2026])])
w.add_author("A9", "Otto Other", ["I5", "I6"], 22, 70, [(F[1], 12)], aff=[("I5", [2024, 2025, 2026]), ("I6", [2019])])
w.add_author("A10", "Ida Italian", ["I7"], 15, 40, [(F[11], 9)], aff=[("I7", [2024, 2025, 2026])])
# works (core journals unless said otherwise)
w.add_work("W1", "Digital family firms", "2025-05-01", F[0], [("A1", "I1"), ("A6", "I3")], cites=50)
w.add_work("W2", "Venture growth", "2024-02-01", F[0], [("A1", "I1")], cites=80)
w.add_work("W3", "Family succession", "2026-03-01", F[1], [("A1", "I1"), ("A9", "I6")], cites=5)
w.add_work("W4", "Off topic", "2026-09-01", "T99999", [("A1", "I1"), ("A8", "I6")], cites=500)
w.add_work("W5", "Founders", "2023-05-01", F[11], [("A1", "I1")], cites=3)
for n in range(6):
    w.add_work(f"W2{n}", f"Student paper {n}", f"2025-0{n + 1}-01", F[0], [("A2", "I1"), ("A3", "I1")], cites=1)
w.add_work("W30", "Mover paper", "2025-06-01", F[2], [("A4", "I1")], cites=20)
w.add_work("W31", "Mover paper two", "2025-07-01", F[2], [("A4", "I1")], cites=2)
w.add_work("W40", "Medieval charters", "2022-01-01", F[2], [("A5", None)], cites=4, core=False)
w.add_work("W41", "Monastic estates", "2023-01-01", F[2], [("A5", None)], cites=2, core=False)
w.add_work("W42", "Town books", "2024-01-01", F[2], [("A5", None)], cites=1, core=False)
for n in range(3):
    w.add_work(f"W5{n}", f"Applied paper {n}", f"2024-0{n + 1}-01", F[0], [("A7", "I4")], cites=10)
w.add_work("W60", "Low share field paper", "2021-01-01", F[0], [("A8", "I6")], cites=3)
w.add_work("W61", "Low share field paper two", "2022-01-01", F[0], [("A8", "I6")], cites=3)
w.add_work("W70", "Vienna paper", "2025-01-01", F[1], [("A9", "I5")], cites=9)
for n in range(4):
    w.add_work(f"W8{n}", f"Bologna paper {n}", f"2024-0{n + 1}-01", F[11], [("A10", "I7")], cites=2, core=(n == 0))
w.roles = {"0000-0000-0000-0001": "Professor of Entrepreneurship", "0000-0000-0000-0002": "PhD candidate"}


def world_finder(extra: str = "", countries=("DE", "AT"), cap=0, key="test-key", cost=0.0001, weights=None, world=None,
                 tiers=None, bands=False, allowance="full"):
    world = world or w
    d = Path(tempfile.mkdtemp(dir=tmp))
    (d / "professors_config.yaml").write_text(
        "cache_dir: cache\n" f"topics: [{', '.join(F)}]\n" + extra, encoding="utf-8")
    c = config_mod.load(d / "professors_config.yaml")
    c["cache_dir"], c["output_dir"] = d / "cache", d / "out"
    c["openalex_api_key"] = key
    c["country_groups"] = [{"name": "Europe", "countries": list(countries), "max_per_country": cap}]
    c["track_new"] = False
    if weights:
        c["topic_weight"] = weights
    if tiers:
        c["topic_tier"] = tiers
    if allowance and "allowance_mode" not in extra:
        c["allowance_mode"] = allowance             # most checks read every list; 2p checks one_day
    if not bands:                                   # most checks look at everyone who passed the floors
        c["min_supervisor_score"], c["more_candidates"] = 0, {"max_per_country": 0}
    lines = []
    fi = use(Finder(c, log=lambda m: (lines.append(m), print(m))), WorldHttp(world, c["cache_dir"], "test", cost=cost))
    return fi, c, lines


def by_name(people):
    return {p.name: p for p in people}


# ---------------------------------------------------------------- 2a. wide collection with a key
w.calls.clear()
fi, c, log = world_finder("core_journals_only: false\n")
people = fi.run()
got = by_name(people)
print({n: (p.country_code, p.supervisor_score, p.found_by, p.field_works) for n, p in got.items()})
# cursor paging: the DE list of the first batch is spread over several pages of 2 groups
pages = [p for path, p in w.calls if path == "/works" and p.get("group_by") == "authorships.author.id"
         and "country_code:de" in p["filter"] and p["filter"].startswith("primary_topic.id:" + F[0])]
assert pages[0]["cursor"] == "*" and len(pages) >= 4 and pages[1]["cursor"].startswith("o"), pages
assert fi.country_stats["DE"]["complete"] is True
assert "Peter Phd" not in got, "ORCID states PhD candidate: removed"
assert got["Eva Early"].rank == "Early career (est.)" and "estimated rank Early career (est.)" in got["Eva Early"].why_listed
assert got["Eva Early"].supervisor_score < got["Paula Professor"].supervisor_score
assert got["Paula Professor"].rank == "Professor" and got["Paula Professor"].rank_source == "ORCID role title"
assert got["Paula Professor"].field_works == 4, got["Paula Professor"].field_works       # W1, W2, W3, W5 (W4 off field)
assert got["Paula Professor"].key_paper["title"] == "Venture growth" and got["Paula Professor"].latest_paper["title"] == "Family succession"
mover = got["Max Mover"]
assert mover.country_code == "DE" and mover.institution == "Technical University of Munich"
assert mover.institution_source.startswith("Institution from recent papers") and "Stanford" in mover.why_listed
hanna = got["Hanna Humanist"]
assert hanna.found_by == "author profiles" and hanna.field_works == 3 and not hanna.field_works_estimated
assert "Fritz Foreign" not in got, "a French co-author is not listed under DE"
assert "university of applied sciences" in got["Ursula Applied"].why_listed
assert "field share below your target" in got["Lars Lowshare"].why_listed and got["Lars Lowshare"].field_share < 0.15
assert got["Otto Other"].country_code == "AT", "main last known institution is in AT, scanned after DE"
assert "Ida Italian" not in got
assert fi.country_stats["DE"]["passed"] == 7 and fi.country_stats["DE"]["shown"] == 6     # Peter removed by ORCID
de = [p for p in people if p.country_code == "DE"]
assert [p.supervisor_score for p in de] == sorted((p.supervisor_score for p in de), reverse=True)
est = fi.cost_estimate
assert est["usd"]["total"] > 0 and est["requests"]["lists"] > 0
assert any("Estimated OpenAlex cost" in m for m in log)
dump = json.loads(json.dumps(to_dicts(people), ensure_ascii=False))
assert [d["country_code"] for d in dump] == sorted(d["country_code"] for d in dump)       # Austria before Germany
de_scores = [d["supervisor_score"] for d in dump if d["country_code"] == "DE"]
assert de_scores == sorted(de_scores, reverse=True) and "why_listed" in dump[0] and "found_by" in dump[0]
print("2a OK: paging, placement, ORCID-only exclusion, profiles, scores")

# ---------------------------------------------------------------- 2b. cap after scoring
fi, c, _ = world_finder("core_journals_only: false\n", countries=("DE",), cap=2)
people = fi.run()
names = [p.name for p in people]
assert len(people) == 2 and names[0] == "Paula Professor", names
assert "Eva Early" not in names, "most field papers (6) but a low score: the cap keeps the best scores"
# AT is not scanned in this run, so Otto Other is listed at his German last known institution (8 pass)
assert fi.country_stats["DE"]["passed"] == 8 and fi.country_stats["DE"]["shown"] == 2
print("2b OK: cap after scoring")

# ---------------------------------------------------------------- 2c. soft floors vs hard floors
fi, c, _ = world_finder("core_journals_only: false\nfloor_h_index: 5\nfloor_field_share: 0.1\n", countries=("DE",))
names = [p.name for p in fi.run()]
assert "Eva Early" not in names and "Lars Lowshare" not in names and "Paula Professor" in names
fi, c, _ = world_finder("core_journals_only: false\nmin_h_index: 0\nmin_field_share: 0\nmin_field_works: 0\n"
                        "exclude_ranks: []\n", countries=("DE",))
got = by_name(fi.run())
assert "below your target" not in got["Lars Lowshare"].why_listed and "Peter Phd" in got
print("2c OK: floors remove, targets only lower the score")

# ---------------------------------------------------------------- 2d. auto journals per country
w.calls.clear()
fi, c, log = world_finder("core_journals_only: auto\nauto_core_min_share: 0.5\n", countries=("DE", "IT"))
people = fi.run()
assert fi.journals == {"DE": True, "IT": False}, fi.journals       # IT: 1 of 4 field works in core journals
lists = [p["filter"] for path, p in w.calls if path == "/works" and p.get("group_by") == "authorships.author.id"]
assert all("is_core" in x for x in lists if "country_code:de" in x)
assert all("is_core" not in x for x in lists if "country_code:it" in x)
assert by_name(people)["Ida Italian"].field_works == 4
assert any("Journals (auto" in m for m in log)
print("2d OK: auto journals")

# ---------------------------------------------------------------- 2e. topic weights: score weighted, floors plain
weights = {t: 1.0 for t in F}
weights[F[0]] = 0.5
fi, c, _ = world_finder("core_journals_only: false\nsupervisor_score:\n  topic_weight_power: 1\n", countries=("DE",),
                        weights=weights)
assert fi.batches[0][1] == 1.0 and abs(fi.batches[-1][1] - 0.75) < 1e-9, fi.batches   # F[0] sorted into the last batch
got = by_name(fi.run())
pp = got["Paula Professor"]
assert pp.field_works == 4 and abs(pp.field_works_weighted - 3.0) < 1e-9, (pp.field_works, pp.field_works_weighted)
assert "(3.0 after topic weights)" in pp.why_listed
fi2, _c, _ = world_finder("core_journals_only: false\n", countries=("DE",))
plain = by_name(fi2.run())["Paula Professor"]
assert plain.supervisor_score >= pp.supervisor_score and plain.field_works_weighted == 4
fi3, _c, _ = world_finder("core_journals_only: false\n", countries=("DE",), weights=weights)    # default power 4
p4 = by_name(fi3.run())["Paula Professor"]
assert p4.field_works == 4 and abs(p4.field_works_weighted - (2 + 2 * 0.5 ** 4)) < 0.01, p4.field_works_weighted
print("2e OK: topic weights")

# ---------------------------------------------------------------- 2f. no key: first page, institution lists
cache = Path(tempfile.mkdtemp(dir=tmp))
conn = institution_db.connect(cache / "institution_db" / "institutions.sqlite")
tkey = institution_db.topic_key(F, {"from_year": 2019, "to_year": 2026, "core_journals_only": False})
conn.execute("INSERT INTO orgs VALUES (?,?,?,?,?,?,?,?,?,?)", ("https://ror.org/x1", "Technical University of Munich",
             "", "TUM", "education", "DE", "Munich", "tum.de", "", ""))
conn.execute("INSERT INTO oa_inst VALUES (?,?,?,?,?,?)", ("I1", "https://ror.org/x1", "DE", "TUM", "education", "now"))
conn.execute("INSERT INTO field_runs VALUES (?,?,?,?,?,?,?,?)", (tkey, "DE", ",".join(F), 1, 1, 1, 1, "now"))
conn.execute("INSERT INTO field_works VALUES (?,?,?,?,?)", (tkey, "DE", "I1", "https://ror.org/x1", 12))
conn.commit()
conn.close()
saved = oa_mod.GROUP_PAGE
oa_mod.GROUP_PAGE = 2                       # a full first page means "more exist"
try:
    w.calls.clear()
    fi, c, log = world_finder("core_journals_only: false\ndiscovery: {author_profiles: false}\n", countries=("DE",), key="")
    fi.cfg["cache_dir"] = cache
    people = fi.run()
finally:
    oa_mod.GROUP_PAGE = saved
assert not any("cursor" in p for _path, p in w.calls), "no key: no cursor paging"
assert fi.country_stats["DE"]["complete"] is False and fi.country_stats["DE"]["institution_lists"] == 1
inst_calls = [p for path, p in w.calls if path == "/works" and "authorships.institutions.id:I1" in p.get("filter", "")]
assert inst_calls, "institution list queried for TUM"
assert any("institution list" in p.found_by for p in people)
assert any("No OpenAlex key" in m for m in log)
print("2f OK: no key, institution lists")

# ---------------------------------------------------------------- 2g. run budget stops cleanly
fi, c, log = world_finder("core_journals_only: false\nmax_run_cost_usd: 0.0015\n", countries=("DE", "AT"))
people = fi.run()
assert fi.budget_hit and fi.notes and any("max_run_cost_usd" in m for m in log)
print("2g OK: run budget")

# ---------------------------------------------------------------- 2h. settings files load
ex = config_mod.load(ROOT / "professors_config.example.yaml")
assert ex["floor_field_works"] == 1 and ex["core_journals_only"] in (True, False, "auto")
assert ex["discovery"]["institution_lists"] in ("auto", "always", "never")
assert ex["country_groups"][0]["max_per_country"] == 300
own = ROOT / "professors_config.yaml"
if own.exists():                            # the owner's file keeps working unchanged
    oc = config_mod.load(own)
    plan = Finder(oc, log=lambda m: None).country_plan(["DE", "AT"])
    # only countries asked for, in the owner's order (which of DE and AT his file holds is his choice)
    assert set(cc for _g, cc, _cap in plan) <= {"DE", "AT"}
assert config_mod.journals_mode("auto") == "auto" and config_mod.journals_mode("no") is False
print("2h OK: settings")

# ---------------------------------------------------------------- 2i. big collaborations: papers one person at a time
big = World()
big.add_inst("I1", "University of Physics", "DE")
big.add_author("A901", "Bea Big", ["I1"], 40, 300, [(F[0], 50)], aff=[("I1", [2024, 2025, 2026])])
big.add_author("A902", "Bo Big", ["I1"], 35, 250, [(F[0], 40)], aff=[("I1", [2024, 2025, 2026])])
for n in range(30):
    big.add_author(f"A95{n:02d}", f"Co Author {n}", ["I1"], 1, 1, [("T99999", 1)])
for n in range(4):
    big.add_work(f"WB{n}", f"Detector paper {n}", f"2025-0{n + 1}-01", F[0],
                 [("A901", "I1"), ("A902", "I1")] + [(f"A95{k:02d}", "I1") for k in range(30)], cites=100 - n)
big.calls.clear()
fi, c, log = world_finder("core_journals_only: false\ndiscovery: {author_profiles: false}\n", countries=("DE",), world=big)
got = by_name(fi.run())
assert got["Bea Big"].field_works == 4 and got["Bea Big"].key_paper["title"] == "Detector paper 0"
single = [p for path, p in big.calls if path == "/works" and "author.id" in p.get("filter", "")
          and "authorships" not in p.get("select", "")]
assert single and any("one person at a time" in m for m in log)
print("2i OK: papers one person at a time for big collaborations")

# ---------------------------------------------------------------- 2j. estimate only, and following given IDs
fi, c, log = world_finder("core_journals_only: auto\n", countries=("DE", "IT"))
est = fi.estimate()
assert est["countries"] == 2 and est["usd"]["total"] > 0 and est["journals"]["DE"] in ("core", "all")
fi, c, log = world_finder("core_journals_only: false\n", countries=("DE", "AT"))
fi.cfg["watch_ids"] = ["A1", "A2", "A6", "A9"]
fi.cfg["watch_file"] = c["output_dir"].parent / "watch.json"
fi.watch = set(fi.cfg["watch_ids"])
fi.run()
seen = json.loads(Path(fi.cfg["watch_file"]).read_text(encoding="utf-8"))
assert any("listed #1" in m for m in seen["A1"]), seen["A1"]
assert any("removed, ORCID rank PhD candidate" in m for m in seen["A2"]), seen["A2"]
assert any("not placed in DE" in m and "(FR)" in m for m in seen["A6"]), seen["A6"]
assert any(m.startswith("AT: listed") for m in seen["A9"]) and any("not placed in DE" in m for m in seen["A9"]), seen["A9"]
print("2j OK: estimate only, watch file")

# ---------------------------------------------------------------- 2k. cheaper look-ups for very large lists
w.calls.clear()
fi, c, log = world_finder("core_journals_only: false\ndiscovery: {lookup_min_field_works: 2}\n", countries=("DE",))
got = by_name(fi.run())
looked = [i for path, p in w.calls if path == "/authors" and "openalex:" in p.get("filter", "")
          for i in p["filter"].split("openalex:")[1].split("|")]
assert "A4" in looked and "A6" not in looked, looked     # Max Mover has 2 field papers; Fritz Foreign only 1
assert "Paula Professor" in got and "Hanna Humanist" in got and "Max Mover" in got   # profiles need no look-up
print("2k OK: lookup_min_field_works")

# ---------------------------------------------------------------- 2l. profile-only people in core journals
fi, c, log = world_finder("core_journals_only: true\nenrich_per_country: 0\n", countries=("DE",))
got = by_name(fi.run())
hanna = got["Hanna Humanist"]                       # her papers are not in core journals and carry no affiliation
assert hanna.field_works_estimated and hanna.field_works >= 1 and "estimated from the OpenAlex profile" in hanna.why_listed
assert fi.core_share["DE"] == 1.0 and hanna.field_works_weighted == hanna.field_works   # every DE field work is core here
fi, c, log = world_finder("core_journals_only: true\n", countries=("DE",))
hanna = by_name(fi.run())["Hanna Humanist"]
assert hanna.field_works_estimated and "none of the papers read had a field topic" in hanna.why_listed, \
    "papers read without a field paper: kept with the profile estimate, not removed"
assert fi.country_stats["DE"]["profile_only_after_papers"] == 1
print("2l OK: profile estimates")

# ---------------------------------------------------------------- 2m. topic tiers in the score
tiers = {t: "core" for t in F}
tiers[F[2]] = "adjacent"                            # Max Mover and Hanna Humanist work only on F[2]
fi, c, log = world_finder("core_journals_only: false\n", countries=("DE",), weights={t: 1.0 for t in F}, tiers=tiers)
got = by_name(fi.run())
mover = got["Max Mover"]
assert mover.field_works == 2, "floors and counts use every topic"
assert abs(mover.field_works_weighted - 2 * 0.25 * 0.4) < 0.01, mover.field_works_weighted
assert "no core-topic papers" in mover.why_listed and "no core-topic papers" not in got["Paula Professor"].why_listed
fi2, c, log = world_finder("core_journals_only: false\n", countries=("DE",), weights={t: 1.0 for t in F})
got2 = by_name(fi2.run())
mover_core = got2["Max Mover"]
assert mover_core.supervisor_score > mover.supervisor_score and mover_core.field_works_weighted == 2
assert got2["Paula Professor"].supervisor_score == got["Paula Professor"].supervisor_score
print("2m OK: topic tiers")

# ---------------------------------------------------------------- 2n. auto journals look at the anchor topics
w2 = World()
w2.add_inst("I7", "University of Bologna", "IT")
w2.add_author("A20", "Carla Core", ["I7"], 12, 40, [(F[0], 9)], aff=[("I7", [2024, 2025, 2026])])
w2.add_author("A21", "Adam Adjacent", ["I7"], 12, 40, [(F[2], 9)], aff=[("I7", [2024, 2025, 2026])])
for n in range(3):
    w2.add_work(f"W9{n}", f"Charter {n}", f"2024-0{n + 1}-01", F[0], [("A20", "I7")], core=False)   # the field: other journals
    w2.add_work(f"W95{n}", f"Archaeology {n}", f"2024-0{n + 1}-01", F[2], [("A21", "I7")], core=True)
wts = {t: 1.0 for t in F}
wts[F[2]] = 0.6                                     # an adjacent topic: lower weight
fi, c, log = world_finder("core_journals_only: auto\nauto_core_min_share: 0.5\n", countries=("IT",), weights=wts, world=w2)
fi.run()
assert fi.journals == {"IT": True}, "without tiers: 3 of 6 field works in core journals"
fi, c, log = world_finder("core_journals_only: auto\nauto_core_min_share: 0.5\n", countries=("IT",), weights=wts, world=w2,
                          tiers={**{t: "core" for t in F}, F[2]: "adjacent"})
got = by_name(fi.run())
assert fi.journals == {"IT": False} and "Carla Core" in got, (fi.journals, list(got))
assert any("in its anchor topics" in m for m in log)
print("2n OK: auto journals on the anchor topics")

# ---------------------------------------------------------------- 2o. main list, 'More candidates', below the line
fi, c, log = world_finder("core_journals_only: false\nmin_supervisor_score: 40\nmore_candidates:\n  min_score: 20\n"
                          "  max_per_country: 1\ninstitution_reserve: {use: never}\n", countries=("DE",), cap=3, bands=True)
people = fi.run()
st = fi.country_stats["DE"]
assert all(p.supervisor_score >= 40 for p in people) and len(people) <= 3
assert len(fi.more) == 1 and fi.more[0].list_band == "More candidates" and fi.more[0].supervisor_score >= 20
assert st["shown"] == len(people) and st["more"] == 1 and st["shown"] + st["more"] + st["below_line"] == st["passed_final"]
assert max(p.supervisor_score for p in fi.more) <= min(p.supervisor_score for p in people) or \
    not fi.more[0].details_read, "the band continues below the main list"
x = Path(tempfile.mkdtemp(dir=tmp)) / "bands.xlsx"
excel.write(people, c, x, fi.http.stats, fi.notes, country_stats=fi.country_stats, estimate=fi.cost_estimate, more=fi.more)
wb = load_workbook(x)
assert wb.sheetnames[:2] == ["Professors", "More candidates"] and wb["More candidates"].max_row == 2
bc = [cell.value for cell in wb["By country"][1]]
assert "More candidates" in bc and "Below the line" in bc
dump = to_dicts(people) + to_dicts(fi.more)
assert dump[-1]["list_band"] == "More candidates" and dump[0]["list_band"] == ""
print("2o OK: list bands")

# ---------------------------------------------------------------- 2p. nobody who passes the floors is lost
fi, c, log = world_finder("core_journals_only: false\nenrich_per_country: 1\nenrich:\n  orcid_per_country: 1\n"
                          "min_supervisor_score: 0\nmore_candidates:\n  max_per_country: 0\n",
                          countries=("DE",), cap=1, bands=True)
people = fi.run()
st = fi.country_stats["DE"]
assert st["kept"] == 2 and st["below_unread"] == st["passed"] - 2, st
seen_ids = [p.openalex_id for p in people] + [p.openalex_id for p in fi.more] + [r["openalex_id"] for r in fi.below]
assert len(seen_ids) == len(set(seen_ids)) == st["passed"], (seen_ids, st["passed"])
assert st["shown"] + st["more"] + st["below_line"] == st["passed"]
assert any("papers and ORCID not read" in r["why_below"] for r in fi.below)
fi3, _c, _l = world_finder("core_journals_only: false\n", countries=("DE",), bands=True)
fi3.run()
assert any(r["name"] == "Peter Phd" and r["why_below"].startswith("ORCID states PhD candidate") for r in fi3.below), \
    "ORCID-removed people are listed below the line too"
csvp = excel.write_below(fi.below, Path(tempfile.mkdtemp(dir=tmp)) / "x_below_the_line.csv")
head = csvp.read_text(encoding="utf-8-sig").splitlines()
assert head[0].startswith("Country,Name,Institution,Supervisor score,Why below the line") and len(head) == len(fi.below) + 1
print("2p OK: below the line")

# ---------------------------------------------------------------- 2q. allowance mode
wts = {t: 1.0 for t in F}
wts[F[2]] = wts[F[11]] = 0.6
tiers = {**{t: "core" for t in F}, F[2]: "adjacent", F[11]: "adjacent"}    # the second batch holds only these
fi, c, log = world_finder("core_journals_only: false\n", countries=("DE",), weights=wts, tiers=tiers, allowance="one_day")
people = fi.run()
everyone = {p.name for p in people} | {p.name for p in fi.more} | {r["name"] for r in fi.below}
assert fi.one_day and fi.list_on == [True, False] and fi.lookup_min == 2, (fi.list_on, fi.lookup_min)
assert "Max Mover" not in everyone, "publishes only in an adjacent topic: left out in one-day mode"
assert any(m.startswith("Allowance mode: one day") and "1 of 2 topic batches" in m and "single field paper" in m
           for m in log), log[:3]
fi2, c, log2 = world_finder("core_journals_only: false\nallowance_mode: full\n", countries=("DE",), weights=wts, tiers=tiers,
                            allowance=None)
got2 = by_name(fi2.run())
assert not fi2.one_day and "Max Mover" in got2 and any(m.startswith("Allowance mode: full") for m in log2)
assert fi2.estimate(["DE"])["requests"]["lists"] >= fi.estimate(["DE"])["requests"]["lists"]
print("2q OK: allowance mode")

# ---------------------------------------------------------------- 2r. lab fields: last authors, leaders, federations
lab = World()
lab.add_inst("I1", "University of Pharmacy", "DE")
lab.add_inst("I2", "International Pharmaceutical Federation", "NL", "nonprofit")
lab.add_author("A801", "Lea Lead", ["I1"], 9, 30, [(F[0], 20)], aff=[("I1", [2024, 2025, 2026])],
               counts=[{"year": y, "works_count": 4} for y in range(2018, 2027)])
lab.add_author("A802", "Paul Post", ["I1"], 9, 30, [(F[0], 20)], aff=[("I1", [2024, 2025, 2026])],
               counts=[{"year": y, "works_count": 4} for y in range(2018, 2027)])
lab.add_author("A803", "Fiona Fip", ["I2"], 12, 40, [(F[0], 10)], aff=[("I1", [2025, 2026]), ("I2", [2025, 2026])])
lab.add_author("A804", "Nora Nowhere", ["I2"], 12, 40, [(F[0], 10)], aff=[("I2", [2025, 2026])])
for k in range(4):
    lab.add_author(f"A81{k}", f"Tech Nician {k}", ["I1"], 2, 5, [(F[0], 5)], aff=[("I1", [2025, 2026])])
for n in range(8):                                   # six authors per paper; Lea is last on six of them
    team = [("A802", "I1")] + [(f"A81{k}", "I1") for k in range(4)]
    order = team + [("A801", "I1")] if n < 6 else [("A801", "I1")] + team
    lab.add_work(f"WL{n}", f"Drug delivery paper {n}", f"2025-0{n + 1}-01", F[0], order, cites=10 - n)
for n in range(3):
    lab.add_work(f"WF{n}", f"Federation paper {n}", f"2025-1{n}-01", F[0], [("A803", "I1"), ("A804", "I2")])
fi, c, log = world_finder("core_journals_only: false\nlead_author: {use: always}\n", countries=("DE", "NL"), world=lab)
people = fi.run()
got = {(p.name, p.country_code): p for p in people}
lea, paul = got[("Lea Lead", "DE")], got[("Paul Post", "DE")]
assert lea.papers_with_authors == 8 and lea.last_author_papers == 6 and lea.mean_authors == 6.0, \
    (lea.papers_with_authors, lea.last_author_papers, lea.mean_authors)
assert lea.rank.startswith("Likely professor (est.)") and "last author on 6 of 8 papers" in lea.rank, lea.rank
assert "last author" not in paul.rank and paul.last_author_papers == 0
assert lea.supervisor_score > paul.supervisor_score
assert ("Fiona Fip", "DE") in got and ("Fiona Fip", "NL") not in got, "a federation's country is not the member's"
assert not any(n == "Nora Nowhere" for n, _cc in got), "known only through a federation: not placed"
assert any("last author counts as the group's head" in m for m in log)
# auto: management papers have few authors, so the last author means nothing there
fi, c, log = world_finder("core_journals_only: false\n", countries=("DE",))
fi.run()
assert not fi.country_stats["DE"].get("last_author_rank") and not any("last author counts" in m for m in log)
# research leaders in ORCID role titles; not administrative heads
assert Finder._role_class("Research Group Leader") == "Leadership / other"
assert Finder._role_class("Head of Department of Pharmaceutical Technology") == "Leadership / other"
assert Finder._role_class("Professor of Pharmacology") == "Professor"
from professor_finder.finder import Professor, is_international_body, research_leader  # noqa: E402
assert not research_leader("Head of Administration") and research_leader("Arbeitsgruppenleiter")
assert is_international_body({"display_name": "International Pharmaceutical Federation"})
assert not is_international_body({"display_name": "International Institute for Applied Systems Analysis"})
assert not is_international_body({"display_name": "European Molecular Biology Laboratory"})
# broad fields: full marks for field share from the country's 90th percentile, only when that is low
fi, c, log = world_finder("", countries=("DE",))
fi.country_stats["DE"] = {}
spread = [Professor(openalex_id=f"X{i}", name=f"P {i}", group="", country_code="DE", field_works=5,
                    field_share_weighted=0.05 + 0.005 * i) for i in range(40)]
fi._broad_share("DE", spread)
assert 0.2 <= fi._cc_score_cfg["DE"]["field_share_full"] < 0.6 and any("spread over many topics" in m for m in log)
narrow = [Professor(openalex_id=f"Y{i}", name=f"Q {i}", group="", country_code="DE", field_works=5,
                    field_share_weighted=0.2 + 0.015 * i) for i in range(40)]
fi._broad_share("DE", narrow)
assert "DE" not in fi._cc_score_cfg, "a focused field keeps full marks at field_share_full"
print("2r OK: last authors in lab fields, research leaders, federations, broad field share")

# ---------------------------------------------------------------- 2s. also at: institutes on recent papers
lab.add_inst("I3", "Helmholtz Institute for Pharmaceutical Research Saarland", "DE", "facility")
lab.authors["A801"]["affiliations"].append({"institution": lab.dehydrate("I3"), "years": [2025, 2026]})
lab.authors["A801"]["affiliations"].append({"institution": lab.dehydrate("I2"), "years": [2025]})   # a federation
lab.authors["A802"]["affiliations"].append({"institution": lab.dehydrate("I3"), "years": [2015]})   # too long ago
fi, c, log = world_finder("core_journals_only: false\n", countries=("DE",), world=lab)
got = by_name(fi.run())
assert [i["id"] for i in got["Lea Lead"].also_at] == ["I3"] and got["Lea Lead"].institution_id == "I1"
assert got["Lea Lead"].also_at[0]["type"] == "Research institute"
assert "also at Helmholtz Institute for Pharmaceutical Research Saarland" in got["Lea Lead"].why_listed
assert got["Paul Post"].also_at == [], "an institution on papers of 2015 is not recent"
assert to_dicts([got["Lea Lead"]])[0]["also_at"][0]["name"].startswith("Helmholtz")
print("2s OK: also at (recent paper affiliations)")

# ---------------------------------------------------------------- 2t. institution reserve in large fields
from professor_finder.finder import RESERVE_NOTE  # noqa: E402
full = "core_journals_only: false\nmin_supervisor_score: 0\nmore_candidates: {min_score: 0, max_per_country: 1}\n"
fi, c, log = world_finder(full, countries=("DE",), cap=1, bands=True)
people = fi.run()
on_lists = {p.name for p in people} | {p.name for p in fi.more}
reserved = [p for p in fi.more if RESERVE_NOTE in p.why_listed]
assert reserved and fi.country_stats["DE"]["reserved_more"] == len(reserved), [p.name for p in fi.more]
assert {"Lars Lowshare", "Hanna Humanist"} <= on_lists, on_lists       # the best at the institute and at Münster
assert any("kept for their institution" in m for m in log)
fi2, c, log2 = world_finder(full + "institution_reserve: {use: never}\n", countries=("DE",), cap=1, bands=True)
fi2.run()
assert len(fi2.more) == 1 and not fi2.country_stats["DE"].get("reserved_more")
# a small field (lists not full) is unchanged
fi3, c, log3 = world_finder("core_journals_only: false\nmin_supervisor_score: 0\n", countries=("DE",), cap=0, bands=True)
fi3.run()
assert not fi3.country_stats["DE"].get("reserved_more") and not any(RESERVE_NOTE in p.why_listed for p in fi3.more)
assert fi.reserve_k("University") == 3 and fi.reserve_k("Research institute") == 2 and fi.reserve_k("Company") == 0
print("2t OK: institution reserve")

print("OK")
shutil.rmtree(tmp, ignore_errors=True)
