import sys, json, re, tempfile, shutil
from pathlib import Path
ROOT = Path(__file__).resolve().parent.parent / "Professors"
sys.path.insert(0, str(ROOT))
from professor_finder import config as config_mod, excel
from professor_finder.finder import Finder
from professor_finder.http import Http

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

class FakeHttp(Http):
    def get_json(self, url, params=None, headers=None, max_age_days=None, retries=4):
        full = self.build_url(url, params)
        self.stats["requests"] += 1
        if "group_by=authorships.author.id" in full:
            assert "authorships.institutions.country_code:de" in full
            n_topics = full.split("primary_topic.id:")[1].split(",")[0].count("|") + 1
            assert n_topics <= 10, n_topics
            return {"group_by": [{"key": f"https://openalex.org/{k}", "key_display_name": v["display_name"], "count": c}
                                 for (k, v), c in zip(A.items(), [82, 78, 66, 63, 40])]}
        if "/authors?" in full:
            ids = re.search(r"openalex:([A0-9|]+)", full).group(1).split("|")
            return {"results": [A[i] for i in ids if i in A]}
        if "/institutions?" in full:
            return {"results": [{"id": "https://openalex.org/I84340266", "display_name": "WHU", "type": "education",
                                  "homepage_url": "https://www.whu.edu/", "geo": {"city": "Vallendar"}}]}
        if "/works?" in full and "author.id:" in full:
            if params["sort"].startswith("publication_date"):
                chunk = full.split("primary_topic.id:")[1].split(",")[0].split("|")
                assert len(chunk) <= 10 and params["per-page"] == 1
                assert "primary_location.source.is_core:true" in full and "publication_date" in params["select"]
                is_first_chunk = "T11843" in chunk
                return {"results": [{
                    "id": "https://openalex.org/W9" if is_first_chunk else "https://openalex.org/W10",
                    "display_name": "New field paper" if is_first_chunk else "Newest field paper",
                    "publication_year": 2026,
                    "publication_date": "2026-06-08" if is_first_chunk else "2026-10-06",
                    "cited_by_count": 30 if is_first_chunk else 0,
                }]}
            assert "primary_topic.id" not in full
            aid = re.search(r"author.id:(A\d+)", full).group(1)
            return {"results": [
                {"id": "https://openalex.org/W1", "doi": "https://doi.org/10.1/x", "display_name": "Digital transformation in family firms and SMEs", "publication_year": 2021, "cited_by_count": 300, "primary_topic": {"id": "https://openalex.org/T11843"}, "primary_location": {"source": {"display_name": "Journal of Business Venturing"}}},
                {"id": "https://openalex.org/W2", "doi": None, "display_name": "Startup incubators and entrepreneurial ecosystems", "publication_year": 2025, "cited_by_count": 10, "primary_topic": {"id": "https://openalex.org/T10058"}, "primary_location": {"source": {"display_name": "Research Policy"}}}, {"id": "https://openalex.org/W3", "display_name": "Off-field paper", "publication_year": 2026, "cited_by_count": 999, "primary_topic": {"id": "https://openalex.org/T99999"}}]}
        if "pub.orcid.org" in full:
            return {"person": {"researcher-urls": {"researcher-url": [{"url-name": "LinkedIn", "url": {"value": "https://www.linkedin.com/in/nadine-kammerlander"}}]}, "keywords": {"keyword": []}},
                    "activities-summary": {"employments": {"affiliation-group": [{"summaries": [{"employment-summary": {"role-title": "Chairholder, Director", "department-name": "Chair of Family Business", "organization": {"name": "WHU"}, "start-date": {"year": {"value": "2016"}}, "end-date": None}}]}]}}}
        if "wikidata" in full:
            return {"results": {"bindings": []}}
        raise AssertionError("unexpected url " + full)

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
f = Finder(cfg, log=print)
f.http = FakeHttp(cfg["cache_dir"], "test")
f.oa.http = f.http; f.orcid.http = f.http; f.wikidata.http = f.http; f.search.http = f.http
people = f.run()
for p in people:
    print(p.name, "|", p.institution, "|", p.rank, "|", p.rank_source, "|", p.linkedin_source, "|", p.fit, p.fit_themes, "|", p.key_paper.get("title"), "|", p.latest_paper.get("year"))
names = [p.name for p in people]
assert "Sascha Kraus" not in names, "Kraus is in IT, must not appear under DE"
assert "Med Person" not in names, "low field share must be excluded"
assert len(people) <= 3
k = [p for p in people if p.name.startswith("Nadine")][0]
assert k.rank == "Professor" and k.linkedin_source.startswith("ORCID") and k.linkedin_url.endswith("kammerlander")
assert k.city == "Vallendar" and k.first_year == 2010
assert k.key_paper["title"] == "Digital transformation in family firms and SMEs"
assert k.latest_paper["title"] == "Newest field paper"
x = excel.write(people, cfg, tmp / "out" / "test.xlsx", f.http.stats, f.notes)
from openpyxl import load_workbook
wb = load_workbook(x)
print(wb.sheetnames)
ws = wb["Professors"]
hdr = [c.value for c in ws[1]]
print(hdr)
li_col = hdr.index("LinkedIn") + 1
print("LinkedIn cell:", ws.cell(row=2, column=li_col).value, ws.cell(row=2, column=li_col).hyperlink.target)
print("OK")
shutil.rmtree(tmp, ignore_errors=True)
