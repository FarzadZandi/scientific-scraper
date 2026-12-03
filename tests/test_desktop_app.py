"""Offline checks for the desktop app: settings, building and saving a field, translations, results and the
allowance used. Web traffic is faked (the field fixtures of test_field_expand.py). The window itself is checked
where Tk and a display exist (Windows: run_tests.bat); elsewhere that part says it was skipped."""
import shutil
import sys
import time
from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import MagicMock, patch

import yaml
from openpyxl import Workbook, load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from scraper_app import defaults, field  # noqa: E402
from scraper_app.workspace import (Workspace, coverage_text, estimate_text, explicit_countries, journals_value,  # noqa: E402
                                   merge_translations, own_keywords, parse_usage, people_per_country, read_yaml,
                                   results_summary, results_text, terms, update_yaml, usage_text, worklist_text, write_yaml)
from professor_finder import config, field_expand as fe  # noqa: E402
from professor_finder.finder import Finder  # noqa: E402
import test_field_expand as tfe  # noqa: E402

QUIET = lambda _line: None  # noqa: E731
EXAMPLES = ("Professors/professors_config.example.yaml", "Positions websites/settings.example.yaml",
            "Positions websites/profiles/_template.yaml")

# An older settings file like the owner's: hand-picked topics, three country groups with their own numbers,
# Windows line ends, no topic weights.
OLD_CONFIG = """openalex_api_key: 'owner-key'
contact_email: ''
topics:
  Entrepreneurship:
    T10058: Entrepreneurship Studies and Influences
  Strategy:
    T12225: Political Influence and Corporate Strategies
core_journals_only: true
from_year: 2019
to_year: 2026
fit_terms:
  Family firms:
    weight: 3
    terms:
    - family firm*
country_groups:
- name: Europe
  countries:
  - DE
  - AT
  - 'NO'
  max_per_country: 80
- name: North America and Oceania
  countries:
  - US
  max_per_country: 120
- name: Rest of the world
  countries: auto
  min_country_works: 150
  max_per_country: 25
enrich:
  orcid: true
cache_dir: '{cache}'
output_dir: '{out}'
"""

PROFILE = """# Field profile (this comment stays)
name: "Management"

# weight: [terms]
keywords:
  4: [entrepreneur*, "family business*", familienunternehm*]
  2: [strategy, strategie*]

negative_keywords:
  4: [chemistry]
min_score: 5
"""


def project(temp):
    root = Path(temp) / "project"
    for name in EXAMPLES:
        destination = root / name
        destination.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(ROOT / name, destination)
    return root, Workspace(root)


def owner_config(workspace, temp):
    text = OLD_CONFIG.format(cache=(Path(temp) / "cache").as_posix(), out=(Path(temp) / "out").as_posix())
    workspace.prof_file.write_bytes(text.replace("\n", "\r\n").encode("utf-8"))


def build(workspace, keywords=tfe.A_KEYWORDS):
    with patch.object(fe, "CappedHttp", lambda *args, **kwargs: tfe.FakeHttp()):
        return workspace.build_field(keywords, "", QUIET)


def test_settings():
    with TemporaryDirectory() as temp:
        root, workspace = project(temp)
        assert not workspace.prof_file.exists() and not workspace.settings_file.exists()
        assert workspace.load_positions()[2]["keywords"] == {}
        prof = workspace.load_professors()
        assert "NO" in explicit_countries(prof)
        view = workspace.professor_view(prof)                   # a new user: journals per country, 300 per country
        assert view["journals"] == "auto" and view["people"] == defaults.PEOPLE_PER_COUNTRY == 300
        assert view["varied"] == [] and view["allowance_mode"] == "one_day" and view["field_keywords"] == []
        assert terms("robotics, robotic arms\nrobotics") == ["robotics", "robotic arms"]
        workspace.save_professors({"T10462": "Reinforcement Learning in Robotics"}, ["NO"], ["robot*"],
                                  "sample-local-key", "all", change_countries=True)
        prof = read_yaml(workspace.prof_file)
        assert prof["topics"] == {"Selected topics": {"T10462": "Reinforcement Learning in Robotics"}}
        assert prof["country_groups"] == [{"name": "Selected countries", "countries": ["NO"], "max_per_country": 300}]
        assert prof["openalex_api_key"] == "sample-local-key" and prof["core_journals_only"] is False
        text = workspace.prof_file.read_text(encoding="utf-8")
        assert "# Setup.bat creates professors_config.yaml" in text and "# Supervisor score (0-100)" in text
        assert "max_per_country: 40" not in text
        prof["country_groups"].append({"name": "Discovery", "countries": "auto", "max_per_country": 11})
        prof["topics"] = {"Engineering": {"T10462": "Reinforcement Learning in Robotics"}}
        prof["fit_terms"] = {"Important": {"weight": 9, "terms": ["robot*"]}}
        write_yaml(workspace.prof_file, prof)
        workspace.save_professors({"T10462": "Reinforcement Learning in Robotics"}, ["NO"], ["robot*"],
                                  "sample-local-key", False)
        assert read_yaml(workspace.prof_file) == prof
        workspace.save_professors({"T10462": "Reinforcement Learning in Robotics"}, ["NO"], ["robot*", "robotic arms"],
                                  "sample-local-key", "all")
        assert read_yaml(workspace.prof_file)["fit_terms"]["Important"]["weight"] == 9
        workspace.save_professors({"T10462": "Reinforcement Learning in Robotics", "T10653": "Robot Learning"},
                                  ["NO"], ["robot*", "robotic arms"], "sample-local-key", "auto")
        saved = read_yaml(workspace.prof_file)
        assert list(saved["topics"]) == ["Engineering", "Selected topics"] and saved["core_journals_only"] == "auto"
        assert config.load(workspace.prof_file)["core_journals_only"] == "auto"
        workspace.save_professors({"T10462": "Reinforcement Learning in Robotics"}, ["NO"], ["robot*"],
                                  "sample-local-key", "core", people=0)
        saved = read_yaml(workspace.prof_file)
        assert [g["max_per_country"] for g in saved["country_groups"]] == [0, 0] and saved["core_journals_only"] is True

        workspace.save_positions("Robotics", ["robot*", "robotic arms"], "europe")
        settings, file, profile = workspace.load_positions()
        assert file.name == "my_field.yaml" and settings["country_scope"] == "europe"
        assert profile["keywords"] == {4: ["robot*", "robotic arms"]} and "field_translations" not in profile
        assert profile["search_queries"] == ["PhD robot", "PhD robotic arms"]
        assert "# weight: [terms]; title hits count twice." in file.read_text(encoding="utf-8")   # template comments
        profile["keywords"] = {2: ["robot*"], 5: ["robotic arms"]}
        profile["negative_keywords"] = {4: ["sales"]}
        profile["search_queries"] = ["custom search"]
        write_yaml(file, profile)
        workspace.save_positions("New name", ["robot*", "robotic arms"], "europe")
        assert read_yaml(file)["search_queries"] == ["custom search"]
        workspace.save_positions("Robotics", ["robot*", "robotic engineering"], "all")
        assert read_yaml(file)["keywords"] == {2: ["robot*"], 4: ["robotic engineering"]}
        assert read_yaml(file)["negative_keywords"] == {4: ["sales"]}

        outside = Path(temp) / "outside.yaml"
        write_yaml(outside, profile)
        write_yaml(workspace.settings_file, {**settings, "profile": str(outside)})
        workspace.save_positions("Local copy", ["robot*"], "europe")
        assert read_yaml(outside) == profile
        assert workspace.load_positions()[1].is_relative_to(workspace.positions / "profiles")

        path = workspace.professors / "report.xlsx"
        path.touch()
        child = MagicMock()
        child.__enter__.return_value = child
        child.stdout = ["11:00:00 Debug sample-local-key\n",
                        f"11:00:01 Done: 5 professors and 2 more candidates; 3 more below the line (x.csv) -> {path}\n"]
        child.wait.return_value = 0
        log = []
        with patch("scraper_app.workspace.subprocess.Popen", return_value=child) as popen:
            assert workspace.run("quick", log.append) == path
            assert popen.call_args.args[0][-3:] == ["professor_finder", "run", "--quick"]
            assert popen.call_args.kwargs["cwd"] == workspace.professors
            result = workspace.run_professors("professors", log.append)
            assert result["path"] == path and result["summary"] is None and popen.call_args.args[0][-1] == "run"
        assert log[0].endswith("[key hidden]")
        with patch("scraper_app.workspace.OpenAlex") as openalex:
            with patch("scraper_app.workspace.config.resolve_cache_dir", return_value=(root / "cache", "")):
                openalex.return_value.search_topics.return_value = [
                    {"id": "https://openalex.org/T10462", "display_name": "Robotics"}
                ]
                assert workspace.find_topics("robotics", "sample-local-key") == {"T10462": "Robotics"}
                openalex.return_value.search_topics.assert_called_once_with("robotics")


def test_old_config():
    with TemporaryDirectory() as temp:
        root, workspace = project(temp)
        owner_config(workspace, temp)
        before = workspace.prof_file.read_bytes()
        prof = workspace.load_professors()
        view = workspace.professor_view(prof)
        assert view["journals"] == "core" and view["people"] == 80 and view["field_keywords"] == []
        assert view["varied"] == [("Europe", 80), ("North America and Oceania", 120), ("Rest of the world", 25)]
        topics = field.saved_topics(prof)
        assert [(t.id, t.section, t.weight, t.tier) for t in topics] == [("T10058", "own", None, ""),
                                                                         ("T12225", "own", None, "")]
        assert field.translations_from_config(prof) == []
        # saving what was loaded changes nothing, byte for byte
        own = field.used_topics(topics)
        fit = ["family firm*"]
        workspace.save_professors(own, explicit_countries(prof), fit, "owner-key", view["journals"])
        assert workspace.prof_file.read_bytes() == before
        cfg = config.load(workspace.prof_file)
        assert cfg["topic_ids"] == ["T10058", "T12225"] and cfg["core_journals_only"] is True
        Finder(cfg)
        # a new number per country applies to every group; everything else stays as it was
        workspace.save_professors(own, explicit_countries(prof), fit, "owner-key", "core", people=300)
        after = workspace.prof_file.read_bytes()
        assert b"\n" not in after.replace(b"\r\n", b"")                       # Windows line ends kept
        text = after.decode("utf-8")
        assert "  - 'NO'\r\n" in text and "  min_country_works: 150\r\n" in text and "max_per_country: 40" not in text
        assert [g["max_per_country"] for g in read_yaml(workspace.prof_file)["country_groups"]] == [300, 300, 300]
        assert read_yaml(workspace.prof_file)["country_groups"][2]["countries"] == "auto"
        # allowance_mode is written only when the professor finder knows it (Chat 05), and only when chosen
        without = {k: v for k, v in config.DEFAULTS.items() if k != "allowance_mode"}
        with patch.object(config, "DEFAULTS", without):
            example = workspace.prof_example.read_text(encoding="utf-8")
            workspace.prof_example.write_text(example.replace("allowance_mode:", "# allowance_mode:"), encoding="utf-8")
            assert not workspace.allowance_supported()
            workspace.save_professors(own, explicit_countries(prof), fit, "owner-key", "core", allowance_mode="full")
            assert "allowance_mode" not in read_yaml(workspace.prof_file)
            workspace.prof_example.write_text(example, encoding="utf-8")
        with patch.dict(config.DEFAULTS, {"allowance_mode": "one_day"}):
            assert workspace.allowance_supported()
            workspace.save_professors(own, explicit_countries(prof), fit, "owner-key", "core", allowance_mode="one_day")
            assert "allowance_mode" not in read_yaml(workspace.prof_file)      # the default needs no line
            workspace.save_professors(own, explicit_countries(prof), fit, "owner-key", "core", allowance_mode="full")
            assert read_yaml(workspace.prof_file)["allowance_mode"] == "full"
            assert workspace.professor_view(read_yaml(workspace.prof_file))["allowance_mode"] == "full"
        # topics: one left out, one added by hand
        workspace.save_professors({"T10058": "Entrepreneurship Studies and Influences", "T99999": "Added"},
                                  explicit_countries(prof), fit, "owner-key", "core")
        saved = read_yaml(workspace.prof_file)
        assert saved["topics"] == {"Entrepreneurship": {"T10058": "Entrepreneurship Studies and Influences"},
                                   field.MANUAL_GROUP: {"T99999": "Added"}} and "topic_weights" not in saved


def test_field():
    with TemporaryDirectory() as temp:
        root, workspace = project(temp)
        owner_config(workspace, temp)
        out = Path(temp) / "out"
        res = build(workspace)
        assert res["workbook_path"] and Path(res["workbook_path"]).is_file() and res["had_key"]
        assert not workspace.prof_file.read_text(encoding="utf-8").count("topic_weights")        # nothing saved yet
        topics = field.topics_from_result(res, field.saved_topics(workspace.load_professors()))
        assert field.counts(topics) == {"core": (8, 8), "adjacent": (4, 4), "subfield": (1, 1), "earlier": (0, 1)}
        earlier = [t for t in topics if t.section == "earlier"]
        assert [(t.id, t.use) for t in earlier] == [("T12225", False)]
        assert next(t for t in topics if t.id == "T10058").section == "core"
        assert "Untick any" in field.build_summary(res) and '"strategy"' in field.build_summary(res)
        assert field.journals_advice(res)[0] == "core"
        # leave out one core topic and the whole adjacent group, keep the earlier topic, add one by hand
        assert field.toggle(topics, "T13151") is False
        assert field.toggle_section(topics, "adjacent") is False and field.counts(topics)["adjacent"] == (0, 4)
        assert field.toggle_section(topics, "adjacent") is True
        field.toggle(topics, "T10344")
        field.toggle(topics, "T12225")
        assert field.add_manual(topics, {"T55555": "Hand-picked"}, tiered=True) == 1
        assert field.add_manual(topics, {"T55555": "Hand-picked"}, tiered=True) == 0
        rows = field.translations_from_result(res)
        assert [(r.keyword, r.lang) for r in rows][:4] == [("entrepreneurship", "de"), ("entrepreneurship", "fr"),
                                                            ("entrepreneurship", "it"), ("entrepreneurship", "pl")]
        assert len(rows) == 9 and field.to_check(rows) == 9 and all(r.status == "check" for r in rows)
        fb_de = next(r for r in rows if r.keyword == "family business" and r.lang == "de")
        fb_de.terms, fb_de.status = field.parse_terms("Familienunternehmen; Familienbetrieb, familienbetrieb"), "edited"
        assert fb_de.terms == ["Familienunternehmen", "Familienbetrieb"]
        rows = [r for r in rows if not (r.keyword == "strategy" and r.lang == "fr")]
        next(r for r in rows if r.keyword == "entrepreneurship" and r.lang == "de").status = "checked"
        info = workspace.save_field(res, topics, rows, "auto")
        assert info["tiers"] == {"core": 7, "adjacent": 3, "subfield": 1} and info["kept_from_before"] == 2
        data = read_yaml(workspace.prof_file)
        ids = config.flatten_topics(data["topics"])[0]
        assert "T13151" not in ids and "T10344" not in ids and {"T12225", "T55555", "T10058"} <= set(ids)
        assert data["topic_weights"]["T12225"] == {"weight": 1.0, "tier": "manual"}
        assert data["topic_weights"]["T55555"] == {"weight": 1.0, "tier": "manual"}
        assert data["topic_weights"]["T10058"]["tier"] == "core" and data["core_journals_only"] == "auto"
        assert data["openalex_api_key"] == "owner-key" and data["country_groups"][0]["max_per_country"] == 80
        prof = data["field_profile"]
        assert prof["keywords"] == tfe.A_KEYWORDS and prof["kept_from_before"] == 2
        assert prof["translations"]["family business"]["de"] == ["Familienunternehmen", "Familienbetrieb"]
        assert "fr" not in prof["translations"]["strategy"] and prof["translations_status"] == "check"
        assert prof["translations_checked"] == {"entrepreneurship": ["de"], "family business": ["de"]}
        backups = list(out.glob("professors_config_*.yaml.bak"))
        assert len(backups) == 1 and "owner-key" not in backups[0].read_text(encoding="utf-8")
        assert b"\n" not in workspace.prof_file.read_bytes().replace(b"\r\n", b"")
        cfg = config.load(workspace.prof_file)
        assert cfg["topic_tier"]["T12345"] == "subfield" and cfg["core_journals_only"] == "auto"
        Finder(cfg)
        # the saved field as the app shows it next time
        view = workspace.professor_view(data)
        assert view["field_keywords"] == tfe.A_KEYWORDS and view["field_workbook"] == Path(res["workbook_path"])
        saved = field.saved_topics(data)
        assert field.counts(saved) == {"core": (7, 7), "adjacent": (3, 3), "subfield": (1, 1), "own": (2, 2)}
        again = field.translations_from_config(data)
        assert len(again) == 8 and field.to_check(again) == 6
        assert next(r for r in again if r.keyword == "family business" and r.lang == "de").status == "checked"
        # an explicit journals choice is saved as it is
        res_b = build(workspace, ["medieval history"])
        topics_b = field.topics_from_result(res_b, saved)
        assert field.journals_advice(res_b)[0] == "all"
        assert field.counts(topics_b)["earlier"] == (0, 11) and field.counts(topics_b)["own"] == (2, 2)
        workspace.save_field(res_b, topics_b, field.translations_from_result(res_b), "all")
        data = read_yaml(workspace.prof_file)
        assert data["core_journals_only"] is False and data["topic_weights"]["T55555"]["tier"] == "manual"
        assert data["field_profile"]["keywords"] == ["medieval history"]
        try:
            workspace.save_field(res_b, [field.Topic("T1", use=False, section="core")], [], "auto")
            raise AssertionError("saving a field without topics must fail")
        except ValueError:
            pass
        # nothing is saved from a build that stopped early
        assert "stopped early" in field.build_summary({"stopped": "the cap", "core": []})
        assert "No core topics" in field.build_summary({"core": [], "notes": []})


def test_new_user():
    """From keywords to saved settings with nothing set up before (no key, no YAML touched by hand)."""
    with TemporaryDirectory() as temp, patch("professor_finder.config.Path.home", return_value=Path(temp)):
        root, workspace = project(temp)
        with patch.object(fe, "CappedHttp", lambda *args, **kwargs: tfe.FakeHttp(key=False)):
            res = workspace.build_field(["medieval history"], "", QUIET)
        assert not workspace.prof_file.exists() and not res["had_key"]
        topics = field.topics_from_result(res, field.saved_topics(workspace.load_professors()))
        assert {"core", "adjacent"} <= set(field.counts(topics)) and "earlier" not in field.counts(topics)
        rows = field.translations_from_result(res)
        workspace.save_professors(None, ["DE", "IT"], [], "", "auto", change_countries=True, people=300)
        workspace.save_field(res, topics, rows, "auto")
        data = read_yaml(workspace.prof_file)
        assert data["core_journals_only"] == "auto" and data["allowance_mode"] == "one_day"
        assert data["country_groups"] == [{"name": "Selected countries", "countries": ["DE", "IT"], "max_per_country": 300}]
        assert data["field_profile"]["translations"]["medieval history"]["it"] == ["storia medievale"]
        assert "# Supervisor score (0-100)" in workspace.prof_file.read_text(encoding="utf-8")
        cfg = config.load(workspace.prof_file)
        assert cfg["topic_ids"] and cfg["topic_tier"]["T10595"] == "core"
        assert workspace.institution_terms(["IT"]) == ["medieval history", "storia medievale"]


def test_translations():
    rows = [field.Translation("entrepreneurship", "de", ["Unternehmertum", "Entrepreneurship"]),
            field.Translation("family business", "de", ["Familienunternehmen"]),
            field.Translation("family business", "sv", ["familjeföretag"], "checked"),
            field.Translation("strategy", "de", ["Strategie"]),
            field.Translation("strategy", "pl", ["strategia"]),
            field.Translation("strategy", "fr", ["stratégie"])]
    assert field.country_languages(["CH", "DE", "GB"]) == ["de", "fr", "it"]
    assert field.terms_for_countries(["entrepreneurship", "strategy"], rows, ["DE", "CH"]) == [
        "entrepreneurship", "strategy", "Unternehmertum", "Familienunternehmen", "Strategie"]   # stratégie = Strategie
    assert field.terms_for_countries(["strategy"], rows, ["GB"]) == ["strategy"]
    assert field.checked_map(rows) == {"family business": ["sv"]}
    with TemporaryDirectory() as temp:
        root, workspace = project(temp)
        profile = workspace.positions / "profiles" / "management.yaml"
        profile.write_text(PROFILE, encoding="utf-8")
        write_yaml(workspace.settings_file, {"profile": "profiles/management.yaml", "output_dir": "output",
                                             "country_scope": "europe"})
        # no professor settings yet: the PhD profile stays as it is
        assert workspace.sync_positions_translations([]) == 0 and profile.read_text(encoding="utf-8") == PROFILE
        # a translation gets the weight of the own terms matching its keyword; terms the profile covers are skipped
        assert workspace.sync_positions_translations(rows) == 3
        data = read_yaml(profile)
        assert data["keywords"] == {4: ["entrepreneur*", "family business*", "familienunternehm*", "Unternehmertum",
                                        "familjeföretag"], 2: ["strategy", "strategie*", "strategia"]}
        assert data["field_translations"] == {"use": True, "added": ["Unternehmertum", "familjeföretag", "strategia"]}
        text = profile.read_text(encoding="utf-8")
        assert "# Field profile (this comment stays)" in text and "# weight: [terms]" in text
        assert own_keywords(data) == ["entrepreneur*", "family business*", "familienunternehm*", "strategy", "strategie*"]
        backups = list((workspace.positions / "output").glob("management_*.yaml.bak"))
        assert len(backups) == 1 and backups[0].read_text(encoding="utf-8") == PROFILE
        # the PhD page: own keywords in the box, translations on or off
        workspace.save_professors({}, ["DE"], [], "", "auto")
        workspace.save_translations(rows)
        workspace.save_positions("Management", own_keywords(data), "europe", use_translations=False)
        data = read_yaml(profile)
        assert data["field_translations"] == {"use": False, "added": []} and "strategia" not in str(data["keywords"])
        assert workspace.sync_positions_translations(rows) == 0                       # switched off stays off
        workspace.save_positions("Management", own_keywords(data), "europe", use_translations=True)
        data = read_yaml(profile)
        assert data["field_translations"]["added"] == ["Unternehmertum", "familjeföretag", "strategia"]
        assert data["search_queries"] if "search_queries" in data else True
        # removing a translation removes its term; own terms typed later win
        workspace.save_translations([r for r in rows if r.lang != "pl"])
        assert "strategia" not in read_yaml(profile)["field_translations"]["added"]
        workspace.save_positions("Management", own_keywords(read_yaml(profile)) + ["Unternehmertum"], "europe")
        data = read_yaml(profile)
        assert "Unternehmertum" not in data["field_translations"]["added"] and "Unternehmertum" in own_keywords(data)
        # the institution search: keywords and their translations for the chosen countries
        prof = workspace.load_professors()
        prof["field_profile"] = {**prof["field_profile"], "keywords": ["entrepreneurship", "family business"]}
        write_yaml(workspace.prof_file, prof)
        assert workspace.institution_terms(["DE"]) == ["entrepreneurship", "family business", "Unternehmertum",
                                                       "Familienunternehmen", "Strategie"]
    plain = {"keywords": {4: ["robot*"]}}
    assert merge_translations(plain, [], True) == 0 and plain == {"keywords": {4: ["robot*"]}}


def test_institution_search():
    rows = [field.Translation("family business", "de", ["Familienunternehmen"]),
            field.Translation("family business", "fr", ["entreprise familiale"]),
            field.Translation("family business", "it", ["impresa familiare"])]
    calls = []
    with TemporaryDirectory() as temp:
        out = Path(temp)

        def fake_build(cfg, countries, words, institution, key, log=print):
            calls.append((list(countries), list(words), cfg["institution_search"]["max_queries"]))
            book = Workbook()
            coverage = book.active
            coverage.title = "Coverage"
            coverage.append(["Country", "Matching registry records", "Records read", "With website", "Queries completed",
                             "Queries failed", "Manual queries", "Registry status"])
            for cc in countries:
                coverage.append([cc, 5, 5, 5, 2 if key else 0, 1 if key else 0, 0, "Complete"])
            searches = book.create_sheet("Institution searches")
            searches.append(["Country", "Institution", "ROR record", "Search", "Open Google", "Status", "Field works"])
            for cc in countries:
                for word in words:
                    searches.append([cc, "Uni", "https://ror.org/x", word, "https://www.google.com/search?q=x", "Open", 1])
            book.create_sheet("Pages to review").append(["Country", "Institution", "Search result title", "Source page"])
            path = out / f"Institutions_part{len(calls)}.xlsx"
            book.save(path)
            return path

        workspace = Workspace(Path(temp) / "project")
        with patch("professor_finder.institutions.build", fake_build):
            path = workspace.search_institutions({"institution_search": {"max_queries": 12}}, ["DE", "AT", "CH", "GB"],
                                                 ["family business"], rows, True, "", "serper-key", QUIET)
            # each country with its own languages; the parts share the 12 automatic searches
            assert calls == [(["DE", "AT"], ["family business", "Familienunternehmen"], 12),
                             (["CH"], ["family business", "Familienunternehmen", "entreprise familiale",
                                       "impresa familiare"], 6),
                             (["GB"], ["family business"], 3)]
            book = load_workbook(path)
            assert [r[0] for r in book["Coverage"].iter_rows(min_row=2, values_only=True)] == ["DE", "AT", "CH", "GB"]
            searched = list(book["Institution searches"].iter_rows(min_row=2, values_only=True))
            assert len(searched) == 9 and book["Institution searches"].cell(row=2, column=5).hyperlink is not None
            assert book["Institution searches"].cell(row=1, column=1).value == "Country"
            book.close()
            assert sorted(p.name for p in out.glob("*.xlsx")) == [path.name]           # the parts are merged
            calls.clear()
            single = workspace.search_institutions({}, ["DE", "CH"], ["family business"], rows, False, "", "", QUIET)
            assert calls == [(["DE", "CH"], ["family business"], 12)] and single.name == "Institutions_part1.xlsx"


def test_usage_and_results():
    log = ("08:00:00 --- professor_finder run ---\n08:00:01 No OpenAlex key: small shared budget ($0.10/day).\n"
           "08:10:00 Requests 9, from cache 1, errors 0, OpenAlex cost $0.0500\n"
           "09:00:09 --- professor_finder check ---\n"
           "09:00:09 --- professor_finder run ---\n"
           "09:00:09 OpenAlex key found: full daily budget ($1); every page of the author lists is read.\n"
           "09:00:10 Estimated OpenAlex cost of this run: up to about $0.86 before cached answers\n"
           "09:40:01 Done: 300 professors and 1000 more candidates; 5 more below the line (x.csv) -> "
           "C:\\Users\\x\\Professors\\output\\Professors_2026-12-01_0940.xlsx\n"
           "09:40:01 Requests 10, from cache 5, errors 0, OpenAlex cost $0.2400, budget left $0.7000\n"
           "10:00:00 --- professor_finder run ---\n10:00:01 Estimate only: 3 countries\n")
    usage = parse_usage(log)
    assert usage["share"] == 0.24 and usage["allowance"] == 1.0 and usage["left"] == 0.7 and not usage["stopped"]
    assert usage["workbook"] == "Professors_2026-12-01_0940.xlsx" and usage["when"] == "1 Dec, 09:40"
    assert usage_text(usage) == ("Last search (1 Dec, 09:40) used 24% of a day's free OpenAlex allowance "
                                 "($0.24 of $1.00).")
    no_key = parse_usage(log.split("09:00:09 --- professor_finder check")[0])
    assert no_key["allowance"] == 0.10 and abs(no_key["share"] - 0.5) < 1e-9 and no_key["when"] == ""
    assert parse_usage("") is None and usage_text(None) == "No professor search has run yet."
    assert "up to 86%" in estimate_text("Estimated OpenAlex cost of this run: up to about $0.86 before", True)
    assert "tomorrow" in estimate_text("Estimated OpenAlex cost of this run: up to about $1.37 before", True)
    assert estimate_text("Countries to scan: 3", True) == ""
    with TemporaryDirectory() as temp:
        root, workspace = project(temp)
        out = workspace.professors / "output"
        out.mkdir(parents=True)
        (out / "run_log.txt").write_text(log, encoding="utf-8")
        assert workspace.last_run_usage()["cost"] == 0.24
        book = Workbook()
        book.active.title = "Professors"
        book.create_sheet("More candidates")
        sheet = book.create_sheet("By country")
        sheet.append(["Country", "Region", "Professors", "Verified LinkedIn", "Top institutions (count)",
                      "Passed the floors", "Shown (after the cap)", "Cap per country", "Journals used",
                      "Author lists read in full", "Found by (people who passed)", "More candidates", "Below the line"])
        sheet.append(["Germany", "Europe", 300, 4, "TUM (9)", 2000, 300, 300, "core", "yes", "", 1000, 700])
        sheet.append(["Austria", "Europe", 132, 1, "WU (5)", 400, 132, 300, "core", "yes", "", 200, ""])
        sheet.append([None] * 13)
        path = out / "Professors_2026-12-01_0940.xlsx"
        book.save(path)
        summary = results_summary(path)
        assert summary["countries"] == [("Germany", 300, 1000), ("Austria", 132, 200)]
        assert (summary["main"], summary["more"]) == (432, 1200)
        assert results_text(summary).startswith("432 people on the main list and 1,200 more candidates in 2 countries")
        old = Workbook()
        old.active.append(["Country", "Region", "Professors"])
        old.active.append(["Norway", "Europe", 12])
        old.active.title = "By country"
        old.save(out / "old.xlsx")
        assert results_summary(out / "old.xlsx")["countries"] == [("Norway", 12, 0)]
        Workbook().save(out / "Institutions_x.xlsx")
        assert results_summary(out / "Institutions_x.xlsx") is None and results_summary(out / "missing.xlsx") is None


def test_helpers():
    assert journals_value(True) == "core" and journals_value(False) == "all" and journals_value("auto") == "auto"
    assert journals_value("no") == "all" and journals_value(None) == "core"
    assert people_per_country({}) == (300, [])
    assert people_per_country({"country_groups": [{"name": "A", "max_per_country": 0}]}) == (0, [])
    assert field.parse_terms(" a ,b;; A\nc ") == ["a", "b", "c"]
    assert field.language_name("de") == "German" and field.language_name("xx") == "xx"
    with TemporaryDirectory() as temp:
        path = Path(temp) / "s.yaml"
        path.write_bytes(b"\xef\xbb\xbf# keep me\r\na: 1\r\n# about b\r\nb:\r\n  - x\r\nc: 'NO'\r\n")
        assert not update_yaml(path, {"a": 1, "b": ["x"], "c": "NO"})                   # unchanged: not written
        assert update_yaml(path, {"a": 2, "b": ["x"], "c": "NO", "d": True})
        raw = path.read_bytes()
        assert raw.startswith(b"\xef\xbb\xbf# keep me\r\na: 2\r\n# about b\r\n") and raw.endswith(b"d: true\r\n")
        assert yaml.safe_load(raw.decode("utf-8-sig")) == {"a": 2, "b": ["x"], "c": "NO", "d": True}
        assert update_yaml(path, {"a": 3})                                               # a key removed: whole file
        assert read_yaml(path) == {"a": 3}
        new = Path(temp) / "new.yaml"
        template = Path(temp) / "template.yaml"
        template.write_text("# from the template\nx: 1\ny: []\n", encoding="utf-8")
        assert update_yaml(new, {"x": 1, "y": [1]}, template=template)
        assert new.read_text(encoding="utf-8") == "# from the template\nx: 1\ny:\n- 1\n"
        assert update_yaml(Path(temp) / "plain.yaml", {"z": 1}) and read_yaml(Path(temp) / "plain.yaml") == {"z": 1}


def complete_project(temp):
    """A project with a finder output, an institution database and the settings pointing at them."""
    import test_coverage as tc
    root, workspace = project(temp)
    cfg, out = tc.setup(Path(temp))
    js, _main, _more = tc.make_run(cfg, out)
    data = read_yaml(Path(temp) / "professors_config.yaml")
    data.update(country_groups=[{"name": "Europe", "countries": ["DE", "AT"], "max_per_country": 3}],
                openalex_api_key="sample-local-key", web_complement={"institutions_per_country": 1})
    write_yaml(workspace.prof_file, data)
    return workspace, out, js, tc


def fake_steps(workspace, out, tc, calls, fail=()):
    """Stand-ins for the commands the app starts: what they print, and the files they write."""
    from professor_finder import __main__ as finder_cli

    def run(args, log, folder=None, keys=()):
        calls.append(list(args))
        lines = []
        if args[0] == "professor_finder.institution_db":
            book = out / "Institutions_Europe_2026-12-01_DE-AT.xlsx"
            Workbook().save(book)
            lines = ["10:00:00 OpenAlex: 40 requests, 3 answered from the cache, cost $0.0040 = 0.4% of the free daily "
                     "allowance (limit for this run 40%).", f"10:00:01 Workbook ready: {book}"]
        elif args[:2] == ["professor_finder", "core-works"]:
            lines = ["10:00:02 Core-topic works: 1 core topics in 2 countries. OpenAlex: 20 requests, cost $0.0020 = "
                     "0.2% of the free daily allowance."]
        elif args[0] == "professor_finder.web_find":
            book = out / f"Web_complement_2026-12-01_{len(calls)}.xlsx"
            wb = Workbook()
            wb.active.title = "Read me"
            wb.create_sheet("Worklist (your turn)").append(["Country", "Institution", "Paste the right page address here"])
            wb.save(book)
            tc.write_web(out, book.with_suffix(".json").name, "Professors_2026-12-01_1200.json", datetime.now(), [
                tc.web_person("Emil Engel", "https://ror.org/u3", ["I3"], "Universität Gamma", "high", "not in OpenAlex")])
            lines = [f"10:05:00 Done: 1 new people, 0 confirmed titles -> {book}"]
        elif args[:2] == ["professor_finder", "coverage"]:
            rest = [a for a in args[2:]]
            code = finder_cli.main(["coverage", "--config", str(workspace.prof_file), *rest])
            text = (out / "run_log.txt").read_text(encoding="utf-8").splitlines()
            lines = [line for line in text if " Done: Coverage: " in line][-1:]
            return code, lines
        elif args[:2] == ["professor_finder", "run"]:
            lines = [f"09:00:00 Done: 4 professors -> {out / 'Professors_2026-12-01_1200.xlsx'}"]
            if not (out / "Professors_2026-12-01_1200.xlsx").exists():
                Workbook().save(out / "Professors_2026-12-01_1200.xlsx")
        for line in lines:
            log(line)
        return (1 if args[0] in fail else 0), lines
    return run


def test_complete_the_list():
    with TemporaryDirectory() as temp:
        workspace, out, js, tc = complete_project(temp)
        calls, log = [], []
        assert workspace.search_categories() == ["university", "research institute", "hospital"]
        assert workspace.save_search_categories(["hospital", "university"])
        text = workspace.prof_file.read_text(encoding="utf-8")
        assert read_yaml(workspace.prof_file)["coverage"]["search_categories"] == ["university", "hospital"]
        assert workspace.search_categories() == ["university", "hospital"]
        assert not workspace.save_search_categories(["university", "hospital"])        # unchanged: not written
        assert workspace.prof_file.read_text(encoding="utf-8") == text
        with patch.object(Workspace, "_python", side_effect=fake_steps(workspace, out, tc, calls)):
            built = workspace.build_institution_list(log.append)
            assert calls[-2:] == [["professor_finder.institution_db", "--countries", "DE,AT"],
                                  ["professor_finder", "core-works", "--countries", "DE,AT"]], calls[-2:]
            assert abs(built["share"] - 0.006) < 1e-9 and built["workbook"].name.startswith("Institutions_Europe") and not built["stopped"]
            first = workspace.update_coverage(log.append)
            assert first["path"] == js.with_suffix(".xlsx") and first["summary"]["coverage"]["university"] == (5, 1)
            assert coverage_text(first["summary"]["coverage"]) == ("1 of 5 universities and 1 of 2 institutes and "
                                                                    "hospitals reached the target.")
            # every kind ticked: the institutions below target of the coverage sheets (the same the targets count)
            web = workspace.search_websites(["university", "research institute", "hospital"], log.append)
            assert calls[-1][:2] == ["professor_finder.web_find", "--institutions"], calls[-1]
            assert web["workbook"].name.startswith("Web_complement_")
            # only some kinds: the institutions below target of those kinds, at most institutions_per_country each
            assert workspace.below_target(["hospital"]) == ["https://ror.org/h1"]
            # one per country (institutions_per_country: 1), the most field works first: Wien (AT), Beta (DE)
            assert workspace.below_target(["university"]) == ["https://ror.org/a1", "https://ror.org/u2"], \
                workspace.below_target(["university"])
            workspace.search_websites(["hospital"], log.append)
            assert calls[-1][:3] == ["professor_finder.web_find", "--institutions", "https://ror.org/h1"], calls[-1]
            with patch("scraper_app.workspace.MAX_ARGUMENT_CHARS", 20):
                workspace.search_websites(["university", "hospital"], log.append)
            parts = [c for c in calls if "--tag" in c]
            assert len(parts) >= 2 and parts[0][-2:] == ["--tag", "part1"], calls[-3:]
            # the worklist (written with the coverage sheets) opens on its own sheet, with one tab selected
            path = workspace.open_worklist()
            assert path.name == "Worklist_2026-12-01_1200.xlsx", path
            book = load_workbook(path)
            assert book.active.title == "Worklist (your turn)"
            assert [bool(ws.sheet_view.tabSelected) for ws in book.worksheets] == [True, False, False, False]
            book.close()
            view = workspace.worklist_view()
            assert view["total"] >= 1 and view["shown"] == view["total"] and view["rows"]
            assert worklist_text(view).startswith(f"Your worklist: {view['shown']} of {view['total']} institutions")
            again = workspace.next_worklist(1)          # fewer than 20 per country: the same ones again
            assert again["shown"] == view["shown"]
            workspace.read_worklist(log.append)
            assert calls[-1] == ["professor_finder.web_find", "--from-worklist", str(path)]
            if workspace.saved_pages_supported():
                workspace.read_saved_pages([Path(temp) / "a.html", Path(temp) / "b.mhtml"], "Universität Gamma", log.append)
                assert calls[-2:] == [["professor_finder.web_find", "--from-saved", str(Path(temp) / "a.html"),
                                       "--institution", "Universität Gamma"],
                                      ["professor_finder.web_find", "--from-saved", str(Path(temp) / "b.mhtml"),
                                       "--institution", "Universität Gamma"]]
            after = workspace.update_coverage(log.append)
            book = load_workbook(after["path"], read_only=True)
            assert "Emil Engel" in [r[3] for r in book["Website only"].iter_rows(values_only=True)]
            book.close()
            # Do everything (the field is saved already, so it is not built again)
            calls.clear()
            notes = []
            done = workspace.do_everything(None, "", "auto", ["university", "research institute", "hospital"], log.append,
                                           notes.append)
            assert [c[0] if c[0] != "professor_finder" else " ".join(c[:2]) for c in calls] == [
                "professor_finder run", "professor_finder.institution_db", "professor_finder core-works",
                "professor_finder.web_find", "professor_finder coverage"], calls
            assert done["steps"] == ["professors", "institutions", "websites", "coverage"] and done["worklist"].exists()
            assert notes[0] == "Step 2 of 5: finding professors…" and done["coverage"]["summary"]["coverage"]
        # a step that fails stops the chain and says which steps are done
        with patch.object(Workspace, "_python", side_effect=fake_steps(workspace, out, tc, calls,
                                                                         fail=("professor_finder.web_find",))):
            try:
                workspace.do_everything(None, "", "auto", ["university"], log.append, QUIET)
                raise AssertionError("a failed step must stop")
            except ValueError as exc:
                assert "Stopped before 'Search institution websites'" in str(exc) and "Build institution list" in str(exc)
        # no finder output yet: the website search says what to do first
        empty = Path(temp) / "empty"
        empty.mkdir()
        data = read_yaml(workspace.prof_file)
        write_yaml(workspace.prof_file, {**data, "output_dir": str(empty)})
        try:
            workspace.search_websites(["university"], QUIET)
            raise AssertionError("no finder output")
        except ValueError as exc:
            assert "Find professors first" in str(exc)
        assert workspace.open_worklist() is None
        try:
            workspace.search_websites([], QUIET)
            raise AssertionError("nothing ticked")
        except ValueError as exc:
            assert "Tick at least one" in str(exc)
        assert "sample-local-key" in workspace._keys()


def test_window():
    """The window, built offline on a field from the fixtures (only where Tk and a display exist)."""
    try:
        import tkinter as tk
        root = tk.Tk()
    except Exception as exc:                       # no Tk in this Python, or no display
        print(f"window check skipped ({exc.__class__.__name__}: Tk or a display is missing here)")
        return
    root.withdraw()
    try:
        import scraper_app.__main__ as app_module
        with TemporaryDirectory() as temp, patch.object(app_module, "messagebox") as box, \
                patch.object(app_module.os, "startfile", create=True) as startfile:
            _root, workspace = project(temp)
            owner_config(workspace, temp)
            res = build(workspace)
            app = app_module.App(root, workspace)
            root.update()
            assert app.journal_value() == "core" and app.people.get() == "80" and "different numbers" in app.people_note.get()
            assert app.topic_tree.exists("section:own") and not app.trans_box.winfo_ismapped()
            app.field_built(res)
            root.update()
            assert app.pending is res and app.topic_tree.exists("section:earlier")
            assert app.topic_tree.item("section:core", "text").endswith("(8 of 8 used)")
            app.toggle_item("topic:T13151")
            app.toggle_item("section:adjacent")
            assert app.topic_tree.item("section:adjacent", "text").endswith("(0 of 4 used)")
            assert app.topic_tree.item("topic:T13151", "text").startswith("☐")
            app.toggle_item("section:adjacent")
            app.trans_tree.selection_set("tr:4")
            app.translation_selected()
            assert app.trans_edit.get() == "Familienunternehmen"
            app.trans_edit.set("Familienunternehmen, Familienbetrieb")
            app.edit_translation()
            assert app.translations[4].status == "edited" and "8 to check" in app.trans_title.get()
            app.trans_tree.selection_set(["tr:0", "tr:1"])
            app.approve_translations()
            assert "6 to check" in app.trans_title.get()
            assert app.discovery_terms.get().startswith("entrepreneurship, family business")
            assert app.save_field() is True and not box.showerror.called
            assert app.pending is None and "Field saved" in app.status.get()
            data = read_yaml(workspace.prof_file)
            assert "T13151" not in config.flatten_topics(data["topics"])[0]
            assert data["field_profile"]["translations"]["family business"]["de"] == ["Familienunternehmen",
                                                                                       "Familienbetrieb"]
            assert app.topic_tree.exists("section:core") and not app.topic_tree.exists("section:earlier")
            summary = {"workbook": "Professors_x.xlsx", "path": str(Path(temp) / "Professors_x.xlsx"),
                       "countries": [("Germany", 300, 1000)], "main": 300, "more": 1000}
            app.professors_done({"path": Path(temp) / "Professors_x.xlsx", "summary": summary,
                                 "usage": {"cost": 0.24, "allowance": 1.0, "share": 0.24, "when": "", "stopped": False}})
            root.update()
            assert app.results_box.winfo_manager() == "pack" and "300 people" in app.results_var.get()
            assert "24%" in app.usage_var.get() and startfile.called
            assert "Searching Germany (1 of 40 countries)" in app_module.progress_text(
                "10:00:00 [1/40] Germany: 3,000 authors", True)
            # step 3, Complete the list
            assert all(var.get() for var in app.category_vars.values()) and app.chosen_categories() == [
                "university", "research institute", "hospital"]
            assert hasattr(app, "serper") and app.serper.get() == ""         # under "Advanced, optional"
            cover = {"university": (40, 12), "research institute": (20, 3), "hospital": (10, 2)}
            app.step_done({"coverage_update": {"path": Path(temp) / "Professors_x.xlsx",
                                               "summary": {**summary, "coverage": cover}}}, "Website search done.")
            assert app.status.get() == ("Website search done. 12 of 40 universities and 5 of 30 institutes and hospitals "
                                        "reached the target.")
            assert app.coverage_var.get().startswith("12 of 40 universities")
            app.category_vars["hospital"].set(False)
            assert app.chosen_categories() == ["university", "research institute"]
            app.category_vars["hospital"].set(True)
            worklist = Path(temp) / "Web_complement_x.xlsx"
            worklist.touch()
            with patch.object(workspace, "do_everything", return_value={
                    "steps": ["professors", "institutions", "websites", "coverage"], "worklist": worklist,
                    "coverage": {"path": Path(temp) / "Professors_x.xlsx", "summary": {**summary, "coverage": cover}},
                    "usage": {"cost": 0.3, "allowance": 1.0, "share": 0.3, "when": "", "stopped": False}}) as everything:
                app.do_everything()
                for _ in range(200):
                    root.update()
                    if not app.busy:
                        break
                    time.sleep(0.02)
            assert everything.called and everything.call_args.args[0] is None        # the saved field is not rebuilt
            assert everything.call_args.args[3] == ["university", "research institute", "hospital"]
            assert app.status.get().startswith("All steps done. 12 of 40 universities") and "worklist is open" in app.status.get()
            assert startfile.call_args.args[0] == str(worklist) and "30%" in app.usage_var.get()
            with patch.object(workspace, "open_worklist", return_value=None):
                app.open_worklist()
            assert box.showinfo.called
            # the worklist in the window: the institutions shown, a counter and Next 20
            view = {"rows": [{"Country": "DE", "Institution": "Universität Gamma", "Category": "University",
                              "Core-topic works": 12, "Found so far": 1, "Target": 2,
                              "Paste the right page address here": "https://gamma.example/team"}],
                    "counters": {"DE": (1, 20, 54), "AT": (1, 14, 14)}, "shown": 34, "total": 68}
            app.show_worklist(view)
            assert app.worklist_var.get() == ("Your worklist: 34 of 68 institutions below target shown (Austria 1-14 "
                                              "of 14, Germany 1-20 of 54).")
            row = app.worklist_tree.item(app.worklist_tree.get_children("")[0], "values")
            assert list(row) == ["Germany", "Universität Gamma", "University", "12", "1 / 2", "yes"], row
            with patch.object(workspace, "next_worklist", return_value={**view, "counters": {"DE": (21, 40, 54)},
                                                                         "shown": 20}) as nxt:
                app.page_worklist(1)
            assert nxt.call_args.args == (1,) and "21-40 of 54" in app.worklist_var.get()
            with patch.object(workspace, "next_worklist", side_effect=ValueError("No worklist yet")):
                app.page_worklist(1)
            assert "No worklist yet" in str(box.showinfo.call_args)
            app.show("PhD positions")
            root.update()
            assert "translated terms" in app.position_translations.get()
            app.close()
    finally:
        try:
            root.destroy()
        except Exception:
            pass
    print("window check passed")



def test_topic_groups():
    """A build's topics carry their OpenAlex subfield as a group; a whole group can be left out before saving."""
    res = {"core": [{"id": "T1", "name": "Pharmacy and Medical Practices", "weight": 1.0, "group": "pharmacy",
                     "theme": "Pharmacy"},
                    {"id": "T2", "name": "Medication Adherence", "weight": 0.8, "group": "pharmacy", "theme": "Pharmacy"},
                    {"id": "T3", "name": "Advanced Drug Delivery Systems", "weight": 0.7, "group": "pharmacology",
                     "theme": "Pharmaceutical Science"}],
           "adjacent": [{"id": "T4", "name": "Receptor Mechanisms", "weight": 0.6, "subfield": "Molecular Biology"}],
           "subfield": []}
    topics = field.topics_from_result(res, [])
    assert field.themes(topics, "core") == ["Pharmacy", "Pharmaceutical Science"]
    assert {t.id: t.theme for t in topics}["T4"] == "Molecular Biology"
    assert field.toggle_theme(topics, "core", "Pharmacy") is False
    kept = field.filtered_result(res, topics)
    assert [t["id"] for t in kept["core"]] == ["T3"] and kept["adjacent"]
    assert field.toggle_theme(topics, "core", "Pharmacy") is True
    print("topic groups OK")

if __name__ == "__main__":
    test_helpers()
    test_settings()
    test_old_config()
    test_field()
    test_new_user()
    test_translations()
    test_institution_search()
    test_usage_and_results()
    test_complete_the_list()
    test_window()
    print("Desktop app: settings, field building, translations, results and the allowance passed.")
    test_topic_groups()
