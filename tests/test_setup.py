import shutil
import sys
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest.mock import Mock, patch
from urllib.parse import parse_qs, urlsplit

ROOT = Path(__file__).resolve().parents[1]
for folder in ("_tools", "Positions websites", "Professors"):
    sys.path.insert(0, str(ROOT / folder))

from setup_project import configure
from scraper_app import defaults
from position_scraper.adapters.jsonld_sites import JsonLdListing
from position_scraper.models import Position
from position_scraper.profile import Profile
from position_scraper.registry import load_sources
from professor_finder import config
from professor_finder.__main__ import cmd_run
from professor_finder.openalex import OpenAlex

with TemporaryDirectory() as temp:
    root = Path(temp)
    for name in ("Professors/professors_config.example.yaml", "Positions websites/settings.example.yaml",
                 "Positions websites/profiles/_template.yaml"):
        destination = root / name
        destination.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(ROOT / name, destination)
    with TemporaryDirectory() as cache:
        with patch("professor_finder.config.Path.home", return_value=Path(cache)):
            created = configure(root, "History", ["medieval history", "Mittelalter"], ["T12345"], ["NO", "GB"])
            assert len(created) == 3
            cfg = config.load(created[0])
            assert cfg["topic_ids"] == ["T12345"]
            assert cfg["country_groups"][0]["countries"] == ["NO", "GB"]
            # new users: 300 people per country on the main list, journals decided per country
            assert cfg["country_groups"][0]["max_per_country"] == defaults.PEOPLE_PER_COUNTRY == 300
            assert cfg["core_journals_only"] == "auto"
            assert isinstance(cfg["to_year"], int)
            text = created[0].read_text(encoding="utf-8")
            assert "# Supervisor score (0-100)" in text and "max_per_country: 40" not in text   # comments stay
            assert "# weight: [terms]; title hits count twice." in created[1].read_text(encoding="utf-8")
    profile = Profile(root / "Positions websites/profiles/my_field.yaml")
    assert profile.keep(profile.evaluate(Position("source", "name", "PhD in medieval history", "https://example.org")))
    assert not profile.keep(profile.evaluate(Position("source", "name", "PhD in chemistry", "https://example.org")))
    assert profile.queries[0] == "PhD medieval history"
    assert configure(root, "Chemistry", ["chemistry"], [], []) == []
    assert Profile(profile.path).name == "History"
    sources = {source["id"]: source for source in load_sources(ROOT / "Positions websites/sources.yaml")}
    for key in ("academics_de", "academictransfer"):
        http = Mock()
        http.get.side_effect = lambda url, **_: (200, "", url)
        JsonLdListing(sources[key], http, profile, {}).fetch()
        assert any(parse_qs(urlsplit(call.args[0]).query).get("q") == ["PhD medieval history"]
                   for call in http.get.call_args_list), http.get.call_args_list

http = Mock()
http.get_json.return_value = {"results": [{"id": "https://openalex.org/T12345"}]}
assert OpenAlex(http).search_topics("medieval history")[0]["id"].endswith("T12345")
assert http.get_json.call_args.kwargs["params"]["search"] == "medieval history"
log = Mock()
assert cmd_run({"topic_ids": []}, SimpleNamespace(), log) == 1
assert "find_topics.bat" in log.call_args.args[0]
with TemporaryDirectory() as temp:
    quick_config = {
        "topic_ids": ["T12345"], "output_dir": temp,
        "country_groups": [{"countries": ["NO", "GB"], "max_per_country": 300}],
    }
    with patch("professor_finder.__main__.Finder") as finder, patch("professor_finder.excel.write"):
        instance = finder.return_value
        instance.run.return_value = []
        instance.http.stats = {"requests": 0, "cache_hits": 0, "errors": 0, "openalex_cost_usd": 0.0}
        instance.http.openalex_remaining_usd = None
        assert cmd_run(quick_config, SimpleNamespace(countries=None, quick=True, offline=False), log) == 0
        instance.run.assert_called_once_with(only_countries=["NO", "GB"])
        assert finder.call_args.args[0]["country_groups"][0]["max_per_country"] == 5
        assert quick_config["country_groups"][0]["max_per_country"] == 300
raw = (ROOT / "Setup.bat").read_bytes()
assert b"\r\n" in raw and b"\n" not in raw.replace(b"\r\n", b""), "Setup.bat needs CRLF line ends"
bat = raw.decode("ascii")
assert 'set "PATH=%SystemRoot%\\System32;' in bat and 'set "ROOT=%CD%"' in bat
assert '"%ROOT%\\_tools\\ensure_env.bat"' in bat and '"%ROOT%\\_tools\\setup_project.py"' in bat
assert "-m scraper_app" in bat and "%~dp0_tools" not in bat
print("Setup, topic lookup and position queries passed for a history profile.")
