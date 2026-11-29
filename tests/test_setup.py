import shutil
import sys
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest.mock import Mock
from urllib.parse import parse_qs, urlsplit

ROOT = Path(__file__).resolve().parents[1]
for folder in ("_tools", "Positions websites", "Professors"):
    sys.path.insert(0, str(ROOT / folder))

from setup_project import configure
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
        from unittest.mock import patch
        with patch("professor_finder.config.Path.home", return_value=Path(cache)):
            created = configure(root, "History", ["medieval history", "Mittelalter"], ["T12345"], ["NO", "GB"])
            assert len(created) == 3
            cfg = config.load(created[0])
            assert cfg["topic_ids"] == ["T12345"]
            assert cfg["country_groups"][0]["countries"] == ["NO", "GB"]
            assert isinstance(cfg["to_year"], int)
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
print("Setup, topic lookup and position queries passed for a history profile.")
