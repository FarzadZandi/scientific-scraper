"""Offline checks for the desktop app's settings and command integration."""
import shutil
import sys
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import MagicMock, patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))
from scraper_app.workspace import Workspace, explicit_countries, read_yaml, terms, write_yaml

with TemporaryDirectory() as temp:
    root = Path(temp) / "project"
    workspace = Workspace(root)
    for name in ("Professors/professors_config.example.yaml", "Positions websites/settings.example.yaml",
                 "Positions websites/profiles/_template.yaml"):
        destination = root / name
        destination.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(ROOT / name, destination)
    assert not workspace.prof_file.exists() and not workspace.settings_file.exists()
    assert workspace.load_positions()[2]["keywords"] == {}
    assert "NO" in explicit_countries(workspace.load_professors())
    assert terms("robotics, robotic arms\nrobotics") == ["robotics", "robotic arms"]
    workspace.save_professors({"T10462": "Reinforcement Learning in Robotics"}, ["NO"], ["robot*"],
                              "sample-local-key", False, change_countries=True)
    prof = read_yaml(workspace.prof_file)
    assert prof["topics"] == {"Selected topics": {"T10462": "Reinforcement Learning in Robotics"}}
    assert prof["country_groups"][0]["countries"] == ["NO"]
    assert prof["openalex_api_key"] == "sample-local-key" and not prof["core_journals_only"]
    prof["country_groups"].append({"name": "Discovery", "countries": "auto", "max_per_country": 11})
    prof["topics"] = {"Engineering": {"T10462": "Reinforcement Learning in Robotics"}}
    prof["fit_terms"] = {"Important": {"weight": 9, "terms": ["robot*"]}}
    write_yaml(workspace.prof_file, prof)
    workspace.save_professors({"T10462": "Reinforcement Learning in Robotics"}, ["NO"], ["robot*"],
                              "sample-local-key", False)
    assert read_yaml(workspace.prof_file) == prof
    workspace.save_professors({"T10462": "Reinforcement Learning in Robotics"}, ["NO"], ["robot*", "robotic arms"],
                              "sample-local-key", False)
    assert read_yaml(workspace.prof_file)["fit_terms"]["Important"]["weight"] == 9
    workspace.save_professors({"T10462": "Reinforcement Learning in Robotics", "T10653": "Robot Learning"},
                              ["NO"], ["robot*", "robotic arms"], "sample-local-key", False)
    assert list(read_yaml(workspace.prof_file)["topics"]) == ["Engineering", "Selected topics"]

    workspace.save_positions("Robotics", ["robot*", "robotic arms"], "europe")
    settings, file, profile = workspace.load_positions()
    assert file.name == "my_field.yaml" and settings["country_scope"] == "europe"
    assert profile["keywords"] == {4: ["robot*", "robotic arms"]}
    assert profile["search_queries"] == ["PhD robot", "PhD robotic arms"]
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
    child.stdout = ["11:00:00 Debug sample-local-key\n", f"11:00:01 Done: 5 professors -> {path}\n"]
    child.wait.return_value = 0
    log = []
    with patch("scraper_app.workspace.subprocess.Popen", return_value=child) as popen:
        assert workspace.run("quick", log.append) == path
        assert popen.call_args.args[0][-3:] == ["professor_finder", "run", "--quick"]
        assert popen.call_args.kwargs["cwd"] == workspace.professors
    assert log[0].endswith("[key hidden]")
    with patch("scraper_app.workspace.OpenAlex") as openalex:
        with patch("scraper_app.workspace.config.resolve_cache_dir", return_value=(root / "cache", "")):
            openalex.return_value.search_topics.return_value = [
                {"id": "https://openalex.org/T10462", "display_name": "Robotics"}
            ]
            assert workspace.find_topics("robotics", "sample-local-key") == {"T10462": "Robotics"}
            openalex.return_value.search_topics.assert_called_once_with("robotics")

print("Desktop settings preserve existing profiles and invoke the expected search command.")
