"""Load and save local scraper settings and run existing commands for the app."""
from __future__ import annotations

import os
import re
import subprocess
import sys
import tempfile
from pathlib import Path

import yaml


ROOT = Path(__file__).resolve().parent.parent
for directory in ("Professors", "Positions websites"):
    sys.path.insert(0, str(ROOT / directory))

from professor_finder import config, countries
from professor_finder.http import BudgetExhausted, Http
from professor_finder.openalex import OpenAlex


def terms(text):
    return list(dict.fromkeys(term.strip() for term in re.split(r"[,\n]+", text) if term.strip()))


def read_yaml(path, fallback=None):
    active = path if path.is_file() else fallback
    if active is None:
        raise ValueError(f"Missing settings file: {path.name}")
    data = yaml.safe_load(active.read_text(encoding="utf-8-sig")) or {}
    if not isinstance(data, dict):
        raise ValueError(f"{active.name} should contain a set of settings.")
    return data


def write_yaml(path, data):
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(mode="w", encoding="utf-8", dir=path.parent, delete=False) as file:
        temp = Path(file.name)
        try:
            yaml.safe_dump(data, file, sort_keys=False, allow_unicode=True)
        except Exception:
            file.close()
            temp.unlink()
            raise
    try:
        temp.replace(path)
    finally:
        temp.unlink(missing_ok=True)


def explicit_countries(data):
    return list(dict.fromkeys(
        "NO" if code is False else str(code).strip().upper()
        for group in data.get("country_groups") or []
        if isinstance(group.get("countries"), list)
        for code in group["countries"]
    ))


def has_automatic_countries(data):
    return any(group.get("countries") == "auto" for group in data.get("country_groups") or [])


def save_terms(groups, keywords, new_group):
    """Retain weights and groups for existing terms, group new terms at the usual weight."""
    remaining = set(keywords)
    updated = {}
    for group, items in groups.items():
        if isinstance(items, list):
            keep = [term for term in items if term in remaining]
            if keep:
                updated[group] = keep
        else:
            keep = [term for term in items.get("terms", []) if term in remaining]
            if keep:
                updated[group] = {**items, "terms": keep}
        remaining.difference_update(keep)
    added = [term for term in keywords if term in remaining]
    if added:
        if isinstance(new_group, int):
            updated.setdefault(new_group, []).extend(added)
        elif new_group in updated:
            updated[new_group]["terms"].extend(added)
        else:
            updated[new_group] = {"weight": 3, "terms": added}
    return updated


def flattened_terms(groups):
    return list(dict.fromkeys(
        term for items in (groups or {}).values()
        for term in (items if isinstance(items, list) else items.get("terms") or [])
    ))


class Workspace:
    def __init__(self, root=ROOT):
        self.root = Path(root)
        self.professors = self.root / "Professors"
        self.positions = self.root / "Positions websites"
        self.prof_file = self.professors / "professors_config.yaml"
        self.settings_file = self.positions / "settings.yaml"

    def load_professors(self):
        return read_yaml(self.prof_file, self.professors / "professors_config.example.yaml")

    def load_positions(self):
        settings = read_yaml(self.settings_file, self.positions / "settings.example.yaml")
        target = self.positions / (settings.get("profile") or "profiles/my_field.yaml")
        template = self.positions / "profiles/_template.yaml"
        profile = read_yaml(target, template)
        if not target.is_file():
            profile.update(name="", keywords={}, negative_keywords={}, search_queries=[], min_score=4)
        return settings, target, profile

    def save_professors(self, selected, selected_countries, keywords, key, core_only, *, change_countries=False):
        data = self.load_professors()
        original = data.copy()
        old_ids, names, old_groups = config.flatten_topics(data.get("topics"))
        if old_ids != list(selected) or any(selected[tid] != names[tid] for tid in old_ids if tid in selected):
            groups = {}
            for topic_id, name in selected.items():
                groups.setdefault(old_groups.get(topic_id, "Selected topics"), {})[topic_id] = name
            data["topics"] = groups
        if change_countries:
            data["country_groups"] = [{"name": "Selected countries", "countries": selected_countries,
                                       "max_per_country": 40}]
        fit_terms = data.get("fit_terms") or {}
        if flattened_terms(fit_terms) != keywords:
            data["fit_terms"] = save_terms(fit_terms, keywords, "Keywords")
        data["openalex_api_key"] = key
        data["core_journals_only"] = core_only
        if data != original or not self.prof_file.is_file():
            write_yaml(self.prof_file, data)

    def save_positions(self, name, keywords, scope):
        settings, target, profile = self.load_positions()
        original_settings, original_profile = settings.copy(), profile.copy()
        target = target.resolve()
        position_directory = self.positions.resolve()
        if not target.is_relative_to(position_directory / "profiles") or target.name == "_template.yaml":
            target = position_directory / "profiles/app_profile.yaml"
            if target.exists():
                with tempfile.NamedTemporaryFile(dir=target.parent, prefix="app_profile_", suffix=".yaml",
                                                 delete=False) as file:
                    target = Path(file.name)
        groups = profile.get("keywords") or {}
        if flattened_terms(groups) != keywords:
            profile["keywords"] = save_terms(groups, keywords, 4)
            clean = [term.replace("*", "").replace("?", "").strip() for term in keywords]
            profile["search_queries"] = [f"PhD {term}" for term in clean if term][:8]
        profile["name"] = name or "My field"
        settings["country_scope"] = scope
        settings["profile"] = target.relative_to(position_directory).as_posix()
        if profile != original_profile or not target.is_file():
            write_yaml(target, profile)
        if settings != original_settings or not self.settings_file.is_file():
            write_yaml(self.settings_file, settings)

    def latest_workbooks(self, prof, settings):
        found = {}
        for label, folder, data, pattern in (
            ("Professors", self.professors, prof, "Professors_*.xlsx"),
            ("PhD positions", self.positions, settings, "PhD_positions_*.xlsx"),
        ):
            files = (folder / data.get("output_dir", "output")).glob(pattern)
            newest = max(files, key=lambda path: path.name, default=None)
            if newest:
                found[label] = newest
        return found

    def find_topics(self, query, key):
        data = self.load_professors()
        cache, _ = config.resolve_cache_dir(data.get("cache_dir"), self.professors, "professors")
        http = Http(cache, "ScientificScraper/1.0 (OpenAlex topic search)", log=lambda _: None)
        try:
            rows = OpenAlex(http, key or os.getenv("OPENALEX_API_KEY", "")).search_topics(query)
        except BudgetExhausted as exc:
            raise ValueError("The OpenAlex daily limit was reached. Add a key or try again tomorrow.") from exc
        if not rows and http.stats["errors"]:
            raise ValueError("OpenAlex could not complete the search. Check your connection and API key, then retry.")
        return {item["id"].rsplit("/", 1)[-1]: item["display_name"] for item in rows}

    def run(self, action, log):
        if action in ("quick", "professors"):
            folder, args = self.professors, ["professor_finder", "run"]
            if action == "quick":
                args.append("--quick")
            keys = [self.load_professors().get("openalex_api_key"), os.getenv("OPENALEX_API_KEY")]
        elif action in ("positions", "registry"):
            folder, args = self.positions, ["position_scraper", "run" if action == "positions" else "registry"]
            keys = []
        else:
            raise ValueError(f"Unknown action: {action}")
        executable = Path(sys.executable)
        if executable.name.lower() == "pythonw.exe":
            executable = executable.with_name("python.exe")
        result = None
        with subprocess.Popen([str(executable), "-X", "utf8", "-u", "-m", *args], cwd=folder,
                              stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, encoding="utf-8",
                              errors="replace", creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)) as process:
            for line in process.stdout:
                line = line.rstrip()
                if re.match(r"\d\d:\d\d:\d\d (?:Done: |Registry -> )", line) and " -> " in line:
                    path = folder / line.split(" -> ", 1)[1]
                    if path.is_file() and path.suffix.lower() == ".xlsx":
                        result = path
                for key in keys:
                    if key:
                        line = line.replace(str(key), "[key hidden]")
                log(line)
            status = process.wait()
        if status or not result:
            raise ValueError("The search did not create a workbook. See the activity log for details.")
        return result
