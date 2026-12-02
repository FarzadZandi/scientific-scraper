"""Load and save local scraper settings and run existing commands for the app."""
from __future__ import annotations

import copy
import os
from collections import Counter
import re
import shutil
import subprocess
import sys
import tempfile
from datetime import date, datetime
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parent.parent
for directory in ("Professors", "Positions websites"):
    if str(ROOT / directory) not in sys.path:
        sys.path.insert(0, str(ROOT / directory))

from professor_finder import config  # noqa: E402
from professor_finder import countries, coverage  # noqa: E402
from professor_finder import field_expand as fe  # noqa: E402
from professor_finder.http import BudgetExhausted, Http  # noqa: E402
from professor_finder.linkedin import fold  # noqa: E402
from professor_finder.openalex import OpenAlex  # noqa: E402

from . import defaults, field  # noqa: E402

JOURNALS_YAML = {"auto": "auto", "core": True, "all": False}
COST_RX = re.compile(r"OpenAlex cost \$(\d+(?:\.\d+)?)(?:, budget left \$(-?\d+(?:\.\d+)?))?")
DONE_RX = re.compile(r"Done: .*? -> (.+\.xlsx)\s*$", re.M)
ESTIMATE_RX = re.compile(r"Estimated OpenAlex cost of this run: up to about \$(\d+(?:\.\d+)?)")
RUN_MARK = "--- professor_finder run ---"
DONE_LINE_RX = re.compile(r"^\d\d:\d\d:\d\d Done: .*? -> (.+\.xlsx)\s*$")
DB_COST_RX = re.compile(r"cost \$(\d+(?:\.\d+)?) = (\d+(?:\.\d+)?)% of the free daily allowance")
DB_WORKBOOK_RX = re.compile(r"Workbook ready: (.+\.xlsx)\s*$")
WORKLIST_SHEET = "Worklist (your turn)"
CATEGORY_OF_SHEET = {"University": "university", "University of applied sciences": "university",
                     "Research institute": "research institute", "Hospital": "hospital"}
MAX_ARGUMENT_CHARS = 24000          # Windows allows about 32,000 characters in one command line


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


def update_yaml(path, data, template=None):
    """Save data in path, rewriting only the top-level keys whose values changed: comments and everything
    else stay as they were. A missing file starts from the template's text. Line ends and a UTF-8 BOM are kept.
    Returns whether the file was written."""
    path = Path(path)
    source = path if path.is_file() else (Path(template) if template and Path(template).is_file() else None)
    raw = source.read_bytes() if source else b""
    bom = raw.startswith(b"\xef\xbb\xbf")
    text = raw.decode("utf-8-sig")
    newline = "\r\n" if "\r\n" in text else "\n"
    text = text.replace("\r\n", "\n")
    try:
        old = yaml.safe_load(text) if text.strip() else {}
    except yaml.YAMLError:
        old = None
    if not isinstance(old, dict):
        old, text = {}, ""
    if path.is_file() and old == data:
        return False
    new_text = None
    if text.strip() and all(k in data for k in old):
        changed = {k: v for k, v in data.items() if k not in old or old[k] != v}
        try:
            candidate = fe.replace_blocks(text, changed)
            if yaml.safe_load(candidate) == data:
                new_text = candidate
        except yaml.YAMLError:
            pass
    if new_text is None:                 # unusual layout: write the whole file
        new_text = yaml.safe_dump(data, sort_keys=False, allow_unicode=True)
    out = (b"\xef\xbb\xbf" if bom else b"") + new_text.replace("\n", newline).encode("utf-8")
    path.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=path.parent, prefix=path.stem + "_", suffix=".tmp", delete=False) as file:
        file.write(out)
        temp = Path(file.name)
    try:
        os.replace(temp, path)
    finally:
        temp.unlink(missing_ok=True)
    return True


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


# ----------------------------------------------------------------------------- professor settings
def journals_value(raw):
    """core_journals_only from the YAML as the app's choice: auto, core or all."""
    mode = config.journals_mode(raw)
    return "auto" if mode == "auto" else ("core" if mode else "all")


def journal_choice(value):
    if isinstance(value, str) and value.strip().lower() in JOURNALS_YAML:
        return value.strip().lower()
    return journals_value(value)


def people_per_country(data):
    """(the number the app shows, [(group, number), ...] when the country groups differ)."""
    caps = []
    for group in data.get("country_groups") or []:
        if not isinstance(group, dict):
            continue
        try:
            cap = int(group.get("max_per_country", defaults.PEOPLE_PER_COUNTRY) or 0)
        except (TypeError, ValueError):
            cap = defaults.PEOPLE_PER_COUNTRY
        caps.append((str(group.get("name") or "Countries"), cap))
    if not caps:
        return defaults.PEOPLE_PER_COUNTRY, []
    return caps[0][1], (caps if len({cap for _name, cap in caps}) > 1 else [])


def allowance_mode_value(raw):
    mode = str(raw or defaults.ALLOWANCE_MODE).strip().lower().replace("-", "_").replace(" ", "_")
    if mode == "all":
        return "full"
    return mode if mode in defaults.ALLOWANCE_MODES else defaults.ALLOWANCE_MODE


def daily_allowance(has_key):
    return defaults.DAILY_ALLOWANCE_USD if has_key else defaults.DAILY_ALLOWANCE_NO_KEY_USD


def percent(share):
    if share is None:
        return ""
    value = 100 * float(share)
    if 0 < value < 1:
        return "less than 1%"
    return f"{value:.0f}%"


def parse_usage(text):
    """The OpenAlex use of the last professor run in a run_log.txt text (None when there is none)."""
    blocks = (text or "").split(RUN_MARK)
    for block in reversed(blocks[1:]):
        costs = list(COST_RX.finditer(block))
        if not costs:
            continue
        cost = float(costs[-1].group(1))
        left = float(costs[-1].group(2)) if costs[-1].group(2) else None
        allowance = daily_allowance("No OpenAlex key" not in block)
        done = list(DONE_RX.finditer(block))
        workbook = re.split(r"[\\/]", done[-1].group(1).strip())[-1] if done else ""
        stamp = re.search(r"_(\d{4})-(\d\d)-(\d\d)_(\d\d)(\d\d)", workbook)
        when = ""
        if stamp:
            try:
                when = datetime(*map(int, stamp.groups())).strftime("%d %b, %H:%M").lstrip("0")
            except ValueError:
                when = ""
        return {"cost": cost, "left": left, "allowance": allowance, "share": cost / allowance,
                "workbook": workbook, "when": when, "stopped": "Stopped:" in block}
    return None


def usage_text(usage):
    if not usage:
        return "No professor search has run yet."
    when = f" ({usage['when']})" if usage.get("when") else ""
    text = (f"Last search{when} used {percent(usage['share'])} of a day's free OpenAlex allowance "
            f"(${usage['cost']:.2f} of ${usage['allowance']:.2f}).")
    if usage.get("stopped"):
        text += " It stopped early: run it again to continue from where it stopped."
    return text


def estimate_text(line, has_key):
    """Status text for the finder's cost estimate line, as a share of a day's free allowance."""
    match = ESTIMATE_RX.search(line or "")
    if not match:
        return ""
    share = float(match.group(1)) / daily_allowance(has_key)
    text = f"Estimated use: up to {percent(share)} of a day's free allowance"
    return text + (". It stops cleanly when the allowance runs out; run it again tomorrow to finish." if share > 1 else ".")


def _count(value):
    try:
        return int(value)
    except (TypeError, ValueError):
        return 0


def results_summary(path):
    """People per country on the main sheet and on 'More candidates', from the workbook's 'By country' sheet."""
    from openpyxl import load_workbook
    try:
        book = load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return None
    try:
        if "By country" not in book.sheetnames:
            return None
        rows = book["By country"].iter_rows(values_only=True)
        header = [str(h or "").strip() for h in next(rows, ())]
        col = {h: i for i, h in enumerate(header)}
        if "Country" not in col or "Professors" not in col:
            return None
        found = []
        for row in rows:
            row = list(row) + [None] * len(header)
            if not row[col["Country"]]:
                continue
            found.append((str(row[col["Country"]]), _count(row[col["Professors"]]),
                          _count(row[col["More candidates"]]) if "More candidates" in col else 0))
        cover = _coverage_rows(book)
    except Exception:
        return None
    finally:
        book.close()
    return {"workbook": Path(path).name, "path": str(path), "countries": found,
            "main": sum(r[1] for r in found), "more": sum(r[2] for r in found), "coverage": cover}


def _coverage_rows(book):
    """The 'All countries' row of a workbook's Coverage sheet: (in the field, at target) per category."""
    if coverage.SUMMARY_SHEET not in book.sheetnames:
        return None
    rows = book[coverage.SUMMARY_SHEET].iter_rows(values_only=True)
    header = [str(h or "").strip() for h in next(rows, ())]
    for row in rows:
        if row and row[0] == "All countries":
            row = list(row) + [None] * len(header)
            pick = lambda i: (_count(row[i]), _count(row[i + 1]))  # noqa: E731
            return {"university": pick(1), "research institute": pick(4), "hospital": pick(7)}
    return None


def coverage_text(cover):
    """'12 of 40 universities and 5 of 30 institutes and hospitals reached the target.'"""
    if not cover:
        return ""
    uni, ri, ho = cover["university"], cover["research institute"], cover["hospital"]
    return (f"{uni[1]:,} of {uni[0]:,} universities and {ri[1] + ho[1]:,} of {ri[0] + ho[0]:,} institutes and "
            "hospitals reached the target.")


def worklist_text(view):
    """'20 of 54 institutions below target shown (Germany 1-20 of 32, Austria 1-14 of 14)'."""
    if not view:
        return ""
    if not view.get("total"):
        return "Your worklist is empty: every institution active in your field reached its target."
    parts = [f"{countries.name(cc)} {a}-{b} of {n}" if a else f"{countries.name(cc)} none"
             for cc, (a, b, n) in sorted(view["counters"].items(), key=lambda kv: countries.name(kv[0])) if n]
    return (f"Your worklist: {view['shown']:,} of {view['total']:,} institutions below target shown"
            + (f" ({', '.join(parts)})" if parts else "") + ".")


def results_text(summary):
    if not summary:
        return ""
    return (f"{summary['main']:,} people on the main list and {summary['more']:,} more candidates in "
            f"{len(summary['countries'])} countries ({summary['workbook']}).")


def queries_used(path):
    """Automatic searches an institution workbook used (Coverage: queries completed plus failed)."""
    from openpyxl import load_workbook
    try:
        book = load_workbook(path, read_only=True)
    except Exception:
        return 0
    try:
        rows = book["Coverage"].iter_rows(values_only=True) if "Coverage" in book.sheetnames else iter(())
        header = [str(h or "") for h in next(rows, ())]
        if "Queries completed" not in header:
            return 0
        done, failed = header.index("Queries completed"), header.index("Queries failed")
        return sum(_count(r[done]) + _count(r[failed]) for r in rows if r and len(r) > failed)
    finally:
        book.close()


def merge_workbooks(paths, target):
    """One workbook from several with the same sheets: the header once, then every row; the parts are removed."""
    from openpyxl import Workbook, load_workbook
    merged = Workbook()
    merged.remove(merged.active)
    for path in paths:
        book = load_workbook(path)
        for sheet in book.worksheets:
            first = sheet.title not in merged.sheetnames
            target_sheet = merged.create_sheet(sheet.title) if first else merged[sheet.title]
            for index, row in enumerate(sheet.iter_rows(values_only=True)):
                if index == 0 and not first:
                    continue
                target_sheet.append(row)
                for cell in target_sheet[target_sheet.max_row]:
                    if isinstance(cell.value, str) and cell.value.startswith(("https://", "http://")):
                        cell.hyperlink = cell.value
                        cell.style = "Hyperlink"
            if first:
                for letter, dimension in sheet.column_dimensions.items():
                    target_sheet.column_dimensions[letter].width = dimension.width
                target_sheet.freeze_panes = sheet.freeze_panes
        book.close()
    for sheet in merged.worksheets:
        sheet.auto_filter.ref = sheet.dimensions
    merged.save(target)
    for path in paths:
        Path(path).unlink(missing_ok=True)
    return Path(target)


# ----------------------------------------------------------------------------- positions profile
def positions_rx(term):
    from position_scraper.profile import Profile
    return Profile._rx(term)


def remove_terms(groups, folded):
    out = {}
    for group, items in (groups or {}).items():
        if isinstance(items, list):
            keep = [t for t in items if fold(str(t)) not in folded]
            if keep:
                out[group] = keep
        elif isinstance(items, dict):
            keep = [t for t in items.get("terms") or [] if fold(str(t)) not in folded]
            if keep:
                out[group] = {**items, "terms": keep}
    return out


def translation_record(profile):
    record = profile.get("field_translations")
    return record if isinstance(record, dict) else {}


def own_keywords(profile):
    """The profile's keywords without the translations the app added."""
    added = {fold(str(t)) for t in translation_record(profile).get("added") or []}
    return [t for t in flattened_terms(profile.get("keywords")) if fold(str(t)) not in added]


def merge_translations(profile, rows, use):
    """Put the reviewed translations of the field keywords into the profile's keywords. A translation gets the
    weight of the profile's own terms that match its keyword (3 when none does) and is skipped when an own term
    already matches it. The terms added are recorded under field_translations, so they can be replaced later.
    Returns how many were added."""
    record = translation_record(profile)
    previous = {fold(str(t)) for t in record.get("added") or []}
    if not previous and not rows and "field_translations" not in profile:
        return 0
    groups = remove_terms(profile.get("keywords") or {}, previous)
    own = [(float(weight), positions_rx(term)) for weight, items in groups.items() if isinstance(items, list)
           for term in items if isinstance(weight, (int, float))]
    seen = {fold(str(t)) for t in flattened_terms(groups)}
    added = []
    for row in (rows or []) if use else []:
        weights = [w for w, rx in own if rx.search(fold(row.keyword))]
        weight = max(weights) if weights else 3.0
        key = int(weight) if float(weight).is_integer() else weight
        bucket = groups.setdefault(key, [])
        if not isinstance(bucket, list):        # not a plain weight group: leave it alone
            continue
        for term in row.terms:
            term = " ".join(str(term).split())
            folded = fold(term)
            if len(folded) < 3 or folded in seen or any(rx.search(folded) for _w, rx in own):
                continue
            seen.add(folded)
            bucket.append(term)
            added.append(term)
    groups = {k: v for k, v in groups.items() if v}
    profile["keywords"] = groups
    profile["field_translations"] = {"use": bool(use), "added": added}
    return len(added)


class Workspace:
    def __init__(self, root=ROOT):
        self.root = Path(root)
        self.professors = self.root / "Professors"
        self.positions = self.root / "Positions websites"
        self.prof_file = self.professors / "professors_config.yaml"
        self.prof_example = self.professors / "professors_config.example.yaml"
        self.settings_file = self.positions / "settings.yaml"

    # ------------------------------------------------------------------ professors
    def load_professors(self):
        if self.prof_file.is_file():
            return read_yaml(self.prof_file)
        data = read_yaml(self.prof_file, self.prof_example)
        data.update(copy.deepcopy(defaults.NEW_PROFESSOR_SETTINGS))       # what a new user starts with
        return data

    def professor_output(self, data=None):
        data = self.load_professors() if data is None else data
        folder = Path(str(data.get("output_dir") or "output"))
        return folder if folder.is_absolute() else self.professors / folder

    def allowance_supported(self):
        """HOOK for allowance_mode (Chat 05: one_day or full). The app offers the choice only when the professor
        finder knows the setting: in its defaults (config.DEFAULTS) or in professors_config.example.yaml."""
        if "allowance_mode" in getattr(config, "DEFAULTS", {}):
            return True
        try:
            text = self.prof_example.read_text(encoding="utf-8-sig")
        except OSError:
            return False
        return bool(re.search(r"^allowance_mode\s*:", text, re.M))

    def professor_view(self, data):
        people, varied = people_per_country(data)
        profile = data.get("field_profile") if isinstance(data.get("field_profile"), dict) else {}
        workbook = str(profile.get("workbook") or "")
        path = self.professor_output(data) / workbook if workbook else None
        return {"journals": journals_value(data.get("core_journals_only", True)), "people": people, "varied": varied,
                "allowance_mode": allowance_mode_value(data.get("allowance_mode")),
                "field_keywords": [str(k) for k in profile.get("keywords") or []],
                "field_workbook": path if path and path.is_file() else None}

    def save_professors(self, selected, selected_countries, keywords, key, journals="auto", *,
                        change_countries=False, people=None, allowance_mode=None):
        """Save the app's choices. selected (topic ID -> name) None leaves the topics as they are; people None
        leaves the numbers per country group as they are (a new country choice gets the default)."""
        data = self.load_professors()
        original = copy.deepcopy(data)
        if selected is not None:
            old_ids, names, old_groups = config.flatten_topics(data.get("topics"))
            if old_ids != list(selected) or any(selected[tid] != names[tid] for tid in old_ids if tid in selected):
                groups = {}
                for topic_id, name in selected.items():
                    groups.setdefault(old_groups.get(topic_id, field.MANUAL_GROUP), {})[topic_id] = name
                data["topics"] = groups
            weights = data.get("topic_weights")
            if isinstance(weights, dict) and weights:
                kept = {str(tid): spec for tid, spec in weights.items() if str(tid) in selected}
                for topic_id in selected:
                    kept.setdefault(topic_id, {"weight": 1.0, "tier": "manual"})
                if kept != weights:
                    data["topic_weights"] = kept
        if change_countries:
            data["country_groups"] = [{"name": "Selected countries", "countries": list(selected_countries),
                                       "max_per_country": defaults.PEOPLE_PER_COUNTRY if people is None else int(people)}]
        elif people is not None:
            data["country_groups"] = [{**group, "max_per_country": int(people)} if isinstance(group, dict) else group
                                      for group in data.get("country_groups") or []]
        fit_terms = data.get("fit_terms") or {}
        if keywords is not None and flattened_terms(fit_terms) != keywords:
            data["fit_terms"] = save_terms(fit_terms, keywords, "Keywords")
        data["openalex_api_key"] = key
        data["core_journals_only"] = JOURNALS_YAML[journal_choice(journals)]
        if allowance_mode is not None and self.allowance_supported():
            mode = allowance_mode_value(allowance_mode)
            if "allowance_mode" in data or mode != defaults.ALLOWANCE_MODE:
                data["allowance_mode"] = mode
        if data != original or not self.prof_file.is_file():
            update_yaml(self.prof_file, data, template=self.prof_example)

    def build_field(self, keywords, key="", log=print):
        """Keywords -> weighted topics, related keywords and translations (professor_finder.field_expand), and
        the field workbook in the output folder. Nothing is saved in the settings."""
        cfg = config.load(self.prof_file if self.prof_file.is_file() else self.prof_example)
        key = (key or "").strip()
        if key:
            cfg["openalex_api_key"] = key
        opts = fe.settings(cfg)
        http = fe.CappedHttp(cfg["cache_dir"], fe.user_agent(cfg), cache_days=float(cfg.get("cache_days", 30)),
                             min_interval={"www.wikidata.org": 1.0}, log=log, max_cost=opts["max_cost_usd"])
        res = fe.expand(cfg, keywords, http, log, opts)
        stem = f"Field_{date.today():%Y-%m-%d}_{fe.slug(res['keywords'])}"
        res["workbook"] = f"{stem}.xlsx"
        try:
            path = fe.write_excel(res, Path(cfg["output_dir"]) / f"{stem}.xlsx")
            res["workbook"], res["workbook_path"] = path.name, str(path)
        except OSError as exc:
            log(f"Could not write the field workbook ({exc}).")
        res["had_key"] = bool(str(cfg.get("openalex_api_key") or "").strip())
        return res

    def save_field(self, res, topics, translations, journals):
        """Save a new build: the topics kept (weights and tiers), fit themes, the reviewed translations and a
        record of the run, through field_expand.apply_to_config (it keeps a copy of the old file, keys left out).
        Then the earlier or hand-picked topics that were kept, the journals choice and which translations were
        looked at. Returns apply_to_config's summary plus 'positions' (translations put in the PhD profile)."""
        kept = [t for t in topics if t.use]
        if not any(t.section in field.TIERS for t in kept):
            raise ValueError("Tick at least one topic of the new field.")
        if not self.prof_file.is_file():
            update_yaml(self.prof_file, self.load_professors(), template=self.prof_example)
        out_dir = self.professor_output()
        info = fe.apply_to_config(field.filtered_result(res, topics, translations), self.prof_file, out_dir)
        data = read_yaml(self.prof_file)
        groups = data.get("topics") if isinstance(data.get("topics"), dict) else {}
        weights = data.get("topic_weights") if isinstance(data.get("topic_weights"), dict) else {}
        extra = 0
        for t in kept:
            if t.section in field.TIERS or t.id in weights:
                continue
            group = t.group or field.MANUAL_GROUP
            if not isinstance(groups.get(group), dict):
                groups[group] = {tid: "" for tid in groups.get(group) or []} if isinstance(groups.get(group), list) else {}
            groups[group][t.id] = t.name
            weights[t.id] = {"weight": 1.0, "tier": "manual"}
            extra += 1
        data["topics"], data["topic_weights"] = groups, weights
        profile = dict(data.get("field_profile") or {})
        if translations is not None:
            profile["translations_checked"] = field.checked_map(translations)
            profile["translations_status"] = ("checked" if translations and not field.to_check(translations)
                                              else "check")
        profile["kept_from_before"] = extra
        data["field_profile"] = profile
        data["core_journals_only"] = JOURNALS_YAML[journal_choice(journals)]
        update_yaml(self.prof_file, data)
        info["kept_from_before"] = extra
        info["positions"] = self.sync_positions_translations(field.translations_from_config(data))
        return info

    def save_translations(self, rows):
        """Save edited translations without a new build (and put them in the PhD profile)."""
        if not self.prof_file.is_file():
            update_yaml(self.prof_file, self.load_professors(), template=self.prof_example)
        data = read_yaml(self.prof_file)
        profile = dict(data.get("field_profile") or {})
        profile["translations"] = field.translation_map(rows)
        profile["translations_checked"] = field.checked_map(rows)
        profile["translations_status"] = "checked" if rows and not field.to_check(rows) else "check"
        data["field_profile"] = profile
        update_yaml(self.prof_file, data)
        return self.sync_positions_translations(rows)

    def saved_translations(self):
        return field.translations_from_config(self.load_professors())

    def institution_terms(self, selected_countries, rows=None, keywords=None):
        """Search terms for the institution search: the field keywords, then their first translation in the
        languages of the chosen countries."""
        data = self.load_professors()
        if keywords is None:
            keywords = self.professor_view(data)["field_keywords"]
        if rows is None:
            rows = field.translations_from_config(data)
        return field.terms_for_countries(keywords, rows, selected_countries)

    def search_institutions(self, cfg, selected_countries, words, rows, local_terms, name="", key="", log=print):
        """The institution search, with each country's own languages: countries that share languages are searched
        together with your terms plus the first translation of each field keyword in those languages. The parts
        share the automatic-search budget and end up in one workbook."""
        from professor_finder.institutions import build
        rows = list(rows or []) if local_terms else []
        have = {r.lang for r in rows if r.terms}
        groups = {}
        for cc in selected_countries:
            groups.setdefault(tuple(lang for lang in field.country_languages([cc]) if lang in have), []).append(cc)
        options = dict(cfg.get("institution_search") or {})
        budget = max(0, int(options.get("max_queries", 12)))
        paths = []
        for _languages, members in groups.items():
            part = {**cfg, "institution_search": {**options, "max_queries": budget}}
            terms_here = field.terms_for_countries(words, rows, members)
            if len(groups) > 1:
                log(f"{', '.join(members)}: searching {', '.join(terms_here)}")
            path = build(part, members, terms_here, name, key, log)
            paths.append(path)
            budget = max(0, budget - queries_used(path))
        if len(paths) == 1:
            return paths[0]
        return merge_workbooks(paths, Path(paths[-1]).with_name(f"Institutions_{datetime.now():%Y%m%d_%H%M%S}.xlsx"))

    def last_run_usage(self):
        path = self.professor_output() / "run_log.txt"
        try:
            with path.open("rb") as file:
                file.seek(0, 2)
                file.seek(max(0, file.tell() - 2_000_000))
                text = file.read().decode("utf-8", "replace")
        except OSError:
            return None
        return parse_usage(text)

    # ------------------------------------------------------------------ positions
    def load_positions(self):
        settings = read_yaml(self.settings_file, self.positions / "settings.example.yaml")
        target = self.positions / (settings.get("profile") or "profiles/my_field.yaml")
        template = self.positions / "profiles/_template.yaml"
        profile = read_yaml(target, template)
        if not target.is_file():
            profile.update(name="", keywords={}, negative_keywords={}, search_queries=[], min_score=4)
        return settings, target, profile

    def _backup_profile(self, target, settings):
        folder = Path(str(settings.get("output_dir") or "output"))
        folder = folder if folder.is_absolute() else self.positions / folder
        folder.mkdir(parents=True, exist_ok=True)
        backup = folder / f"{target.stem}_{datetime.now():%Y-%m-%d_%H%M%S}.yaml.bak"
        shutil.copyfile(target, backup)
        return backup

    def save_positions(self, name, keywords, scope, translations=None, use_translations=None):
        """Save the position search. keywords are the user's own terms; the reviewed translations of the field
        keywords (from the professor settings unless given) are added to them unless use_translations is off."""
        settings, target, profile = self.load_positions()
        original_settings, original_profile = copy.deepcopy(settings), copy.deepcopy(profile)
        existed = target.is_file()
        target = target.resolve()
        position_directory = self.positions.resolve()
        if not target.is_relative_to(position_directory / "profiles") or target.name == "_template.yaml":
            existed = False
            target = position_directory / "profiles/app_profile.yaml"
            if target.exists():
                with tempfile.NamedTemporaryFile(dir=target.parent, prefix="app_profile_", suffix=".yaml",
                                                 delete=False) as file:
                    target = Path(file.name)
        record = translation_record(profile)
        groups = remove_terms(profile.get("keywords") or {}, {fold(str(t)) for t in record.get("added") or []})
        if flattened_terms(groups) != keywords:
            groups = save_terms(groups, keywords, 4)
            clean = [term.replace("*", "").replace("?", "").strip() for term in keywords]
            profile["search_queries"] = [f"PhD {term}" for term in clean if term][:8]
        profile["keywords"] = groups
        if "field_translations" in profile:
            profile["field_translations"] = {**record, "added": []}
        use = record.get("use", True) if use_translations is None else bool(use_translations)
        merge_translations(profile, self.saved_translations() if translations is None else translations, use)
        if profile.get("field_translations") == {"use": True, "added": []} and "field_translations" not in original_profile:
            profile.pop("field_translations")
        profile["name"] = name or "My field"
        settings["country_scope"] = scope
        settings["profile"] = target.relative_to(position_directory).as_posix()
        if profile != original_profile or not existed:
            if existed and profile.get("keywords") != original_profile.get("keywords"):
                self._backup_profile(target, settings)
            update_yaml(target, profile, template=self.positions / "profiles/_template.yaml")
        if settings != original_settings or not self.settings_file.is_file():
            update_yaml(self.settings_file, settings, template=self.positions / "settings.example.yaml")

    def sync_positions_translations(self, rows):
        """Put the reviewed translations into the PhD position profile when one exists. Returns how many terms it
        holds now (None when there is no profile yet: the next save on the PhD positions page adds them)."""
        if not self.settings_file.is_file():
            return None
        settings, target, profile = self.load_positions()
        if not target.is_file() or target.name == "_template.yaml":
            return None
        before = copy.deepcopy(profile)
        count = merge_translations(profile, rows, translation_record(profile).get("use", True))
        if profile.get("field_translations") == {"use": True, "added": []} and "field_translations" not in before:
            profile.pop("field_translations")
        if profile != before:
            if profile.get("keywords") != before.get("keywords"):
                self._backup_profile(target, settings)
            update_yaml(target, profile)
        return count

    # ------------------------------------------------------------------ files and runs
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

    def run(self, action, log, config_file=None, extra=()):
        """Run a professor search (quick or professors) or a PhD position command; returns the workbook it wrote.
        config: another professors_config file (tests and HQ checks); extra: more command-line options."""
        if action in ("quick", "professors"):
            folder, args = self.professors, ["professor_finder", "run"]
            if action == "quick":
                args.append("--quick")
            if config_file:
                args += ["--config", str(config_file)]
            args += list(extra)
            keys = self._keys(config_file)
        elif action in ("positions", "registry"):
            folder, args = self.positions, ["position_scraper", "run" if action == "positions" else "registry"]
            keys = []
        else:
            raise ValueError(f"Unknown action: {action}")
        status, lines = self._python(args, log, folder, keys)
        result = None
        for line in lines:
            if re.match(r"\d\d:\d\d:\d\d (?:Done: |Registry -> )", line) and " -> " in line:
                path = folder / line.split(" -> ", 1)[1]
                if path.is_file() and path.suffix.lower() == ".xlsx":
                    result = path
        if status or not result:
            raise ValueError("The search did not create a workbook. See the activity log for details.")
        return result

    def _keys(self, config_file=None):
        """The OpenAlex key (and the search key) to hide in the activity log."""
        try:
            data = read_yaml(Path(config_file)) if config_file else self.load_professors()
        except (OSError, ValueError, yaml.YAMLError):
            data = {}
        return [k for k in (data.get("openalex_api_key"), os.getenv("OPENALEX_API_KEY"),
                            (data.get("search_api") or {}).get("api_key") if isinstance(data.get("search_api"), dict)
                            else None) if k]

    def _python(self, args, log, folder=None, keys=()):
        """Run python -m <args> in folder (Professors by default); every line goes to log with keys hidden.
        Returns (exit status, lines)."""
        executable = Path(sys.executable)
        if executable.name.lower() == "pythonw.exe":
            executable = executable.with_name("python.exe")
        lines = []
        with subprocess.Popen([str(executable), "-X", "utf8", "-u", "-m", *args], cwd=folder or self.professors,
                              stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, encoding="utf-8",
                              errors="replace", creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)) as process:
            for line in process.stdout:
                line = line.rstrip()
                for key in keys:
                    if key:
                        line = line.replace(str(key), "[key hidden]")
                lines.append(line)
                log(line)
            status = process.wait()
        return status, lines

    def run_professors(self, action, log):
        """A professor run, then what the app shows afterwards: people per country and the allowance used."""
        path = self.run(action, log)
        return {"path": path, "summary": results_summary(path), "usage": self.last_run_usage()}

    # ------------------------------------------------------------------ complete the list
    def finder_settings(self, config_file=None):
        """The professor finder's settings as it reads them (defaults filled in, folders resolved)."""
        path = Path(config_file) if config_file else (self.prof_file if self.prof_file.is_file() else self.prof_example)
        return config.load(path)

    def _args(self, config_file):
        return ["--config", str(config_file)] if config_file else []

    def search_categories(self):
        return coverage.settings(self.finder_settings())["search_categories"]

    def save_search_categories(self, categories):
        """Remember the tick boxes (coverage.search_categories); written only when they change."""
        chosen = coverage.categories(categories)
        if not self.prof_file.is_file() or chosen == self.search_categories():
            return False
        data = read_yaml(self.prof_file)
        block = dict(data.get("coverage") or {}) if isinstance(data.get("coverage"), dict) else {}
        block["search_categories"] = chosen
        data["coverage"] = block
        return update_yaml(self.prof_file, data)

    def build_institution_list(self, log, config_file=None):
        """The institution database for the chosen countries (build_institution_db.bat). Returns the share of the
        free daily allowance it used, its workbook and whether OpenAlex stopped it."""
        from professor_finder import institution_db
        cfg = self.finder_settings(config_file)
        raw = read_yaml(Path(config_file)) if config_file else self.load_professors()
        known = set(institution_db.settings(cfg)["countries"])
        chosen = [c for c in explicit_countries(raw) if c in known]
        args = ["professor_finder.institution_db", *self._args(config_file)]
        if chosen:
            args += ["--countries", ",".join(chosen)]
        status, lines = self._python(args, log, keys=self._keys(config_file))
        text = "\n".join(lines)
        costs = [float(m.group(2)) / 100 for m in DB_COST_RX.finditer(text)]
        books = [DB_WORKBOOK_RX.search(line) for line in lines]
        books = [m.group(1).strip() for m in books if m]
        if status:
            raise ValueError("The institution list was not built. See the activity log, then run it again.")
        # the works in the field's core topics decide which institutions are active in it (coverage sheets)
        core = ["professor_finder", "core-works", *self._args(config_file)]
        if chosen:
            core += ["--countries", ",".join(chosen)]
        status2, lines2 = self._python(core, log, keys=self._keys(config_file))
        text2 = "\n".join(lines2)
        costs += [float(m.group(2)) / 100 for m in DB_COST_RX.finditer(text2)]
        if status2:
            log("Core-topic works were not counted; the coverage sheets use all field topics for now.")
        return {"share": sum(costs) if costs else None, "workbook": Path(books[-1]) if books else None,
                "stopped": any(w in t for t in (text, text2) for w in ("Stopped at", "OpenAlex stopped")),
                "countries": chosen}

    def newest_professor_workbook(self, config_file=None):
        out = Path(self.finder_settings(config_file)["output_dir"])
        files = [p for p in out.glob("Professors_*.xlsx") if not p.name.startswith("~$")]
        return max(files, key=lambda p: p.stat().st_mtime) if files else None

    def below_target(self, categories, config_file=None):
        """IDs of the institutions below target in the chosen categories, from the newest workbook's coverage
        sheets, at most as many per country as the website step reads on its own (web_complement)."""
        from openpyxl import load_workbook
        path = self.newest_professor_workbook(config_file)
        if path is None:
            return None
        web = self.finder_settings(config_file).get("web_complement") or {}
        caps = {True: int(web.get("institutions_per_country", 40) or 0),
                False: int(web.get("institutes_per_country", 40) or 0)}
        wanted = set(coverage.categories(categories))
        out, per = [], Counter()
        book = load_workbook(path, read_only=True, data_only=True)
        try:
            sheets = [t for t in (coverage.UNI_SHEET, coverage.INST_SHEET) if t in book.sheetnames]
            if not sheets:
                return None
            for title in sheets:
                rows = book[title].iter_rows(values_only=True)
                head = [str(h or "").strip() for h in next(rows, ())]
                col = {h: i for i, h in enumerate(head)}
                for row in rows:
                    cat = CATEGORY_OF_SHEET.get(str(row[col["Category"]] or ""))
                    if cat not in wanted or row[col["Status"]] == "reached" or not row[col["ID"]]:
                        continue
                    uni = cat == "university"
                    group = (row[col["Country"]], uni)
                    if caps[uni] and per[group] >= caps[uni]:
                        continue
                    per[group] += 1
                    out.append(str(row[col["ID"]]))
        finally:
            book.close()
        return out

    def search_websites(self, categories, log, config_file=None):
        """The website step (find_on_websites.bat, choice 1) for the institutions below target. With every kind of
        institution ticked it chooses them itself; otherwise only those of the ticked kinds are read."""
        cats = coverage.categories(categories)
        if not cats:
            raise ValueError("Tick at least one kind of institution: universities, research institutes or hospitals.")
        cfg = self.finder_settings(config_file)
        if coverage.newest_finder_output(Path(cfg["output_dir"])) is None:
            raise ValueError("Find professors first: the website search completes the finder's list.")
        base = ["professor_finder.web_find", *self._args(config_file)]
        # always the institutions active in the field and below target, from the coverage sheets (so the website
        # step reads the same institutions the targets count)
        ids = self.below_target(cats, config_file)
        if ids is None:
            self.update_coverage(log, config_file)
            ids = self.below_target(cats, config_file) or []
        if not ids:
            log("Every institution of the ticked kinds reached its target, or none is below it: nothing to read.")
            return {"workbook": None, "runs": 0}
        parts, part = [], []
        for i in ids:
            if part and len("; ".join(part + [i])) > MAX_ARGUMENT_CHARS:
                parts.append(part)
                part = []
            part.append(i)
        parts.append(part)
        runs = [base + ["--institutions", "; ".join(p)] + (["--tag", f"part{n}"] if len(parts) > 1 else [])
                for n, p in enumerate(parts, 1)]
        log(f"Website search for {len(ids)} institutions below target ({', '.join(cats)})")
        books = []
        for args in runs:
            status, lines = self._python(args, log, keys=self._keys(config_file))
            done = [m.group(1).strip() for m in map(DONE_LINE_RX.match, lines) if m]
            if status or not done:
                raise ValueError("The website search did not finish. See the activity log; run it again to continue "
                                 "(pages already read are kept for a week).")
            books.append(Path(done[-1]))
        return {"workbook": books[-1], "runs": len(books)}

    def _web_step(self, args, log, config_file=None, what="The website step"):
        status, lines = self._python(["professor_finder.web_find", *self._args(config_file), *args], log,
                                     keys=self._keys(config_file))
        done = [m.group(1).strip() for m in map(DONE_LINE_RX.match, lines) if m]
        if status or not done:
            raise ValueError(f"{what} did not finish. See the activity log.")
        return {"workbook": Path(done[-1])}

    def read_worklist(self, log, config_file=None):
        """Read the pages pasted (and the files saved) in the newest worklist (find_on_websites.bat, choice 2)."""
        path = self.worklist_path(config_file)
        if path is None:
            raise ValueError("No worklist yet: choose Find professors first.")
        return self._web_step(["--from-worklist", str(path)], log, config_file, "Reading the pasted pages")

    def saved_pages_supported(self):
        """Whether this version of the website step reads pages saved in the browser (--from-saved)."""
        import professor_finder
        for folder in (self.professors / "professor_finder", Path(professor_finder.__file__).resolve().parent):
            try:
                return "--from-saved" in (folder / "web_find.py").read_text(encoding="utf-8")
            except OSError:
                continue
        return False

    def read_saved_pages(self, files, institution, log, config_file=None):
        """Read web pages saved in the browser (Ctrl+S), one run per file; no request is made to any site."""
        if not self.saved_pages_supported():
            raise ValueError("This version of the website step cannot read saved pages.")
        books = []
        for f in files:
            args = ["--from-saved", str(f)] + (["--institution", institution] if institution else [])
            books.append(self._web_step(args, log, config_file, "Reading the saved page")["workbook"])
        return {"workbook": books[-1] if books else None}

    def update_coverage(self, log, config_file=None):
        """Rebuild the newest professor workbook with the coverage sheets and every website result of the field."""
        status, lines = self._python(["professor_finder", "coverage", *self._args(config_file)], log,
                                     keys=self._keys(config_file))
        done = [m.group(1).strip() for m in map(DONE_LINE_RX.match, lines) if m]
        if status or not done:
            raise ValueError("The coverage sheets could not be updated. See the activity log.")
        path = Path(done[-1])
        return {"path": path, "summary": results_summary(path)}

    def worklist_path(self, config_file=None):
        """The worklist of the newest professor list (Worklist_<date>.xlsx, written with the coverage sheets)."""
        js = coverage.newest_finder_output(Path(self.finder_settings(config_file)["output_dir"]))
        if js is None:
            return None
        path = coverage.worklist_path(js)
        return path if path.exists() else None

    def worklist_view(self, config_file=None):
        """The institutions shown in the worklist now, with the counters per country ("20 of 54")."""
        path = self.worklist_path(config_file)
        return coverage.worklist_view(path) if path else None

    def next_worklist(self, step=1, config_file=None):
        """Show the next 20 institutions below target of every country (step 0: back to the first 20)."""
        path = self.worklist_path(config_file)
        if path is None:
            raise ValueError("No worklist yet: choose Find professors first.")
        size = coverage.settings(self.finder_settings(config_file))["worklist_size"]
        coverage.page_worklist(path, step, size)
        return coverage.worklist_view(path)

    def open_worklist(self, config_file=None):
        """The newest worklist, set to open on its sheet 'Worklist (your turn)'."""
        from openpyxl import load_workbook
        path = self.worklist_path(config_file)
        if path is None:
            return None
        try:
            book = load_workbook(path)
            if WORKLIST_SHEET in book.sheetnames and book.active.title != WORKLIST_SHEET:
                for sheet in book.worksheets:          # one selected tab only, or Excel groups the sheets
                    sheet.sheet_view.tabSelected = sheet.title == WORKLIST_SHEET
                book.active = book.sheetnames.index(WORKLIST_SHEET)
                book.save(path)
            book.close()
        except Exception:                               # open in Excel already: it opens where it was
            pass
        return path

    def do_everything(self, keywords, key, journals, categories, log, note=print, config_file=None):
        """Build my field (when keywords are given) -> find professors -> institution list -> institution websites
        -> coverage sheets -> the worklist. Each step can also run alone; a step that stops at the daily allowance
        keeps what it found, and the next steps go on with it."""
        done = {"steps": []}

        def step(n, title):
            note(f"Step {n} of 5: {title}…")
            log(f"=== Step {n} of 5: {title} ===")
        try:
            if keywords:
                step(1, "building your field")
                res = self.build_field(keywords, key, log)
                if res.get("stopped") or not res.get("core"):
                    raise ValueError("Your field could not be built from these keywords. " + field.build_summary(res))
                topics = field.topics_from_result(res, field.saved_topics(self.load_professors()))
                choice, _advice = field.journals_advice(res)
                if choice and journals not in ("auto", choice):
                    journals = choice
                self.save_field(res, topics, field.translations_from_result(res), journals)
                done["field"] = res
                done["steps"].append("field")
            step(2, "finding professors")
            done["professors"] = self.run("professors", log, config_file)
            done["usage"] = self.last_run_usage()
            done["steps"].append("professors")
            step(3, "building the institution list")
            done["institutions"] = self.build_institution_list(log, config_file)
            done["steps"].append("institutions")
            step(4, "reading institution websites")
            done["websites"] = self.search_websites(categories, log, config_file)
            done["steps"].append("websites")
            step(5, "updating the coverage sheets")
            done["coverage"] = self.update_coverage(log, config_file)
            done["steps"].append("coverage")
        except ValueError as exc:
            names = {"field": "Build my field", "professors": "Find professors", "institutions": "Build institution list",
                     "websites": "Search institution websites", "coverage": "Update the coverage sheets"}
            order = ["field", "professors", "institutions", "websites", "coverage"]
            todo = [o for o in order if o not in done["steps"] and (o != "field" or keywords)]
            raise ValueError(f"{exc} Stopped before '{names[todo[0]]}'" + (f"; done: {', '.join(names[d] for d in done['steps'])}"
                                                                          if done["steps"] else "")
                             + ". What is done is saved; run the rest with its own button.") from exc
        done["worklist"] = self.open_worklist(config_file)
        return done
