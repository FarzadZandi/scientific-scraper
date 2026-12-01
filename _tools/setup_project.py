"""Create local settings for both tools from the field selected in Setup.bat."""
import argparse
import re
import sys
from pathlib import Path

import yaml

ROOT = Path(__file__).resolve().parents[1]
for folder in (ROOT, ROOT / "Professors"):
    if str(folder) not in sys.path:
        sys.path.insert(0, str(folder))

from professor_finder.field_expand import replace_blocks  # noqa: E402
from scraper_app import defaults  # noqa: E402


def split_terms(value):
    return list(dict.fromkeys(term.strip() for term in value.split(",") if term.strip()))


def create_config(template, target, updates):
    """Copy the template with the updates. Only the updated keys are rewritten, so its comments stay."""
    if target.exists():
        return False
    text = template.read_text(encoding="utf-8-sig").replace("\r\n", "\n")
    expected = {**(yaml.safe_load(text) or {}), **updates}
    new = replace_blocks(text, updates) if updates else text
    try:
        same = yaml.safe_load(new) == expected
    except yaml.YAMLError:
        same = False
    if not same:
        new = yaml.safe_dump(expected, sort_keys=False, allow_unicode=True)
    target.parent.mkdir(parents=True, exist_ok=True)
    with target.open("x", encoding="utf-8") as file:
        file.write(new)
    return True


def configure(root, name, terms, topic_ids, countries):
    professors = root / "Professors"
    positions = root / "Positions websites"
    profile = positions / "profiles/my_field.yaml"
    config = professors / "professors_config.yaml"
    settings = positions / "settings.yaml"
    updates = {"topics": topic_ids, "fit_terms": {name: {"weight": 3, "terms": terms}},
               **defaults.NEW_PROFESSOR_SETTINGS}
    if countries:
        updates["country_groups"] = [{"name": "My countries", "countries": countries,
                                      "max_per_country": defaults.PEOPLE_PER_COUNTRY}]
    created = []
    if create_config(professors / "professors_config.example.yaml", config, updates):
        created.append(config)
    if not settings.exists():
        if create_config(positions / "profiles/_template.yaml", profile, {
            "name": name,
            "keywords": {4: terms},
            "negative_keywords": {},
            "search_queries": ["PhD " + term.replace("*", "").replace("?", "") for term in terms[:8]],
            "min_score": 4,
        }):
            created.append(profile)
        if create_config(positions / "settings.example.yaml", settings, {}):
            created.append(settings)
    return created


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--non-interactive", action="store_true")
    parser.add_argument("--field")
    parser.add_argument("--keywords")
    parser.add_argument("--topics", default="")
    parser.add_argument("--countries", default="")
    args = parser.parse_args()
    if all((ROOT / filename).exists() for filename in (
        "Professors/professors_config.yaml", "Positions websites/settings.yaml"
    )):
        print("Both tools already have settings. Open the app (double-click Setup.bat) to change your field.")
        return
    if not args.non_interactive:
        print("Set up a research field for the professor finder and PhD position scraper.")
        print("Add specific terms. Include translations where useful, such as a German subject name.")
        args.field = args.field or input("Research field: ").strip()
        args.keywords = args.keywords or input("Research keywords, separated by commas: ")
        args.topics = args.topics or input("OpenAlex topic IDs, or Enter to build them in the app from your keywords: ")
        args.countries = args.countries or input("Professor country codes, or Enter for Europe: ")
    terms = split_terms(args.keywords or "")
    topics = split_terms(args.topics.upper())
    countries = split_terms(args.countries.upper())
    if not args.field or not terms:
        parser.error("Enter a field and at least one keyword.")
    if any(not re.fullmatch(r"T\d+", topic) for topic in topics):
        parser.error("Enter comma-separated OpenAlex topic IDs like T12345.")
    if any(not re.fullmatch(r"[A-Z]{2}", country) for country in countries):
        parser.error("Enter comma-separated two-letter country codes like DE,NO,GB.")
    for path in configure(ROOT, args.field, terms, topics, countries):
        print(f"Created {path.relative_to(ROOT)}")
    if not topics:
        print("Next: double-click Setup.bat to open the app. Under Professors, type your keywords in "
              "\"Describe your field\" and choose Build my field (or double-click Professors\\expand_field.bat).")
    print("In the app, Do everything builds your field, finds professors, builds the institution list, reads the "
          "institution websites and opens your worklist. Quick run tests a few countries first.")
    print("Run Positions websites\\run_positions.bat, or use the PhD positions page of the app, to find PhD ads.")
    print("See README.md for the free OpenAlex key and the scoring settings.")


if __name__ == "__main__":
    main()
