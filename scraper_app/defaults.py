"""Settings a new user starts with. Shared by the app and Setup (_tools/setup_project.py)."""

# People per country on the main sheet "Professors" (max_per_country); the next band goes to "More candidates".
PEOPLE_PER_COUNTRY = 300
# core_journals_only for new settings: "auto" decides per country (all journals where the field's work is
# mostly outside core journals, as in history).
JOURNALS = "auto"
# allowance_mode, when the professor finder has it: one_day fits a Europe-wide run into one free day.
ALLOWANCE_MODE = "one_day"
ALLOWANCE_MODES = ("one_day", "full")
# Free OpenAlex allowance per day in US dollars (help.openalex.org, checked 1 Dec 2026): $1 with a free key,
# $0.10 without. Nothing is charged: a request beyond the allowance is refused.
DAILY_ALLOWANCE_USD = 1.0
DAILY_ALLOWANCE_NO_KEY_USD = 0.10

NEW_PROFESSOR_SETTINGS = {"core_journals_only": JOURNALS}
