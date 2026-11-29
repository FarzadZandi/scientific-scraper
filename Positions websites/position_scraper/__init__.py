"""PhD position scraper for European job sites, driven by a field profile.

Sites are listed in sources.yaml (one entry each, with the adapter that reads it).
A profile (profiles/*.yaml) decides which ads are relevant and which warnings to show,
so other people can reuse the scraper by writing their own profile.
"""

__version__ = "1.0.0"
