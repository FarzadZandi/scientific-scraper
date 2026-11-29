"""Wikidata lookups by ORCID and OpenAlex ID: LinkedIn (P6634), Google Scholar (P1960), website (P856)."""
from __future__ import annotations

from .http import Http

ENDPOINT = "https://query.wikidata.org/sparql"


class Wikidata:
    def __init__(self, http: Http):
        self.http = http

    def _query(self, sparql: str):
        data = self.http.get_json(ENDPOINT, params={"format": "json", "query": sparql},
                                  headers={"Accept": "application/sparql-results+json"},
                                  max_age_days=60)
        return ((data or {}).get("results") or {}).get("bindings") or []

    def lookup(self, orcids: list[str], openalex_ids: list[str]) -> dict[str, dict]:
        """Return {key: {...}} where key is an ORCID or an OpenAlex author ID."""
        out: dict[str, dict] = {}
        for chunk in _chunks(sorted(set(o for o in orcids if o)), 150):
            values = " ".join(f'"{o}"' for o in chunk)
            q = ("SELECT ?key ?item ?li ?gs ?web WHERE { VALUES ?key { " + values + " } "
                 "?item wdt:P496 ?key . OPTIONAL { ?item wdt:P6634 ?li } "
                 "OPTIONAL { ?item wdt:P1960 ?gs } OPTIONAL { ?item wdt:P856 ?web } }")
            _merge(out, self._query(q))
        for chunk in _chunks(sorted(set(a for a in openalex_ids if a)), 150):
            values = " ".join(f'"{a}"' for a in chunk)
            q = ("SELECT ?key ?item ?li ?gs ?web WHERE { VALUES ?key { " + values + " } "
                 "?item wdt:P10283 ?key . OPTIONAL { ?item wdt:P6634 ?li } "
                 "OPTIONAL { ?item wdt:P1960 ?gs } OPTIONAL { ?item wdt:P856 ?web } }")
            _merge(out, self._query(q))
        return out


def _merge(out, rows):
    for b in rows:
        key = b.get("key", {}).get("value")
        if not key:
            continue
        rec = out.setdefault(key, {"item": "", "linkedin": "", "scholar": "", "website": ""})
        rec["item"] = rec["item"] or b.get("item", {}).get("value", "")
        li = b.get("li", {}).get("value", "")
        if li and not rec["linkedin"]:
            rec["linkedin"] = "https://www.linkedin.com/in/" + li.strip("/")
        gs = b.get("gs", {}).get("value", "")
        if gs and not rec["scholar"]:
            rec["scholar"] = "https://scholar.google.com/citations?user=" + gs
        web = b.get("web", {}).get("value", "")
        if web and not rec["website"]:
            rec["website"] = web


def _chunks(seq, n):
    seq = list(seq)
    for i in range(0, len(seq), n):
        yield seq[i:i + n]
