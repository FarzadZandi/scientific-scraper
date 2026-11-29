"""Professor finder: field-specific researchers by country and institution, with contact links.

Data sources (all open and free to query):
  - OpenAlex (works, authors, institutions, topics)  https://openalex.org
  - ORCID public API (self-declared role, department, LinkedIn and other links)
  - Wikidata (LinkedIn ID, Google Scholar ID, website)
  - Optional web search API (Brave or Serper) to look up LinkedIn profile URLs

LinkedIn itself is never fetched or scraped. When no verified profile URL is known,
the workbook carries a one-click LinkedIn search link instead.
"""

__version__ = "1.0.0"
