"""Data model shared by all adapters."""
from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date


@dataclass
class Position:
    source_id: str
    source_name: str
    title: str
    url: str
    employer: str = ""
    country: str = ""            # country name as given by the site, normalized later
    city: str = ""
    posted: date | None = None
    deadline: date | None = None
    description: str = ""        # snippet or full text (plain text)
    site_type: str = ""          # position type as the site labels it
    site_fields: str = ""        # research fields as the site labels them
    languages_required: str = ""  # structured language requirements (EURAXESS)
    extra: dict = field(default_factory=dict)

    # computed by the profile
    position_type: str = ""
    score: float = 0.0
    matched: list = field(default_factory=list)
    flags: list = field(default_factory=list)
    ad_language: str = ""
    also_on: list = field(default_factory=list)
    is_new: bool = False
    first_seen: str = ""

    @property
    def days_left(self) -> int | None:
        if not self.deadline:
            return None
        return (self.deadline - date.today()).days

    def text(self) -> str:
        return " \n".join([self.title, self.employer, self.site_type, self.site_fields, self.description])
