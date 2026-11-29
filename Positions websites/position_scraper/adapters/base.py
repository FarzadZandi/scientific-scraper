"""Adapter base class."""
from __future__ import annotations

import re

from ..http import Http
from ..models import Position
from ..profile import TYPE_TITLE, Profile, fold


class Adapter:
    kind = "base"

    def __init__(self, source: dict, http: Http, profile: Profile, settings: dict, log=print):
        self.source = source
        self.params = source.get("params") or {}
        self.http = http
        self.profile = profile
        self.settings = settings
        self.log = log
        self.sid = source["id"]
        self.sname = source.get("name", self.sid)

    def fetch(self) -> list[Position]:
        raise NotImplementedError

    # helpers -----------------------------------------------------------
    def pos(self, **kw) -> Position:
        return Position(source_id=self.sid, source_name=self.sname, **kw)

    def looks_relevant(self, text: str, need_type: bool = True) -> bool:
        """Cheap pre-filter before fetching a detail page: PhD-type words and any field term."""
        t = fold(text.replace("-", " ").replace("_", " "))
        type_ok = any(re.search(x, t) for _, pats in TYPE_TITLE[:2] for x in pats) or \
            bool(re.search(r"\bpromotion\b", t))
        field_ok = any(rx.search(t) for _, _, rx in self.profile.terms)
        return field_ok and (type_ok or not need_type)

    @property
    def max_details(self) -> int:
        return int(self.params.get("max_details", self.settings.get("max_details_per_source", 60)))
