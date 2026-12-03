"""Job lists published as plain XML (not RSS): one element per job, field names set in sources.yaml.

Examples: the Helmholtz Association's job export (all Helmholtz centres in one file) and Personio career
feeds ({company}.jobs.personio.de/xml). params:
  feeds:        list of URLs (or {url, employer, country} entries)
  record:       element name of one job, e.g. job or position
  fields:       our field -> element path; "a|b" tries a, then b; "a/b" is a child element;
                fields: title, url, employer, city, country, deadline, posted, description, site_type, id
  url_template: build the link from fields, e.g. "https://x.jobs.personio.de/job/{id}" (used when url is empty)
A feed entry may carry its own record, fields and url_template (two export formats in one source).
"""
from __future__ import annotations

import re
import xml.etree.ElementTree as ET

from ..http import Blocked
from ..jsonld import html_to_text
from ..profile import parse_date
from .base import Adapter


def _strip_ns(root):
    for el in root.iter():
        if isinstance(el.tag, str) and "}" in el.tag:
            el.tag = el.tag.split("}", 1)[1]
    return root


def _value(el, spec: str) -> str:
    for alt in (spec or "").split("|"):
        node = el.find(alt.strip()) if alt.strip() else None
        if node is not None:
            text = "".join(node.itertext()).strip()
            if text:
                return text
    return ""


class XmlJobs(Adapter):
    kind = "xml_jobs"

    def _feeds(self):
        for f in self.params.get("feeds") or [self.source["url"]]:
            yield (f, {}) if isinstance(f, str) else (f["url"], f)

    def fetch(self):
        out = []
        self.feed_status = {}
        for url, extra in self._feeds():
            rec_tag = extra.get("record") or self.params.get("record", "job")
            fields = extra.get("fields") or self.params.get("fields") or {}
            url_template = extra.get("url_template") or self.params.get("url_template")
            try:
                status, text, _ = self.http.get(url, max_age_hours=8)
            except Blocked as exc:
                self.feed_status[url] = "blocked"
                self.log(f"  {self.sname}: {exc}")
                continue
            except Exception as exc:  # one feed failing must not stop the others
                self.feed_status[url] = f"error: {exc.__class__.__name__}"
                continue
            if status != 200:
                self.feed_status[url] = f"HTTP {status}"
                continue
            try:
                root = _strip_ns(ET.fromstring(re.sub(r"^﻿", "", text).encode("utf-8")))
            except ET.ParseError as exc:
                self.feed_status[url] = f"not XML ({exc.msg})"
                continue
            records = root.iter(rec_tag)
            n = 0
            for el in records:
                v = {k: _value(el, spec) for k, spec in fields.items()}
                link = v.get("url") or ""
                if not link and url_template:
                    try:
                        link = url_template.format(**v)
                    except (KeyError, IndexError):
                        link = ""
                title = html_to_text(v.get("title", ""), 300)
                if not title or not link:
                    continue
                n += 1
                out.append(self.pos(
                    title=title, url=link.strip(),
                    employer=v.get("employer") or extra.get("employer") or self.params.get("employer", ""),
                    city=v.get("city", ""),
                    country=v.get("country") or extra.get("country") or self.source.get("country_name", ""),
                    deadline=parse_date(v.get("deadline", "")[:10]) if v.get("deadline") else None,
                    posted=parse_date(v.get("posted", "")[:10]) if v.get("posted") else None,
                    description=html_to_text(v.get("description", "")),
                    site_type=v.get("site_type", "")))
            self.feed_status[url] = f"ok ({n} items)"
        return out
