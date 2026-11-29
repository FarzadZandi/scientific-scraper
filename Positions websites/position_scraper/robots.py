"""robots.txt with Google semantics: most specific (longest) matching rule wins, * and $ wildcards."""
from __future__ import annotations

import re
from urllib.parse import urlsplit


class Robots:
    def __init__(self, text: str | None):
        self.groups: list[tuple[list[str], list[tuple[bool, str]]]] = []
        self.sitemaps: list[str] = []
        self.crawl_delay: dict[str, float] = {}
        if text:
            self._parse(text)

    def _parse(self, text: str):
        agents: list[str] = []
        rules: list[tuple[bool, str]] = []
        last_was_rule = False
        for raw in text.splitlines():
            line = raw.split("#", 1)[0].strip()
            if not line or ":" not in line:
                continue
            key, _, value = line.partition(":")
            key, value = key.strip().lower(), value.strip()
            if key == "user-agent":
                if last_was_rule:
                    self.groups.append((agents, rules))
                    agents, rules = [], []
                agents.append(value.lower())
                last_was_rule = False
            elif key in ("allow", "disallow"):
                if agents:
                    if value or key == "allow":
                        rules.append((key == "allow", value))
                    last_was_rule = True
            elif key == "crawl-delay":
                try:
                    for a in agents:
                        self.crawl_delay[a] = float(value)
                except ValueError:
                    pass
            elif key == "sitemap":
                self.sitemaps.append(value)
        if agents:
            self.groups.append((agents, rules))

    def _rules_for(self, agent: str):
        agent = agent.lower()
        best, best_len = None, -1
        for agents, rules in self.groups:
            for a in agents:
                if a == "*" and best_len < 0:
                    best, best_len = rules, 0
                elif a != "*" and a in agent and len(a) > best_len:
                    best, best_len = rules, len(a)
        return best or []

    @staticmethod
    def _match(pattern: str, path: str) -> int:
        if not pattern:
            return -1
        rx = "^" + re.escape(pattern).replace(r"\*", ".*")
        if rx.endswith(r"\$"):
            rx = rx[:-2] + "$"
        return len(pattern) if re.match(rx, path) else -1

    def allowed(self, url: str, agent: str = "*") -> bool:
        parts = urlsplit(url)
        path = (parts.path or "/") + (("?" + parts.query) if parts.query else "")
        best_len, verdict = -1, True
        for allow, pattern in self._rules_for(agent):
            n = self._match(pattern, path)
            if n > best_len or (n == best_len and allow):
                best_len, verdict = n, allow
        return verdict

    def delay(self, agent: str = "*") -> float | None:
        agent = agent.lower()
        for a, d in self.crawl_delay.items():
            if a != "*" and a in agent:
                return d
        return self.crawl_delay.get("*")
