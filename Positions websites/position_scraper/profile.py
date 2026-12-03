"""Field profile: position-type classification, relevance score, gates (language, security), deadlines."""
from __future__ import annotations

import re
import unicodedata
from datetime import date, datetime
from pathlib import Path

import yaml
from dateutil import parser as dateparser

from .models import Position

# ---------------------------------------------------------------- position types
TYPE_TITLE = [
    ("PhD", [r"\bph\.?\s?d\b", r"(?<!post-)(?<!post )\bdoctoral\b", r"\bdoctorate\b", r"doktorand", r"promotionsstelle",
             r"\bpromotions?(stelle|vorhaben|studium|student|möglichkeit|moglichkeit)", r"qualifikationsstelle",
             r"stipendiat", r"doktorgrad", r"väitöskirja|vaitoskirja|tohtorikoulutettava", r"promovend",
             r"\baio\b", r"(?<!post-)(?<!post)(?<!post )doctorant", r"contrat doctoral", r"\bthese\b|\bthèse\b", r"dottorat|dottorand",
             r"doctorand|predoctoral|pre-doctoral|contrato predoctoral", r"doutorament|doutorand",
             r"doktorant", r"early[- ]stage researcher", r"doctoral network", r"\bstudentships?\b",
             r"\bph\.?d\.?-?(stipend|scholarship|fellow|candidate|student|position|project)"]),
    ("Predoc", [r"\bpr(e|ae|ä)[\s-]?docs?\b", r"prädoc|praedoc", r"university assistant.{0,20}(prae|pre|prä)",
                r"universitätsassistent.{0,25}(prae|pre|prä)"]),
    ("Postdoc", [r"post-?docs?\b", r"postdoctoral", r"post-doctoral", r"post-?doktor", r"post[- ]?doctora",
                 r"post[- ]?dottora", r"posdoctoral", r"p\u00f3s-doutora|pos-doutora"]),
    ("Faculty", [r"\bprofessor", r"\blecturer\b", r"tenure[- ]track", r"\bw[123]\b", r"juniorprofessur",
                 r"\bprofessur", r"\bdocent\b", r"universitetslektor", r"\bassociate professor",
                 r"\bassistant professor", r"\badjunkt\b|universitetsadjunkt|\blektor\b",
                 r"f(ø|o)rsteamanuensis|\bamanuensis\b|\bdosent\b|\bmaître de conférences|\bricercatore"]),
    ("WiMi (PhD possible)", [r"wissenschaftliche(r|n|/r|\(r\)|\*r|:r|_r)?\s*(mitarbeit|beschäftigte|beschaftigte|angestellte)",
                             r"wiss\.\s*mitarbeiter", r"\bwimi\b", r"projektmitarbeiter"]),
    ("Research assistant/associate", [r"research associate", r"research assistant", r"forskningsassistent",
                                      r"forskarassistent", r"\bresearcher\b"]),
]

# Ad text that offers a doctorate (used when the title names no position type). Deliberately narrower than
# the title patterns: "PhD programmes" or "a PhD is required" in a staff or postdoc ad must not count.
FROM_TEXT_PHD = (
    r"\bph\.?\s?d\.?[\s-]*(position|candidate|scholarship|studentship|fellowship|stipend|vacancy|opening)s?\b|"
    r"\bdoctoral (candidate|position|fellowship|researcher position)s?\b|\bfunded (ph\.?\s?d|doctoral)\b|"
    r"\b(pursue|obtain|earn|complete|work towards?|do|write) (a |your |the )?(ph\.?\s?d|doctorate|doctoral degree|"
    r"doctoral thesis|dissertation)\b|\bopportunity (to|for) (a |pursue a |obtain a )?(ph\.?\s?d|doctorate)|"
    r"(möglichkeit|moglichkeit|gelegenheit) zur promotion|promotion (ist )?(möglich|moglich|erwünscht|erwunscht|"
    r"vorgesehen)|promotionsstelle|qualifikationsstelle|qualifizierungsstelle|eigenen wissenschaftlichen "
    r"qualifi|promotionsvorhaben|doktorandtjänst|doktorandtjanst|anställning som doktorand|anstallning som doktorand|"
    r"stipendiatstilling|forskerutdanning|promotieplek|promotieonderzoek|promovendus|promotietraject|"
    r"contrat doctoral|sujet de thèse|sujet de these|\bstudentships?\b|early[- ]stage researcher|doctoral network")
ACADEMIC_CONTEXT = r"universit|hochschule|lehrstuhl|institut|fakult|faculty|wissenschaft|research"


def fold(s: str) -> str:
    s = unicodedata.normalize("NFKD", s or "")
    return "".join(c for c in s if not unicodedata.combining(c)).lower()


STRONG_PHD = (r"ph\.?\s?d\.?[\s-]*(position|candidate|student|fellow|scholarship|studentship|researcher|project|"
              r"programme|program|stipend|place)|(?<!post-)(?<!post)\bdoctoral (candidate|student|researcher|position|"
              r"fellow)|studentship|stipendiat|doktorand|promotionsstelle|(?<!post-)(?<!post)doctorant|(?<!post-)(?<!post)dottorand|doctorand|"
              r"early[- ]stage researcher|doctoral network|\bph\.?\s?d\.?\s*(or|and|/|&)\s*post")


# The site's own label for the position type (Helmholtz "PHD Thesis", CNRS "CDD Doctorant", EURAXESS "R1").
SITE_PHD = (r"\bph\.?\s?d\b|(?<!post)(?<!post-)(?<!post )\bdoctoral|(?<!post-)(?<!post)doctorant|doktorand|dottorand|doctorand|"
            r"first stage researcher|\br1\b|stipendiat|promovend")


def classify(p: Position) -> str:
    title = (p.title or "").lower()
    hits = {label: any(re.search(x, title) for x in pats) for label, pats in TYPE_TITLE}
    strong = bool(re.search(STRONG_PHD, title))
    if hits["Postdoc"] and not strong:
        return "Postdoc"
    if hits["Faculty"] and not strong:
        return "Faculty"
    for label in ("PhD", "Predoc", "Postdoc", "Faculty", "WiMi (PhD possible)"):
        if hits[label]:
            return label
    if re.search(r"\bpromotion\b", title) and re.search(ACADEMIC_CONTEXT, p.text().lower()):
        return "PhD"
    site = fold(p.site_type or "")
    if re.search(SITE_PHD, site):
        return "PhD"
    head = (p.description or "")[:900].lower()
    if hits["Research assistant/associate"]:
        # a PhD is possible only when the ad says so; otherwise (UK research associate = postdoc level) not
        return "WiMi (PhD possible)" if re.search(FROM_TEXT_PHD, head) else "Research assistant/associate"
    if any(re.search(x, head) for x in TYPE_TITLE[1][1]):
        return "Predoc (from text)"
    if re.search(FROM_TEXT_PHD, head):
        return "PhD (from text)"
    return "Other"


# ---------------------------------------------------------------- language
STOP = {
    "en": "the and of to in for with is are will you we our this that be".split(),
    "de": "der die und das mit für fur ist wir sie eine einen zur zum bei auf ihre ihr werden".split(),
    "nl": "de het een en van voor met zijn wij je jouw onze bij naar".split(),
    "fr": "le la les et des pour avec une est vous nous dans sur aux".split(),
    "sv": "och att för med som är en på vi av till inom har".split(),
    "no/da": "og for med som er til på vi av af en ved har innen inden".split(),
    "fi": "ja on sekä että tai kanssa sinä meidän".split(),
    "it": "il la e di per con una che sono del della nel".split(),
    "es": "el la y de para con una que los las del en".split(),
    "pt": "o a e de para com uma que os as do da em".split(),
    "pl": "i w na z do się jest oraz dla".split(),
}
LANG_NAMES = {"en": "English", "de": "German", "nl": "Dutch", "fr": "French", "sv": "Swedish",
              "no/da": "Norwegian/Danish", "fi": "Finnish", "it": "Italian", "es": "Spanish",
              "pt": "Portuguese", "pl": "Polish"}


def detect_language(text: str) -> str:
    words = re.findall(r"[a-zäöüßåæøéèàùç]+", (text or "").lower())[:600]
    if len(words) < 8:
        return ""
    counts = {lang: sum(1 for w in words if w in set(sw)) for lang, sw in STOP.items()}
    best = max(counts, key=counts.get)
    return best if counts[best] >= 3 else ""


# ---------------------------------------------------------------- deadlines
MONTHS = {
    # German, Dutch, Scandinavian, French, Italian, Spanish, Portuguese -> English
    "januar": "january", "jänner": "january", "janvier": "january", "januari": "january", "gennaio": "january",
    "enero": "january", "janeiro": "january", "februar": "february", "februari": "february",
    "février": "february", "fevrier": "february", "febbraio": "february", "febrero": "february",
    "fevereiro": "february", "märz": "march", "marz": "march", "maart": "march", "mars": "march",
    "marzo": "march", "março": "march", "marco": "march", "april": "april", "avril": "april",
    "aprile": "april", "abril": "april", "mai": "may", "mei": "may", "maj": "may", "maggio": "may",
    "mayo": "may", "maio": "may", "juni": "june", "juin": "june", "giugno": "june", "junio": "june",
    "junho": "june", "juli": "july", "juillet": "july", "luglio": "july", "julio": "july", "julho": "july",
    "august": "august", "augustus": "august", "augusti": "august", "août": "august", "aout": "august",
    "agosto": "august", "september": "september", "septembre": "september", "settembre": "september",
    "septiembre": "september", "setembro": "september", "oktober": "october", "octobre": "october",
    "ottobre": "october", "octubre": "october", "outubro": "october", "november": "november",
    "novembre": "november", "noviembre": "november", "novembro": "november", "dezember": "december",
    "december": "december", "décembre": "december", "decembre": "december", "dicembre": "december",
    "diciembre": "december", "dezembro": "december", "desember": "december",
}
DEADLINE_WORDS = (r"deadline|closing date|closes|close date|apply (by|before|until|no later than)|applications? "
                  r"(must be (received|submitted) by|until|by)|bewerbungsfrist|bewerbungsschluss|bis (zum|spätestens)"
                  r"|bewerbungen bis|søknadsfrist|soknadsfrist|sista ansökningsdag|sista ansökningsdatum|"
                  r"ansøgningsfrist|ansogningsfrist|sluitingsdatum|reageren (kan )?tot|date limite|scadenza|plazo|"
                  r"prazo|hakuaika päättyy|haku päättyy|application period ends|last day to apply|"
                  r"termin (składania|skladania|zgłoszeń|zgloszen|nadsyłania|nadsylania)|uzávěrka|uzaverka|"
                  r"határidő|hatarido|rok za prijavu|rok prijave|paraiškų pateikimo terminas|"
                  r"date limite de candidature|fecha límite|fecha limite|data limite")
DATE_RX = (r"(\d{4}-\d{1,2}-\d{1,2}|\d{1,2}[./]\d{1,2}[./]\d{2,4}|\d{1,2}\.\s\d{1,2}\.\s\d{4}|\d{1,2}\.?\s+[a-zäöüéûôçå]+\.?\s+\d{4}|"
           r"[a-z]+\.?\s+\d{1,2},?\s+\d{4})")


def parse_date(s: str) -> date | None:
    if not s:
        return None
    s = s.strip()
    t = s.lower()
    for k, v in MONTHS.items():
        t = re.sub(rf"\b{k}\b", v, t)
    try:
        if re.match(r"^\d{4}-\d{1,2}-\d{1,2}", t):
            return datetime.strptime(t[:10], "%Y-%m-%d").date()
        d = dateparser.parse(t, dayfirst=True, fuzzy=True, default=datetime(date.today().year, 1, 1))
        if 2000 < d.year < 2100:
            return d.date()
    except (ValueError, OverflowError):
        return None
    return None


def find_deadline(text: str) -> date | None:
    low = (text or "").lower()
    for m in re.finditer(DEADLINE_WORDS, low):
        window = low[m.end(): m.end() + 80]
        dm = re.search(DATE_RX, window)
        if dm:
            d = parse_date(dm.group(1))
            if d:
                return d
    return None


# ---------------------------------------------------------------- profile
class Profile:
    def __init__(self, path: Path, data: dict | None = None):
        self.path = Path(path)
        if data is None:
            data = yaml.safe_load(self.path.read_text(encoding="utf-8")) or {}
        self.field_note = ""
        self.name = data.get("name", self.path.stem)
        self.keep_types = data.get("keep_position_types",
                                   ["PhD", "Predoc", "WiMi (PhD possible)", "PhD (from text)", "Predoc (from text)"])
        self.min_score = float(data.get("min_score", 3))
        self.queries = data.get("search_queries", ["PhD"])
        self.local_queries = data.get("local_search_queries", {})
        self.terms = self._compile(data.get("keywords", {}))
        self.negative = self._compile(data.get("negative_keywords", {}))
        self.require_any = [self._rx(t) for t in data.get("require_any", [])]
        self.gates = []
        for g in data.get("gates", []):
            self.gates.append((g["flag"], [re.compile(x, re.I) for x in g.get("patterns", [])],
                               g.get("structured_languages", [])))
        self.flag_ad_languages = set(data.get("flag_ad_languages", ["de", "nl", "fr", "it", "es", "sv",
                                                                     "no/da", "fi", "pl", "pt"]))

    @staticmethod
    def _rx(term: str) -> re.Pattern:
        t = fold(str(term)).strip()
        pat = re.escape(t).replace(r"\*", r"\w*").replace(r"\?", ".").replace(r"\ ", r"[\s-]+")
        tail = "" if t.endswith("*") else r"\b"
        return re.compile(rf"\b{pat}{tail}")

    def add_term(self, term: str, weight: float):
        """Add a keyword at run time (the saved field of the professor finder, see field.py)."""
        self.terms.append((float(weight), str(term), self._rx(term)))

    def _compile(self, spec) -> list[tuple[float, str, re.Pattern]]:
        out = []
        for weight, terms in (spec or {}).items():
            for t in terms or []:
                out.append((float(weight), str(t), self._rx(t)))
        return out

    def evaluate(self, p: Position) -> Position:
        p.position_type = classify(p)
        title = fold(p.title)
        body = fold(" ".join([p.site_fields, p.description, p.employer]))
        score, matched = 0.0, []
        for w, term, rx in self.terms:
            if rx.search(title):
                score += 2 * w
                matched.append(term)
            elif rx.search(body):
                score += w
                matched.append(term)
        # A strong field term in the title (weight 3 or more) means the topic words of other fields describe
        # the setting, not the discipline ("business models for electric vehicle batteries").
        strong_title = any(w >= 3 and rx.search(title) for w, _, rx in self.terms)
        for w, term, rx in self.negative:
            if rx.search(title):
                score -= (0.5 if strong_title else 2) * abs(w)
                matched.append("-" + term)
            elif rx.search(body):
                score -= 0.5 * abs(w)
        if self.require_any and not any(rx.search(title + " " + body) for rx in self.require_any):
            score = min(score, self.min_score - 0.5)
        p.score = round(score, 1)
        p.matched = matched[:12]
        # gates
        flags = []
        full = p.text()
        for flag, pats, langs in self.gates:
            hit = any(rx.search(full) for rx in pats)
            if not hit and langs and p.languages_required:
                lr = p.languages_required.upper()
                hit = any(l.upper() in lr for l in langs)
            if hit:
                flags.append(flag)
        p.ad_language = detect_language(p.title + " " + p.description)
        if p.ad_language in self.flag_ad_languages:
            flags.append(f"Ad written in {LANG_NAMES.get(p.ad_language, p.ad_language)}")
        if p.languages_required:
            flags.append("Languages (site): " + p.languages_required)
        p.flags = flags
        if not p.deadline:
            p.deadline = find_deadline(full)
        return p

    def keep(self, p: Position) -> bool:
        if p.deadline and p.deadline < date.today():
            return False
        return p.position_type in self.keep_types and p.score >= self.min_score
