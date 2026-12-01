"""Web complement: find professors and PIs on the institutions' own websites where the OpenAlex finder
missed them, and confirm the titles of people it found.

Run:  python -m professor_finder.web_find                      (find_on_websites.bat)
      python -m professor_finder.web_find --from-worklist [file]  (read the pages you pasted)

1. Read the finder's newest output (main list and "More candidates"). Count the confirmed professors or
   PIs per institution (rank stated in ORCID). Universities need university_target (2), research
   institutes and hospitals institute_target (1). Targets apply only to institutions active in the
   field: field works in the institution database, people on the finder's lists, or field terms on
   their website. The others are listed as "no activity in this field found".
2. For each institution below target, without any search engine: robots.txt, the sitemap and the
   homepage, then links that look like people, team, staff, chair or department pages in the
   country's languages. Pages are kept when they hold the field's terms (at most
   pages_per_institution pages; 2 s between requests to the same site, or the robots.txt crawl-delay).
3. Each kept page of the institution is read: people with a title next to their name. Professors,
   chairs, heads, group leaders, PIs, directors of research, readers and clinical heads are kept.
   Postdocs, PhD students, assistants, lecturers, visiting, guest, adjunct, honorary and emeritus
   staff, administrators, former members and names in news, events, job adverts or publication lists
   are not.
4. Names are folded (accents, order, initials) and merged, then matched to the finder's rows, to its
   below-the-line list and, when still unknown, to OpenAlex (author search, a small share of the free
   allowance, estimated first).
5. Output: output/Web_complement_<date>.xlsx and .json. Institutions still below target get search
   links that you open in your own browser; paste the right page address into the sheet and run
   --from-worklist. The tool itself never requests a search engine page and never requests Google
   Scholar.

E-mail addresses and phone numbers are removed from every page before it is read or cached; only
name, title, unit, institution and the page link are kept.
"""
from __future__ import annotations

import argparse
import csv
import gzip
import hashlib
import heapq
import json
import re
import sqlite3
import sys
import threading
import time
import unicodedata
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from urllib.parse import quote_plus, unquote, urljoin, urlsplit, urlunsplit

import requests
from bs4 import BeautifulSoup, NavigableString, Tag

from . import config as config_mod
from . import institution_db
from .http import BudgetExhausted, Http

HERE = Path(__file__).resolve().parent.parent

DEFAULTS = {
    "finder_output": "auto",          # newest Professors_*.json in output_dir, or a file
    "countries": [],                  # empty: the countries in the finder output
    "university_target": 2,           # professors per university
    "institute_target": 1,            # PIs per research institute or hospital
    "count_estimated_ranks": False,   # true: "Likely professor (est.)" on the main list counts too
    "count_confidence": "medium",     # web people at this confidence or higher count toward a target
    "institutions_per_country": 40,   # most field-active universities read per country (0 = all)
    "institutes_per_country": 40,     # most field-active research institutes and hospitals read per country
    "branch_pages": 5,                # pages per site branch (host + first folder) until it shows the field
    "max_institutions": 0,            # in the whole run (0 = no limit)
    "pages_per_institution": 15,
    "sitemaps_per_institution": 3,
    "inactive_pages": 0,              # >0: read this many pages of institutions without field works
    "inactive_per_country": 20,       # ... for at most this many of them per country
    "delay_seconds": 2.0,             # between requests to the same site (robots.txt crawl-delay wins)
    "parallel_sites": 4,              # institutions read at the same time (each site stays polite)
    "page_cache_days": 7,
    "max_minutes": 180,               # stop cleanly and write what was found
    "field_terms": [],                # extra field terms, any language
    "field_file": "",                 # a Field_<date>_<keywords>.json from field expansion
    "openalex_match": True,
    "max_openalex_share": 0.2,        # of the free daily allowance ($1 with a key, $0.10 without)
    "user_agent": "ScientificScraper/1.0 (web complement; polite, respects robots.txt)",
}
CONFIDENCE_ORDER = {"high": 3, "medium": 2, "low": 1}
CONFIRMED_RANKS = {"Professor", "Associate professor / senior lecturer", "Assistant professor / lecturer"}
ESTIMATED_SENIOR = {"Likely professor (est.)"}

# --------------------------------------------------------------------------------------------- text
_TRANS = str.maketrans({"ł": "l", "Ł": "l", "ø": "o", "Ø": "o", "đ": "d", "Đ": "d", "æ": "ae", "Æ": "ae",
                        "œ": "oe", "Œ": "oe", "ı": "i", "þ": "th", "ð": "d", "ß": "ss", "’": "'", "‘": "'",
                        "–": "-", "—": "-", " ": " "})


def fold(s) -> str:
    s = unicodedata.normalize("NFKD", str(s or "").translate(_TRANS))
    return "".join(c for c in s if not unicodedata.combining(c)).casefold()


def clean(s) -> str:
    return re.sub(r"\s+", " ", str(s or "")).strip()


EMAIL_RX = re.compile(r"[\w.+-]+\s*(?:@|\(at\)|\[at\]|\{at\}|&#0*64;|&#x0*40;|%40)\s*[\w-]+"
                      r"(?:\s*(?:\.|\(dot\)|\[dot\]|\{dot\})\s*[\w-]+)+", re.I)
MAILTO_RX = re.compile(r"""(href\s*=\s*["']?)\s*(?:mailto|tel|callto|sms|fax):[^"'\s>]*""", re.I)
PHONE_RX = re.compile(r"(?:(?:\+|00)\d{1,3}[\s./-]?)?(?:\(0?\d{1,5}\)[\s./-]?)?\d[\d\s./-]{6,}\d")


def _phone(m: re.Match) -> str:
    s = m.group(0)
    digits = sum(c.isdigit() for c in s)
    if digits >= 9 and (s.startswith(("+", "00", "(")) or re.search(r"\d[\s./-]\d", s)):
        return " "
    return s


def scrub(text: str) -> str:
    """Remove e-mail addresses (also written as (at) or [at]), mailto and tel links and phone numbers."""
    text = MAILTO_RX.sub(r"\1#", text or "")
    text = EMAIL_RX.sub(" ", text)
    return PHONE_RX.sub(_phone, text)


TWO_LEVEL = {"ac.uk", "co.uk", "org.uk", "gov.uk", "nhs.uk", "ac.at", "co.at", "gv.at", "or.at", "edu.pl",
             "com.pl", "org.pl", "gov.pl", "waw.pl", "ac.be", "edu.tr", "gov.tr", "org.tr", "bel.tr",
             "ac.rs", "edu.rs", "ac.me", "edu.me", "edu.mk", "ukim.mk", "ac.cy", "com.cy", "edu.ua",
             "org.ua", "com.ua", "gov.ua", "edu.gr", "gov.gr", "edu.es", "gob.es", "edu.mt", "gov.mt",
             "org.mt", "edu.al", "edu.ba", "edu.lv", "edu.ee", "edu.pt", "gov.pt", "edu.it", "gov.it",
             "ac.il", "edu.ro", "ac.ro", "edu.hr", "edu.sk", "ac.si", "edu.si", "co.ua", "edu.md"}


def reg_domain(host: str) -> str:
    host = (host or "").lower().strip(".")
    if host.startswith("www."):
        host = host[4:]
    parts = [p for p in host.split(".") if p]
    if len(parts) >= 3 and ".".join(parts[-2:]) in TWO_LEVEL:
        return ".".join(parts[-3:])
    return ".".join(parts[-2:])


def host_of(url: str) -> str:
    try:
        return (urlsplit(url).hostname or "").lower()
    except ValueError:
        return ""


# ------------------------------------------------------------------------------------- languages
COUNTRY_LANGUAGES = {
    "AD": ["ca"], "AL": ["sq"], "AT": ["de"], "BA": ["bs", "hr", "sr"], "BE": ["nl", "fr"], "BG": ["bg"],
    "CH": ["de", "fr", "it"], "CY": ["el"], "CZ": ["cs"], "DE": ["de"], "DK": ["da"], "EE": ["et"],
    "ES": ["es", "ca"], "FI": ["fi", "sv"], "FR": ["fr"], "GB": [], "GR": ["el"], "HR": ["hr"], "HU": ["hu"],
    "IE": ["ga"], "IS": ["is"], "IT": ["it"], "LI": ["de"], "LT": ["lt"], "LU": ["fr", "de"], "LV": ["lv"],
    "MD": ["ro"], "ME": ["sr"], "MK": ["mk"], "MT": [], "NL": ["nl"], "NO": ["nb"], "PL": ["pl"],
    "PT": ["pt"], "RO": ["ro"], "RS": ["sr"], "SE": ["sv"], "SI": ["sl"], "SK": ["sk"], "TR": ["tr"],
    "UA": ["uk"], "XK": ["sq", "sr"],
}
# words in link text or addresses that lead to people, team, staff, chair or department pages (folded)
PEOPLE_WORDS = {
    "en": ["people", "team", "staff", "members", "professors", "chairs", "directory",
           "persons", "researchers", "academic staff", "our team", "leadership", "principal investigators",
           "group leaders", "research groups", "chair", "professorship"],
    "de": ["team", "personen", "personal", "mitarbeiter", "mitarbeitende", "professuren", "professoren",
           "professorinnen", "lehrstuhl", "lehrstuhle", "lehrstuehle", "personenverzeichnis", "arbeitsgruppe", "arbeitsgruppen", "forschungsgruppe",
           "forschungsgruppen", "fachgebiet", "professur", "beschaftigte"],
    "fr": ["equipe", "equipes", "personnel", "membres", "annuaire", "enseignants", "chercheurs", "professeurs",
           "direction", "laboratoire"],
    "it": ["persone", "personale", "docenti", "organigramma", "componenti", "professori", "rubrica",
           "gruppo di ricerca", "gruppi di ricerca"],
    "es": ["equipo", "personal", "profesorado", "docentes", "investigadores", "directorio", "miembros", "grupos de investigacion"],
    "ca": ["personal", "equip", "professorat", "investigadors"],
    "pt": ["equipa", "equipe", "pessoas", "docentes", "investigadores", "membros", "corpo docente"],
    "nl": ["medewerkers", "mensen", "team", "hoogleraren", "staf", "personeel", "onderzoekers",
           "vakgroep", "leerstoel", "onderzoeksgroep"],
    "pl": ["pracownicy", "kadra", "zespol", "osoby", "sklad", "kierownictwo", "zaklad", "katedra", "instytut"],
    "cs": ["pracovnici", "zamestnanci", "lide", "tym", "katedra", "ustav", "vedeni"],
    "sk": ["zamestnanci", "pracovnici", "katedra", "ustav", "tim"],
    "sl": ["sodelavci", "zaposleni", "katedra", "osebje", "raziskovalci"],
    "hr": ["djelatnici", "zaposlenici", "nastavnici", "katedra", "zavod", "odsjek", "osoblje"],
    "sr": ["zaposleni", "nastavnici", "katedra", "osoblje", "saradnici"],
    "bs": ["uposlenici", "nastavnici", "osoblje"],
    "bg": ["преподаватели", "състав", "катедра", "персонал"],
    "mk": ["вработени", "кадар", "катедра"],
    "uk": ["співробітники", "викладачі", "кафедра", "персонал", "колектив"],
    "el": ["προσωπικο", "μελη", "διδακτικο"],
    "ro": ["personal", "cadre didactice", "echipa", "departament", "membri", "colectiv"],
    "hu": ["munkatarsak", "oktatok", "szemelyek", "tanszek", "intezet", "kutatok"],
    "sv": ["personal", "medarbetare", "anstallda", "forskare", "forskargrupp"],
    "da": ["medarbejdere", "ansatte", "personale", "forskere", "forskningsgruppe"],
    "nb": ["ansatte", "medarbeidere", "forskere", "forskergruppe"],
    "fi": ["henkilosto", "henkilokunta", "tutkijat", "tutkimusryhma", "yhteystiedot"],
    "et": ["tootajad", "inimesed", "oppejoud"],
    "lv": ["darbinieki", "personals", "katedra"],
    "lt": ["darbuotojai", "destytojai", "katedra"],
    "tr": ["akademik kadro", "personel", "kadro", "ogretim uyeleri", "bolum"],
    "sq": ["stafi", "personeli"], "is": ["starfsfolk"], "ga": ["foireann"],
}
UNIT_WORDS = ["institute", "institut", "instituut", "istituto", "instituto", "department", "dept", "departement",
              "dipartimento", "departamento", "chair", "lehrstuhl", "professur", "group", "gruppe", "groep",
              "lab", "laboratory", "laboratoire", "centre", "center", "zentrum", "school", "faculty", "fakultat",
              "faculteit", "facolta", "facultad", "seminar", "abteilung", "afdeling", "katedra", "zaklad",
              "wydzial", "ustav", "intezet", "tanszek", "laitos", "clinic", "klinik", "unit", "division",
              "institutes", "departments", "faculties", "fakultaten", "fachbereich", "fachbereiche", "dipartimenti",
              "facolta", "faculteiten", "facultades", "facultes", "wydzialy", "instytuty", "katedry", "zaklady",
              "schools", "chairs", "lehrstuhle", "lehrstuehle", "professuren", "research groups", "institutionen",
              "institutter", "laitokset", "seminare", "abteilungen", "struttura", "strutture", "organization",
              "organisation", "organisatie", "organizzazione", "struktur", "structure", "struktura", "organigramm",
              "sections", "units", "vakgroepen", "afdelingen", "sezioni"]
# worklist search links: the professor title words people use on their pages (OR-combined)
TITLE_WORDS = {
    "en": ["professor", "chair"], "de": ["Professur", "Lehrstuhl", "Professor"], "fr": ["professeur", "directeur de recherche"],
    "it": ["professore ordinario", "professore associato"], "es": ["catedrático", "profesor titular"],
    "ca": ["catedràtic"], "pt": ["professor catedrático", "professor associado"],
    "nl": ["hoogleraar", "universitair hoofddocent"], "pl": ["profesor", "dr hab."], "cs": ["profesor", "docent"],
    "sk": ["profesor", "docent"], "sl": ["redni profesor", "izredni profesor"], "hr": ["redoviti profesor"],
    "sr": ["redovni profesor"], "bs": ["redovni profesor"], "bg": ["професор"], "mk": ["професор"],
    "uk": ["професор"], "el": ["καθηγητής"], "ro": ["profesor", "conferențiar"], "hu": ["egyetemi tanár"],
    "sv": ["professor"], "da": ["professor", "lektor"], "nb": ["professor", "førsteamanuensis"],
    "fi": ["professori"], "et": ["professor"], "lv": ["profesors"], "lt": ["profesorius"],
    "tr": ["profesör", "doçent"], "sq": ["profesor"], "is": ["prófessor"], "ga": ["ollamh"],
}


def languages_of(cc: str) -> list[str]:
    return ["en"] + [x for x in COUNTRY_LANGUAGES.get((cc or "").upper(), []) if x != "en"]


def words_rx(words) -> re.Pattern:
    alts = sorted({re.escape(fold(w)) for w in words if w}, key=len, reverse=True)
    return re.compile(r"(?<![^\W_])(?:" + "|".join(alts) + r")(?![^\W_])") if alts else re.compile(r"(?!x)x")


UNIT_RX = words_rx(UNIT_WORDS)
SKIP_PAGE_WORDS = [
    "news", "aktuelles", "aktuell", "neuigkeiten", "nieuws", "notizie", "actualites", "actualite", "actualidad",
    "noticias", "noticies", "aktualnosci", "aktuality", "uutiset", "nyheter", "nyheder", "hirek", "stiri",
    "press", "presse", "pressemitteilungen", "media", "blog", "events", "event", "veranstaltungen", "termine",
    "agenda", "kalender", "calendar", "eventi", "evenements", "eventos", "wydarzenia", "jobs", "job",
    "karriere", "career", "careers", "stellen", "stellenangebote", "stellenausschreibungen", "vacancies",
    "vacancy", "vacatures", "vacature", "lavora con noi", "bandi", "concorsi", "offres d'emploi", "empleo",
    "ofertas", "praca", "kariera", "rekrutacja", "publications", "publikationen", "pubblicazioni",
    "publicaties", "publicaciones", "publikacje", "publicacoes", "login", "anmelden", "search", "suche",
    "zoeken", "cerca", "recherche avancee", "shop", "print", "rss", "feed", "download", "downloads", "alumni",
    "newsletter", "podcast", "video", "videos", "gallery", "galerie", "impressum", "datenschutz", "privacy",
    "cookie", "cookies", "sitemap", "accessibility", "barrierefreiheit", "imprint", "disclaimer"]
SKIP_PAGE_RX = words_rx(SKIP_PAGE_WORDS)
SKIP_EXT_RX = re.compile(r"\.(?:pdf|docx?|xlsx?|pptx?|zip|rar|gz|jpe?g|png|gif|svg|webp|mp[34]|avi|mov|ics|"
                         r"css|js|json|xml|txt|rtf|odt|eps|tiff?)$", re.I)
JOB_TEXT_RX = re.compile(r"we are looking for|we are seeking|wir suchen|stellenausschreibung|application deadline|"
                         r"bewerbungsfrist|apply (?:now|online|by|before)|how to apply|we offer|wir bieten|"
                         r"your profile|ihr profil|ihre aufgaben|your tasks|closing date|vacature|offerta di lavoro|"
                         r"scadenza|date limite de candidature|fecha limite|termin skladania|salary scale|"
                         r"entgeltgruppe|tv-l e ?1[34]|fixed-term contract|befristet")

# ----------------------------------------------------------------------------------- title rules
# All rules are applied to folded text (lower case, accents removed, ß -> ss, ł -> l).
STATUS_RX = re.compile(
    r"emerit|\bem\.\s*(?:o\.\s*)?(?:univ|prof|dr)|\bprof\.?\s*em\.|\bi\.\s?r\.(?!\w)|\bim ruhestand|\bretired\b|\bin memoriam\b|"
    r"\bverstorben|\bdeceased\b|\bvisiting\b|\bguests?\b|\bgast(?:prof|wissenschaft|dozent|forscher)|"
    r"\badjunct\b|\bhonorary\b|\bhonorarprof|\bhon\.?\s?-?\s?prof|\bformer\s+(?:member|staff|professor|"
    r"colleague|employee|phd|postdoc|doctoral|researcher|head|director)|\behemalige|\balumn[ia]e?\b|"
    r"\bprofessor ii\b|\bprofessore? a contratto|\bdocente a contratto|\bprofessor convidado|"
    r"\bprofesor visitante|\bexternal lecturer|\blehrbeauftragte|\bassociate member|"
    r"\baffiliated (?:professor|member|researcher|faculty)|\bpensionierte|\bprofessor in residence")
KEEP_RULES = [   # (title class, rule); the first class whose rule matches wins
    ("Assistant professor", r"\bassistant prof|\basst\.?\s*prof|\bass\.?\s*-?\s*prof|\bassistenzprof|"
                            r"\btenure[- ]track|\buniversitair docent\b|\bricercat(?:ore|rice) (?:a tempo determinato )?"
                            r"(?:di )?tipo b|\brtd[- ]?b\b|\badiunkt\b|\bprofesor ayudante doctor|\bbitradande lektor|"
                            r"\bapulaisprofessori|\bmaitre assistant"),
    ("Junior professor", r"\bjun(?:ior)?\.?\s*-?\s*prof|\bjuniorprof|\bw1\b"),
    ("Associate professor", r"\bassociate prof|\bassoc\.?\s*prof|\bassoz\.?\s*prof|\bassoziierte?r? prof|"
                            r"\bausserordentliche[rn]? prof|\bao\.?\s*univ\.?\s*-?\s*prof|\ba\.\s?o\.\s?univ|"
                            r"\bprofessor(?:e|essa)? associat|\bprofesseure? associee?|\bprofesor(?:a)? titular|"
                            r"\bprofesor(?:a)? agregad|\bprofesor(?:a)? contratad[oa] doctor|\buniversitair hoofddocent|"
                            r"\bhoofddocent|\buhd\b|\bforsteamanuensis|\bmaitre de conferences|\bprofesor(?:ka)? uczelni|"
                            r"\bprof\.?\s*ucz|\bprofesor nadzwyczajny|\bizredni prof|\bizvanredni prof|"
                            r"\bvanredni prof|\bdoc\.?\s*dr|\begyetemi docens|\bconferentiar|\bdocentka\b|"
                            r"\bdoc\.\s?(?:ing|phdr|mgr|rndr|judr|mudr)|\bw2\b|\bapl\.?\s*prof|\bausserplanm|"
                            r"\buniversitetslektor|\blektor\b|\bdosentti|\bdocent\b"),
    ("Professor", r"\bfull prof|\bprofessor(?:in)?\b|\bprof\b|\bprofesseure?\b|\bprofessor(?:e|essa)\b|"
                  r"\bprofesor(?:a|ius|s|i|e)?\b|\bprofessori\b|\bprofesor\b|\bhoogleraar|\buniv\.?\s*-?\s*prof|"
                  r"\buniversitatsprofessor|\bordentliche[rn]? prof|\bordinari[oa]\b|\bcatedratic|\bkathigit|"
                  r"\bкатедр|\bпрофесор|\begyetemi tanar|\bredovit|\bredni prof|\bprofesor zwyczajny|\bw3\b|"
                  r"\bollamh\b|\bprofesor\b"),
    ("Chair or head", r"\bchair(?:holder|woman|man)?\b(?! of the (?:board|committee|examination))|\bchaired\b|"
                      r"\blehrstuhl(?:inhaber|leiter)|\binhaber(?:in)? de[rs] lehrstuhls?|"
                      r"\b(?:deputy )?head of (?:the )?(?:institute|department|dept|chair|group|unit|division|"
                      r"research|lab|laboratory|centre|center|section|school|clinic|programme group)|"
                      r"\binstitutsleit|\bleiter(?:in)? de[rs] (?:instituts|lehrstuhls|abteilung|arbeitsgruppe|"
                      r"forschungsgruppe|fachgebiets|zentrums|klinik)|\babteilungsleit|\bfachgebietsleit|"
                      r"\bdirector of (?:the )?(?:institute|research|centre|center|department|laboratory|lab|"
                      r"clinic|division)|\binstitute director|\bscientific director|"
                      r"\bwissenschaftliche[rn]? direktor|\bdirekt(?:or|orin) de[rs] (?:instituts|klinik|zentrums)|"
                      r"\bklinikdirektor|\bchefarzt|\bchefarztin|\bchef de service|\bjefe de servicio|"
                      r"\bdirettore (?:del dipartimento|dell'istituto|della clinica|di unita|di struttura)|"
                      r"\bprimario\b|\bdirect(?:eur|rice) de (?:laboratoire|l'institut|l'unite|departement)|"
                      r"\bdirect(?:eur|rice) d'unite|\bkierownik (?:zakladu|katedry|instytutu|pracowni)|"
                      r"\bvedouci (?:katedry|ustavu)|\bpredstojnik|\bafdelingshoofd|\bvakgroepvoorzitter|"
                      r"\bprefekt\b|\bclinical professor|\bhead of clinic"),
    ("Group leader or PI", r"\b(?:research )?group lead|\bteam lead|\blab head|\blab lead|\bprincipal investigator|"
                           r"(?<![a-z])pi\b|\bgruppenleit|\bnachwuchsgruppenleit|\bforschungsgruppenleit|"
                           r"\barbeitsgruppenleit|\bleiter(?:in)? der (?:nachwuchs)?(?:forschungs)?gruppe|"
                           r"\bemmy noether|\berc (?:starting|consolidator|advanced) grant|\bchef d'equipe|"
                           r"\bresponsable d'equipe|\bcapogruppo|\bjefe de grupo|\bgroepsleider|"
                           r"\bforskningsledare|\bgruppeleder|\bryhmanjohtaja"),
    ("Director of research", r"\bdirector of research|\bresearch director|\bdirect(?:eur|rice) de recherche|"
                             r"\bdirettore di ricerca|\bdirigente di ricerca|\bprofesora? de investigacion|"
                             r"\bresearch professor|\bforschungsdirektor"),
    ("Reader or senior lecturer", r"\breader\b|\bsenior lecturer\b|\bprincipal lecturer"),
    ("Habilitated", r"\bpriv\.?\s*-?\s*doz|\bprivatdozent|\bpd\.?\s+dr|\bdr\.?\s*hab\b|\bhabil\.?(?!\w)|\bhabilitiert"),
]
WEAK_CLASSES = {"Reader or senior lecturer", "Habilitated"}
ROLE_REJECT_RX = re.compile(
    r"post-?\s?doc|postdoctoral|\bph\.?\s?d\.?\s*(?:student|candidate|researcher|fellow)|\bdoctoral|\bdoktorand|"
    r"\bpromovend|\bdoctorant|\bdottorand|\bdoctorand|\bdoktorant|\bpre-?doc|\bprae-?doc|\bpraedoc|"
    r"\bresearch (?:assistant|associate|fellow|scientist|staff|engineer|officer)|\bwissenschaftliche[rn]? mitarbeiter|"
    r"\bwiss\.\s*mitarbeiter|\bmitarbeiter(?:in)?\b|\buniversitatsassistent|\buniv\.?\s*-?\s*ass\b|"
    r"\bprojektmitarbeit|\bstudent(?:ische[rn]?)? (?:assistant|hilfskraft)|\bhilfskraft|\bhiwi\b|\btutor|"
    r"\bsecretar|\bsekretar|\bsegreteria|\bsecretariaat|\boffice (?:assistant|manager)|\bteam assistant|"
    r"\bassistant to\b|\bpersonal assistant|\bproject assistant|\badministrat|\bverwaltung|\bcoordinat|"
    r"\bkoordinat|\bmanager\b|\breferent(?:in)?\b|\btechnician|\btechniker|\blecturer\b|\blehrkraft|"
    r"\bdozent(?:in)?\b|\bdocente\b|\bjunior teacher|\bteaching (?:assistant|associate)|\bricercat|"
    r"\bassegnist|\bborsist|\bakademische[rn]? rat|\bhabilitand|\bscientific staff|\bmgr\b|\bm\.\s?sc\b|\bmsc\b|"
    r"\bm\.\s?a\.|\bb\.\s?sc|\bstagiair|\bintern\b|\btrainee|\bgeschaftsfuhr|"
    r"\b(?:managing|administrative|executive|finance|financial|operations|communications?|programme|program|"
    r"marketing|technical|kaufmannische[rn]?) director|\bdirector of (?:studies|communications?|finance|"
    r"operations|marketing|administration|programmes?|programs?|admissions)")
DOCENT_KEEP_COUNTRIES = {"SE", "FI", "CZ", "SK", "DK", "NO", "EE", "IS"}
PLAIN_DIRECTOR_RX = re.compile(r"\bdirector\b|\bdirektor(?:in)?\b|\bdirecteur\b|\bdirectrice\b|\bdirettore\b|"
                               r"\bdirectora?\b|\bdyrektor\b|\bleiter(?:in)?\b|\bhead\b")
ORG_RX = re.compile(r"(?:\(|,|;|\bat\b|\bbei\b|\ban der\b|\bvon der\b|\bfrom\b|\bnow\b|\bjetzt\b|-)\s*(?:the\s+)?"
                    r"[^,;()|]{0,60}?(?:\buniversity|\buniversitat|\buniversiteit|\buniversita\b|\buniversite\b|"
                    r"\buniversidad|\buniwersytet|\bcollege\b|\bbusiness school|\bschool of\b|\bgmbh\b|\bag\b|"
                    r"\bltd\b|\binc\b|\bconsulting|\bmckinsey|\bcompany\b|\bhochschule\b|\bpolitecnico|"
                    r"\bpolytechnique|\binstitute of technology|\bacademy of sciences)")

# section headings: which group of people follows
GROUP_STATUS_RX = re.compile(r"alumn|\bformer|ehemalig|emerit|visiting|guest|\bgast|adjunct|honorary|honorar|"
                             r"in memoriam|retired|pension|lehrbeauftragt|external|\bextern\b|associate members|"
                             r"affiliated|oud-?medewerk|\bbyli\b|previous members|past members")
GROUP_ROLE_RX = re.compile(r"\bph\.?\s?d|doctoral|doktorand|promovend|dottorand|doctorant|doktorant|pre-?doc|"
                           r"praedoc|post-?doc|^researchers?$|^(?:our )?researchers?\b|research (?:staff|associates|"
                           r"assistants|fellows)|scientific staff|wissenschaftliche|mitarbeiter|mitarbeitende|"
                           r"staff members|administration|administrative|verwaltung|secretar|sekretariat|segreteria|"
                           r"\boffice\b|student(?:ische)? (?:assistants|hilfskr)|hilfskr|tutor|technical staff|"
                           r"support staff|team assistan|non-academic|dottorandi|assegnisti|borsisti|doktoranci|"
                           r"promovendi|ondersteunend|lecturers|lehrbeauftragte|teaching staff")
GROUP_KEEP_RX = re.compile(r"professor|professur|hoogleraren|professori|profesores|professeurs|profesorowie|"
                           r"profesorzy|chair ?holders?|lehrstuhlinhaber|principal investigators|group leaders|"
                           r"\bpis\b|\bleitung\b|heads of|directors\b|direction\b")
GROUP_SKIP_RX = re.compile(r"\bnews\b|aktuelles|neuigkeiten|nieuws|notizie|\bevents?\b|veranstaltungen|"
                           r"publications|publikationen|pubblicazioni|publicaties|selected papers|termine|"
                           r"press releases?|pressemitteilung|in the media|vacancies|\bjobs\b|offene stellen|"
                           r"open positions|projects|projekte|teaching|lehre\b|courses|kurse|theses|abschlussarbeiten")
PUB_BLOCK_RX = re.compile(r"\bet al\.|\(\s*(?:19|20)\d{2}[a-z]?\s*\)|\bdoi\b|\bvol\.|\bpp\.|\bisbn\b|"
                          r"\bjournal of\b|\bin:\s|\beds?\.\)|\bverlag\b|\buniversity press\b|\bproceedings\b")
DATE_START_RX = re.compile(r"^\s*(?:\d{1,2}[./]\s?\d{1,2}[./]\s?\d{2,4}|\d{4}-\d{2}-\d{2}|\d{1,2}\.?\s+"
                           r"(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec|mai|okt|dez|gen|giu|lug|ago|set|ott|"
                           r"dic|maa|mrt|kwi|cze|lip|sie|wrz|paz|lis|gru)\w*\.?\s+\d{4})")


def _rules(cc: str) -> list[tuple[str, re.Pattern]]:
    out = []
    for cls, rule in KEEP_RULES:
        if cls == "Associate professor" and cc not in DOCENT_KEEP_COUNTRIES:
            rule = rule.replace(r"|\bdocent\b", "")
        out.append((cls, re.compile(rule)))
    return out


_RULE_CACHE: dict[str, list] = {}


def keep_rules(cc: str):
    cc = (cc or "").upper()
    if cc not in _RULE_CACHE:
        _RULE_CACHE[cc] = _rules(cc)
    return _RULE_CACHE[cc]


def keep_match(text: str, cc: str, category: str = "") -> tuple[str, int] | None:
    """(class, position of the first keep word) or None. Text must be folded."""
    best = None
    for cls, rx in keep_rules(cc):
        m = rx.search(text)
        if m and (best is None or m.start() < best[1]):
            best = (cls, m.start())
    if best is None and category != "University":
        m = PLAIN_DIRECTOR_RX.search(text)
        if m:
            best = ("Chair or head", m.start())
    if best is None:
        return None
    for cls, rx in keep_rules(cc):      # the class: the most specific rule matching the decisive part
        if rx.search(text[: best[1] + 60]):
            return cls, best[1]
    return best


def classify(text: str, cc: str = "", category: str = "") -> tuple[str, str] | None:
    """('keep', class) / ('reject', why) / None for one title text. Whichever comes first decides; a status
    word (emeritus, visiting, honorary, ...) always rejects."""
    t = fold(text)
    if not t.strip():
        return None
    if STATUS_RX.search(t):
        return "reject", "status (emeritus, visiting, guest, adjunct, honorary or former)"
    k = keep_match(t, cc, category)
    r = ROLE_REJECT_RX.search(t)
    if k and (r is None or k[1] <= r.start()):
        return "keep", k[0]
    if r:
        return "reject", "not a professor or PI (" + clean(r.group(0)) + ")"
    return None


def heading_group(text: str) -> str | None:
    t = fold(text).strip(" :")
    if len(t) > 90:
        return None
    if GROUP_SKIP_RX.search(t):
        return "skip"
    if GROUP_STATUS_RX.search(t):
        return "status"
    if GROUP_ROLE_RX.search(t):
        return "role"
    if GROUP_KEEP_RX.search(t):
        return "keep"
    return None


# ------------------------------------------------------------------------------------ field terms
NAV_GENERIC = {"management", "business", "studies", "science", "sciences", "research", "economics", "social",
               "development", "policy", "systems", "technology", "society", "culture", "international"}
TERM_STOP = {"and", "the", "of", "for", "und", "der", "die", "das", "des", "von", "van", "de", "la", "le", "les",
             "di", "del", "della", "en", "et", "och", "og", "og", "i", "w", "z", "a", "e", "y", "da", "do", "dos"}


def term_patterns(term: str) -> list[re.Pattern]:
    pats = []
    for tok in re.findall(r"[^\W\d_]+", fold(term)):
        if tok in TERM_STOP or len(tok) < 3:
            continue
        if len(tok) <= 4:
            pats.append(re.compile(r"(?<![^\W_])" + re.escape(tok) + r"(?![^\W_])"))
        else:
            stem = tok if len(tok) <= 6 else tok[: max(7, min(len(tok) - 2, 10))]
            pats.append(re.compile(r"(?<![^\W_])" + re.escape(stem)))
    return pats


@dataclass
class FieldTerms:
    strong: list = field(default_factory=list)    # [(label, [patterns])]
    weak: list = field(default_factory=list)

    @classmethod
    def build(cls, strong_terms, weak_terms) -> "FieldTerms":
        ft, seen = cls(), set()
        for kind, terms in (("strong", strong_terms), ("weak", weak_terms)):
            for term in terms:
                term = clean(str(term).replace("*", ""))
                key = fold(term)
                if len(key) < 3 or key in seen or not re.search(r"[^\W\d_]{3}", term):
                    continue
                pats = term_patterns(term)
                if pats:
                    seen.add(key)
                    getattr(ft, kind).append((term, pats))
        return ft

    def hits(self, text: str) -> tuple[list[str], list[str]]:
        t = fold(text)
        s = [label for label, pats in self.strong if all(p.search(t) for p in pats)]
        w = [label for label, pats in self.weak if all(p.search(t) for p in pats)]
        return s, w

    def relevant(self, text: str) -> tuple[bool, list[str]]:
        s, w = self.hits(text)
        need_weak = 2 if self.strong else 1
        return (bool(s) or len(w) >= need_weak), s + w

    def any_hit(self, text: str) -> tuple[bool, list[str]]:
        """One main or supporting term is enough (for the text next to one person)."""
        if not text or not text.strip():
            return False, []
        s, w = self.hits(text)
        return bool(s or w), s + w

    def nav_tokens(self) -> list[tuple[re.Pattern, int]]:
        """Single words of the main terms (and their translations), with a weight: 'Geschichte', 'storia',
        'entrepreneurship' count 3, broad words ('management', 'business') 1. A link whose text holds one leads
        toward the field's faculty or department. The stems are longer than for page text, so that
        'Unternehmertum' does not match 'Unternehmen'."""
        if not hasattr(self, "_nav"):
            seen, out = set(), []
            for label, _ in self.strong:
                for tok in re.findall(r"[^\W\d_]+", fold(label)):
                    if len(tok) < 5 or tok in TERM_STOP or tok in seen:
                        continue
                    seen.add(tok)
                    stem = tok[: max(6, len(tok) - 3)]
                    weight = 1 if tok in NAV_GENERIC else 3
                    out.append((re.compile(r"(?<![^\W_])" + re.escape(stem)), weight))
            self._nav = out
        return self._nav

    def all_labels(self) -> list[str]:
        return [x[0] for x in self.strong] + [x[0] for x in self.weak]


def load_field_file(path) -> dict:
    try:
        data = json.loads(Path(path).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}
    trans = {}
    for t in data.get("translations") or []:
        if isinstance(t, dict) and t.get("keyword"):
            trans[t["keyword"]] = t.get("labels") or {}
    return {"keywords": data.get("keywords") or [], "translations": trans,
            "broad_keywords": (data.get("core_info") or {}).get("broad") or [],
            "related_keywords": [r.get("term") for r in data.get("related_keywords") or [] if isinstance(r, dict)]}


def field_terms_from(cfg: dict, opts: dict, log=print) -> FieldTerms:
    prof = cfg.get("field_profile") if isinstance(cfg.get("field_profile"), dict) else {}
    if opts.get("field_file"):
        p = Path(str(opts["field_file"]))
        if not p.is_absolute():
            p = Path(cfg.get("output_dir") or HERE / "output") / p
        extra = load_field_file(p)
        if extra:
            prof = {**prof, **{k: v for k, v in extra.items() if v}}
        else:
            log(f"Field file not readable: {p}")
    broad = {fold(b) for b in prof.get("broad_keywords") or []}
    strong, weak = [], []
    for kw in prof.get("keywords") or []:
        (weak if fold(kw) in broad else strong).append(kw)
    trans = prof.get("translations") if isinstance(prof.get("translations"), dict) else {}
    for kw, labels in trans.items():
        target = weak if fold(kw) in broad else strong
        for names in (labels or {}).values():
            for n in (names if isinstance(names, list) else [names]):
                for part in str(n).split(";"):
                    target.append(part)
    weak += [t for t in prof.get("related_keywords") or [] if isinstance(t, str)]
    fit = [t for spec in (cfg.get("fit_terms") or {}).values() if isinstance(spec, dict)
           for t in spec.get("terms") or []]
    extra_terms = opts.get("field_terms") or []
    if isinstance(extra_terms, dict):
        extra_terms = [t for v in extra_terms.values() for t in (v if isinstance(v, list) else [v])]
    strong += [str(t) for t in extra_terms]
    if strong:
        weak += fit
    else:
        strong += fit          # no field profile: the fit terms are the field
    return FieldTerms.build(strong, weak)


# ----------------------------------------------------------------------------------------- names
PARTICLES = {"von", "van", "der", "den", "de", "del", "della", "dalla", "di", "da", "dos", "das", "du", "la",
             "le", "ten", "ter", "zu", "zur", "y", "e", "af", "av", "bin", "ibn", "al", "el", "mac", "vom", "d'"}
NAME_STOP = set("""
university universitat universiteit universita universite universidad universidade uniwersytet univerzita
universitet yliopisto egyetem institute institut instituut istituto instituto school faculty fakultat
faculteit facolta facultad faculte department dept departement dipartimento departamento chair lehrstuhl
professur professorship professur center centre zentrum group gruppe groep lab laboratory laboratoire team
office room building campus street strasse str phone tel fax email mail contact kontakt research forschung
management business economics history studies science sciences technology innovation entrepreneurship
strategy family seminar historisches geschichte zaklad wydzial katedra instytut historii home news events
publications teaching projects jobs read more profile website homepage curriculum vitae cv mr mrs ms herr
frau sig dott dottssa professor professorin prof dr phd msc mba ma ba bsc dipl ing mag univ head director
dean deputy member members staff people associate assistant full junior senior emeritus emerita visiting
guest adjunct honorary lecturer reader postdoc doctoral candidate student students secretary administration
assistant coordinator manager the and of for in at on with und fur der die das des im am zum zur et les
du pour avec dans della degli delle per con nel van het een voor met bij op en og och i w z na do pod
january february march april may june july august september october november december januar februar
marz juni juli oktober dezember montag dienstag mittwoch donnerstag freitag monday tuesday wednesday thursday
friday saturday sunday germany austria switzerland netherlands italy poland france spain belgium sweden
norway denmark finland europe european munich munchen vienna wien zurich groningen bologna warsaw warszawa
utrecht munster berlin london paris rome roma milan milano madrid barcelona amsterdam brussels prague
budapest google scholar orcid linkedin researchgate twitter facebook instagram youtube twitter
vice president rector rektor dekan dekanin prodekan leiter leiterin leitung sprecher sprecherin speaker
chairman chairwoman founder ceo cto cfo board committee council senate award prize grant erc
medieval middle ages mittelalter storia medievale historia sredniowiecza
alumni former ehemalige new affiliation open position positions vacancy vacancies apply
habil hab habilitated habilitation ph phil rer nat pol oec jur med iur lic llm ll mgr inz doc doz priv apl jun
""".split())
NOUN_SUFFIX_RX = re.compile(r"(?:ung|ungen|schaft|schaften|heit|keit|ismus|ologie|ologies?|ische[nrs]?|"
                            r"liche[nrs]?|ial|ive|tion|tionen|tions|ment|ments|ship|ships|ogy|ics|ness|ities|ical|"
                            r"zione|zioni|ione|dad|logia|izm|stwo|ostwo|nictwo|ectwo|wissenschaften?|geschichte|"
                            r"forschung|management|ieren|itat|itaet|ität)$")
WORD_RX = re.compile(r"[^\W\d_]+(?:['’-][^\W\d_]+)*\.?")
TITLE_TOKEN = (r"(?:o\.\s?univ\.?\s?-?\s?prof(?:essor(?:in)?)?\.?|a\.?\s?o\.\s?univ\.?\s?-?\s?prof\.?|"
               r"univ\.?\s?-?\s?prof(?:essor(?:in)?)?\.?(?:in)?|univ\.?\s?-?\s?ass\.?|em\.(?:\s?o\.)?|emer\.|"
               r"jun\.?\s?-?\s?prof\.?|junior\s?-?prof(?:essor(?:in)?)?\.?|apl\.?\s?prof(?:essor)?\.?|"
               r"hon\.?\s?-?\s?prof\.?|assoc\.?\s?prof\.?|assoz\.?\s?prof\.?|asst\.?\s?prof\.?|ass\.?\s?-?\s?prof\.?|"
               r"associate\s+professor|assistant\s+professor|full\s+professor|prof\.?\s?ucz\.?|"
               r"prof(?:essor(?:in)?|esseure?|essore|essoressa|esor(?:ka)?|\.ssa)?\.?|priv\.?\s?-?\s?doz\.?|"
               r"privatdozent(?:in)?|pd|dr\s+hab\.?|dr\.?(?:-ing\.?)?|hab\.|habil\.?|h\.\s?c\.(?:\s?mult\.)?|"
               r"mult\.|rer\.\s?\w+\.|phil\.|med\.|jur\.|oec\.|ing\.|dipl\.?\s?-?\s?[\w.]*|"
               r"mag\.?(?:a\.?)?(?:\s?\(fh\))?|mgr\.?(?:\s?in[zż]\.?)?|in[zż]\.|ir\.|drs\.|mr\.?|mrs\.?|ms\.?|"
               r"dott\.(?:ssa)?|dott\.ssa|sir|dame|ph\.?\s?d\.?|m\.?\s?sc\.?|mba|m\.\s?a\.|sr\.|dra?\.)")
PREFIX_RX = re.compile(r"(?:(?<![^\W_])" + TITLE_TOKEN + r"[\s,]*)+$", re.I)
INV_RX = re.compile(
    r"(?P<last>[^\W\d_][^\W\d_'’-]*(?:\s(?:van der|van den|van de|van|von|de|der|den|da|di|dos|du|la|le|ten|ter|"
    r"[^\W\d_][^\W\d_'’-]*)){0,3}),\s*(?:(?:prof|dr|drs|ir|mr|dhr|mw|mevr)\.?\s*)*"
    r"(?P<first>(?:[^\W\d_]\.\s?-?){1,4}|[^\W\d_][^\W\d_'’-]+)"
    r"(?:\s(?P<part>van der|van den|van de|van|von|de|der|den|da|di|du|ter|ten|la|le))?(?=\s*(?:[,:;(|]|$))")


def _token_ok(core: str) -> bool:
    return len(core) <= 15 or "-" in core


def _is_cap(core: str) -> bool:
    return core[:1].isupper()


def find_names(line: str, stop: set[str], stems: tuple = ()) -> list[tuple[int, int, str]]:
    """Person names in one line of text: (start, end, display name). Words in `stop`, or starting with one
    of `stems` (field terms), are never part of a name; neither is text in quotation marks."""
    out: list[tuple[int, int, str]] = []
    taken: list[tuple[int, int]] = []
    for m in INV_RX.finditer(line):
        last, first, part = m.group("last"), m.group("first"), m.group("part") or ""
        initials = bool(re.fullmatch(r"(?:[^\W\d_]\.\s?-?){1,4}", first))
        if not initials and line[: m.start()].strip(" 0123456789.-|"):
            continue                     # "Last, First" with a full first name only at the start of a line
        words = last.split()
        if not all(_is_cap(w) or w.lower() in PARTICLES for w in words) or not _is_cap(first):
            continue
        if any(fold(w).strip(".") in stop for w in words + ([] if initials else [first])) or \
                any(not _token_ok(w) for w in words):
            continue
        if any(NOUN_SUFFIX_RX.search(fold(w)) and len(w) > 6 for w in words):
            continue
        name = clean(f"{first} {part} {last}".replace(". ", ".").replace(".", ". ")).replace(" -", "-")
        out.append((m.start(), m.end(), name))
        taken.append((m.start(), m.end()))
        if not line[: m.start()].strip(" 0123456789.-|"):
            return out                   # a directory line "Last, F.: title" holds one person
    toks = [(m.start(), m.end(), m.group(0)) for m in WORD_RX.finditer(line)]
    seqs, cur = [], []
    for i, (s, e, w) in enumerate(toks):
        gap = line[cur[-1][1]:s] if cur else ""
        core = w.rstrip(".")
        is_initial = len(core) == 1 and w.endswith(".") and core.isupper()
        is_word = len(core) >= 2 and _is_cap(core) and not (core.isupper() and len(core) <= 3)
        is_part = core.lower() in PARTICLES and not _is_cap(core)
        if cur and (gap.strip() or "\n" in gap or (gap == "" and not cur[-1][3])):
            seqs.append(cur)
            cur = []
        if is_initial or is_word or is_part:
            cur.append((s, e, w, is_initial))
            if is_word and w.endswith(".") and not is_initial:
                seqs.append(cur)          # a full stop after a word ends the name
                cur = []
        else:
            if cur:
                seqs.append(cur)
            cur = []
    if cur:
        seqs.append(cur)
    for seq in seqs:
        part: list = []
        segments = []
        for tok in seq:
            core = tok[2].rstrip(".")
            fc = fold(core)
            if not tok[3] and (fc in stop or (stems and len(fc) >= 6 and fc.startswith(stems))):
                if part:
                    segments.append(part)
                part = []
            else:
                part.append(tok)
        if part:
            segments.append(part)
        for seg in segments:
            while seg and seg[0][2].rstrip(".").lower() in PARTICLES and not _is_cap(seg[0][2]):
                seg = seg[1:]
            while seg and (seg[-1][3] or seg[-1][2].rstrip(".").lower() in PARTICLES):
                seg = seg[:-1]
            words = [t for t in seg if not t[3] and t[2].rstrip(".").lower() not in PARTICLES]
            if len(words) < 2 and not (len(words) == 1 and any(t[3] for t in seg)):
                continue
            if len(seg) > 5 or len(words) > 4 or not words:
                continue
            if any(not _token_ok(t[2].rstrip(".")) for t in words):
                continue
            if any(NOUN_SUFFIX_RX.search(fold(t[2].rstrip("."))) and len(t[2]) > 6 for t in words):
                continue
            if not any(any(c.islower() for c in t[2]) for t in words):
                continue
            s, e = seg[0][0], seg[-1][1]
            if seg[-1][2].endswith(".") and not seg[-1][3]:
                e -= 1
            if line[max(0, s - 1):s] in ('"', "“", "„", "«", "'", "‚", "‘") or line[e:e + 1] in ('"', "”", "“", "»", "'", "’"):
                continue
            if any(a < e and s < b for a, b in taken):
                continue
            disp = " ".join(t[2] if not t[2].isupper() or len(t[2]) <= 2 else t[2].capitalize()
                            for t in seg).rstrip(".")
            out.append((s, e, disp))
    return sorted(out)


def name_tokens(name: str) -> list[str]:
    toks = re.findall(r"[a-z]+", fold(name))
    return [t for t in toks if t not in PARTICLES and t not in {"prof", "dr", "phd", "msc", "mba", "univ",
                                                                  "dipl", "hab", "habil", "mgr", "dott"}]


def _alt(t: str) -> str:
    return t.replace("ue", "u").replace("ae", "a").replace("oe", "o")


def same_person(a: str, b: str) -> bool:
    ta, tb = name_tokens(a), name_tokens(b)
    la, lb = [t for t in ta if len(t) > 1], [t for t in tb if len(t) > 1]
    if not la or not lb or not ta or not tb:
        return False
    xa, xb = {_alt(t) for t in la}, {_alt(t) for t in lb}
    if _alt(la[-1]) not in xb and _alt(lb[-1]) not in xa:
        return False
    a0, b0 = ta[0], tb[0]
    if len(a0) == 1 or len(b0) == 1:
        return a0[0] == b0[0]
    if _alt(a0) == _alt(b0):
        return True
    return xa <= xb or xb <= xa


def name_key(name: str) -> str:
    toks = [_alt(t) for t in name_tokens(name) if len(t) > 1]
    first = name_tokens(name)[:1]
    return (first[0][:1] if first else "") + "|" + (toks[-1] if toks else "")


# ------------------------------------------------------------------------------------ page reading
BLOCK_TAGS = {"p", "li", "dt", "dd", "h1", "h2", "h3", "h4", "h5", "h6", "td", "th", "tr", "caption",
              "figcaption", "blockquote", "address", "div", "section", "article", "header", "aside", "main",
              "ul", "ol", "dl", "table", "tbody", "thead", "tfoot", "figure", "body", "summary", "details",
              "fieldset", "center", "hgroup"}
DROP_TAGS = ["script", "style", "noscript", "svg", "iframe", "nav", "footer", "template", "button",
             "select", "input", "textarea", "object", "embed", "canvas", "map", "picture", "video", "audio"]
DROP_ATTR_RX = re.compile(r"breadcrumb|cookie|skip-?link|navbar|main-?menu|menu-?main|site-?nav|nav-?main|"
                          r"footer|social|share|sharing|consent|offcanvas|megamenu|mega-menu", re.I)
BR = " "


@dataclass
class Block:
    tag: str
    text: str
    level: int = 0           # heading level (1-6; 7 for bold lines and definition terms), 0 = not a heading


@dataclass
class Page:
    url: str
    title: str
    h1: str
    blocks: list
    links: list              # [(absolute url, anchor text)]
    text: str
    article: bool = False    # og:type article or a NewsArticle / BlogPosting record: a news item


def _text(el) -> str:
    raw = el.get_text(" ")
    raw = re.sub(r"[ \t\r\n\f\v]+", " ", raw)
    return "\n".join(clean(x) for x in raw.split(BR) if clean(x))


def parse_page(html: str, url: str) -> Page:
    soup = BeautifulSoup(scrub(html or ""), "html.parser")
    title = clean(soup.title.get_text(" ")) if soup.title else ""
    published = soup.find("meta", attrs={"property": "article:published_time"})
    body = soup.find("body")
    body_class = " ".join(body.get("class") or []) if body is not None else ""
    article = bool(re.search(r'"@type"\s*:\s*"(?:NewsArticle|BlogPosting)"', html or "")) or bool(
        re.search(r"\b(?:single-post|post-template-default|tag-\d+|category-\d+|blog)\b", body_class))
    links = []
    for a in soup.find_all("a", href=True):
        href = a.get("href") or ""
        if href.startswith(("#", "javascript:", "mailto:", "tel:")):
            continue
        try:
            absu = urljoin(url, href)
        except ValueError:
            continue
        absu = urlunsplit(urlsplit(absu)._replace(fragment=""))
        links.append((absu, clean(a.get_text(" ") or a.get("title") or a.get("aria-label") or "")[:150]))
    for t in soup(DROP_TAGS):
        t.decompose()
    for t in soup.find_all("form"):             # search and login boxes; ASP.NET pages wrap the whole page in a form
        if len(clean(t.get_text(" "))) < 300:
            t.decompose()
    for t in soup.find_all(attrs={"role": ["navigation", "search", "contentinfo"]}):
        t.decompose()
    for t in soup.find_all(True):
        if t.attrs is None or t.parent is None:
            continue
        ident = " ".join([t.get("id") or ""] + list(t.get("class") or []))
        if ident and DROP_ATTR_RX.search(ident) and t.name not in ("body", "main", "html"):
            text = len(clean(t.get_text(" ")))
            linked = sum(len(clean(x.get_text(" "))) for x in t.find_all("a"))
            if text < 200 or linked >= 0.5 * text:      # a menu; page content wrongly nested in it is kept
                t.decompose()
    for br in soup.find_all("br"):
        br.replace_with(NavigableString(BR))
    root = soup.body or soup
    blocks: list[Block] = []

    def level_of(el) -> int:
        if re.fullmatch(r"h[1-6]", el.name or ""):
            return int(el.name[1])
        if el.name == "dt":
            return 7
        strong = el.find(["strong", "b"])
        if strong is not None and clean(strong.get_text(" ")) == clean(el.get_text(" ")) and len(clean(el.get_text(" "))) <= 80:
            return 7
        return 0

    def walk(el, depth=0):
        if depth > 400:
            return
        loose = []
        for child in el.children:
            if isinstance(child, NavigableString):
                if child.strip() and child.strip() != BR:
                    loose.append(str(child))
                continue
            if not isinstance(child, Tag):
                continue
            if child.name in BLOCK_TAGS:
                if loose and clean(" ".join(loose)):
                    t = "\n".join(clean(x) for x in " ".join(loose).split(BR) if clean(x))
                    if t:
                        blocks.append(Block("text", t))
                    loose = []
                if child.name == "tr":
                    cells = [_text(c).replace("\n", " ") for c in child.find_all(["td", "th"])]
                    t = " | ".join(c for c in cells if c)
                    if t:
                        blocks.append(Block("tr", t))
                elif child.find(list(BLOCK_TAGS)) is None:
                    t = _text(child)
                    if t:
                        blocks.append(Block(child.name, t, level_of(child)))
                else:
                    walk(child, depth + 1)
            else:
                if child.find(list(BLOCK_TAGS)) is None:
                    loose.append(child.get_text(" "))
                else:
                    walk(child, depth + 1)
        if loose and clean(" ".join(loose)):
            t = "\n".join(clean(x) for x in " ".join(loose).split(BR) if clean(x))
            if t:
                blocks.append(Block("text", t))

    walk(root)
    h1 = next((b.text for b in blocks if b.level == 1), "")
    text = "\n".join([title] + [b.text for b in blocks])
    return Page(url, title, h1, blocks, links, text, article)


NEWS_TITLE_RX = re.compile(r"\bnews\b|nieuws|notizie|aktuell|actualit|noticia|press release|blog")
PROGRAMME_SEGMENTS = {"study", "studies", "studium", "studia", "studiare", "studieren", "studeren", "etudes",
                      "admission", "admissions", "programs", "programmes", "program", "programme", "courses",
                      "summer-school", "summerschool", "winter-school", "executive-education", "weiterbildung",
                      "zertifikate", "bewerbung", "how-to-apply", "apply", "tuition", "studiengaenge",
                      "studiengange", "corsi", "corsi-di-studio", "opleidingen"}
PROGRAMME_TITLE_RX = re.compile(r"\b(?:summer school|winter school|how to apply|admission|tuition|study programme|"
                                r"study program|studiengang|master'?s? programme|bachelor'?s? programme)\b")


def page_kind(page: Page) -> str:
    """'' for a normal page, else why it is not read for people: news, events, job advert, publications."""
    path = fold(unquote(urlsplit(page.url).path)).replace("-", " ").replace("_", " ").replace("/", " ")
    head = fold(page.title + " " + page.h1)
    for words, label in ((["news", "aktuelles", "neuigkeiten", "nieuws", "notizie", "actualites", "noticias",
                           "aktualnosci", "press", "presse", "blog", "pressemitteilung"], "news"),
                         (["events", "event", "veranstaltungen", "termine", "agenda", "eventi", "evenements",
                           "calendar", "kalender"], "events"),
                         (["jobs", "job", "karriere", "career", "careers", "stellen", "stellenangebote", "vacancies",
                           "vacancy", "vacatures", "vacature", "stellenausschreibung", "ausschreibung",
                           "open positions", "offerte di lavoro", "empleo", "rekrutacja"], "job advert"),
                         (["publications", "publikationen", "pubblicazioni", "publicaties", "publicaciones",
                           "publikacje", "bibliography", "schriftenverzeichnis"], "publications")):
        rx = words_rx(words)
        if rx.search(path) or rx.search(head):
            return label
    if re.search(r"/(?:19|20)\d{2}/\d{1,2}/", page.url) or page.article:
        return "news"
    segs = {fold(x) for x in unquote(urlsplit(page.url).path).lower().split("/") if x}
    if segs & PROGRAMME_SEGMENTS or PROGRAMME_TITLE_RX.search(fold(page.title + " " + page.h1)):
        return "study programme"
    body = fold(" ".join(b.text for b in page.blocks[:80]))[:6000]
    if len(set(m.group(0) for m in JOB_TEXT_RX.finditer(body))) >= 2:
        return "job advert"
    return ""


@dataclass
class Hit:
    name: str
    title: str
    title_class: str
    confidence: str
    unit: str
    url: str
    institution_key: str
    field_terms: list
    how: str                       # title before the name / after / next line / section heading
    page_title: str = ""
    external: bool = False
    field_ok: bool = True
    note: str = ""


def identity_tokens(inst) -> set[str]:
    toks = set()
    for text in [inst.name, inst.acronyms] + list(inst.other_names or []):
        for t in re.findall(r"[a-z0-9]+", fold(text)):
            if len(t) >= 3 and t not in {"university", "universitat", "universite", "universita", "universiteit",
                                         "universidad", "the", "and", "for", "school", "institute", "institut",
                                         "of", "technical", "technology", "college", "business", "management",
                                         "economics", "sciences", "science", "research", "center", "centre"}:
                toks.add(t)
    for d in inst.domains:
        toks.add(d.split(".")[0])
    return toks


TOPIC_STOP = set("""
professor professorin professore professoressa professeur professeure profesor profesora profesorka hoogleraar prof
dr phd ph full associate assistant junior senior tenured tenure track endowed fixed term deputy head heads chair
chairholder chaired holder director directora directrice direttore direktor direktorin leiter leiterin member members
department departement dipartimento institute institut faculty school university universitat universita campus
the and of for at in an a der die das des und fur von am im zum zur di del della e de la le et en du van het
show more mehr read profile contact kontakt homepage website office room phone email mail lecturer reader
researcher emeritus univ ass assoc asst apl priv doz habil hab ucz uczelni vice president dean rector rektor
prorektor dekan ordinario ordinaria associato associata ricercatore universites universitair hoofddocent docent
group leader principal investigator team lab clinic klinik since seit visiting now currently
""".split())
UI_WORDS_RX = re.compile(r"\b(?:show more|read more|mehr erfahren|mehr|zum profil|profile|details)\b", re.I)
BRACKET_RX = re.compile(r"\(\s*(?P<t>(?:" + TITLE_TOKEN + r"\s*)+)(?P<n>[^\W\d_][^\W\d_'’-]+(?:[ -][^\W\d_][^\W\d_'’-]+){0,2})\s*\)", re.I)
AFTER_OK_RX = re.compile(r"[ \t]*(?:[,:;|.–—\-/\n]|$)")
HOME_PATH_RX = re.compile(r"^/?(?:(?:[a-z]{2}(?:[-_][a-z]{2})?)(?:\.html?|/)?)?(?:index\.(?:html?|php))?$", re.I)


def topic_words(text: str) -> list[str]:
    t = UI_WORDS_RX.sub(" ", fold(text))
    return [w for w in re.findall(r"[^\W\d_]{4,}", t) if w not in TOPIC_STOP]


def is_homepage(url: str) -> bool:
    return bool(HOME_PATH_RX.match(urlsplit(url).path or "/"))


def extract_people(page: Page, inst, terms: FieldTerms, people_rx: re.Pattern, external: bool = False) -> tuple[list[Hit], int]:
    """People with a professor or PI title on one page, and the number of person entries seen (kept or not).
    Each kept person carries field_ok: the field's terms are in the person's own line or block (chair, group,
    the text next to the name), or, when that text names no topic at all, in the person's unit heading."""
    if is_homepage(page.url):
        return [], 0                        # a homepage shows news and events, not the people of a unit
    cc, category = inst.country, inst.category
    stop = NAME_STOP | inst.stop_words | {fold(t) for label in terms.all_labels() for t in re.findall(r"[^\W\d_]+", label)
                                         if len(t) >= 4}
    stems = tuple(sorted({p.pattern.split(")", 1)[1].replace("\\", "") for _, pats in terms.strong + terms.weak
                          for p in pats if len(p.pattern.split(")", 1)[1]) >= 7}))
    ident = identity_tokens(inst)
    known = list(getattr(inst, "known", []) or [])
    path_text = fold(unquote(urlsplit(page.url).path)).replace("-", " ").replace("_", " ").replace("/", " ")
    is_people_page = bool(people_rx.search(path_text) or people_rx.search(fold(page.title + " " + page.h1)))
    page_unit = clean(page.h1 or page.title)[:150]
    unit_terms = terms.relevant(page.title + " " + page.h1)[0]
    hits: list[Hit] = []
    entries = 0
    section: tuple[str, int, str] | None = None     # (group, level, heading text)
    unit = page_unit
    consumed: set[int] = set()
    blocks = page.blocks
    names_in = [None] * len(blocks)

    def names_of(i):
        if names_in[i] is None:
            b = blocks[i]
            out = []
            if PUB_BLOCK_RX.search(fold(b.text)) and re.search(r"\b(?:19|20)\d{2}\b", b.text):
                names_in[i] = []
                return []
            if DATE_START_RX.search(fold(b.text)) and len(b.text) > 60:
                names_in[i] = []
                return []
            offset = 0
            for line in b.text.split("\n"):
                for s, e, n in find_names(line, stop, stems):
                    if len(b.text) > 350 and s + offset > 100:
                        continue              # narrative: only a name at the very start counts
                    out.append((s + offset, e + offset, n, ""))
                offset += len(line) + 1
            # "Chair of Entrepreneurship (Prof. Patzelt)": the person is the one in the brackets; with only a
            # family name, the full name comes from the finder's people at this institution (unique match only)
            for m in BRACKET_RX.finditer(b.text):
                n = m.group("n")
                if any(s <= m.start("n") < e for s, e, *_ in out):
                    continue
                if len(n.split()) == 1:
                    fam = fold(n)
                    full = [k for k in known if name_tokens(k)[-1:] == [fam] or
                            (name_tokens(k) and _alt(name_tokens(k)[-1]) == _alt(fam))]
                    full = list(dict.fromkeys(full))
                    if len(full) == 1:
                        out.append((m.start("n"), m.end("n"), full[0], "family name completed from the finder's list"))
            out.sort()
            names_in[i] = out
        return names_in[i]

    for i, b in enumerate(blocks):
        names = names_of(i)
        if b.level and not names:
            if i in consumed:
                continue
            grp = heading_group(b.text)
            if grp:
                section = (grp, b.level, b.text)
            else:
                if section and b.level <= section[1]:
                    section = None
                if len(b.text) <= 150 and not b.text.rstrip().endswith(":"):
                    unit = b.text
            continue
        if not names:
            if i in consumed:
                continue
            t = b.text.strip()
            if len(t) <= 60 and (t.endswith(":") or b.level):
                grp = heading_group(t)
                if grp:
                    section = (grp, 7, t)
            continue
        if section and section[0] == "skip":
            continue
        text = b.text
        for j, (s, e, name, name_note) in enumerate(names):
            entries += 1
            nxt = names[j + 1][0] if j + 1 < len(names) else len(text)
            if j + 1 < len(names):
                pm = PREFIX_RX.search(text[max(e, nxt - 80):nxt])
                if pm:
                    nxt = max(e, nxt - 80) + pm.start()
            prev_end = names[j - 1][1] if j else 0
            before = text[max(prev_end, s - 80):s]
            pm = PREFIX_RX.search(before)
            pre = before[pm.start():] if pm else ""
            label = before[: pm.start()] if pm else before
            label = label if re.search(r"[:–-]\s*$", label) and len(label) <= 60 else ""
            after = text[e:nxt][:160]
            if not name_note and re.match(r"\s*\(\s*" + TITLE_TOKEN, after, re.I):
                continue                    # "Big Data (Prof. X)": a chair or course name, not a person
            after_ok = bool(AFTER_OK_RX.match(after)) or bool(name_note)
            how, decision, written = "", None, ""
            if section and section[0] == "status":
                decision, how = ("reject", "listed under '" + clean(section[2])[:40] + "'"), "section"
            for part, where in ((pre, "before"), (label, "label"), (after[:80], "after")):
                if decision is None and part and STATUS_RX.search(fold(part)):
                    decision, how = ("reject", "status (emeritus, visiting, guest, adjunct, honorary or former)"), where
            if decision is None and pre:
                d = classify(pre, cc, category)
                if d:
                    decision, how, written = d, "before", pre
            for part, where in ((label, "label"), (after if after_ok else "", "after")):
                if decision is None and part:
                    d = classify(part, cc, category)
                    if d:
                        decision, how, written = d, where, part
            nexttext = ""
            if len(names) == 1:
                for k in (i + 1, i + 2):
                    if k >= len(blocks) or k in consumed:
                        break
                    nb = blocks[k]
                    if len(nb.text) > 200 or (nb.level and nb.level < 7):
                        break
                    if UI_WORDS_RX.fullmatch(nb.text.strip()):
                        continue
                    nb_names = names_of(k)
                    if any(PREFIX_RX.search(nb.text[max(0, s2 - 60):s2]) for s2, *_ in nb_names):
                        break                   # the next person's entry
                    if decision is None:
                        if nb_names:
                            break
                        d = classify(nb.text, cc, category)
                        if d:
                            decision, how, written = d, "next line", nb.text
                            consumed.add(k)
                            nexttext = nb.text
                        break
                    nexttext = nb.text          # the person's topic line ("Space Mobility and Propulsion")
                    consumed.add(k)
                    break
            if decision is None and len(names) == 1 and i > 0 and (i - 1) not in consumed:
                pb = blocks[i - 1]
                if len(pb.text) <= 60 and not names_of(i - 1) and (not pb.level or pb.level == 7):
                    d = classify(pb.text, cc, category)
                    if d:
                        decision, how, written = d, "line before", pb.text
                        consumed.add(i - 1)
                        k = i + 1          # the unit or topic line after the name ("Medieval History")
                        if k < len(blocks) and k not in consumed and not names_of(k) and len(blocks[k].text) <= 200 \
                                and not (blocks[k].level and blocks[k].level < 7) and classify(blocks[k].text, cc, category) is None:
                            nexttext = blocks[k].text
                            consumed.add(k)
            if decision and decision[0] == "keep" and how != "next line" and nexttext and STATUS_RX.search(fold(nexttext)):
                decision = ("reject", "status (emeritus, visiting, guest, adjunct, honorary or former)")
            if decision is None and section and section[0] in ("role", "keep") and not b.level and after_ok:
                if section[0] == "role":
                    decision = ("reject", "listed under '" + clean(section[2])[:40] + "'")
                else:
                    decision = ("keep", "Professor")
                    written = "(listed under '" + clean(section[2])[:60] + "')"
                how = "section"
            if decision is None or decision[0] != "keep":
                continue
            if not name_note and (not _plausible_name(name) or re.search(r"['’]s$", name)):
                continue
            if re.search(r"[„“\"«»].{30,}[“”\"«»]", text) and len(text) > 120:
                continue                    # a quotation: the name is its source, not a list entry
            cls = decision[1]
            tail = fold(after + " " + (written if how == "next line" else ""))
            if ORG_RX.search(tail[:160]) and not any(re.search(r"(?<![a-z0-9])" + re.escape(t) + r"(?![a-z0-9])", tail)
                                                    for t in ident):
                continue                        # another institution is named next to the person
            who_unit = unit
            if b.level or name_note:
                rest = text.replace(name, " ") if not name_note else text[:s]
                rest = re.sub(r"\(.*?\)", " ", rest)
                rest = clean(PREFIX_RX.sub("", rest)).strip(" ,;:-/(")
                if len(rest) >= 8:
                    who_unit = rest
            own = " ".join(x for x in (label, after if after_ok else "", nexttext,
                                       who_unit if (b.level or name_note) else "") if x)
            own_hit, own_labels = terms.any_hit(own)
            if own_hit:
                field_ok, flabels = True, own_labels
            elif topic_words(own):
                field_ok, flabels = False, []       # the person's own line names another topic
            else:
                field_ok, flabels = terms.any_hit(who_unit)
            if how == "section":
                conf = "medium" if is_people_page else "low"
            elif cls in WEAK_CLASSES or external:
                conf = "medium"
            elif is_people_page and (field_ok or unit_terms):
                conf = "high"
            else:
                conf = "medium"
            title = clean(scrub((pre + " " + (written if written != pre else "")).strip()))
            title = title.strip(" ,;:|-–") or cls
            hits.append(Hit(name=name, title=title[:120], title_class=cls, confidence=conf, unit=clean(who_unit)[:120],
                            url=page.url, institution_key=inst.key, field_terms=flabels, how=how,
                            page_title=clean(page.title)[:120], external=external, field_ok=field_ok,
                            note=name_note))
    # a person's own page (the heading is the person): only that person counts, and the page shows their field
    head = page.h1 or re.split(r"\s[-|–—]\s", page.title)[0]
    head_names = find_names(head, stop, stems) if head and len(head) <= 90 else []
    if len(head_names) == 1 and len(topic_words(PREFIX_RX.sub(" ", head.replace(head_names[0][2], " ")))) <= 1:
        me = head_names[0][2]
        hits = [h for h in hits if same_person(h.name, me)]
        body = " ".join(b.text for b in blocks[:60])[:5000]
        ok, labels = terms.any_hit(body)
        for h in hits:
            h.field_ok, h.field_terms = ok, labels[:6]
            h.unit = h.unit if h.unit and not same_person(h.unit, me) else clean(page.title)[:120]
    if entries >= 3 and not is_people_page:
        for h in hits:              # a list of several people is a people page
            if h.confidence == "medium" and h.how != "section" and h.title_class not in WEAK_CLASSES and not external:
                if h.field_ok:
                    h.confidence = "high"
            elif h.how == "section" and h.confidence == "low":
                h.confidence = "medium"
    return hits, entries


COMMON_WORDS = set("""
big data decision making value chain economic economics policy law property intellectual resources resource systems
system agricultural sustainable sustainability management business marketing digital innovation research science
sciences technology technologies studies study analytics intelligence supply logistics operations finance
accounting strategy strategic international global public private social political corporate organization
organisation design behavior behaviour health sport food energy environment environmental circular economy
applied quantitative methods method entrepreneurial family human computer information data-driven machine
learning artificial network networks markets market consumer production product products process processes
development history medieval modern early late ancient culture cultures society societies media communication
education teaching learning program programme course courses seminar project projects thesis master bachelor
summer school winter center centre office student students alumni career careers news events overview contact
""".split())


def _plausible_name(name: str) -> bool:
    """A person's name, not a noun phrase: at least one word that is not a common subject word."""
    toks = [t for t in re.findall(r"[^\W\d_]+", fold(name)) if len(t) > 1]
    return bool(toks) and not all(t in COMMON_WORDS for t in toks)


# ----------------------------------------------------------------------------------- web client
class Robots(institution_db.Robots):
    def __init__(self, text: str):
        super().__init__(text)
        self.sitemaps = [clean(line.split(":", 1)[1]) for line in (text or "").splitlines()
                         if line.lower().startswith("sitemap:") and ":" in line]


@dataclass
class Resp:
    status: int
    url: str
    text: str = ""
    ctype: str = ""
    note: str = ""


CHALLENGE_RX = re.compile(r"captcha|just a moment|checking your browser|are you a robot|access denied|"
                          r"cf-chl|challenge-platform|ddos protection|bot protection|verify you are human", re.I)
CHALLENGE_TITLE_RX = re.compile(r"<title[^>]*>[^<]*(?:crowdsec|captcha challenge|security challenge|browser challenge|"
                                r"just a moment|attention required|checking your "
                                r"browser|ddos-guard|are you a robot|verify you are human|access denied|bot verification|"
                                r"making sure you(?:'|&#39;)?re not a bot|captcha)[^<]*</title>", re.I)


def is_challenge(r: "Resp") -> bool:
    head = (r.text or "")[:6000]
    if CHALLENGE_TITLE_RX.search(head):
        return True
    return r.status in (403, 429, 503) and (r.note == "cf-ray" or bool(CHALLENGE_RX.search(head)))


class WebClient:
    """Polite reader: robots.txt for every host, one request per site every delay_seconds (or the
    crawl-delay), a scrubbed page cache (no e-mail addresses, no phone numbers), never a search engine."""

    BLOCKED_HOSTS = ("google.", "bing.com", "duckduckgo.com", "yahoo.", "yandex.", "baidu.", "ecosia.",
                     "startpage.", "qwant.", "scholar.google", "linkedin.com", "indeed.", "stepstone.", "xing.com",
                     "glassdoor.", "facebook.com", "twitter.com", "x.com", "instagram.com", "youtube.com")

    def __init__(self, cache_dir: Path, user_agent: str, delay: float = 2.0, cache_days: float = 7,
                 offline: bool = False, fetcher=None, log=print, sleep=time.sleep):
        self.cache_dir = Path(cache_dir)
        self.cache_dir.mkdir(parents=True, exist_ok=True)
        self.ua, self.delay, self.cache_days, self.offline = user_agent, max(2.0, float(delay)), cache_days, offline
        self.fetcher = fetcher
        self.log, self.sleep = log, sleep
        self._robots: dict[str, Robots | None] = {}
        self._blocked: dict[str, str] = {}
        self._next: dict[str, float] = {}
        self._lock = threading.Lock()
        self._host_locks: dict[str, threading.Lock] = {}
        self._local = threading.local()
        self.stats = {"requests": 0, "cache_hits": 0, "robots_refused": 0, "errors": 0, "blocked_sites": 0}

    # ---- low level
    def _session(self):
        s = getattr(self._local, "session", None)
        if s is None:
            s = requests.Session()
            s.headers.update({"User-Agent": self.ua, "Accept-Language": "en,de;q=0.8,*;q=0.5"})
            self._local.session = s
        return s

    def _raw(self, url: str) -> Resp:
        if self.fetcher is not None:
            r = self.fetcher(url)
            if isinstance(r, Resp):
                return r
            status, text = r[0], r[1]
            ctype = r[2] if len(r) > 2 else ("text/xml" if url.endswith(".xml") else "text/html")
            return Resp(status, url, text or "", ctype)
        try:
            r = self._session().get(url, timeout=30, stream=True, allow_redirects=True)
            ctype = r.headers.get("Content-Type", "")
            body = b""
            for chunk in r.iter_content(65536):
                body += chunk
                if len(body) > 4_000_000:
                    break
            r.close()
            if url.lower().endswith(".gz") or body[:2] == b"\x1f\x8b":
                try:
                    body = gzip.decompress(body)
                except OSError:
                    pass
            text = body.decode(r.encoding or "utf-8", errors="replace") if body else ""
            note = "cf-ray" if "cf-ray" in {k.lower() for k in r.headers} else ""
            return Resp(r.status_code, r.url, text, ctype, note)
        except requests.RequestException as exc:
            return Resp(0, url, "", "", f"network error: {exc.__class__.__name__}")

    def _wait(self, host: str, extra: float = 0.0):
        key = reg_domain(host)
        with self._lock:
            lock = self._host_locks.setdefault(key, threading.Lock())
        with lock:
            now = time.time()
            nxt = self._next.get(key, 0.0)
            if nxt > now:
                self.sleep(nxt - now)
            self._next[key] = time.time() + max(self.delay, extra)

    def _cache_path(self, url: str) -> Path:
        k = hashlib.sha1(url.encode("utf-8")).hexdigest()
        return self.cache_dir / k[:2] / f"{k}.json"

    def _cached(self, url: str, days: float) -> Resp | None:
        p = self._cache_path(url)
        if not p.exists():
            return None
        try:
            rec = json.loads(p.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return None
        if self.offline or (time.time() - rec.get("fetched", 0)) / 86400 <= days:
            return Resp(rec.get("status", 0), rec.get("final_url") or url, rec.get("text") or "", rec.get("ctype", ""))
        return None

    def _store(self, url: str, r: Resp):
        p = self._cache_path(url)
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(json.dumps({"url": url, "final_url": r.url, "fetched": time.time(), "status": r.status,
                                 "ctype": r.ctype, "text": scrub(r.text)[:2_000_000]}, ensure_ascii=False),
                     encoding="utf-8")

    # ---- robots and blocking
    def _challenge(self, url: str, r: "Resp") -> "Resp":
        host = host_of(url)
        if host not in self._blocked:
            self._blocked[host] = f"bot protection (a challenge page, HTTP {r.status}); not bypassed"
            self.stats["blocked_sites"] += 1
        return Resp(-1, url, "", "", self._blocked[host])

    def blocked(self, host: str) -> str:
        return self._blocked.get(host, "")

    def robots(self, url: str) -> Robots | None:
        parts = urlsplit(url)
        host = (parts.hostname or "").lower()
        if host in self._robots:
            return self._robots[host]
        robots_url = f"{parts.scheme or 'https'}://{parts.netloc}/robots.txt"
        r = self._cached(robots_url, 1.0)
        if r is None:
            if self.offline:
                r = Resp(404, robots_url)
            else:
                self._wait(host)
                r = self._raw(robots_url)
                self.stats["requests"] += 1
                if r.status:
                    self._store(robots_url, r)
        if r.status == 0 or r.status >= 500 or r.status in (401, 403) and CHALLENGE_RX.search(r.text or ""):
            rob = None              # robots.txt not readable: Google treats the site as closed
            self._blocked[host] = "robots.txt not readable (HTTP %s)" % (r.status or "error")
        else:
            rob = Robots(r.text if r.status < 400 else "")
        self._robots[host] = rob
        return rob

    def allowed(self, url: str) -> tuple[bool, str]:
        host = host_of(url)
        if not host or any(b in host for b in self.BLOCKED_HOSTS):
            return False, "search engines, social and job sites are never read"
        if self._blocked.get(host):
            return False, self._blocked[host]
        rob = self.robots(url)
        if rob is None:
            return False, self._blocked.get(host, "robots.txt not readable")
        if not rob.allowed(url):
            self.stats["robots_refused"] += 1
            return False, "robots.txt does not allow it"
        return True, ""

    def get(self, url: str) -> Resp:
        ok, why = self.allowed(url)
        if not ok:
            return Resp(-1, url, "", "", why)
        r = self._cached(url, self.cache_days)
        if r is not None:
            self.stats["cache_hits"] += 1
            if is_challenge(r):
                return self._challenge(url, r)
            return r
        if self.offline:
            return Resp(-2, url, "", "", "offline: not in the cache")
        host = host_of(url)
        rob = self._robots.get(host)
        self._wait(host, rob.delay if rob else 0.0)
        r = self._raw(url)
        self.stats["requests"] += 1
        if is_challenge(r):
            return self._challenge(url, r)
        if r.status == 0:
            self.stats["errors"] += 1
            return r
        final_host = host_of(r.url)
        if final_host and final_host != host:
            ok, why = self.allowed(r.url)
            if not ok:
                return Resp(-1, r.url, "", "", why)
        r.text = scrub(r.text)
        if r.status < 500:
            self._store(url, r)
        return r


# ----------------------------------------------------------------------------------- institutions
@dataclass
class Inst:
    key: str
    name: str
    country: str
    category: str = "University"             # University, Research institute, Hospital
    category_source: str = ""
    domains: list = field(default_factory=list)
    homepage: str = ""
    openalex_ids: set = field(default_factory=set)
    ror_id: str = ""
    works: int | None = None
    acronyms: str = ""
    other_names: list = field(default_factory=list)
    active: bool = False
    active_why: str = ""
    finder_rows: list = field(default_factory=list)
    confirmed: list = field(default_factory=list)       # finder rows that count toward the target
    seeds: list = field(default_factory=list)
    unit_hints: tuple = ()
    known: list = field(default_factory=list)          # names the finder holds here (lists and below the line)
    unlisted: set = field(default_factory=set)         # ... of them, those not on its main list
    network: str = ""
    parent: str = ""
    reason: str = ""                                    # why the web step could not reach the target
    stop_words: set = field(default_factory=set)
    pages_read: int = 0
    pages_kept: int = 0
    notes: list = field(default_factory=list)
    read: bool = False
    web_field_terms: bool = False

    def as_dict(self) -> dict:
        return {"key": self.key, "name": self.name, "country": self.country, "category": self.category,
                "category_source": self.category_source, "domains": self.domains, "homepage": self.homepage,
                "openalex_ids": sorted(self.openalex_ids), "ror_id": self.ror_id, "works": self.works,
                "active": self.active, "active_why": self.active_why, "pages_read": self.pages_read,
                "pages_kept": self.pages_kept, "notes": self.notes, "read": self.read, "network": self.network,
                "parent": self.parent, "reason": self.reason}


def category_of(category_col, ror_types, oa_type, name="") -> tuple[str, str]:
    c = fold(category_col or "")
    if c in ("other", "company", "funder", "archive"):
        return "Other", "institution database category"
    if c:
        if re.search(r"hosp|clinic|klinik|health|medical cent", c):
            return "Hospital", "institution database category"
        if re.search(r"univ|college|educat|school|hochschul|academ", c):
            return "University", "institution database category"
        return "Research institute", "institution database category"
    t = fold(ror_types or "")
    if t:
        if "healthcare" in t:
            return "Hospital", "derived from the ROR type (" + t + ")"
        if "education" in t:
            return "University", "derived from the ROR type (" + t + ")"
        return "Research institute", "derived from the ROR type (" + t + ")"
    o = fold(oa_type or "")
    if o:
        if "health" in o:
            return "Hospital", "derived from the OpenAlex type (" + o + ")"
        if "univ" in o or "educat" in o:
            return "University", "derived from the OpenAlex type (" + o + ")"
        return "Research institute", "derived from the OpenAlex type (" + o + ")"
    n = fold(name)
    if re.search(r"univers|college|hochschul|school|politec|polytech", n):
        return "University", "derived from the name"
    if re.search(r"hospital|klinik|clinic|ospedale|hopital|szpital|ziekenhuis|sjukhus", n):
        return "Hospital", "derived from the name"
    return "Research institute", "derived from the name"


def is_confirmed(row: dict, count_estimated: bool) -> bool:
    if row.get("rank_source") == "ORCID role title" and row.get("rank") in CONFIRMED_RANKS:
        return True
    return bool(count_estimated and row.get("rank") in ESTIMATED_SENIOR and not row.get("list_band"))


def newest_finder_output(out_dir: Path) -> Path | None:
    files = [p for p in Path(out_dir).glob("Professors_*.json")]
    return max(files, key=lambda p: p.stat().st_mtime) if files else None


def read_below(path: Path) -> list[dict]:
    if not path or not Path(path).exists():
        return []
    with Path(path).open(encoding="utf-8-sig", newline="") as fh:
        return [{"name": r.get("Name", ""), "institution": r.get("Institution", ""),
                 "institution_id": r.get("Institution ID", ""), "openalex_id": r.get("OpenAlex", ""),
                 "reason": r.get("Why below the line", ""), "rank": r.get("Rank", ""),
                 "country": r.get("Country", ""), "score": r.get("Supervisor score", "")}
                for r in csv.DictReader(fh)]


def db_lookup(cfg: dict, oa_ids) -> dict[str, dict]:
    """Institution database rows for OpenAlex institution IDs (works with the old and the new layout)."""
    path = institution_db.db_path(cfg)
    ids = [i for i in oa_ids if i]
    if not path.exists() or not ids:
        return {}
    out: dict[str, dict] = {}
    try:
        conn = institution_db.connect(path)
        cols = {r[1] for r in conn.execute("PRAGMA table_info(orgs)")}
        for i in range(0, len(ids), 400):
            part = ids[i:i + 400]
            if "openalex_id" in cols:
                for r in conn.execute(f"SELECT * FROM orgs WHERE openalex_id IN ({','.join('?' * len(part))})", part):
                    out[r["openalex_id"]] = dict(r)
            rest = [x for x in part if x not in out]
            if rest:
                q = ("SELECT i.openalex_id AS oa_key, o.* FROM oa_inst i JOIN orgs o ON o.ror_id = i.ror_id "
                     f"WHERE i.ror_id != '' AND i.openalex_id IN ({','.join('?' * len(rest))})")
                for r in conn.execute(q, rest):
                    d = dict(r)
                    out[d.pop("oa_key")] = d
        conn.close()
    except sqlite3.Error:
        return out
    return out


def org_key(r: dict) -> str:
    return str(r.get("org_id") or r.get("ror_id") or "")


def inst_from_org(r: dict, cc: str, oa_type: str = "") -> "Inst":
    cat, src = category_of(r.get("category"), r.get("types"), oa_type or r.get("oa_type"), r.get("name"))
    inst = Inst(key=org_key(r), name=r.get("name") or "?", country=(r.get("country") or cc or "").upper(),
                category=cat, category_source=src, domains=[d for d in (r.get("domains") or "").split() if d],
                ror_id=r.get("ror_id") or "", works=int(r.get("works") or 0), acronyms=r.get("acronyms") or "",
                other_names=[x.strip() for x in re.split(r"[;|]", r.get("other_names") or "") if x.strip()][:6])
    inst.network = str(r.get("network") or "")
    inst.parent = str(r.get("parent_name") or "")
    for oid in re.split(r"[,\s]+", (r.get("openalex_ids") or "") + "," + (r.get("openalex_id") or "")):
        if oid.strip():
            inst.openalex_ids.add(oid.strip())
    return inst


def build_institutions(cfg: dict, opts: dict, rows: list[dict], countries: list[str], log=print,
                       db_rows: dict | None = None) -> tuple[dict[str, Inst], list[str]]:
    """Every institution in scope: field-active ones from the database and the finder's lists, and the
    database's inactive ones (for the "No field activity" sheet)."""
    notes = []
    insts: dict[str, Inst] = {}
    by_oa: dict[str, Inst] = {}
    if db_rows is None:
        db_rows = {}
        for cc in countries:
            try:
                got = institution_db.ranked(cfg, cc)
            except (sqlite3.Error, OSError) as exc:
                got = None
                notes.append(f"Institution database not usable ({exc.__class__.__name__}).")
            if got:
                db_rows[cc] = got["rows"]
    if not db_rows:
        notes.append("No institution database with field works for these topics: only institutions with people "
                     "on the finder's lists are used (run build_institution_db.bat for the full picture).")
    has_category = any("category" in r for rs in db_rows.values() for r in rs[:1])
    if db_rows and not has_category:
        notes.append("The institution database has no category column yet: universities, institutes and hospitals "
                     "are told apart by their ROR type (education = university, healthcare = hospital, others = "
                     "institute).")
    for cc, rs in db_rows.items():
        for r in rs:
            if not org_key(r):
                continue
            inst = inst_from_org(r, cc)
            for oid in inst.openalex_ids:
                by_oa[oid] = inst
            if inst.works:
                inst.active, inst.active_why = True, f"{inst.works} field works in the institution database"
            insts[inst.key] = inst
    # finder rows
    oa_ids = {r.get("institution_id") for r in rows if r.get("institution_id")}
    found = db_lookup(cfg, oa_ids - set(by_oa))
    for r in rows:
        oid = r.get("institution_id") or ""
        cc = (r.get("country_code") or "").upper()
        if countries and cc not in countries:
            continue
        inst = by_oa.get(oid)
        if inst is None and oid in found:
            o = found[oid]
            inst = insts.get(org_key(o))
            if inst is None:
                inst = inst_from_org(o, cc, r.get("institution_type"))
                inst.works = 0
                insts[inst.key] = inst
            inst.openalex_ids.add(oid)
            by_oa[oid] = inst
        if inst is None:
            key = "openalex:" + (oid or fold(r.get("institution") or "?"))
            inst = insts.get(key)
            if inst is None:
                cat, src = category_of("", "", r.get("institution_type"), r.get("institution"))
                home = r.get("institution_homepage") or ""
                inst = Inst(key=key, name=r.get("institution") or "?", country=cc, category=cat, category_source=src,
                            domains=[reg_domain(host_of(home))] if host_of(home) else [], homepage=home)
                if oid:
                    inst.openalex_ids.add(oid)
                    by_oa[oid] = inst
                insts[key] = inst
        if not inst.homepage and r.get("institution_homepage"):
            inst.homepage = r["institution_homepage"]
        if not inst.domains and host_of(inst.homepage):
            inst.domains = [reg_domain(host_of(inst.homepage))]
        inst.finder_rows.append(r)
        if not inst.active:
            inst.active, inst.active_why = True, "people on the finder's lists"
        site = r.get("website") or ""
        if host_of(site) and urlsplit(site).path.strip("/") and any(reg_domain(host_of(site)) == reg_domain(d)
                                                                   for d in inst.domains):
            inst.seeds.append(site)
    generic = {"management", "business", "school", "faculty", "department", "institute", "research", "economics",
               "university", "professor", "chair", "history", "staff", "scientific staff"}
    for inst in insts.values():
        inst.stop_words = {t for t in re.findall(r"[^\W\d_]+", fold(inst.name + " " + " ".join(inst.other_names)))
                           if len(t) >= 3}
        inst.confirmed = [r for r in inst.finder_rows if is_confirmed(r, bool(opts.get("count_estimated_ranks")))]
        counts: dict[str, int] = {}
        for r in inst.finder_rows:
            for v in (r.get("department"), r.get("role_org")):
                h = clean(re.sub(r"^(?:department|dept\.?|chair|institute|school|faculty) (?:of|for) ", "", fold(v or "")))
                if 6 <= len(h) <= 60 and h not in generic and not re.search(r"universit|college|hochschule", h) \
                        and not any(t in h for t in inst.stop_words if len(t) > 4):
                    counts[h] = counts.get(h, 0) + 1
        inst.unit_hints = tuple(sorted(counts, key=lambda h: -counts[h])[:15])
        inst.domains = list(dict.fromkeys(reg_domain(d) for d in inst.domains if d))
        inst.seeds = list(dict.fromkeys(inst.seeds))
    return insts, notes


def target_of(inst: Inst, opts: dict) -> int:
    if inst.category == "Other":
        return 0                    # companies, funders, archives and the like: no target
    return int(opts["university_target"] if inst.category == "University" else opts["institute_target"])


# -------------------------------------------------------------------------------------- crawling
@dataclass
class Crawl:
    hits: list = field(default_factory=list)
    pages: list = field(default_factory=list)      # [(url, status, kept for people?, why)]
    field_seen: bool = False
    notes: list = field(default_factory=list)
    reason: str = ""
    js_pages: int = 0
    robots_refused: int = 0
    field_pages: int = 0


def people_regex(cc: str) -> re.Pattern:
    words = []
    for lang in languages_of(cc):
        words += PEOPLE_WORDS.get(lang, [])
    return words_rx(words)


def score_link(url: str, anchor: str, people_rx: re.Pattern, terms: FieldTerms, hints=()) -> int | None:
    try:
        p = urlsplit(url)
    except ValueError:
        return None
    if p.scheme not in ("http", "https"):
        return None
    path = unquote(p.path or "/")
    if SKIP_EXT_RX.search(path) or len(p.query) > 80 or len(url) > 300:
        return None
    txt = fold(path.replace("-", " ").replace("_", " ").replace("/", " ").replace(".html", " ").replace(".php", " ")
               + " " + p.query.replace("=", " ").replace("&", " ") + " " + anchor)
    if SKIP_PAGE_RX.search(txt):
        return None
    s = 0
    if people_rx.search(txt):
        s += 4
    if UNIT_RX.search(txt):
        s += 1
    strong, weak = terms.hits(txt)
    s += 4 * min(len(strong), 2) + min(len(weak), 2)
    if hints and any(h in txt for h in hints):
        s += 3                      # a department named by the finder's people (ORCID) at this institution
    return s


def read_sitemaps(client: WebClient, robots: Robots | None, home: str, limit_files: int, people_rx, terms,
                  base: set[str], log=print, scorer=None) -> list[tuple[int, str]]:
    urls = list(robots.sitemaps if robots else [])
    if not urls:
        urls = [urljoin(home, "/sitemap.xml")]
    found, files = [], 0
    queue = list(dict.fromkeys(urls))
    seen = set()
    score = scorer or (lambda u, a: score_link(u, a, people_rx, terms))
    while queue and files < limit_files:
        sm = queue.pop(0)
        if sm in seen:
            continue
        seen.add(sm)
        r = client.get(sm)
        files += 1
        if r.status != 200 or not r.text:
            continue
        locs = re.findall(r"<loc>\s*([^<\s]+)\s*</loc>", r.text, re.I)
        if not locs and r.text.lstrip()[:4] == "http":
            locs = [x.strip() for x in r.text.splitlines() if x.strip().startswith("http")]     # sitemap.txt
        if re.search(r"<sitemapindex", r.text, re.I):
            kids = sorted(locs, key=lambda u: -(score(u, "") or 0))
            queue = kids[: limit_files * 2] + queue
            continue
        for u in locs[:60000]:
            if reg_domain(host_of(u)) not in base:
                continue
            sc = score(u, "")
            if sc is not None and sc >= 4:
                found.append((sc, u))
    found.sort(key=lambda x: -x[0])
    return found[:300]


LANG_SEG_RX = re.compile(r"^(?:[a-z]{2}(?:[-_][a-z]{2})?|lang|language|index\.html?)$", re.I)


def branch_of(url: str) -> str:
    """host + first meaningful path segment: the part of a site one unit usually lives in."""
    p = urlsplit(url)
    segs = [x for x in (p.path or "/").split("/") if x and not LANG_SEG_RX.match(x)]
    return (p.hostname or "") + "/" + (segs[0].lower() if segs else "")


def parent_of(url: str) -> str:
    p = urlsplit(url)
    path = (p.path or "/").rstrip("/")
    if "/" not in path.strip("/"):
        return ""
    return urlunsplit((p.scheme, p.netloc, path.rsplit("/", 1)[0] + "/", "", ""))


APP_ROOT_RX = re.compile(r'<div[^>]+id=["\'](?:app|root|__next|__nuxt|main-app)["\'][^>]*>\s*</div>|enable javascript|'
                         r'javascript (?:is )?(?:required|disabled)|requires javascript|<app-root', re.I)


def needs_script(raw: str, page: Page) -> bool:
    """An empty page shell that a script fills in the browser (a single-page app)."""
    visible = sum(len(b.text) for b in page.blocks)
    return visible < 300 and raw.count("<script") >= 2 and bool(APP_ROOT_RX.search(raw))


def surname_tokens(inst, names=None) -> set[str]:
    out = set()
    for n in (getattr(inst, "known", []) or []) if names is None else names:
        toks = [t for t in name_tokens(n) if len(t) >= 4]
        if toks:
            out.add(toks[-1])
    return out


HUB_WORDS = ["faculties", "faculty", "fakultaten", "fakultat", "fachbereiche", "fachbereich", "departments", "schools",
             "dipartimenti", "facolta", "faculteiten", "facultades", "facultes", "wydzialy", "instytuty", "katedry",
             "fakulty", "karek", "fakultetai", "fakultates", "teaduskonnad", "tiedekunnat", "fakulteter", "fakulteten",
             "institutes", "institute", "institutionen", "institutter", "laitokset", "lehrstuhle", "lehrstuehle",
             "professuren", "chairs", "seminare", "abteilungen", "departements", "departamentos", "struttura", "strutture",
             "organisation", "organization", "organisatie", "organigramm", "structure", "struktura", "struktur",
             "sezioni", "afdelingen", "vakgroepen", "units", "research units", "fakultaten und institute",
             "faculties and institutes", "organizzazione", "jednostki", "wydzialy i jednostki", "ustavy", "intezetek"]
HUB_RX = words_rx(HUB_WORDS)
NEWS_SEGMENTS = {"tag", "tags", "category", "categories", "kategorie", "articoli", "artikel", "magazine", "blog", "blogs",
                 "bloggen", "news", "nieuws", "notizie", "aktuelles", "actualites", "noticias", "aktualnosci", "press",
                 "presse", "events", "event", "agenda", "veranstaltungen", "kalender", "calendar", "page", "archive",
                 "archiv", "feed", "rss"}
NEWS_HOST_RX = re.compile(r"^(?:magazine|news|blog|blogs|press|presse|nieuws|notizie|events?)\.", re.I)


def twin_key(url: str) -> str:
    """Language twins and spelling variants of one page share a key: /en/x/, /de/x.html and /x count once."""
    p = urlsplit(url)
    segs = [x for x in (p.path or "/").split("/") if x and not LANG_SEG_RX.match(x)]
    if segs:
        segs[-1] = re.sub(r"\.(?:s?html?|php|aspx?)$", "", segs[-1])
    host = (p.hostname or "").lower()
    if host.startswith("www."):
        host = host[4:]
    q = "&".join(x for x in sorted(p.query.split("&")) if x and not x.lower().startswith(("lang=", "language=", "l=")))
    return host + "/" + "/".join(s.lower() for s in segs) + ("?" + q if q else "")


def known_names_regex(inst) -> re.Pattern | None:
    """The finder's people at this institution (lists and below the line), as "given ... family" in folded text."""
    alts = set()
    for n in getattr(inst, "known", []) or []:
        toks = [t for t in name_tokens(n) if len(t) > 1]
        if len(toks) >= 2 and len(toks[-1]) >= 3:
            alts.add(re.escape(toks[0]) + r"\W+(?:[a-z]\w*\W+){0,2}" + re.escape(toks[-1]))
    if not alts:
        return None
    return re.compile(r"(?<![a-z])(?:" + "|".join(sorted(alts)) + r")(?![a-z])")


def crawl_institution(inst: Inst, client: WebClient, terms: FieldTerms, opts: dict, budget: int, log=print,
                      deadline: float | None = None, extract: bool = True) -> Crawl:
    """Read one institution's own site toward the field's units, best page first.

    A link scores by its text and address: a hub of faculties or departments (in the country's languages),
    the field's words in any translation, people and unit words, department names the finder's people give
    in ORCID, and the finder's people themselves (their family names in addresses, their names in link text).
    A page that names two or more of the finder's people is a unit page of the field: its links count more.
    News, tags, events and study programmes are not followed; language twins of a page are read once; at most
    branch_pages pages per site branch until it shows the field, at most 2 profile pages side by side before
    the list above them; the sitemap of each unit site that looks like the field's is read."""
    res = Crawl()
    base = set(inst.domains)
    if not base:
        res.notes.append("no website known")
        res.reason = "no website known"
        return res
    people_rx = people_regex(inst.country)
    nav = terms.nav_tokens()
    surnames = surname_tokens(inst)
    sur_rx = re.compile(r"(?<![a-z])(?:" + "|".join(sorted(map(re.escape, surnames))) + r")(?![a-z])") if surnames else None
    hi = surname_tokens(inst, getattr(inst, "unlisted", set()))
    hi_rx = re.compile(r"(?<![a-z])(?:" + "|".join(sorted(map(re.escape, hi))) + r")(?![a-z])") if hi else None
    known_rx = known_names_regex(inst)
    branch_cap = int(opts.get("branch_pages", 5) or 5)
    homes = []
    if inst.homepage and reg_domain(host_of(inst.homepage)) in base:
        homes.append(inst.homepage)
    homes += [f"https://www.{d}/" for d in inst.domains[:2]]
    heap: list = []
    order = [0]
    seen: set[str] = set()
    seen_twins: set[str] = set()
    branch_reads: dict[str, int] = {}
    branch_good: set[str] = set()
    sibling_reads: dict[str, int] = {}
    sitemap_left = [int(opts.get("sitemaps_per_institution", 3)) + 3]
    sitemap_hosts: set[str] = set()
    js_pages, robots_refused, field_pages = [0], [0], [0]

    def score(url, anchor):
        p = urlsplit(url)
        segs = {x.lower() for x in (p.path or "").split("/") if x}
        if segs & NEWS_SEGMENTS or NEWS_HOST_RX.match(p.hostname or ""):
            return None
        sc = score_link(url, anchor, people_rx, terms, inst.unit_hints)
        if sc is None:
            return None
        a = fold(anchor)
        txt = fold(unquote(url).replace("-", " ").replace("_", " ").replace("/", " ").replace(".", " ") + " " + anchor)
        sc += min(6, sum(w for q, w in nav if q.search(txt)))
        if HUB_RX.search(a) or HUB_RX.search(fold(unquote(p.path).replace("-", " ").replace("_", " ").replace("/", " "))):
            sc += 4
        if hi_rx and hi_rx.search(txt):
            sc += 6                 # a person the finder holds but did not put on its main list: worth confirming
        elif sur_rx and sur_rx.search(txt):
            sc += 2
        if known_rx and known_rx.search(a):
            sc += 4
        return sc

    def push(url, sc, depth, external=False):
        url = url.split("#")[0]
        if url in seen or sc is None or twin_key(url) in seen_twins:
            return
        order[0] += 1
        heapq.heappush(heap, (-(sc * 10 - depth * 4), order[0], url, depth, external, sc))

    def sitemap(host_url):
        h = host_of(host_url)
        if sitemap_left[0] <= 0 or h in sitemap_hosts:
            return
        sitemap_hosts.add(h)
        rob = client.robots(host_url)
        if rob is None:
            return
        n = min(2, sitemap_left[0])
        got = read_sitemaps(client, rob, urlunsplit(("https", h, "/", "", "")), n, people_rx, terms, base, log,
                            scorer=score)
        sitemap_left[0] -= n
        for sc, u in got[:150]:
            push(u, sc, 1)
            if sur_rx and sur_rx.search(fold(unquote(u))) and parent_of(u):
                push(parent_of(u), sc + 1, 1)       # the list page above a finder person's profile

    for h in homes[:1]:
        push(h, 100, 0)
    for sd in inst.seeds[:6]:
        if urlsplit(sd).path.strip("/").count("/") >= 1:
            push(sd, 6, 1)
    rob = client.robots(homes[0]) if homes else None
    if rob is None and homes and client.blocked(host_of(homes[0])):
        res.notes.append(f"{host_of(homes[0])}: {client.blocked(host_of(homes[0]))}")
        alt = f"https://{inst.domains[0]}/"             # the bare domain may still answer
        rob = client.robots(alt)
        if rob is not None:
            homes = [alt]
            heap.clear()
            push(alt, 100, 0)
    if rob is not None:
        sitemap(homes[0])
    pages = 0
    blocked_noted = {host_of(h) for h in homes if client.blocked(host_of(h))}
    while heap and pages < budget:
        if deadline and time.time() > deadline:
            res.notes.append("time limit reached")
            break
        _, _, url, depth, external, sc = heapq.heappop(heap)
        tk = twin_key(url)
        if url in seen or tk in seen_twins:
            continue
        br, par = branch_of(url), parent_of(url)
        if depth > 0 and branch_reads.get(br, 0) >= branch_cap and br not in branch_good and sc < 14:
            continue                        # this part of the site has not shown the field: spend pages elsewhere
        if depth > 0 and par and sibling_reads.get(par, 0) >= 2 and not (sur_rx and sur_rx.search(fold(unquote(url)))):
            if par not in seen:
                push(par, sc + 1, max(0, depth - 1))
            continue                        # a third profile page next to two others: read the list above them
        seen.add(url)
        r = client.get(url)
        if r.status < 0:
            host = host_of(url)
            if client.blocked(host) and host not in blocked_noted:
                blocked_noted.add(host)
                res.notes.append(f"{host}: {client.blocked(host)}")
            if "robots.txt does not allow" in (r.note or ""):
                robots_refused[0] += 1
            res.pages.append((url, "not read", False, r.note))
            continue
        seen_twins.add(tk)
        if r.url and r.url != url:
            seen_twins.add(twin_key(r.url))
        pages += 1
        branch_reads[br] = branch_reads.get(br, 0) + 1
        if par:
            sibling_reads[par] = sibling_reads.get(par, 0) + 1
        if r.status != 200 or not r.text or ("html" not in (r.ctype or "html").lower() and "<html" not in r.text[:2000].lower()):
            res.pages.append((url, r.status, False, r.note or "not an HTML page"))
            continue
        page = parse_page(r.text, r.url or url)
        if needs_script(r.text, page):
            js_pages[0] += 1
            res.pages.append((r.url or url, r.status, False, "the page is built by JavaScript; nothing to read"))
            continue
        relevant, labels = terms.relevant(page.text)
        kind = page_kind(page)
        density = len({m.group(0) for m in known_rx.finditer(fold(page.text))}) if known_rx else 0
        kept = (relevant or density >= 2) and not kind
        if relevant:
            res.field_seen = True
            field_pages[0] += 1
        why = kind or ("" if kept else "no field terms")
        if kept and extract:
            hits, entries = extract_people(page, inst, terms, people_rx, external=external)
            res.hits += hits
            if any(h.field_ok for h in hits) or density >= 2:
                branch_good.add(br)
            why = f"{len(hits)} kept of {entries} people" + (f"; {density} of the finder's people named" if density else "")
        res.pages.append((r.url or url, r.status, kept, why))
        if kind in ("news", "events", "job advert", "publications"):
            continue                        # links in news items lead to more news
        if external:
            continue
        bonus = (2 if relevant else -2) + (4 if density >= 2 else 0)
        for link, anchor in page.links:
            lh = host_of(link)
            if not lh:
                continue
            same = reg_domain(lh) in base
            s2 = score(link, anchor)
            if s2 is None:
                continue
            if same and lh not in sitemap_hosts and lh != host_of(url) and s2 >= 6:
                sitemap(link)               # a unit's own site that looks like the field's: its sitemap first
            if same and depth < 6 and s2 >= 1:
                push(link, s2 + bonus, depth + 1)
            elif not same and s2 >= 6 and depth < 3 and not any(b in lh for b in WebClient.BLOCKED_HOSTS):
                push(link, s2 - 2, depth + 1, external=True)    # a unit's own site, linked from the institution
    res.js_pages, res.robots_refused, res.field_pages = js_pages[0], robots_refused[0], field_pages[0]
    return res


# -------------------------------------------------------------------------------------- matching
class FinderIndex:
    def __init__(self, rows: list[dict], below: list[dict]):
        self.rows, self.below = rows, below
        self.by_inst: dict[str, list] = {}
        self.by_key: dict[str, list] = {}
        for r in rows:
            self.by_inst.setdefault(r.get("institution_id") or "", []).append(r)
            self.by_key.setdefault(name_key(r.get("name") or ""), []).append(r)
        self.below_by_inst: dict[str, list] = {}
        self.below_by_key: dict[str, list] = {}
        for r in below:
            self.below_by_inst.setdefault(r.get("institution_id") or "", []).append(r)
            self.below_by_key.setdefault(name_key(r.get("name") or ""), []).append(r)

    def listed(self, name: str, inst: Inst) -> tuple[dict | None, str]:
        for oid in inst.openalex_ids:
            for r in self.by_inst.get(oid, []):
                if same_person(name, r.get("name") or ""):
                    return r, ""
        for r in self.by_key.get(name_key(name), []):
            if (r.get("country_code") or "").upper() == inst.country and same_person(name, r.get("name") or ""):
                return r, f"listed under {r.get('institution')}"
        return None, ""

    def below_line(self, name: str, inst: Inst) -> dict | None:
        for oid in inst.openalex_ids:
            for r in self.below_by_inst.get(oid, []):
                if same_person(name, r.get("name") or ""):
                    return r
        return None


def openalex_search(http: Http, key: str | None, name: str, inst: Inst) -> dict | None:
    params = {"search": name, "per-page": 10,
              "select": "id,display_name,display_name_alternatives,last_known_institutions,works_count,orcid"}
    if inst.openalex_ids:
        params["filter"] = "affiliations.institution.id:" + "|".join(sorted(inst.openalex_ids)[:10])
    else:
        params["filter"] = "last_known_institutions.country_code:" + inst.country.lower()
    if key:
        params["api_key"] = key
    data = http.get_json("https://api.openalex.org/authors", params=params)
    for a in (data or {}).get("results") or []:
        names = [a.get("display_name") or ""] + list(a.get("display_name_alternatives") or [])
        if any(same_person(name, n) for n in names):
            return a
    return None


# ---------------------------------------------------------------------------------------- people
@dataclass
class Person:
    name: str
    institution: Inst
    hits: list = field(default_factory=list)
    outcome: str = ""            # already listed / in OpenAlex, not listed / not in OpenAlex
    reason: str = ""
    finder_row: dict | None = None
    openalex_id: str = ""
    openalex_name: str = ""

    @property
    def best(self) -> Hit:
        return max(self.hits, key=lambda h: (CONFIDENCE_ORDER[h.confidence], h.how != "section", len(h.title)))

    @property
    def confidence(self) -> str:
        c = max(CONFIDENCE_ORDER[h.confidence] for h in self.hits)
        if c == 2 and len({h.url for h in self.hits}) >= 2:
            c = 3 if any(h.how != "section" for h in self.hits) else 2
        return {3: "high", 2: "medium", 1: "low"}[c]


def merge_hits(hits: list[Hit], insts: dict[str, Inst]) -> list[Person]:
    people: list[Person] = []
    by_inst: dict[str, list[Person]] = {}
    for h in hits:
        lst = by_inst.setdefault(h.institution_key, [])
        for p in lst:
            if same_person(h.name, p.name):
                p.hits.append(h)
                if len(name_tokens(h.name)) > len(name_tokens(p.name)) and not re.search(r"\b\w\.", h.name):
                    p.name = h.name
                break
        else:
            p = Person(h.name, insts[h.institution_key], [h])
            lst.append(p)
            people.append(p)
    return people


def scholar_link(p: Person) -> tuple[str, str]:
    r = p.finder_row or {}
    if r.get("scholar_url") and r.get("scholar_source") and r.get("scholar_source") != "Search link":
        return r["scholar_url"], f"profile ({r['scholar_source']})"
    q = quote_plus(f"{p.name} {p.institution.name}")
    return f"https://scholar.google.com/citations?view_op=search_authors&mauthors={q}", "search link (not checked)"


def search_links(inst: Inst, terms: FieldTerms, cfg: dict) -> dict:
    domain = inst.domains[0] if inst.domains else ""
    langs = languages_of(inst.country)
    local = [x for x in langs if x != "en"]
    term = ""
    prof = cfg.get("field_profile") if isinstance(cfg.get("field_profile"), dict) else {}
    trans = prof.get("translations") if isinstance(prof.get("translations"), dict) else {}
    for kw, labels in trans.items():
        for lang in local:
            names = (labels or {}).get(lang)
            if names:
                term = names[0] if isinstance(names, list) else str(names)
                break
        if term:
            break
    if not term:
        term = (terms.strong or terms.weak or [("", [])])[0][0]
    words = []
    for lang in (local[:1] or ["en"]) + ["en"]:
        words += TITLE_WORDS.get(lang, [])
    words = list(dict.fromkeys(words))[:4]
    q = f'site:{domain} "{term}" (' + " OR ".join(f'"{w}"' if " " in w else w for w in words) + ")"
    return {"query": q, "google": "https://www.google.com/search?q=" + quote_plus(q),
            "bing": "https://www.bing.com/search?q=" + quote_plus(q),
            "duckduckgo": "https://duckduckgo.com/?q=" + quote_plus(q)}


# ----------------------------------------------------------------------------------------- run
class Logger:
    def __init__(self, path: Path | None):
        self.fh = None
        if path:
            path.parent.mkdir(parents=True, exist_ok=True)
            self.fh = path.open("a", encoding="utf-8")
        self.lock = threading.Lock()

    def __call__(self, msg: str):
        line = f"{datetime.now():%H:%M:%S} {msg}"
        with self.lock:
            try:
                print(line, flush=True)
            except UnicodeEncodeError:
                print(line.encode("ascii", "replace").decode(), flush=True)
            if self.fh:
                self.fh.write(line + "\n")
                self.fh.flush()


def settings(cfg: dict) -> dict:
    opts = dict(DEFAULTS)
    user = cfg.get("web_complement") if isinstance(cfg.get("web_complement"), dict) else {}
    opts.update({k: v for k, v in user.items() if v is not None})
    opts["countries"] = institution_db.codes(opts.get("countries"))
    return opts


class Runner:
    def __init__(self, cfg: dict, log=print, fetcher=None, http: Http | None = None, offline: bool = False):
        self.cfg, self.log = cfg, log
        self.opts = settings(cfg)
        self.terms = field_terms_from(cfg, self.opts, log)
        cache = Path(cfg["cache_dir"]) / "web_pages"
        self.client = WebClient(cache, self.opts["user_agent"], float(self.opts["delay_seconds"]),
                                float(self.opts["page_cache_days"]), offline=offline, fetcher=fetcher, log=log)
        self.key = (cfg.get("openalex_api_key") or "").strip() or None
        self.http = http or Http(cfg["cache_dir"], "ProfessorFinder/1.0 (web complement)", cache_days=30, log=log,
                                 offline=offline)
        self.notes: list[str] = []
        self.oa_searches = 0

    # ---- inputs
    def finder_output(self, path=None) -> tuple[list[dict], list[dict], Path | None]:
        want = path or self.opts.get("finder_output") or "auto"
        if str(want).lower() == "auto":
            p = newest_finder_output(Path(self.cfg["output_dir"]))
        else:
            p = Path(str(want))
            if not p.is_absolute():
                p = Path(self.cfg["output_dir"]) / p
        if p is None or not p.exists():
            self.notes.append("No finder output found: every institution counts as having no confirmed professor.")
            return [], [], None
        rows = json.loads(p.read_text(encoding="utf-8"))
        below = read_below(p.with_name(p.stem + "_below_the_line.csv"))
        self.log(f"Finder output: {p.name}: {sum(1 for r in rows if not r.get('list_band'))} on the main list, "
                 f"{sum(1 for r in rows if r.get('list_band'))} more candidates, {len(below):,} below the line")
        return rows, below, p

    # ---- the automatic part
    def run(self, only_institutions=None, ignore_targets=False, finder_path=None, countries=None,
            estimate_only=False) -> dict:
        t0 = time.time()
        deadline = t0 + float(self.opts["max_minutes"]) * 60 if float(self.opts["max_minutes"] or 0) > 0 else None
        rows, below, fpath = self.finder_output(finder_path)
        ccs = institution_db.codes(countries) or self.opts["countries"] or sorted(
            {(r.get("country_code") or "").upper() for r in rows if r.get("country_code")})
        insts, notes = build_institutions(self.cfg, self.opts, rows, ccs, self.log)
        self.notes += notes
        if not self.terms.strong and not self.terms.weak:
            self.notes.append("No field terms: set web_complement.field_terms or build the field in the app.")
        self.log(f"Field terms: {len(self.terms.strong)} main, {len(self.terms.weak)} supporting "
                 f"({', '.join(self.terms.all_labels()[:8])}{' ...' if len(self.terms.all_labels()) > 8 else ''})")
        index = FinderIndex(rows, below)
        for inst in insts.values():
            names = [r.get("name") or "" for r in inst.finder_rows]
            for oid in inst.openalex_ids:
                names += [r.get("name") or "" for r in index.below_by_inst.get(oid, [])]
            inst.known = list(dict.fromkeys(n for n in names if n))
            inst.unlisted = {n for n in names[len(inst.finder_rows):] if n} | \
                {r.get("name") for r in inst.finder_rows if r.get("list_band") and r.get("name")}
        chosen = self._worklist(insts, only_institutions, ignore_targets)
        if estimate_only:
            pages = len(chosen) * int(self.opts["pages_per_institution"])
            self.log(f"Estimate only: {len(chosen)} institutions to read, up to {pages:,} pages "
                     f"(about {pages * 2.5 / 60 / max(1, int(self.opts['parallel_sites'])):.0f} minutes).")
            return {"institutions": insts, "chosen": chosen, "people": []}
        unis = [i for i in chosen if i.category == "University"]
        others = [i for i in chosen if i.category != "University"]
        hits = []
        for label, group in (("universities (target %s)" % self.opts["university_target"], unis),
                             ("research institutes and hospitals (target %s)" % self.opts["institute_target"], others)):
            if group:
                self.log(f"Search: {len(group)} {label}")
                hits += self._read(group, deadline)
        if float(self.opts.get("inactive_pages") or 0) > 0:
            hits += self._read_inactive(insts, ccs, deadline)
        people = merge_hits(hits, insts)
        self._match(people, index)
        people = self._field_filter(people)
        result = {"institutions": insts, "chosen": chosen, "people": people, "finder_path": fpath,
                  "countries": ccs, "minutes": (time.time() - t0) / 60}
        return result

    def _worklist(self, insts: dict[str, Inst], only=None, ignore_targets=False) -> list[Inst]:
        if only:
            wanted = [fold(x) for x in only]
            chosen = [i for i in insts.values()
                      if any(w in {fold(i.key), fold(i.ror_id)} | {fold(o) for o in i.openalex_ids}
                             or (len(w) > 6 and w in fold(i.name)) for w in wanted)]
            self.log(f"Institutions chosen by name or ID: {len(chosen)} of {len(only)} asked for")
            return chosen
        per_cc: dict[tuple, list] = {}
        for i in insts.values():
            if not i.active or i.category == "Other":
                continue
            if not ignore_targets and len(i.confirmed) >= target_of(i, self.opts):
                continue
            per_cc.setdefault((i.country, i.category == "University"), []).append(i)
        chosen = []
        for (cc, uni), lst in sorted(per_cc.items()):
            key = "institutions_per_country" if uni else "institutes_per_country"
            cap = int(self.opts.get(key) or 0)
            lst.sort(key=lambda i: (-(i.works or 0), -len(i.finder_rows), i.name))
            for k, i in enumerate(lst):
                if cap and k >= cap:
                    i.notes.append(f"not read: beyond the {cap} most field-active "
                                   f"{'universities' if uni else 'institutes and hospitals'} of {cc} ({key})")
                    i.reason = f"not read this run ({key})"
                    continue
                chosen.append(i)
        maxn = int(self.opts["max_institutions"] or 0)
        if maxn and len(chosen) > maxn:
            for i in chosen[maxn:]:
                i.notes.append("not read: max_institutions reached")
            chosen = chosen[:maxn]
        unis = sum(1 for i in chosen if i.category == "University")
        self.log(f"Worklist: {len(chosen)} institutions below target ({unis} universities, "
                 f"{len(chosen) - unis} institutes and hospitals)")
        return chosen

    def _read(self, chosen: list[Inst], deadline, budget=None, extract=True) -> list[Hit]:
        budget = int(budget or self.opts["pages_per_institution"])
        hits: list[Hit] = []
        lock = threading.Lock()
        done = [0]

        def one(inst: Inst):
            if deadline and time.time() > deadline:
                inst.notes.append("not read: time limit (max_minutes)")
                return
            try:
                res = crawl_institution(inst, self.client, self.terms, self.opts, budget, self.log, deadline, extract)
            except Exception as exc:          # one failing site never stops the run
                inst.notes.append(f"error: {exc.__class__.__name__}: {str(exc)[:120]}")
                res = Crawl()
            inst.read = True
            inst.pages_read = sum(1 for p in res.pages if p[1] != "not read")
            inst.pages_kept = sum(1 for p in res.pages if p[2])
            inst.web_field_terms = res.field_seen
            inst.notes += res.notes
            blocked = [n for n in res.notes if "bot protection" in n or "robots.txt not readable" in n]
            if res.reason:
                inst.reason = res.reason
            elif blocked and inst.pages_kept == 0:
                inst.reason = "the site answers with bot protection; open it in your own browser (" + blocked[0] + ")"
            elif res.js_pages >= 2 and inst.pages_kept <= 1:
                inst.reason = f"{res.js_pages} pages are built by JavaScript (staff lists); the tool reads plain HTML only"
            elif res.robots_refused >= 3 and inst.pages_kept <= 1:
                inst.reason = f"robots.txt closes {res.robots_refused} of the pages it wanted (often addresses with '?')"
            elif inst.pages_kept == 0:
                inst.reason = (f"no page with your field's terms in {inst.pages_read} pages read; the field's unit may sit "
                               "deeper or on its own site")
            else:
                inst.reason = "pages with your field read, but too few professors or PIs of your field on them"
            inst.crawl_pages = res.pages
            with lock:
                hits.extend(res.hits)
                done[0] += 1
                self.log(f"  [{done[0]}/{len(chosen)}] {inst.country} {inst.name[:60]}: {inst.pages_read} pages, "
                         f"{inst.pages_kept} with field terms, {len(res.hits)} people with a title"
                         + (f" ({'; '.join(res.notes)[:120]})" if res.notes else ""))

        workers = max(1, int(self.opts.get("parallel_sites") or 1))
        if workers == 1 or self.client.fetcher is not None:
            for inst in chosen:
                one(inst)
        else:
            with ThreadPoolExecutor(max_workers=workers) as pool:
                list(pool.map(one, chosen))
        return hits

    def _read_inactive(self, insts: dict[str, Inst], ccs, deadline) -> list[Hit]:
        cap = int(self.opts.get("inactive_per_country") or 0)
        todo = []
        for cc in ccs:
            lst = [i for i in insts.values() if i.country == cc and not i.active and i.domains]
            todo += lst[:cap] if cap else lst
        if not todo:
            return []
        self.log(f"Checking {len(todo)} institutions without field works for field terms on their website")
        hits = self._read(todo, deadline, budget=int(self.opts["inactive_pages"]))
        for i in todo:
            if i.web_field_terms:
                i.active, i.active_why = True, "field terms found on its website"
        return [h for h in hits if insts[h.institution_key].active]

    def _field_filter(self, people: list[Person]) -> list[Person]:
        """A person is kept when the field shows next to them on a page (their own line, block or unit), or
        when the finder holds them at this institution (their OpenAlex papers are in the field)."""
        kept, dropped = [], []
        for p in people:
            if any(h.field_ok for h in p.hits) or p.finder_row is not None:
                kept.append(p)
            else:
                dropped.append(p)
        self.dropped = dropped
        if dropped:
            self.log(f"Left out {len(dropped)} people whose own line or unit does not show the field "
                     f"(e.g. {', '.join(p.name for p in dropped[:4])})")
        return kept

    def _match(self, people: list[Person], index: FinderIndex):
        unknown = []
        for p in people:
            row, where = index.listed(p.name, p.institution)
            if row is not None:
                p.finder_row, p.outcome = row, "already listed"
                p.reason = ("More candidates" if row.get("list_band") else "main list") + (f"; {where}" if where else "")
                p.openalex_id = row.get("openalex_id") or ""
                continue
            b = index.below_line(p.name, p.institution)
            if b is not None:
                p.outcome, p.openalex_id = "in OpenAlex, not listed", b.get("openalex_id") or ""
                p.reason = "below the finder's line: " + (b.get("reason") or "")
                continue
            if not any(h.field_ok for h in p.hits):
                p.outcome, p.reason = "not in OpenAlex", "not checked (outside the field)"
                continue
            unknown.append(p)
        if not unknown:
            return
        allowance = 1.0 if self.key else 0.10
        cap_usd = float(self.opts["max_openalex_share"]) * allowance
        est = len(unknown) * 0.001
        self.log(f"OpenAlex author search for {len(unknown)} people not on the finder's lists: about ${est:.3f} = "
                 f"{est / allowance:.1%} of the free daily allowance (limit {float(self.opts['max_openalex_share']):.0%})")
        if not self.opts.get("openalex_match"):
            for p in unknown:
                p.outcome, p.reason = "not in OpenAlex", "not checked in OpenAlex (openalex_match: false)"
            return
        start = self.http.stats["openalex_cost_usd"]
        for p in unknown:
            spent = self.http.stats["openalex_cost_usd"] - start
            if spent + 0.001 > cap_usd or (self.oa_searches + 1) * 0.001 > cap_usd:
                p.outcome, p.reason = "not in OpenAlex", "not checked: the OpenAlex share for this run is used up"
                continue
            try:
                a = openalex_search(self.http, self.key, p.name, p.institution)
                self.oa_searches += 1
            except BudgetExhausted:
                p.outcome, p.reason = "not in OpenAlex", "not checked: the OpenAlex daily allowance is used up"
                continue
            if a:
                p.outcome = "in OpenAlex, not listed"
                p.openalex_id = (a.get("id") or "").rsplit("/", 1)[-1]
                p.openalex_name = a.get("display_name") or ""
                p.reason = (f"OpenAlex profile with {a.get('works_count', 0)} works; the finder did not list them "
                            "(no or few field papers in the topic window, or placed at another institution)")
            else:
                p.outcome, p.reason = "not in OpenAlex", "no OpenAlex profile at this institution (new hire, or not in OpenAlex)"

    # ---- the semi-manual part
    def from_worklist(self, xlsx: Path) -> dict:
        from openpyxl import load_workbook
        prev = json.loads(xlsx.with_suffix(".json").read_text(encoding="utf-8")) if xlsx.with_suffix(".json").exists() else {}
        book = load_workbook(xlsx, read_only=True, data_only=True)
        if "Worklist (your turn)" not in book.sheetnames:
            raise ValueError(f"{xlsx.name} has no sheet 'Worklist (your turn)'.")
        ws = book["Worklist (your turn)"]
        rows_iter = ws.iter_rows(values_only=True)
        header = [clean(h) for h in next(rows_iter)]
        col = {h: k for k, h in enumerate(header)}
        kcol, pcol = col.get("Institution key"), col.get("Paste the right page address here")
        if kcol is None or pcol is None:
            raise ValueError("The worklist sheet is missing its 'Institution key' or paste column.")
        pasted: dict[str, list[str]] = {}
        for row in rows_iter:
            key, cell = row[kcol], row[pcol]
            urls = [u for u in re.split(r"[\s;,]+", str(cell or "")) if u.startswith(("http://", "https://"))]
            if key and urls:
                pasted.setdefault(str(key), []).extend(urls)
        book.close()
        finder_path = prev.get("finder_output") or None
        rows, below, fpath = self.finder_output(finder_path)
        insts = {}
        for d in prev.get("institutions") or []:
            inst = Inst(key=d["key"], name=d["name"], country=d["country"], category=d.get("category", "University"),
                        category_source=d.get("category_source", ""), domains=d.get("domains") or [],
                        homepage=d.get("homepage") or "", openalex_ids=set(d.get("openalex_ids") or []),
                        ror_id=d.get("ror_id") or "", works=d.get("works"), active=d.get("active", True),
                        active_why=d.get("active_why", ""))
            inst.stop_words = {t for t in re.findall(r"[^\W\d_]+", fold(inst.name)) if len(t) >= 3}
            insts[inst.key] = inst
        for r in rows:
            for inst in insts.values():
                if r.get("institution_id") in inst.openalex_ids:
                    inst.finder_rows.append(r)
        for inst in insts.values():
            inst.confirmed = [r for r in inst.finder_rows if is_confirmed(r, bool(self.opts.get("count_estimated_ranks")))]
        self.log(f"Worklist: {sum(len(v) for v in pasted.values())} pasted addresses for {len(pasted)} institutions")
        hits: list[Hit] = []
        for key, urls in pasted.items():
            inst = insts.get(key)
            if inst is None:
                self.log(f"  unknown institution key {key}; skipped")
                continue
            people_rx = people_regex(inst.country)
            for u in urls[:10]:
                r = self.client.get(u)
                if r.status != 200 or not r.text:
                    inst.notes.append(f"pasted page not read: {u} ({r.note or r.status})")
                    self.log(f"  {inst.name[:50]}: {u} not read ({r.note or r.status})")
                    continue
                page = parse_page(r.text, r.url or u)
                kind = page_kind(page)
                if kind:
                    inst.notes.append(f"pasted page is a {kind}; not used: {u}")
                    continue
                own = reg_domain(host_of(r.url or u)) in set(inst.domains)
                got, entries = extract_people(page, inst, self.terms, people_rx, external=not own)
                inst.read = True
                inst.pages_read += 1
                inst.pages_kept += 1
                if not own:
                    inst.notes.append(f"pasted page on another site ({host_of(u)}); confidence at most medium")
                hits += got
                self.log(f"  {inst.name[:50]}: {u}: {len(got)} of {entries} people kept")
        people = merge_hits(hits, insts)
        self._match(people, FinderIndex(rows, below))
        old = prev.get("people") or []
        return {"institutions": insts, "chosen": [i for i in insts.values() if i.key in pasted], "people": people,
                "previous_people": old, "finder_path": fpath, "countries": sorted({i.country for i in insts.values()}),
                "minutes": 0}


# ---------------------------------------------------------------------------------------- output
def person_dict(p: Person) -> dict:
    b = p.best
    urls = list(dict.fromkeys(h.url for h in sorted(p.hits, key=lambda h: -CONFIDENCE_ORDER[h.confidence])))
    sch, sch_src = scholar_link(p)
    r = p.finder_row or {}
    return {"name": p.name, "title": b.title, "title_class": b.title_class, "confidence": p.confidence,
            "unit": b.unit, "institution": p.institution.name, "institution_key": p.institution.key,
            "institution_openalex_ids": sorted(p.institution.openalex_ids), "ror_id": p.institution.ror_id,
            "country_code": p.institution.country, "category": p.institution.category, "outcome": p.outcome,
            "reason": p.reason, "openalex_id": p.openalex_id, "finder_name": r.get("name", ""),
            "list_band": (r.get("list_band") or "Main list") if r else "", "finder_rank": r.get("rank", ""),
            "finder_rank_source": r.get("rank_source", ""), "evidence_url": urls[0], "evidence_urls": urls[:5],
            "field_terms": list(dict.fromkeys(t for h in p.hits for t in h.field_terms))[:6],
            "how": b.how, "scholar_url": sch, "scholar_source": sch_src, "found_by": "institution website"}


def count_after(inst: Inst, people: list[dict], opts: dict) -> int:
    need = CONFIDENCE_ORDER.get(str(opts.get("count_confidence", "medium")), 2)
    names = [r.get("name") or "" for r in inst.confirmed]
    for p in people:
        if p["institution_key"] != inst.key or CONFIDENCE_ORDER[p["confidence"]] < need:
            continue
        if not any(same_person(p["name"], n) for n in names):
            names.append(p["name"])
    return len(names)


def write_outputs(result: dict, runner: Runner, out_dir: Path, tag: str = "", suffix: str = "") -> tuple[Path, Path]:
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    opts, cfg = runner.opts, runner.cfg
    insts: dict[str, Inst] = result["institutions"]
    people = [person_dict(p) for p in result["people"]]
    for old in result.get("previous_people") or []:
        if not any(o["institution_key"] == old.get("institution_key") and same_person(o["name"], old.get("name", ""))
                   for o in people):
            people.append(old)
    people.sort(key=lambda d: (d["country_code"], d["institution"], -CONFIDENCE_ORDER[d["confidence"]], d["name"]))
    new = [d for d in people if d["outcome"] != "already listed"]
    confirmed = [d for d in people if d["outcome"] == "already listed"]
    chosen_keys = {i.key for i in result.get("chosen") or []}
    stamp = datetime.now().strftime("%Y-%m-%d")
    clean_tag = "".join(c for c in tag if c.isalnum() or c in "-_")
    stem = f"Web_complement_{stamp}" + (f"_{clean_tag}" if clean_tag else "") + suffix
    out_dir.mkdir(parents=True, exist_ok=True)
    xlsx = out_dir / f"{stem}.xlsx"
    if xlsx.exists():
        stem += datetime.now().strftime("_%H%M%S")
        xlsx = out_dir / f"{stem}.xlsx"
    js = out_dir / f"{stem}.json"
    book = Workbook()
    bold = Font(bold=True)
    head_fill = PatternFill("solid", fgColor="DDEBF7")

    def sheet(title, headers, widths, first=False):
        ws = book.active if first else book.create_sheet(title)
        ws.title = title
        ws.append(headers)
        for c in ws[1]:
            c.font, c.fill = bold, head_fill
            c.alignment = Alignment(wrap_text=True, vertical="top")
        for c, w in zip(ws[1], widths):
            ws.column_dimensions[c.column_letter].width = w
        ws.freeze_panes = "A2"
        return ws

    def add(ws, values):
        ws.append([v if not isinstance(v, (list, set)) else "; ".join(map(str, v)) for v in values])
        for c in ws[ws.max_row]:
            if isinstance(c.value, str):
                c.value = scrub(c.value) if not c.value.startswith("http") else c.value
                if c.value.startswith(("https://", "http://")):
                    c.hyperlink = c.value
                    c.style = "Hyperlink"

    ws = sheet("New people", ["Country", "Institution", "Category", "Name", "Title as written", "Title class",
                              "Confidence", "Unit", "Outcome", "Why", "Evidence link", "More evidence", "Field terms",
                              "OpenAlex", "Google Scholar", "Scholar link is"],
               [8, 34, 14, 26, 40, 20, 11, 36, 22, 50, 50, 40, 26, 34, 40, 22], first=True)
    for d in new:
        add(ws, [d["country_code"], d["institution"], d["category"], d["name"], d["title"], d["title_class"],
                 d["confidence"], d["unit"], d["outcome"], d["reason"], d["evidence_url"], d["evidence_urls"][1:],
                 d["field_terms"], f"https://openalex.org/{d['openalex_id']}" if d["openalex_id"] else "",
                 d["scholar_url"], d["scholar_source"]])
    ws.auto_filter.ref = ws.dimensions
    ws = sheet("Confirmed titles", ["Country", "Institution", "Name on the web", "Name in the finder", "Finder list",
                                    "Finder rank", "Rank source", "Title on the web", "Title class", "Confidence",
                                    "Unit", "Evidence link", "OpenAlex", "Google Scholar"],
               [8, 34, 26, 26, 16, 30, 24, 40, 20, 11, 36, 50, 34, 40])
    for d in confirmed:
        add(ws, [d["country_code"], d["institution"], d["name"], d["finder_name"], d["list_band"], d["finder_rank"],
                 d["finder_rank_source"], d["title"], d["title_class"], d["confidence"], d["unit"], d["evidence_url"],
                 f"https://openalex.org/{d['openalex_id']}" if d["openalex_id"] else "", d["scholar_url"]])
    ws.auto_filter.ref = ws.dimensions
    status_rows = []
    for inst in insts.values():
        if not inst.active:
            continue
        before = len(inst.confirmed)
        tgt = target_of(inst, opts)
        if before >= tgt and inst.key not in chosen_keys:
            continue
        after = count_after(inst, people, opts)
        status_rows.append((inst, before, after, tgt))
    status_rows.sort(key=lambda x: (x[2] >= x[3], x[0].country, -(x[0].works or 0), x[0].name))
    heads = ["Country", "Institution", "Category", "Network or parent", "Field works (database)", "Active because",
             "Confirmed by the finder", "After the web step", "Target", "Status", "Why still below", "Pages read",
             "Pages with field terms", "Website", "Notes"]
    widths = [8, 40, 16, 26, 12, 34, 12, 12, 8, 26, 50, 9, 11, 30, 60]
    wu = sheet("Universities below target", heads, widths)
    wi = sheet("Institutes below target", heads, widths)
    worklist = []
    for inst, before, after, tgt in status_rows:
        if after >= tgt:
            status = "reached after the web step" if before < tgt else "reached (finder)"
        elif not inst.read and inst.key in chosen_keys:
            status = "still below target (not read)"
        elif not inst.read:
            status = "below target (not read)"
        else:
            status = "still below target"
        if after < tgt:
            worklist.append((inst, after, tgt))
        add(wu if inst.category == "University" else wi,
            [inst.country, inst.name, inst.category, inst.network or inst.parent,
             inst.works if inst.works is not None else "", inst.active_why,
             before, after, tgt, status, inst.reason if after < tgt else "", inst.pages_read, inst.pages_kept,
             f"https://{inst.domains[0]}/" if inst.domains else "", "; ".join(dict.fromkeys(inst.notes))[:500]])
    for w in (wu, wi):
        w.auto_filter.ref = w.dimensions
    ws = sheet("Worklist (your turn)", ["Country", "Institution", "Category", "Found so far", "Target",
                                        "Search on Google", "Search on Bing", "Search on DuckDuckGo",
                                        "Paste the right page address here", "Why the tool stopped", "Search used",
                                        "Institution key"],
               [8, 40, 16, 10, 8, 30, 30, 30, 55, 50, 60, 30])
    for inst, after, tgt in worklist:
        if not inst.domains:
            continue
        links = search_links(inst, runner.terms, cfg)
        add(ws, [inst.country, inst.name, inst.category, after, tgt, links["google"], links["bing"],
                 links["duckduckgo"], "", inst.reason or ("not read this run" if not inst.read else ""),
                 links["query"], inst.key])
        for c in ws[ws.max_row][5:8]:
            c.value = "open search"
            c.style = "Hyperlink"
    ws.column_dimensions["L"].hidden = True
    ws.auto_filter.ref = ws.dimensions
    ws = sheet("No field activity", ["Country", "Institution", "Category", "Website", "Why"], [8, 50, 16, 34, 60])
    for inst in sorted(insts.values(), key=lambda i: (i.country, i.name)):
        if inst.active:
            continue
        why = "no field works in the institution database" + ("; no field terms on the pages read" if inst.read else "")
        add(ws, [inst.country, inst.name, inst.category, f"https://{inst.domains[0]}/" if inst.domains else "", why])
    ws.auto_filter.ref = ws.dimensions
    ws = sheet("Read me", ["Web complement: what this workbook holds"], [120])
    reached = sum(1 for _, b, a, t in status_rows if b < t <= a)
    lines = [
        f"Made {datetime.now():%Y-%m-%d %H:%M} from {Path(str(result.get('finder_path') or '')).name or 'no finder output'}.",
        f"Countries: {', '.join(result.get('countries') or [])}. Institutions read: {sum(1 for i in insts.values() if i.read)}; "
        f"{reached} reached their target through the web step.",
        f"New people: {len(new)} ({sum(1 for d in new if d['outcome'] == 'in OpenAlex, not listed')} in OpenAlex but not on "
        f"the finder's lists, {sum(1 for d in new if d['outcome'] == 'not in OpenAlex')} not in OpenAlex). "
        f"Confirmed titles for people the finder listed: {len(confirmed)}.",
        "Targets: at least {0} professors per university and {1} PI per research institute or hospital, only for "
        "institutions active in your field (field works in the institution database, people on the finder's lists, or "
        "field terms on their website).".format(opts["university_target"], opts["institute_target"]),
        "Counted toward a target: people whose rank ORCID states (finder) plus people found on the web with confidence "
        f"'{opts['count_confidence']}' or higher.",
        "Confidence: high = title next to the name on a people page of the right unit; medium = title found, but the page "
        "is not clearly the unit's people page, the title is weaker (reader, senior lecturer, habilitated) or it comes "
        "from the section heading; low = only the section heading on another kind of page.",
        "Your field: a person is kept when your field's terms are in their own line or block (chair, group, the text next "
        "to the name) or, when that names no topic, in their unit's heading; people the finder lists are kept anyway "
        "(their OpenAlex papers are in the field). Two searches: universities first, then research institutes and "
        "hospitals, each with its own target and its own number per country.",
        "Why still below: bot protection (the site shows a challenge page), staff lists built by JavaScript, robots.txt "
        "closing the pages, or no page with your field within the page budget. These institutions are on the worklist.",
        "Kept: full, associate, assistant and junior professors, chairs, heads of institute or department, group leaders, "
        "principal investigators, directors of research, readers and clinical heads. Not kept: postdocs, PhD students, "
        "research assistants, lecturers, visiting, guest, adjunct, honorary and emeritus staff, administrators, former "
        "members, and names in news, events, job adverts or publication lists.",
        "Only name, title, unit, institution and page link are kept. E-mail addresses and phone numbers are removed "
        "from every page before it is read or cached.",
        "Pages: robots.txt is respected, 2 seconds between requests to the same site (or the site's crawl-delay), "
        f"at most {opts['pages_per_institution']} pages per institution. Bot protection is never bypassed.",
        "Worklist (your turn): for institutions still below target, open a search link in your own browser, find the "
        "people page and paste its address in the yellow column. Several addresses may go in one cell. Save the file, "
        "then run find_on_websites.bat and choose 2 (or drop this file onto it). The tool never opens a search engine.",
        "Google Scholar: a profile link when Wikidata has one, otherwise a search link you click yourself. Scholar is "
        "never read and never decides who is kept.",
        f"OpenAlex author searches this run: {runner.oa_searches} (about ${runner.oa_searches * 0.001:.3f}).",
    ] + [f"Note: {n}" for n in dict.fromkeys(runner.notes)]
    for line in lines:
        ws.append([line])
        ws[ws.max_row][0].alignment = Alignment(wrap_text=True, vertical="top")
    wl = book["Worklist (your turn)"]
    for row in wl.iter_rows(min_row=2, min_col=9, max_col=9):
        for c in row:
            c.fill = PatternFill("solid", fgColor="FFF2CC")
    book.move_sheet("Read me", offset=-(len(book.sheetnames) - 1))
    book.save(xlsx)
    data = {"made": datetime.now().isoformat(timespec="seconds"), "tool": "professor_finder.web_find",
            "finder_output": str(result.get("finder_path") or ""), "countries": result.get("countries") or [],
            "settings": {k: v for k, v in opts.items() if k not in ("user_agent",)},
            "openalex_searches": runner.oa_searches, "notes": list(dict.fromkeys(runner.notes)),
            "people": people, "institutions": [i.as_dict() for i in insts.values() if i.active or i.read]}
    js.write_text(json.dumps(data, ensure_ascii=False, indent=1, default=str), encoding="utf-8")
    return xlsx, js


# ------------------------------------------------------------------------------------------ main
def newest_workbook(out_dir: Path) -> Path | None:
    files = [p for p in Path(out_dir).glob("Web_complement_*.xlsx") if not p.name.startswith("~$")]
    return max(files, key=lambda p: p.stat().st_mtime) if files else None


def main(argv=None, fetcher=None, http=None) -> int:
    ap = argparse.ArgumentParser(prog="professor_finder.web_find", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--config", default=str(HERE / "professors_config.yaml"))
    ap.add_argument("--finder-output", help="a Professors_*.json (default: the newest in the output folder)")
    ap.add_argument("--countries", help="comma-separated ISO codes (default: the countries in the finder output)")
    ap.add_argument("--institutions", help="read only these institutions (names, ROR or OpenAlex IDs, ';'-separated); "
                                           "they are read even when they reach their target")
    ap.add_argument("--ignore-targets", action="store_true", help="read every field-active institution")
    ap.add_argument("--from-worklist", nargs="?", const="newest", help="read the pages pasted into a workbook's worklist")
    ap.add_argument("--estimate-only", action="store_true", help="say how many institutions and pages a run reads")
    ap.add_argument("--offline", action="store_true", help="cached pages and answers only")
    ap.add_argument("--tag", default="", help="added to the output file names")
    args = ap.parse_args(argv)
    cfg = config_mod.load(Path(args.config))
    log = Logger(Path(cfg["output_dir"]) / "web_find_log.txt")
    log("--- web complement " + ("(worklist)" if args.from_worklist else "") + " ---")
    try:
        runner = Runner(cfg, log=log, fetcher=fetcher, http=http, offline=args.offline)
        if args.from_worklist:
            path = newest_workbook(Path(cfg["output_dir"])) if args.from_worklist == "newest" else Path(args.from_worklist)
            if not path or not Path(path).exists():
                log("No Web_complement workbook found. Run the automatic part first.")
                return 1
            log(f"Reading the worklist in {Path(path).name}")
            result = runner.from_worklist(Path(path))
            xlsx, js = write_outputs(result, runner, Path(cfg["output_dir"]), args.tag, suffix="_worklist")
        else:
            only = [x.strip() for x in args.institutions.split(";") if x.strip()] if args.institutions else None
            result = runner.run(only_institutions=only, ignore_targets=args.ignore_targets,
                                finder_path=args.finder_output, countries=args.countries,
                                estimate_only=args.estimate_only)
            if args.estimate_only:
                return 0
            xlsx, js = write_outputs(result, runner, Path(cfg["output_dir"]), args.tag)
        people = result["people"]
        new = sum(1 for p in people if p.outcome != "already listed")
        s = runner.client.stats
        log(f"Done: {new} new people, {len(people) - new} confirmed titles -> {xlsx}")
        log(f"Web: {s['requests']} requests, {s['cache_hits']} from the cache, {s['robots_refused']} refused by robots.txt, "
            f"{s['blocked_sites']} sites with bot protection (left alone), {s['errors']} errors. OpenAlex: "
            f"{runner.oa_searches} author searches, ${runner.http.stats['openalex_cost_usd']:.4f}")
        for n in dict.fromkeys(runner.notes):
            log("NOTE: " + n)
        return 0
    except KeyboardInterrupt:
        log("Stopped by user.")
        return 130
    except Exception:
        import traceback
        log("ERROR, the run stopped:\n" + traceback.format_exc())
        return 1


if __name__ == "__main__":
    sys.exit(main())
