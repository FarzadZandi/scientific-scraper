"""Europe's research institutions: the ROR data dump plus OpenAlex, with categories and networks, ranked
by field activity in OpenAlex, and a coverage check against official lists.

Run:  python -m professor_finder.institution_db [--countries AT,CH] [--topics T10039]
                                                [--check-list DE=list.xlsx] [--add-missing]

1. Downloads the newest ROR data dump from Zenodo when there is a newer one and stores every active
   organisation of the configured countries (all types; step 4 decides which ones are kept).
2. Reads every institution OpenAlex lists for each country (second source). Rows join by ROR ID, else by
   website or exact name; institutions that only OpenAlex knows are added (source "OpenAlex").
3. Counts OpenAlex field works per institution and country (same topics, years and core-journal setting
   as the finder, topic batches of 10). With an OpenAlex key every page is read.
4. Decides for each row whether it is kept (institution_search: database_types are always kept,
   conditional_types only with research evidence) and sets its category (university, research institute,
   hospital, other), "university of applied sciences", parent and network, and, with ETER data,
   "can award doctorate".
5. Checks the database against lists (--check-list) and against official counts.
6. Writes output/Institutions_Europe_<date>.xlsx, a summary text and an audit text.

The database is one SQLite file in the cache folder (outside OneDrive). institutions.build and the finder
read it to choose the most active institutions per country.
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import io
import json
import re
import sqlite3
import sys
import time
import unicodedata
import zipfile
from collections import Counter, defaultdict
from datetime import date, datetime
from pathlib import Path
from urllib.parse import urlsplit

import requests
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

from . import config as config_mod
from .http import BudgetExhausted, Http

HERE = Path(__file__).resolve().parent.parent
# EU, EEA, UK, Switzerland, Western Balkans, Ukraine, Moldova, Turkey (GeoNames codes: GB, GR, XK)
EUROPE = ["AT", "BE", "BG", "HR", "CY", "CZ", "DK", "EE", "FI", "FR", "DE", "GR", "HU", "IE", "IT",
          "LV", "LT", "LU", "MT", "NL", "PL", "PT", "RO", "SK", "SI", "ES", "SE", "IS", "LI", "NO",
          "GB", "CH", "AL", "BA", "ME", "MK", "RS", "XK", "UA", "MD", "TR"]
RESEARCH_TYPES = ["education", "facility", "government", "nonprofit"]      # always kept
# Kept only with research evidence ("research"), always ("all") or never ("none"). Funders are never kept.
CONDITIONAL_TYPES = {"healthcare": "research", "company": "research", "other": "research", "archive": "research"}
CATEGORIES = ["university", "research institute", "hospital", "funder", "government body",
              "central bank or regulator", "international organisation", "other"]
RANK_CATEGORIES = ["university", "research institute", "hospital"]
NO_TARGET = ["funder", "government body", "central bank or regulator", "international organisation", "other"]
ZENODO = "https://zenodo.org"
ROR_CONCEPT = "6347574"      # Zenodo concept record of the ROR data dump; resolves to the newest release
OPENALEX = "https://api.openalex.org"
ETER_API = "https://eter-project.com/api/4.0/HEIs/full/flattened"
DAILY_ALLOWANCE_USD = 1.0    # free OpenAlex allowance per day with a free key
TOPIC_CHUNK = 10             # same batches as the finder (OpenAlex slows OR-lists above 10)
GROUP_PAGE = 200             # most groups OpenAlex returns per page
LOOKUP_BATCH = 100           # OpenAlex accepts up to 100 OR-values per filter
OA_SELECT = ("id,ror,display_name,display_name_alternatives,display_name_acronyms,type,homepage_url,"
             "works_count,geo,lineage,country_code")

# Umbrella organisations whose branches are listed under them (ROR ID; the name pattern catches rows that
# have no ROR parent, for example rows only OpenAlex knows).
NETWORKS = [
    # umbrella: the category of the umbrella organisation itself when its institutes are listed separately
    {"name": "Fraunhofer-Gesellschaft", "ror": "https://ror.org/05hkkdn48", "pattern": r"\bfraunhofer",
     "umbrella": "funder"},
    {"name": "Max Planck Society", "ror": "https://ror.org/01hhn8329", "pattern": r"max.planck.(institut|forschung)",
     "umbrella": "funder"},
    {"name": "Leibniz Association", "ror": "https://ror.org/01n6r0e97",
     "pattern": r"leibniz.(institut|zentrum|centre|center|forschung|information)", "umbrella": "funder"},
    {"name": "Helmholtz Association", "ror": "https://ror.org/0281dp749",
     "pattern": r"helmholtz.?(zentrum|centre|center|institut)", "umbrella": "funder"},
    {"name": "CNRS", "ror": "https://ror.org/02feahw73", "pattern": ""},
    {"name": "CSIC", "ror": "https://ror.org/02gfc7t72", "pattern": ""},
    {"name": "CNR", "ror": "https://ror.org/04zaypm56", "pattern": ""},
    {"name": "Inserm", "ror": "https://ror.org/02vjkv261", "pattern": ""},
    {"name": "INRAE", "ror": "https://ror.org/003vg9w96", "pattern": ""},
    {"name": "CEA", "ror": "https://ror.org/00jjx8s55", "pattern": ""},
    {"name": "Institut Pasteur", "ror": "https://ror.org/0495fxg12", "pattern": ""},
    {"name": "Austrian Academy of Sciences", "ror": "https://ror.org/03anc3s24", "pattern": ""},
    {"name": "Royal Netherlands Academy of Arts and Sciences", "ror": "https://ror.org/043c0p156", "pattern": ""},
    {"name": "Medical Research Council", "ror": "https://ror.org/03x94j517", "pattern": ""},
    {"name": "Polish Academy of Sciences", "ror": "https://ror.org/01dr6c206", "pattern": ""},
    {"name": "Czech Academy of Sciences", "ror": "https://ror.org/053avzc18", "pattern": ""},
    {"name": "Slovak Academy of Sciences", "ror": "https://ror.org/03h7qq074", "pattern": ""},
    {"name": "Bulgarian Academy of Sciences", "ror": "https://ror.org/01x8hew03", "pattern": ""},
    {"name": "Hungarian Research Network", "ror": "https://ror.org/04w6pnc49", "pattern": ""},
    {"name": "ETH Domain", "ror": "https://ror.org/01rvn4p91", "pattern": "", "umbrella": "funder"},
    {"name": "Ludwig Boltzmann Gesellschaft", "ror": "https://ror.org/01v1jam04",
     "pattern": r"ludwig boltzmann institut", "umbrella": "funder"},
    # added by Chat 12 (3 Dec 2026) after comparing the official institute lists of 18 countries
    {"name": "INFN", "ror": "https://ror.org/005ta0471", "pattern": r"istituto nazionale di fisica nucleare"},
    {"name": "Istituto Italiano di Tecnologia", "ror": "https://ror.org/042t93s57", "pattern": ""},
    {"name": "Instituto de Salud Carlos III", "ror": "https://ror.org/00ca2c886", "pattern": ""},
    {"name": "NWO-I", "ror": "https://ror.org/010e01376", "pattern": ""},
    {"name": "UK Research and Innovation", "ror": "https://ror.org/001aqnf71", "pattern": "", "umbrella": "funder"},
    {"name": "FORTH", "ror": "https://ror.org/052rphn09", "pattern": r"^forth institute"},
    {"name": "NCSR Demokritos", "ror": "https://ror.org/038jp4m40", "pattern": ""},
    {"name": "VIB", "ror": "https://ror.org/03xrhmk39", "pattern": r"^vib.(ugent|ku leuven|vub|uantwerp|uhasselt)"},
    {"name": "SINTEF", "ror": "https://ror.org/01f677e56", "pattern": r"^sintef\b"},
    {"name": "RISE", "ror": "https://ror.org/03nnxqz81", "pattern": ""},
]
# Members that ROR does not link to their network, and members of official national institute lists (checked by
# Chat 12 on 3 Dec 2026 against each organisation's own directory; lists and sources in HQ/reference/12_lists).
# ROR IDs without the https://ror.org/ prefix. They only add a network where ROR gives none.
NETWORK_MEMBERS = {
    "CSIC": ["05e9bn444", "02n65n237", "05rtchs68", "00f3x4340", "041px5t13", "03ppnws78"],
    "CNR": ["01jzrzb86", "03byxpq91", "044bfsy89"],
    "Hungarian Research Network": ["05c9vr219", "03m7pt185"],
    "Instituto de Salud Carlos III": ["00bvhmc43"],
    # UKRI-supported institutes (ukri.org "Explainer: how UKRI's institutes support research and innovation")
    "UK Research and Innovation": ["00pggkr55", "05dt4bt98", "02frzq211", "03px4ez74", "035dkdb55", "01djcs087",
                                   "04r1cjx59", "04tnbqb63", "04rtjaj74", "02wedp412", "00gqx0331", "00874hx02",
                                   "05etxs293"],
    # institutes with government basic funding (forskningsradet.no "Grunnbevilgning", 33 institutes)
    "Norwegian research institutes (basic funding)": [
        "01gw5dy53", "05ey0h058", "02xhrye98", "00q7d9z06", "04aha0598", "03hrf8236", "04p2pa451", "02gagpf75",
        "02v1rsx93", "04aah1z61", "0169gd037", "05m6y3182", "02w7rbf39", "00ee9xb13", "04ep2t954", "04dx54y73",
        "05swz5441", "02w4kss89", "032jh6m87", "02wvb2a30", "01pznaa94", "01vmqaq17", "05pv30e80", "02jjgkb92",
        "02ya78342", "04z1q2j11", "02jqtg033", "02gm7te43", "053qb6g74", "032ksge37", "02vw8cm83"],
    # Danish GTS institutes (Approved Technological Service Institutes)
    "GTS institutes (Denmark)": ["00n87rr37", "05jmnvy38", "006rhxn50", "05qbzsj10", "054z83b16", "01wmqvz89"],
    "RISE": ["01ep8zz70"],
    # accredited health research institutes (sanidad.gob.es, tabla29_2: 35 institutes)
    "Accredited health research institutes (ISCIII)": [
        "026yy9j15", "00j9b6f88", "05n3asa33", "03njn4610", "05xzb7x97", "037xbgq12", "05n7v5997", "059wbyv33",
        "00zmnkx60", "025gxrt12", "03em6xj44", "041gvmd67", "0008xqs48", "01d5vx451", "03bzdww12", "005teat46",
        "042nkmz09", "03mfyme49", "038c0gc18", "05n7xcf53", "04c9g9234", "00jdfsf63", "017bynh47", "02zx68e15",
        "02whsjy88", "03fftr154", "002x1sg85", "02p8e3h61", "014v12a39", "053j10c72", "023d5h353", "0061s4v88",
        "01a2wsa50"],
}
# Official counts the audit compares with (checked 1 Dec 2026). "network" counts kept rows under that
# network; "category" counts kept rows of that category in the country.
OFFICIAL_COUNTS = [
    {"label": "Fraunhofer institutes and independent research units", "country": "DE",
     "network": "Fraunhofer-Gesellschaft", "official": 75,
     "source": "https://www.fraunhofer.de/en/about-fraunhofer.html", "checked": "2026-12-01"},
    {"label": "Max Planck institutes and research facilities (4 institutes and 1 facility abroad)", "country": "",
     "network": "Max Planck Society", "official": 84,
     "source": "https://www.mpg.de/facts-and-figures", "checked": "2026-12-01"},
    {"label": "Leibniz institutes", "country": "DE", "network": "Leibniz Association", "official": 96,
     "source": "https://www.leibniz-gemeinschaft.de/en/about-us/organisation/leibniz-in-figures",
     "checked": "2026-12-01"},
    {"label": "Helmholtz centres", "country": "DE", "network": "Helmholtz Association", "official": 18,
     "source": "https://www.helmholtz.de/en/about-us/structure-and-governance/statutes-and-governance/"
               "assembly-of-members/", "checked": "2026-12-01"},
    {"label": "CNRS research units (about 1,100, most shared with universities)", "country": "FR",
     "network": "CNRS", "official": 1100,
     "source": "https://www.cnrs.fr/sites/default/files/page/2026-03/"
               "Livret%20d%E2%80%99accueil%20des%20nouveaux%20personnels_2026.pdf", "checked": "2026-12-01"},
    {"label": "CSIC institutes (121) and national centres (3)", "country": "ES", "network": "CSIC", "official": 124,
     "source": "https://www.csic.es/sites/default/files/document/2026-08-07/Memoria%20Anual%20CSIC%202025.pdf",
     "checked": "2026-12-01"},
    {"label": "CNR institutes", "country": "IT", "network": "CNR", "official": 88,
     "source": "https://www.cnr.it/sites/default/files/public/media/amministrazione_trasparente/"
               "20260202_deliberaCdA_022.pdf", "checked": "2026-12-01"},
    {"label": "UK higher education providers reporting to HESA (2024-25)", "country": "GB",
     "category": "university", "official": 304,
     "source": "https://www.universitiesuk.ac.uk/latest/insights-and-analysis/higher-education-numbers",
     "checked": "2026-12-01"},
    {"label": "GERiT research institutions in Germany (counts institutes and chairs inside universities, "
              "so it is far larger than any list of organisations)", "country": "DE", "category": "",
     "official": 34500, "source": "https://www.gerit.org/en", "checked": "2026-12-01"},
]

SCHEMA_VERSION = "2"
ORG_COLS = ["org_id", "ror_id", "openalex_id", "name", "other_names", "acronyms", "types", "country", "city",
            "domains", "parent_ror", "parent_name", "parents", "related", "source", "kept", "keep_rule",
            "category", "applied", "can_award_doctorate", "network", "oa_works", "oa_type", "eter_id",
            "category_rule", "supervision_likely", "doctorate"]
NEW_COLS = ["category_rule", "supervision_likely", "doctorate"]       # added in place to older databases
SCHEMA = """
CREATE TABLE IF NOT EXISTS meta (key TEXT PRIMARY KEY, value TEXT);
CREATE TABLE IF NOT EXISTS org (org_id TEXT PRIMARY KEY, ror_id TEXT, openalex_id TEXT, name TEXT,
    other_names TEXT, acronyms TEXT, types TEXT, country TEXT, city TEXT, domains TEXT, parent_ror TEXT,
    parent_name TEXT, parents TEXT, related TEXT, source TEXT, kept INTEGER, keep_rule TEXT, category TEXT,
    applied INTEGER, can_award_doctorate TEXT, network TEXT, oa_works INTEGER, oa_type TEXT, eter_id TEXT,
    category_rule TEXT, supervision_likely TEXT, doctorate TEXT);
CREATE INDEX IF NOT EXISTS orgs_country ON org(country);
CREATE INDEX IF NOT EXISTS orgs_ror ON org(ror_id);
CREATE INDEX IF NOT EXISTS orgs_oa ON org(openalex_id);
CREATE TABLE IF NOT EXISTS oa_inst (openalex_id TEXT PRIMARY KEY, ror_id TEXT, country TEXT, name TEXT,
    type TEXT, fetched TEXT);
CREATE TABLE IF NOT EXISTS oa_list (openalex_id TEXT PRIMARY KEY, ror_id TEXT, country TEXT, name TEXT,
    other_names TEXT, acronyms TEXT, type TEXT, homepage TEXT, works INTEGER, city TEXT, lineage TEXT,
    fetched TEXT);
CREATE TABLE IF NOT EXISTS oa_list_runs (country TEXT PRIMARY KEY, complete INTEGER, pages INTEGER,
    rows INTEGER, fetched TEXT);
CREATE TABLE IF NOT EXISTS eter (eter_id TEXT PRIMARY KEY, country TEXT, name TEXT, name_en TEXT, website TEXT,
    category TEXT, doctorate TEXT, year TEXT, org_id TEXT);
CREATE TABLE IF NOT EXISTS field_runs (topic_key TEXT, country TEXT, topics TEXT, complete INTEGER,
    pages INTEGER, groups_read INTEGER, matched INTEGER, fetched TEXT, PRIMARY KEY (topic_key, country));
CREATE TABLE IF NOT EXISTS field_works (topic_key TEXT, country TEXT, openalex_id TEXT, org_id TEXT,
    works INTEGER, PRIMARY KEY (topic_key, country, openalex_id));
-- the table of schema 1, kept as a view so older readers and writers keep working
CREATE VIEW IF NOT EXISTS orgs AS SELECT org_id AS ror_id, name, other_names, acronyms, types, country, city,
    domains, parent_ror, parent_name FROM org;
CREATE TRIGGER IF NOT EXISTS orgs_insert INSTEAD OF INSERT ON orgs BEGIN
    INSERT OR REPLACE INTO org (org_id, ror_id, openalex_id, name, other_names, acronyms, types, country, city,
        domains, parent_ror, parent_name, parents, related, source, kept, keep_rule, category, applied,
        can_award_doctorate, network, oa_works, oa_type, eter_id)
    VALUES (NEW.ror_id, NEW.ror_id, '', NEW.name, NEW.other_names, NEW.acronyms, NEW.types, NEW.country, NEW.city,
        NEW.domains, NEW.parent_ror, NEW.parent_name, '[]', '[]', 'ROR', 1, 'type ' || NEW.types,
        CASE WHEN NEW.types LIKE '%education%' THEN 'university' WHEN NEW.types LIKE '%healthcare%' THEN 'hospital'
             ELSE 'research institute' END, 0, '', '', 0, '', '');
END;
"""


# ---------------------------------------------------------------- text helpers and name rules
def fold(text: str) -> str:
    text = unicodedata.normalize("NFKD", (text or "").replace("ß", "ss"))
    return "".join(c for c in text if not unicodedata.combining(c)).lower()


def plain(text: str) -> str:
    """Folded text with punctuation turned into single spaces."""
    return re.sub(r"[^a-z0-9]+", " ", fold(text)).strip()


def rx(words) -> re.Pattern:
    return re.compile("|".join(f"(?:{w})" for w in words))


RESEARCH_WORDS = [r"institut(?!ion)", r"istitut", r"instytut", r"research", r"forschung", r"recherche",
                  r"ricerca", r"investigaci", r"onderzoek", r"laborator", r"observator", r"sternwarte",
                  r"academy of sciences", r"akademie der wissenschaften", r"academie des sciences",
                  r"accademia nazionale", r"akademia nauk", r"science cent", r"wissenschaftszentrum",
                  r"forskning", r"tutkimus", r"kutato", r"vyzkum", r"\bustav\b", r"\bstudies\b", r"natural history",
                  r"naturkunde", r"naturhistorisch", r"biocent", r"laser zentrum"]
HOSPITAL_ACADEMIC = [r"universit", r"\buni\b", r"uniklinik", r"academ", r"akadem", r"teaching", r"lehrkrankenhaus",
                     r"\bchu\b", r"hospitalier universitaire", r"hospitalo universitaire", r"\bumc\b",
                     r"medisch centrum", r"irccs", r"policlinico", r"ospedaliero universitari", r"charite",
                     r"karolinska", r"klinikum der", r"rechts der isar", r"research", r"forschung", r"recherche",
                     r"ricerca", r"investigaci", r"institut(?!ion)", r"cancer cent", r"krebs"]
UNI_WORDS = [r"univers", r"hochschule", r"college", r"school", r"ecole", r"escola", r"escuela", r"scuola",
             r"polytechn", r"politecn", r"politehn", r"conservato", r"faculty", r"fakultat", r"academy",
             r"akademie", r"academie", r"accademia", r"akademia", r"hogeschool", r"hogskol", r"hogskul",
             r"yliopisto", r"korkeakoulu", r"egyetem", r"uniwersytet", r"szkola", r"vysoka skola", r"\bfh\b"]
APPLIED_WORDS = [r"applied science", r"angewandte", r"fachhochschule", r"\bfh\b", r"hogeschool", r"haute ecole",
                 r"hautes ecoles", r"ammattikorkeakoulu", r"instituto politecnico", r"escola superior",
                 r"university college of applied"]
HOCHSCHULE_NOT_APPLIED = [r"universit", r"padagogische", r"musik", r"kunst", r"sporthochschule", r"film",
                          r"medizinische", r"tierarztliche", r"graduate", r"rheinisch westfalische",
                          r"eidgenossische", r"theolog", r"philosoph", r"jesuit", r"politik"]
COMPANY_RESEARCH_FORM = [r"\bggmbh\b", r"gemeinnutzig", r"\bgug\b"]
LIST_HOSPITAL = [r"klinik", r"hospital", r"krankenhaus", r"clinic", r"\bnhs\b", r"health board", r"ziekenhuis",
                 r"ospedale", r"hopital", r"spital", r"medical cent", r"universitatsmedizin", r"charite", r"\bumc\b",
                 r"\bchu\b", r"irccs", r"klinikum", r"healthcare trust", r"medisch centrum"]

# Education rows count as universities when a name says so, ETER lists them, or OpenAlex shows research
# output (EDU_MIN_WORKS); otherwise (schools, further-education colleges) they are "other".
UNI_STRONG = [r"univers", r"hochschule", r"polytechn", r"politecn", r"politehn", r"ecole", r"hogeschool",
              r"hogskol", r"hogskul", r"yliopisto", r"korkeakoulu", r"egyetem", r"uniwersytet", r"fakultat",
              r"faculty", r"conservato", r"business school", r"graduate school", r"school of management",
              r"school of economics", r"institute of technology", r"\bfh\b", r"vysoka skola", r"\bescola superior",
              r"universidad", r"universita"]
EDU_MIN_WORKS = 20
RX_UNI_STRONG = rx(UNI_STRONG)
RX_HOSPITAL = rx(HOSPITAL_ACADEMIC)
RX_UNI = rx(UNI_WORDS)
RX_APPLIED = rx(APPLIED_WORDS)
RX_HS_NOT = rx(HOCHSCHULE_NOT_APPLIED)
RX_COMPANY_FORM = rx(COMPANY_RESEARCH_FORM)
RX_LIST_HOSPITAL = rx(LIST_HOSPITAL)


# ---------------------------------------------------------------- categories without a coverage target
# Checked in this order for every row that is not a university or a hospital (category_rule names the rule).
CENTRAL_BANK_WORDS = [r"central bank", r"\bnational ?bank\b", r"nationalbank", r"bundesbank", r"nederlandsche bank",
                      r"banque de france", r"banque nationale", r"banca d.?italia", r"banco de espana", r"banco de portugal",
                      r"riksbank", r"norges bank", r"suomen pankki", r"eesti pank", r"latvijas banka", r"lietuvos bankas",
                      r"banka slovenije", r"narodowy bank", r"narodni banka", r"narodna banka", r"nemzeti bank",
                      r"banca nationala", r"bank of (england|finland|greece|lithuania|latvia|estonia|slovenia|albania|"
                      r"italy|spain|portugal|cyprus|malta)", r"bank for international settlements",
                      r"single resolution board", r"european systemic risk board"]
REGULATOR_WORDS = [r"finanzmarktaufsicht", r"finanzdienstleistungsaufsicht", r"\bbafin\b", r"\bfinma\b",
                   r"financial (supervis|conduct authority|services authority|market authority)", r"prudential regulation",
                   r"autorite des marches financiers", r"autorite de controle prudentiel", r"securities and (exchange|markets)",
                   r"european (banking|securities and markets|insurance and occupational pensions) authority",
                   r"\besma\b", r"\beiopa\b", r"competition (authority|commission|and markets)", r"kartellamt",
                   r"bundesnetzagentur", r"\bofcom\b", r"\bofgem\b", r"regulatory authority", r"regulierungsbehorde",
                   r"data protection (authority|commission)", r"autoriteit financiele markten", r"autoriteit consument"]
INTL_WORDS = [r"united nations", r"intergovernmental", r"\bunesco\b", r"\bunido\b", r"\bunctad\b", r"\bunicef\b", r"\bunhcr\b", r"\bundp\b",
              r"\bunep\b", r"world health organi", r"\bwho (regional|collaborating|europe)", r"international labou?r (organi|office)",
              r"world intellectual property", r"\bwipo\b", r"\boecd\b", r"organi[sz]ation for economic co.?operation",
              r"world bank", r"international monetary fund", r"world trade organi", r"european commission",
              r"joint research cent", r"european parliament", r"council of the european union", r"council of europe",
              r"eurostat", r"european investment (bank|fund)", r"european bank for reconstruction",
              r"european (medicines|environment|food safety|chemicals|defence|space|maritime safety|aviation safety|"
              r"labour) agency", r"european union agency", r"\bnato\b", r"\bosce\b", r"international atomic energy agency",
              r"food and agriculture organi", r"world meteorological organi", r"international telecommunication union",
              r"european patent office", r"european court", r"european ombudsman", r"european centre for disease",
              r"\becdc\b", r"\befsa\b", r"\beurofound\b", r"\bcedefop\b", r"international organi[sz]ation for migration",
              r"world food programme", r"international committee of the red cross", r"european training foundation",
              r"european institute for gender equality", r"european union intellectual property"]
# intergovernmental bodies whose main purpose is research and which host doctoral researchers
INTL_RESEARCH_WORDS = [r"\bcern\b", r"european organi[sz]ation for nuclear research", r"european molecular biology",
                       r"\bembl\b", r"european southern observatory", r"european synchrotron", r"\besrf\b",
                       r"laue.langevin", r"european xfel", r"international institute for applied systems analysis",
                       r"\biiasa\b", r"united nations university", r"international agency for research on cancer",
                       r"european university institute", r"international centre for theoretical physics",
                       r"european bioinformatics institute", r"joint institute for nuclear research", r"ihe delft",
                       r"institute for water education"]
# a foundation's legal form alone is weak evidence (Dutch research institutes are often a stichting)
FOUNDATION_WORDS = [r"foundation", r"stiftung", r"fondation", r"fondazione", r"fundacion", r"fundacao", r"stichting"]
FUNDER_WORDS = [r"forschungsgemeinschaft", r"\bfonds\b", r"\bfund\b", r"nationalfonds", r"research council",
                r"science foundation", r"research foundation", r"forderung", r"funding", r"\btrust\b",
                r"agence nationale de la recherche", r"innosuisse", r"\bnwo\b", r"organisatie voor wetenschappelijk onderzoek",
                r"academy of finland", r"\bgrants?\b", r"\bfwf\b", r"wissenschaftsfonds",
                # UKRI's councils without "research council" in their names (Chat 12)
                r"^innovate uk\b", r"^research england\b", r"facilities council"]
GOVERNMENT_WORDS = [r"\bministry\b", r"ministerium", r"\bministere\b", r"ministero", r"ministerio", r"\bministerie\b",
                    r"ministerstvo", r"bundesamt\b", r"federal office", r"landesamt\b", r"statisti", r"\bcourt\b",
                    r"parliament", r"bundestag", r"senatsverwaltung", r"city council", r"municipality", r"\bgemeente\b",
                    r"stadtverwaltung", r"regional government", r"landesregierung", r"county council", r"\bpolice\b",
                    r"polizei", r"ministry of defen", r"verteidigung", r"defen[cs]e (agency|staff|forces|procurement|"
                    r"science|research|materiel|equipment)", r"armed forces", r"bundeswehr", r"\barmy\b", r"\bnavy\b",
                    r"air force", r"militar"]


# Regional delegations, support services and IT offices of research organisations (CNRS and Inserm delegations,
# INRAE "services deconcentres d'appui a la recherche"): they publish a little but nobody is supervised there.
ADMIN_WORDS = [r"^(antenne )?services? deconcentres?", r"appui a la recherche", r"^delegation\b",
               r"^l.inserm dans\b", r"^dsi.service informatique", r"^direction coordination des services"]
RX_ADMIN = rx(ADMIN_WORDS)
# "Academy of Sciences" names an academy network, not a university: removed before the university-word test.
ACADEMY_OF_SCIENCES = [r"academy of sciences?( and arts)?", r"akademie der wissenschaften", r"akademie ved( cr| ceske)?",
                       r"akademii nauk", r"akademia nauk", r"akademie vied", r"academie des sciences",
                       r"tudomanyos akademia", r"academia de stiinte", r"academia romana", r"academy of arts and sciences",
                       r"\bav cr\b", r"\bpan\b", r"\bsav\b"]
RX_ACADEMY = rx(ACADEMY_OF_SCIENCES)
# "research agency" alone does not make a funder: FOI (Sweden) is a research performer. A row named only with these
# words stays a research institute when its own name has research words and it has at least 500 OpenAlex works.
WEAK_FUNDER_WORDS = [r"research agency", r"research and innovation"]
RX_WEAK_FUNDER = rx(WEAK_FUNDER_WORDS)


def category_words(opts: dict) -> dict:
    """The word rules, with any extra words from the setting category_words added."""
    extra = opts.get("category_words") or {}
    base = {"central bank or regulator": CENTRAL_BANK_WORDS + REGULATOR_WORDS,
            "international organisation": INTL_WORDS, "international research body": INTL_RESEARCH_WORDS,
            "funder": FUNDER_WORDS, "weak funder": WEAK_FUNDER_WORDS, "foundation": FOUNDATION_WORDS,
            "government body": GOVERNMENT_WORDS, "administration": ADMIN_WORDS}
    return {k: rx(v + extra.get(k, [])) for k, v in base.items()}


def refine_category(cat: str, types: set, names: str, display: str, *, words: dict, research_name: bool,
                    network: str, umbrella: str, ancestor_names: str, linked_uni: bool = False,
                    oa_works: int = 0, research_display: bool = False) -> tuple[str, str]:
    """Split the old 'research institute' and 'other' into the categories without a coverage target.
    Returns (category, rule). Universities and hospitals keep their category."""
    if cat in ("university", "hospital"):
        return cat, ""
    if umbrella:
        return umbrella, "umbrella of a research network (its institutes are listed separately)"
    if cat == "research institute" and network and words["administration"].search(display):
        return "other", "regional office or support service of a research organisation (name)"
    if words["international research body"].search(names):
        return "research institute", "intergovernmental research body (CERN, EMBL, IIASA, UNU ...)"
    if words["central bank or regulator"].search(names):
        return "central bank or regulator", "central bank or regulator (name)"
    if words["international organisation"].search(names):
        return "international organisation", "international organisation (name)"
    if words["international organisation"].search(ancestor_names) and not ("facility" in types and research_name):
        return "international organisation", "part of an international organisation (parent)"
    if "funder" in types and not types & {"education", "facility", "healthcare"}:
        weak_only = (not words["funder"].search(names) and words["weak funder"].search(names)
                     and research_display and oa_works >= 500)
        if (words["funder"].search(names) or words["weak funder"].search(names) or not types - {"funder"}) \
                and not weak_only:
            return "funder", "funder (ROR type funder and a funder name)"
        if words["foundation"].search(names) and not research_display and oa_works < 500:
            return "funder", "foundation of ROR type funder, without research words or many papers"
    in_network = bool(network)
    # a defence research agency or establishment with real output is a research institute (FOI, FFI, Dstl)
    defence_research = bool(re.search(r"defen[cs]e (research|science)", names)) and oa_works >= 500
    if words["government body"].search(names) and not in_network and not linked_uni and not defence_research \
            and not ("facility" in types and research_name) and ("government" in types or not research_name):
        return "government body", "ministry, office, statistics, defence or other authority (name)"
    if cat == "research institute" and "government" in types and not research_name and "facility" not in types \
            and not in_network and not linked_uni:
        return "government body", "government type without research words (kept for its papers)"
    if cat == "research institute" and not research_name and "facility" not in types and not in_network \
            and not linked_uni and (words["funder"].search(names) or words["foundation"].search(names)):
        return "other", "foundation without research words"
    if cat == "research institute" and not research_name and "facility" not in types and not in_network \
            and not linked_uni and not types & {"government"} and not RX_COMPANY_FORM.search(names):
        return "other", "kept for its papers only: no research words, network or university link"
    return cat, ""


# Doctorate by law (checked 2 Dec 2026): in these countries universities award doctorates in their own right and
# universities of applied sciences do not (they work with a partner university). Germany: some states give
# research-strong departments of universities of applied sciences their own right (Hessen, Nordrhein-Westfalen via
# the Promotionskolleg, Bayern, Berlin, Baden-Wuerttemberg via the Promotionsverband, Sachsen-Anhalt); this row-level
# detail is not in a free source, so they stay "with a partner university" unless ETER says otherwise.
DOCTORATE_LAW = {"DE", "AT", "CH", "NL", "BE", "FI", "DK"}


def doctorate_of(country: str, names: str, applied: bool, eter_doc: str) -> str:
    if eter_doc == "yes":
        return "own right"
    if country not in DOCTORATE_LAW:
        return "unknown"
    if "padagogische hochschule" in names:
        return "own right" if country == "DE" else "with a partner university"
    if applied:
        return "with a partner university"
    if re.search(r"univers", names) and eter_doc != "no":
        return "own right"
    return "unknown"


UNI_HOSPITAL = rx([r"universit", r"uniklinik", r"university hospital", r"\bchu\b", r"hospitalier universitaire",
                   r"hospitalo universitaire", r"\bumc\b", r"academisch", r"universitair", r"charite", r"karolinska",
                   r"policlinico universitario", r"ospedaliero universitari", r"klinikum der", r"rechts der isar",
                   r"medical university", r"medizinische universitat"])


def is_applied(names_text: str, country: str) -> bool:
    """University of applied sciences, from the names (ETER replaces this where it has the institution)."""
    if RX_APPLIED.search(names_text):
        return True
    return (country in ("DE", "AT", "CH", "LI") and "hochschule" in names_text
            and not RX_HS_NOT.search(names_text))


# ---------------------------------------------------------------- name matching
LEGAL = {"gmbh", "ggmbh", "mbh", "ev", "gug", "ag", "kg", "haftungsbeschrankt", "gemeinnutzige",
         "gemeinnutziger", "srl", "spa", "sl", "ltd", "limited", "plc", "bv", "nv", "asbl", "vzw", "ets",
         "onlus", "scarl", "inc", "eg", "stiftung", "foundation", "cic",
         # suffixes of academy and research-council institutes ("Instytut Fizyki PAN", "IGG-CNR", "v. v. i.")
         "pan", "pas", "sav", "csic", "cnr", "vvi"}
STOP = {"der", "die", "das", "des", "dem", "den", "fur", "und", "an", "in", "zu", "am", "im", "von", "vom",
        "of", "the", "for", "and", "at", "de", "la", "le", "les", "du", "di", "del", "della", "e", "et",
        "y", "i", "en", "van", "het", "voor", "a", "on", "s"}
SYN = {"universitat": "university", "universitaet": "university", "universite": "university",
       "universita": "university", "universidad": "university", "universidade": "university",
       "universiteit": "university", "uniwersytet": "university", "univerzita": "university",
       "universitet": "university", "universitatea": "university", "uni": "university",
       "institut": "institute", "istituto": "institute", "instituto": "institute", "instytut": "institute",
       "institutet": "institute", "instituut": "institute", "zentrum": "centre", "center": "centre",
       "centro": "centre", "centrum": "centre", "technische": "technical", "technischen": "technical",
       "fachhochschule": "uas", "hochschule": "uas", "hogeschool": "uas", "fh": "uas",
       "akademie": "academy", "academie": "academy", "accademia": "academy", "akademia": "academy",
       "academia": "academy", "wissenschaften": "sciences", "science": "sciences",
       "munchen": "munich", "koln": "cologne", "nurnberg": "nuremberg", "wien": "vienna",
       "hospitals": "hospital", "hosp": "hospital", "institutes": "institute", "centres": "centre",
       "centers": "centre", "laboratories": "laboratory", "laboratoire": "laboratory", "laboratorio": "laboratory",
       "laboratorium": "laboratory"}
PHRASES = [(r"\b(university|universitat|hochschule) (of|fur) applied sciences?\b", " uas "),
           (r"\bhochschule fur angewandte wissenschaft(en)?\b", " uas "),
           (r"\bapplied sciences?\b", " uas "),
           (r"\bmax planck (institut|institute)\b", " mpi "),
           (r"\bsaint\b", " st "),
           (r"\b(of the |of |, )?(polish|czech|slovak|hungarian|bulgarian|romanian|austrian) academy of sciences?\b", " "),
           (r"\b(polskiej akademii nauk|akademie ved( ceske republiky| cr)?|slovenskej akademie vied|v v i)\b", " ")]


GENERIC = {"university", "uas", "institute", "centre", "technical", "sciences", "academy", "research",
           "school", "hospital", "society", "association", "national", "international", "german", "deutsches",
           "deutsche"}


def name_tokens(name: str, _strip: bool = True) -> list[str]:
    text = plain(name)
    for pattern, repl in PHRASES if _strip else PHRASES[:-2]:
        text = re.sub(pattern, repl, text)
    out = []
    for t in text.split():
        t = SYN.get(t, t)
        if t in LEGAL or t in STOP or len(t) < 2:
            continue
        if t not in out:
            out.append(t)
    if not out and _strip:          # the academy itself ("Polish Academy of Sciences") keeps its words
        return name_tokens(name, _strip=False)
    return out


def name_key(name: str) -> str:
    return " ".join(sorted(name_tokens(name)))


def variants(name: str) -> list[str]:
    """The name, its parts in brackets, and the part before a dash, comma or 'an der ...' (a unit 'an der
    Universität X' is matched as the unit, never as the university)."""
    out = [name]
    out += re.findall(r"\(([^)]+)\)", name)
    base = re.sub(r"\([^)]*\)", " ", name).strip()
    out.append(base)
    out += re.split(r"\s+[-–—|]\s+|,\s+|\s+/\s+", base)
    for v in list(out):
        cut = re.split(r"\s+(?:an der|an den|am|at the|at|in der|der universitat)\s+", v, maxsplit=1,
                       flags=re.IGNORECASE)
        if len(cut) > 1 and len(cut[0].split()) >= 2:
            out.append(cut[0])
    seen, res = set(), []
    for v in out:
        v = v.strip(" -–,;:")
        if v and v.lower() not in seen:
            seen.add(v.lower())
            res.append(v)
    return res


def head_variants(name: str) -> list[str]:
    """What an index may safely file a name under besides the name itself: the part before a dash or comma
    and before 'an der ...'. Later parts ('..., Technische Universität Dresden') are never aliases."""
    base = re.sub(r"\([^)]*\)", " ", name).strip()
    head = re.split(r"\s+[-–—|]\s+|,\s+|\s+/\s+", base)[0].strip()
    out = [head] if plain(head) != plain(base) else []
    cut = re.split(r"\s+(?:an der|an den|am|at the|in der)\s+", head, maxsplit=1, flags=re.IGNORECASE)
    if len(cut) > 1 and len(cut[0].split()) >= 2:
        out.append(cut[0])
    return [v for v in out if len(name_tokens(v)) >= 2]


def host_of(url: str) -> str:
    url = (url or "").strip()
    if url and "://" not in url:
        url = "http://" + url
    try:
        return (urlsplit(url).hostname or "").lower().removeprefix("www.")
    except ValueError:
        return ""


class Matcher:
    """Finds an organisation by website, exact name or acronym, word set, and (optionally) close word set."""

    def __init__(self, rows):
        self.exact = defaultdict(set)       # (country, plain full name) -> ids
        self.keys = defaultdict(set)        # (country, word-set key of a full name) -> ids
        self.part = defaultdict(set)        # (country, plain head of a name) -> ids
        self.partkeys = defaultdict(set)    # (country, word-set key of a head) -> ids
        self.acr = defaultdict(set)         # (country, acronym) -> ids
        self.token_ids = defaultdict(set)   # (country, word) -> ids
        self.domains = defaultdict(set)     # host -> ids
        self.sets = defaultdict(list)       # id -> word sets of its names
        self.info = {}
        for r in rows:
            r = dict(r)
            oid, cc = r["org_id"], r["country"]
            self.info[oid] = r
            names = [r["name"]] + [n for n in (r.get("other_names") or "").split("; ") if n]
            for n in names:
                base = re.sub(r"\([^)]*\)", " ", n).strip()
                for v, ex, ks in [(n, self.exact, self.keys), (base, self.exact, self.keys)] + \
                                 [(h, self.part, self.partkeys) for h in head_variants(n)]:
                    toks = name_tokens(v)
                    if not toks:
                        continue
                    ex[(cc, plain(v))].add(oid)
                    ks[(cc, " ".join(sorted(toks)))].add(oid)
                    self.sets[oid].append(set(toks))
                    for t in toks:
                        self.token_ids[(cc, t)].add(oid)
            for a in (r.get("acronyms") or "").split("; "):
                if a.strip():
                    self.acr[(cc, plain(a))].add(oid)
            for d in (r.get("domains") or "").split():
                self.domains[d].add(oid)

    def _pick(self, ids, query: str):
        ids = sorted(ids)
        if len(ids) == 1:
            return ids[0], False
        q = plain(query)
        local = [i for i in ids if plain(self.info[i].get("city") or "") and plain(self.info[i]["city"]) in q]
        if len(local) == 1:
            return local[0], False
        return ids[0], True

    def _known(self, oid: str) -> set:
        r = self.info[oid]
        known = set()
        for n in [r["name"], r.get("city") or "", r.get("acronyms") or ""] + (r.get("other_names") or "").split("; "):
            known |= set(name_tokens(n))
        return known

    def _checked(self, oid: str, name: str, variant: str, how: str) -> str:
        """A unit named 'X an der Universität Y' matched as 'X' gets '(check)' when 'Y' does not appear in the
        matched institution's names: it may be the same-named unit of another university."""
        m = re.search(r"\s(?:an der|an den|am|at the|in der)\s(.+)$", re.sub(r"\([^)]*\)", " ", name), re.IGNORECASE)
        if not m or plain(m.group(1)) in plain(variant):
            return how
        rest = set(name_tokens(m.group(1))) - GENERIC
        return how + (" (check)" if rest - self._known(oid) else "")

    def find(self, name: str, country: str, homepage: str = "", fuzzy: bool = True, strict: bool = False):
        """(org_id, how) or (None, ""). how: website, name, acronym, words, close words; '(several)' marks an
        ambiguous match, '(check)' a match on a shortened name. strict: whole name and website only."""
        host = host_of(homepage)
        if host:
            ids = set(self.domains.get(host, ()))
            parent_domain = False
            if not ids and not strict and host.count(".") >= 2:
                ids = set(self.domains.get(host.split(".", 1)[1], ()))
                parent_domain = True
            ids = {i for i in ids if self.info[i]["country"] == country}
            if parent_domain:       # ujc.avcr.cz is not the academy's avcr.cz unless the names agree
                words = set(name_tokens(re.sub(r"\([^)]*\)", " ", name))) - GENERIC
                ids = {i for i in ids if words and words <= self._known(i)}
            if len(ids) == 1:
                return next(iter(ids)), "website"
        vs = [name] if strict else variants(name)
        short = [v for v in vs if len(name_tokens(v)) <= 1 and len(plain(v)) <= 12]   # acronyms, legal forms
        vs = [v for v in vs if v not in short and name_tokens(v)] or ([name] if name_tokens(name) else [])
        steps = [(self.exact, plain, "name")] + ([] if strict else
                                                  [(None, None, "acronym"), (self.keys, name_key, "words"),
                                                   (self.part, plain, "name part"),
                                                   (self.partkeys, name_key, "words of a name part")])
        for index, norm, label in steps:
            if index is None:
                # an acronym alone is too weak: the full names must also share a distinctive word
                words = set(name_tokens(re.sub(r"\([^)]*\)", " ", name))) - GENERIC
                for v in short:
                    ids = self.acr.get((country, plain(v)))
                    if ids and len(ids) == 1:
                        oid = next(iter(ids))
                        if plain(v) == plain(name) or words & self._known(oid):
                            return oid, "acronym"
                    elif ids and words:
                        fit = [i for i in sorted(ids) if words & self._known(i)]
                        if len(fit) == 1:
                            return fit[0], "acronym"
                continue
            for v in vs:
                ids = index.get((country, norm(v)))
                if ids:
                    oid, several = self._pick(ids, name)
                    how = self._checked(oid, name, v, label + (" (several)" if several else ""))
                    if "part" in label and "check" not in how:
                        # the registry name was shortened too: what the list name has beyond it must be known
                        rest = set(name_tokens(re.sub(r"\([^)]*\)", " ", name))) - set(name_tokens(v)) - GENERIC
                        how += " (check)" if rest - self._known(oid) else ""
                    return oid, how
        if strict or not fuzzy:
            return None, ""
        scores: dict[str, float] = {}
        for v in vs:
            a = set(name_tokens(v))
            if len(a) < 2:
                continue
            # for the 'registry name inside the list name' rule: the part before 'an der ...' only, so a unit
            # 'X an der Universität Y' never becomes 'Universität Y'
            head = set(name_tokens(re.split(r"\s(?:an der|an den|am|at the|in der)\s", v, maxsplit=1,
                                            flags=re.IGNORECASE)[0]))
            freq = {t: len(self.token_ids.get((country, t), ())) for t in a}
            rare = sorted((t for t in a if 0 < freq[t] <= 200), key=lambda t: (freq[t], t))[:3]
            cands = set()
            for t in rare:
                cands |= self.token_ids[(country, t)]
            for oid in sorted(cands):
                city = set(name_tokens(self.info[oid].get("city") or ""))
                for b in self.sets[oid]:
                    bb = b | (city & a)
                    s = len(a & bb) / len(a | bb)
                    if b <= head and len(b) >= 2 and b - GENERIC and len(head - b) <= 3:
                        s = max(s, 0.65)        # the list adds a place or legal form to the registry name
                    scores[oid] = max(scores.get(oid, 0.0), s)
        if scores:
            ordered = sorted(scores.items(), key=lambda kv: -kv[1])
            best_id, best = ordered[0]
            second = ordered[1][1] if len(ordered) > 1 else 0.0
            if best >= 0.6 and best - second >= 0.1:
                return best_id, f"close words ({best:.0%})" + (" (check)" if best < 0.7 else "")
        return None, ""


# ---------------------------------------------------------------- settings and database
def codes(values) -> list[str]:
    if isinstance(values, str):
        values = values.split(",")
    out = []
    for v in values or []:
        if v is False:          # YAML reads a bare NO (Norway) as false
            out.append("NO")
        elif v is not None and str(v).strip():
            out.append(str(v).strip().upper())
    return out


def settings(cfg: dict) -> dict:
    opts = cfg.get("institution_search") or {}
    cond = dict(CONDITIONAL_TYPES)
    user = opts.get("conditional_types")
    if isinstance(user, dict):
        cond = {str(k).strip().lower(): str(v).strip().lower() for k, v in user.items()}
    elif isinstance(user, list):
        cond = {str(t).strip().lower(): "research" for t in user}
    nets = []
    for n in opts.get("networks") or NETWORKS:
        if isinstance(n, dict) and n.get("name"):
            nets.append({"name": str(n["name"]), "ror": str(n.get("ror") or ""), "pattern": str(n.get("pattern") or ""),
                         "umbrella": str(n.get("umbrella") or "")})
    lists = []
    for item in opts.get("check_lists") or []:
        if isinstance(item, dict) and item.get("file"):
            lists.append({"file": str(item["file"]), "country": str(item.get("country") or "").upper(),
                          "add": item.get("add_missing")})
        elif isinstance(item, str):
            lists.append(parse_list_arg(item))
    return {"countries": codes(opts.get("database_countries")) or list(EUROPE),
            "types": [str(t).strip().lower() for t in (opts.get("database_types") or RESEARCH_TYPES)],
            "conditional": cond,
            "top": max(1, int(opts.get("top_per_country", 20))),
            "max_pages": max(1, int(opts.get("max_openalex_pages", 50))),
            "min_openalex_works": max(1, int(opts.get("min_openalex_works", 100))),
            "min_field_works": max(1, int(opts.get("min_field_works", 3))),
            "openalex_institutions": bool(opts.get("openalex_institutions", True)),
            "rank_categories": [str(c).strip().lower() for c in (opts.get("rank_categories") or RANK_CATEGORIES)],
            "networks": nets,
            "research_words": [str(w) for w in (opts.get("research_words") or RESEARCH_WORDS)],
            "eter_file": str(opts.get("eter_file") or ""),
            "eter_download": bool(opts.get("eter_download", True)),
            "check_lists": lists,
            "add_missing": bool(opts.get("add_missing_from_lists", False)),
            "max_share": float(opts.get("max_share_of_daily_allowance", 0.4)),
            "official_counts": opts.get("official_counts") or OFFICIAL_COUNTS,
            "category_words": merge_words(DEFAULT_CATEGORY_WORDS, opts.get("category_words") or {}),
            "network_members": merge_members(NETWORK_MEMBERS, opts.get("network_members") or {})}


# Extra category words that are always on; the setting category_words adds to them (HQ, 2 Dec 2026: ZSI Vienna and
# the Global Climate Forum are research institutes although ROR shows no research word, network or university link).
DEFAULT_CATEGORY_WORDS = {"research institute": ["social innovation", "climate forum"]}


def merge_words(base: dict, extra: dict) -> dict:
    out = {k: list(v) for k, v in base.items()}
    for k, v in extra.items():
        key = str(k).strip().lower()
        out.setdefault(key, [])
        out[key] += [str(w) for w in (v or []) if str(w) not in out[key]]
    return out


def merge_members(base: dict, extra: dict) -> dict:
    """NETWORK_MEMBERS plus the setting network_members (network name -> ROR IDs); names keep their spelling."""
    out = {k: list(v) for k, v in base.items()}
    for k, v in (extra if isinstance(extra, dict) else {}).items():
        key = next((b for b in out if b.lower() == str(k).strip().lower()), str(k).strip())
        out.setdefault(key, [])
        out[key] += [str(i).strip() for i in (v or []) if str(i).strip() and str(i).strip() not in out[key]]
    return out


def parse_list_arg(text: str) -> dict:
    """'DE=path/to/list.xlsx' or 'path' -> {file, country}."""
    m = re.match(r"^([A-Za-z]{2})=(.+)$", text.strip())
    if m:
        return {"file": m.group(2).strip().strip('"'), "country": m.group(1).upper(), "add": None}
    return {"file": text.strip().strip('"'), "country": "", "add": None}


def db_folder(cfg: dict) -> Path:
    return Path(cfg["cache_dir"]) / "institution_db"


def db_path(cfg: dict) -> Path:
    return db_folder(cfg) / "institutions.sqlite"


def connect(path: Path) -> sqlite3.Connection:
    path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(path))
    conn.row_factory = sqlite3.Row
    old = conn.execute("SELECT 1 FROM sqlite_master WHERE name='orgs' AND type='table'").fetchone()
    if old:                                    # database of schema 1: rebuilt from the saved dump
        conn.executescript("DROP TABLE orgs; DROP TABLE IF EXISTS field_works; DROP TABLE IF EXISTS field_runs;")
    have = [r[1] for r in conn.execute("PRAGMA table_info(org)")]
    if have:
        for col in NEW_COLS:
            if col not in have:
                conn.execute(f"ALTER TABLE org ADD COLUMN {col} TEXT DEFAULT ''")
    conn.executescript(SCHEMA)
    set_meta(conn, "schema", SCHEMA_VERSION)
    conn.commit()
    return conn


def get_meta(conn, key, default=""):
    row = conn.execute("SELECT value FROM meta WHERE key=?", (key,)).fetchone()
    return row[0] if row else default


def set_meta(conn, key, value):
    conn.execute("INSERT OR REPLACE INTO meta VALUES (?, ?)", (key, str(value)))


def topic_key(topic_ids, cfg: dict) -> str:
    years = f"{cfg.get('from_year', 2019)}-{cfg.get('to_year', date.today().year)}"
    return f"{','.join(sorted(topic_ids))}|{years}|core={int(bool(cfg.get('core_journals_only', True)))}"


# ---------------------------------------------------------------- robots.txt, polite downloads, Zenodo
class Robots:
    """Rules for user-agent * with Google semantics: the longest matching rule wins, * and $ wildcards."""

    def __init__(self, text: str):
        self.rules: list[tuple[bool, str]] = []
        self.delay = 0.0
        active = after_rules = False
        for raw in (text or "").splitlines():
            key, _, value = raw.split("#", 1)[0].partition(":")
            key, value = key.strip().lower(), value.strip()
            if key == "user-agent":
                if after_rules:
                    active = after_rules = False
                active = active or value == "*"
            elif key in ("allow", "disallow"):
                after_rules = True
                if active and (value or key == "allow"):
                    self.rules.append((key == "allow", value))
            elif key == "crawl-delay" and active:
                try:
                    self.delay = float(value)
                except ValueError:
                    pass

    def allowed(self, url: str) -> bool:
        parts = urlsplit(url)
        path = (parts.path or "/") + ("?" + parts.query if parts.query else "")
        best, verdict = -1, True
        for allow, pattern in self.rules:
            pat = "^" + re.escape(pattern).replace(r"\*", ".*")
            if pat.endswith(r"\$"):
                pat = pat[:-2] + "$"
            if re.match(pat, path) and (len(pattern) > best or (len(pattern) == best and allow)):
                best, verdict = len(pattern), allow
        return verdict


class Site:
    """Polite GET for one host: reads robots.txt first, keeps its crawl delay (at least 2 s)."""
    base = ""

    def __init__(self, session: requests.Session, log=print, sleep=None, base: str = ""):
        self.session, self.log = session, log
        self.sleep = sleep or time.sleep
        self.base = base or self.base
        self.host = urlsplit(self.base).hostname
        self.robots: Robots | None = None
        self.last = 0.0

    def get(self, url: str, **kw) -> requests.Response:
        if self.robots is None:
            r = self.session.get(self.base + "/robots.txt", timeout=60)
            self.last = time.time()
            if r.status_code >= 500:
                raise RuntimeError(f"robots.txt of {self.host} could not be read; try again later.")
            self.robots = Robots(r.text if r.status_code < 400 else "")
        if urlsplit(url).hostname == self.host and not self.robots.allowed(url):
            raise RuntimeError(f"robots.txt of {self.host} does not allow {url}")
        wait = max(self.robots.delay, 2.0) - (time.time() - self.last)
        if wait > 0:
            self.sleep(wait)
        try:
            r = self.session.get(url, timeout=kw.pop("timeout", 120), **kw)
        finally:
            self.last = time.time()
        if r.status_code >= 400:
            raise RuntimeError(f"HTTP {r.status_code} from {url}")
        if urlsplit(r.url).hostname == self.host and not self.robots.allowed(r.url):
            raise RuntimeError(f"robots.txt of {self.host} does not allow {r.url}")
        return r


class Zenodo(Site):
    """Finds and downloads the newest ROR dump. Zenodo's robots.txt (checked 29 Nov 2026) blocks /api
    except /api/records/*/files, so the newest record is found through the public record page."""
    base = ZENODO

    def latest(self) -> dict:
        record = ""
        for start in (f"{ZENODO}/records/{ROR_CONCEPT}", f"https://doi.org/10.5281/zenodo.{ROR_CONCEPT}"):
            try:
                r = self.get(start, allow_redirects=True)
            except (RuntimeError, requests.RequestException) as exc:
                self.log(f"  could not open {start}: {exc}")
                continue
            m = re.search(r"zenodo\.org/records/(\d+)", r.url)
            if m:
                record = m.group(1)
                if record != ROR_CONCEPT:
                    break
        if not record:
            raise RuntimeError("Could not find the newest ROR release on Zenodo.")
        data = self.get(f"{ZENODO}/api/records/{record}/files").json()
        entries = data.get("entries", []) if isinstance(data, dict) else data
        zips = [e for e in entries or [] if str(e.get("key", "")).lower().endswith(".zip")]
        if not zips:
            raise RuntimeError(f"Zenodo record {record} lists no ZIP file.")
        e = zips[0]
        key = e["key"]
        url = (e.get("links") or {}).get("content") or f"{ZENODO}/api/records/{record}/files/{key}/content"
        return {"record": record, "key": key, "url": url, "size": int(e.get("size") or 0),
                "checksum": str(e.get("checksum") or "")}

    def download(self, info: dict, folder: Path) -> Path:
        folder.mkdir(parents=True, exist_ok=True)
        target = folder / Path(info["key"]).name
        part = target.with_name(target.name + ".part")
        md5 = hashlib.md5()
        self.log(f"Downloading {info['key']} ({info['size'] / 1e6:.0f} MB) from Zenodo")
        r = self.get(info["url"], stream=True)
        done, step = 0, 20_000_000
        with part.open("wb") as fh:
            for block in r.iter_content(1 << 20):
                fh.write(block)
                md5.update(block)
                done += len(block)
                if done >= step:
                    self.log(f"  {done / 1e6:.0f} MB")
                    step += 20_000_000
        expected = info["checksum"].removeprefix("md5:")
        if expected and md5.hexdigest() != expected:
            part.unlink(missing_ok=True)
            raise RuntimeError("The downloaded ROR file is damaged (checksum mismatch); run again.")
        part.replace(target)
        return target


# ---------------------------------------------------------------- ROR dump
def iter_json_array(fh, chunk: int = 1 << 20):
    """Yield the objects of a large JSON array one by one, without loading the whole file."""
    dec = json.JSONDecoder()
    buf, pos, eof = "", 0, False
    while True:
        while pos < len(buf) and buf[pos] in " \t\r\n,[]﻿":
            pos += 1
        if pos >= len(buf):
            if eof:
                return
            buf, pos = fh.read(chunk), 0
            eof = not buf
            continue
        try:
            obj, end = dec.raw_decode(buf, pos)
        except json.JSONDecodeError:
            if eof:
                raise
            more = fh.read(chunk)
            eof = not more
            buf, pos = buf[pos:] + more, 0
            continue
        yield obj
        pos = end


_host = host_of


def normalize(rec: dict) -> dict:
    """One ROR record (schema 2, or schema 1 for older dumps) as a flat row."""
    if "names" in rec:
        names = rec.get("names") or []
        name = next((n["value"] for n in names if "ror_display" in (n.get("types") or [])),
                    names[0]["value"] if names else rec.get("id", ""))
        acronyms = [n["value"] for n in names if "acronym" in (n.get("types") or [])]
        others = [n["value"] for n in names if n["value"] != name and n["value"] not in acronyms]
        loc = ((rec.get("locations") or [{}])[0] or {}).get("geonames_details") or {}
        country, city = loc.get("country_code") or "", loc.get("name") or ""
        websites = [x.get("value", "") for x in rec.get("links") or []
                    if isinstance(x, dict) and x.get("type") == "website"]
    else:
        name = rec.get("name", "")
        acronyms = list(rec.get("acronyms") or [])
        others = list(rec.get("aliases") or []) + [x.get("label", "") for x in rec.get("labels") or []]
        country = (rec.get("country") or {}).get("country_code") or ""
        city = ((rec.get("addresses") or [{}])[0] or {}).get("city") or ""
        websites = [x for x in rec.get("links") or [] if isinstance(x, str)]
    hosts = []
    for h in [host_of(w) for w in websites] + [host_of(d) for d in rec.get("domains") or []]:
        if h and h not in hosts:
            hosts.append(h)
    rels = rec.get("relationships") or []
    parents = [r for r in rels if str(r.get("type", "")).lower() == "parent"]
    related = [r.get("id", "") for r in rels if str(r.get("type", "")).lower() == "related"]
    return {"ror_id": rec.get("id", ""), "name": name, "other_names": "; ".join(o for o in others if o),
            "acronyms": "; ".join(acronyms), "types": ", ".join(str(t).lower() for t in rec.get("types") or []),
            "country": str(country).upper(), "city": city, "domains": " ".join(hosts),
            "parent_ror": parents[0].get("id", "") if parents else "",
            "parent_name": "; ".join(p.get("label", "") for p in parents),
            "parents": json.dumps([p.get("id", "") for p in parents]), "related": json.dumps(related),
            "status": str(rec.get("status", "active")).lower()}


def org_row(**kw) -> list:
    base = {c: "" for c in ORG_COLS}
    base.update(kept=0, applied=0, oa_works=0, parents="[]", related="[]", category_rule="", supervision_likely="",
                doctorate="")
    base.update(kw)
    return [base[c] for c in ORG_COLS]


def insert_orgs(conn, rows: list[list]):
    conn.executemany(f"INSERT OR REPLACE INTO org VALUES ({','.join('?' * len(ORG_COLS))})", rows)


def dump_member(zf: zipfile.ZipFile) -> str:
    names = [n for n in zf.namelist() if n.lower().endswith(".json")]
    v2 = [n for n in names if "schema_v2" in n.lower()]
    if v2 or names:
        return (v2 or names)[0]
    raise RuntimeError("The ROR ZIP contains no JSON file.")


def load_dump(conn, zip_path: Path, countries, types=None, log=print) -> dict:
    """Store every active organisation of `countries` (all types; classify() decides what is kept)."""
    keep_c = set(countries)
    stats = {"read": 0, "kept": 0}
    rows = []
    with zipfile.ZipFile(zip_path) as zf:
        member = dump_member(zf)
        log(f"Reading {member}")
        with zf.open(member) as raw:
            for rec in iter_json_array(io.TextIOWrapper(raw, encoding="utf-8")):
                stats["read"] += 1
                r = normalize(rec)
                if r["status"] != "active" or r["country"] not in keep_c:
                    continue
                r.pop("status")
                rows.append(org_row(org_id=r["ror_id"], source="ROR", **r))
    with conn:
        conn.execute("DELETE FROM org")
        insert_orgs(conn, rows)
        set_meta(conn, "dump_file", zip_path.name)
        set_meta(conn, "filter", json.dumps(sorted(keep_c)))
        set_meta(conn, "built", datetime.now().isoformat(timespec="seconds"))
    stats["kept"] = len(rows)
    log(f"ROR records read: {stats['read']:,}; active in the chosen countries: {stats['kept']:,}")
    return stats


def manual_dumps() -> list[Path]:
    """ZIPs the owner downloaded by hand and put into the Professors folder."""
    return sorted(HERE.glob("*ror-data*.zip"), key=lambda p: p.name, reverse=True)


def update_orgs(conn, cfg, opts, log=print, dump=None, download=True, session=None) -> str:
    """Make sure the organisation table is current. Returns a short status line."""
    folder = db_folder(cfg)
    wanted = json.dumps(sorted(set(opts["countries"])))
    have = conn.execute("SELECT COUNT(*) FROM org WHERE source LIKE 'ROR%'").fetchone()[0]
    stored = get_meta(conn, "dump_file")
    same_filter = get_meta(conn, "filter") == wanted
    if dump:
        load_dump(conn, Path(dump), opts["countries"], log=log)
        return f"Built from {Path(dump).name}"
    if download:
        try:
            z = Zenodo(session or _session(cfg), log)
            info = z.latest()
            if info["key"] == stored and have and same_filter:
                log(f"ROR dump {stored} is the newest; no download needed.")
                return f"Up to date ({stored})"
            path = folder / Path(info["key"]).name
            if not path.exists():
                path = z.download(info, folder)
            load_dump(conn, path, opts["countries"], log=log)
            set_meta(conn, "dump_record", info["record"])
            conn.commit()
            for old in folder.glob("*.zip"):
                if old.name != path.name:
                    old.unlink(missing_ok=True)
            return f"Built from {path.name} (Zenodo record {info['record']})"
        except (RuntimeError, requests.RequestException, OSError, ValueError) as exc:
            log(f"ROR download did not work: {exc}")
    local = manual_dumps() + sorted(folder.glob("*.zip"), key=lambda p: p.name, reverse=True)
    if local and (local[0].name != stored or not have or not same_filter):
        load_dump(conn, local[0], opts["countries"], log=log)
        return f"Built from {local[0].name} (local file)"
    if have:
        return f"Kept the existing database ({stored})"
    raise RuntimeError("No ROR data. Download the newest ZIP from https://doi.org/10.5281/zenodo.6347574 , "
                       "put it in the Professors folder and run build_institution_db.bat again.")


def _session(cfg) -> requests.Session:
    s = requests.Session()
    s.headers["User-Agent"] = user_agent(cfg)
    return s


def user_agent(cfg) -> str:
    email = (cfg.get("contact_email") or "").strip()
    return "ScientificScraper/1.0 (institution database" + (f"; mailto:{email}" if email else "") + ")"


# ---------------------------------------------------------------- OpenAlex
class ShareLimit(BudgetExhausted):
    """This run reached its share of the free daily OpenAlex allowance."""


class Guard:
    def __init__(self, http, share: float):
        self.http, self.limit = http, max(0.0, share) * DAILY_ALLOWANCE_USD

    def check(self):
        if self.limit and self.http.stats.get("openalex_cost_usd", 0.0) >= self.limit:
            raise ShareLimit(f"this run used {self.limit / DAILY_ALLOWANCE_USD:.0%} of the free daily allowance")


def _get(http, key, path, max_age=None, guard=None, **params):
    if guard:
        guard.check()
    if key:
        params["api_key"] = key
    return http.get_json(OPENALEX + path, params=params, max_age_days=max_age)


def short(url_or_id) -> str:
    return str(url_or_id or "").rstrip("/").split("/")[-1]


def list_openalex(conn, http, key, countries, max_pages, log=print, guard=None, refresh=False) -> dict:
    """Every institution OpenAlex lists for each country, stored in oa_list. Returns {cc: rows read}."""
    out = {}
    for cc in countries:
        cursor, page, pages, complete, select = ("*" if key else None), 1, 0, True, OA_SELECT
        found = []
        while True:
            params = {"filter": f"country_code:{cc.lower()}", "per-page": GROUP_PAGE}
            if select:
                params["select"] = select
            if cursor:
                params["cursor"] = cursor
            else:
                params["page"] = page
            data = _get(http, key, "/institutions", max_age=0 if refresh else None, guard=guard, **params)
            pages += 1
            if data is None and select and not found:
                select = None                       # a field name OpenAlex does not accept: whole records
                continue
            if data is None:
                complete = False
                break
            results = data.get("results") or []
            found += results
            if key:
                cursor = (data.get("meta") or {}).get("next_cursor")
                if not cursor or not results:
                    break
            else:
                page += 1
                if len(results) < GROUP_PAGE:
                    break
            if pages >= max_pages * 5:
                complete = False
                break
        now = datetime.now().isoformat(timespec="seconds")
        rows = []
        for r in found:
            oid = short(r.get("id"))
            if not oid:
                continue
            lineage = [short(x) for x in r.get("lineage") or [] if short(x) != oid]
            rows.append((oid, r.get("ror") or "", str(r.get("country_code") or cc).upper(),
                         r.get("display_name") or "", "; ".join(r.get("display_name_alternatives") or []),
                         "; ".join(r.get("display_name_acronyms") or []), str(r.get("type") or "").lower(),
                         r.get("homepage_url") or "", int(r.get("works_count") or 0),
                         ((r.get("geo") or {}).get("city") or ""), json.dumps(lineage), now))
        if rows or complete:
            with conn:
                conn.execute("DELETE FROM oa_list WHERE country=?", (cc,))
                conn.executemany("INSERT OR REPLACE INTO oa_list VALUES (?,?,?,?,?,?,?,?,?,?,?,?)", rows)
                conn.execute("INSERT OR REPLACE INTO oa_list_runs VALUES (?,?,?,?,?)",
                             (cc, int(complete), pages, len(rows), now))
        out[cc] = len(rows)
        log(f"  {cc}: OpenAlex lists {len(rows)} institutions" + ("" if complete else " (incomplete)"))
    return out


def merge_openalex(conn, countries, log=print) -> dict:
    """Join OpenAlex institutions to the ROR rows (ROR ID, else website or exact name); add the rest."""
    qs = ",".join("?" * len(countries))
    oa = conn.execute(f"SELECT * FROM oa_list WHERE country IN ({qs}) ORDER BY works DESC", countries).fetchall()
    by_ror = {r["ror_id"]: r["org_id"] for r in conn.execute("SELECT org_id, ror_id FROM org WHERE ror_id != ''")}
    base = conn.execute("SELECT * FROM org WHERE source != 'OpenAlex'").fetchall()
    matcher = Matcher(base)
    stats: dict[str, Counter] = defaultdict(Counter)
    taken, updates, inserts = set(), [], []
    for r in oa:
        cc, oid = r["country"], r["openalex_id"]
        org = by_ror.get(r["ror_id"]) if r["ror_id"] else None
        how = "ROR ID"
        if not org:
            org, how = matcher.find(r["name"], cc, r["homepage"], fuzzy=False, strict=True)
            how = "name or website" if org else ""
        if org in taken:
            stats[cc]["OpenAlex duplicates of one ROR record (skipped)"] += 1
            continue
        if org:
            taken.add(org)
            updates.append((oid, r["works"], r["type"], org))
            stats[cc][f"joined by {how}"] += 1
            continue
        inserts.append(org_row(org_id=f"https://openalex.org/{oid}", ror_id=r["ror_id"], openalex_id=oid,
                               name=r["name"], other_names=r["other_names"], acronyms=r["acronyms"],
                               types=r["type"], country=cc, city=r["city"], domains=host_of(r["homepage"]),
                               parents=r["lineage"], source="OpenAlex", oa_works=r["works"], oa_type=r["type"]))
        stats[cc]["added (only in OpenAlex)"] += 1
    with conn:                                  # only the countries of this run change
        conn.execute(f"DELETE FROM org WHERE source='OpenAlex' AND country IN ({qs})", countries)
        conn.execute("UPDATE org SET openalex_id='', oa_works=0, oa_type='', "
                     f"source=CASE WHEN source='ROR + OpenAlex' THEN 'ROR' ELSE source END WHERE country IN ({qs})",
                     countries)
        conn.executemany("UPDATE org SET openalex_id=?, oa_works=?, oa_type=?, "
                         "source=CASE WHEN source='ROR' THEN 'ROR + OpenAlex' ELSE source END WHERE org_id=?",
                         updates)
        insert_orgs(conn, inserts)
    for cc in countries:
        if stats.get(cc):
            log(f"  {cc}: " + ", ".join(f"{v} {k}" for k, v in sorted(stats[cc].items())))
    return stats


def works_filter(topic_ids, cfg, country) -> str:
    parts = ["primary_topic.id:" + "|".join(topic_ids),
             f"publication_year:{cfg.get('from_year', 2019)}-{cfg.get('to_year', date.today().year)}"]
    if cfg.get("core_journals_only", True):
        parts.append("primary_location.source.is_core:true")
    parts.append(f"authorships.institutions.country_code:{country.lower()}")
    return ",".join(parts)


def resolve(conn, http, key, ids, log=print, guard=None) -> None:
    """Store country and ROR ID for OpenAlex institutions not yet known (kept for good)."""
    ids = list(dict.fromkeys(ids))
    known = set()
    for i in range(0, len(ids), 500):
        part = ids[i:i + 500]
        known |= {r[0] for r in conn.execute(
            f"SELECT openalex_id FROM oa_inst WHERE openalex_id IN ({','.join('?' * len(part))})", part)}
    missing = [i for i in ids if i not in known]
    if missing:
        log(f"  looking up {len(missing)} OpenAlex institutions")
    for i in range(0, len(missing), LOOKUP_BATCH):
        batch = missing[i:i + LOOKUP_BATCH]
        data = _get(http, key, "/institutions", guard=guard, filter="openalex:" + "|".join(batch),
                    select="id,display_name,ror,country_code,type", **{"per-page": LOOKUP_BATCH})
        if data is None:
            continue
        now = datetime.now().isoformat(timespec="seconds")
        found = {short(r.get("id")): r for r in data.get("results") or []}
        conn.executemany("INSERT OR REPLACE INTO oa_inst VALUES (?,?,?,?,?,?)",
                         [(b, (found.get(b) or {}).get("ror") or "",
                           str((found.get(b) or {}).get("country_code") or "").upper(),
                           (found.get(b) or {}).get("display_name") or "", (found.get(b) or {}).get("type") or "",
                           now) for b in batch])
        conn.commit()


def count_country(http, key, topic_ids, cfg, country, max_pages, max_age=None, guard=None):
    """Field works per OpenAlex institution for works with an author in `country`."""
    counts: dict[str, int] = {}
    complete, pages = True, 0
    for start in range(0, len(topic_ids), TOPIC_CHUNK):
        flt = works_filter(topic_ids[start:start + TOPIC_CHUNK], cfg, country)
        cursor, chunk_pages = ("*" if key else None), 0
        while True:
            params = {"filter": flt, "group_by": "authorships.institutions.id", "per-page": GROUP_PAGE}
            if cursor:
                params["cursor"] = cursor
            data = _get(http, key, "/works", max_age=max_age, guard=guard, **params)
            pages += 1
            chunk_pages += 1
            if data is None:
                complete = False
                break
            groups = data.get("group_by") or []
            for g in groups:
                k = short(g.get("key"))
                if k.startswith("I"):
                    counts[k] = counts.get(k, 0) + int(g.get("count") or 0)
            if not key:
                complete = complete and len(groups) < GROUP_PAGE
                break
            cursor = (data.get("meta") or {}).get("next_cursor")
            if not cursor or not groups:
                break
            if chunk_pages >= max_pages:
                complete = False
                break
    return counts, complete, pages


def field_activity(conn, cfg, http, countries, topic_ids, log=print, max_pages=50, refresh=False,
                   guard=None) -> dict:
    key = (cfg.get("openalex_api_key") or "").strip() or None
    tkey = topic_key(topic_ids, cfg)
    log(f"Counting field works for {len(topic_ids)} topics in {len(countries)} countries "
        + ("(all pages, OpenAlex key)" if key else "(first page only, no OpenAlex key)"))
    summary = {"countries": 0, "stopped": ""}
    for cc in countries:
        try:
            counts, complete, pages = count_country(http, key, topic_ids, cfg, cc, max_pages,
                                                    max_age=0 if refresh else None, guard=guard)
            listed = conn.execute("SELECT complete FROM oa_list_runs WHERE country=?", (cc,)).fetchone()
            if not (listed and listed["complete"]):
                resolve(conn, http, key, counts, log, guard)
        except BudgetExhausted as exc:
            summary["stopped"] = cc
            log(f"OpenAlex stopped at {cc} ({exc}). Run again tomorrow; finished countries are kept.")
            break
        if not counts and not complete:
            log(f"  {cc}: no answer from OpenAlex; kept earlier counts if any")
            continue
        prev = conn.execute("SELECT complete FROM field_runs WHERE topic_key=? AND country=?", (tkey, cc)).fetchone()
        if prev and prev["complete"] and not complete:
            log(f"  {cc}: this run read less than an earlier complete run; kept the earlier counts")
            continue
        mapping = {r["openalex_id"]: r["org_id"] for r in conn.execute(
            "SELECT org_id, openalex_id FROM org WHERE country=? AND openalex_id != ''", (cc,))}
        rest = [i for i in counts if i not in mapping]
        for i in range(0, len(rest), 500):
            part = rest[i:i + 500]
            for r in conn.execute("SELECT i.openalex_id, o.org_id FROM oa_inst i JOIN org o ON o.ror_id = i.ror_id "
                                  "WHERE i.ror_id != '' AND o.country = ? AND i.openalex_id IN (%s)"
                                  % ",".join("?" * len(part)), [cc, *part]):
                mapping.setdefault(r["openalex_id"], r["org_id"])
        rows = [(tkey, cc, oid, mapping[oid], counts[oid]) for oid in counts if oid in mapping]
        with conn:
            conn.execute("DELETE FROM field_works WHERE topic_key=? AND country=?", (tkey, cc))
            conn.executemany("INSERT INTO field_works VALUES (?,?,?,?,?)", rows)
            conn.execute("INSERT OR REPLACE INTO field_runs VALUES (?,?,?,?,?,?,?,?)",
                         (tkey, cc, ",".join(topic_ids), int(complete), pages, len(counts), len(rows),
                          datetime.now().isoformat(timespec="seconds")))
        summary["countries"] += 1
        log(f"  {cc}: {len(counts)} institutions in the results, {len(rows)} in the database for {cc}"
            + ("" if complete else " (first page only)"))
    return summary


# ---------------------------------------------------------------- ETER (European Tertiary Education Register)
def _field(keys, *wanted, avoid=()):
    for k in keys:
        n = re.sub(r"[^a-z0-9]", "", fold(k))
        if all(w in n for w in wanted) and not any(a in n for a in avoid):
            return k
    return None


ETER_FIELDS: dict = {}          # the ETER columns the last read used (shown in the log and the audit)


def _num(v) -> float | None:
    try:
        return float(str(v).replace(",", "."))
    except (TypeError, ValueError):
        return None


def eter_records(rows) -> list[dict]:
    """ETER rows (API 'flattened' JSON objects or a downloaded table) -> one record per institution,
    newest reference year. Column names are found by their words, so exports with other labels work.
    Doctorate: an explicit right-to-award column, else the highest degree delivered (ISCED 8 = doctorate),
    else doctoral students or graduates above 0 (counts) mean "yes"."""
    rows = [r for r in rows if isinstance(r, dict)]
    if not rows:
        return []
    keys = list(dict.fromkeys(k for r in rows[:500] for k in r.keys()))
    f_id = _field(keys, "eterid", avoid=("year",)) or _field(keys, "eterid")
    f_name = _field(keys, "instname", avoid=("engl",)) or _field(keys, "institutionname", avoid=("english", "engl"))
    f_en = _field(keys, "instname", "engl") or _field(keys, "english", "name")
    f_cc = _field(keys, "country", avoid=("name",))
    f_cat = _field(keys, "catstand") or _field(keys, "category", "standard")
    f_web = _field(keys, "website") or _field(keys, "url")
    f_right = (_field(keys, "doctor", "right") or _field(keys, "doctor", "award") or _field(keys, "phd", "right")
               or _field(keys, "doctor", "legal"))
    f_high = _field(keys, "highdeg") or _field(keys, "highest", "degree")
    norm = {k: re.sub(r"[^a-z0-9]", "", fold(k)) for k in keys}
    if not f_right:             # a doctorate column whose values are yes/no is the right to award
        for k in keys:
            if ("doct" in norm[k] or "phd" in norm[k]) and k != f_high:
                vals = [plain(str(r.get(k))) for r in rows[:500] if r.get(k) not in (None, "")]
                if vals and sum(v in ("yes", "no", "0", "1", "true", "false") for v in vals) >= 0.9 * len(vals):
                    f_right = k
                    break
    f_counts = [k for k in keys if "isced8" in norm[k] or ("doct" in norm[k] and k not in (f_right, f_high)
                                                            and any(w in norm[k] for w in ("stud", "grad", "enrol", "entr")))]
    f_year = _field(keys, "refyear") or _field(keys, "reference", "year") or _field(keys, "year", avoid=("found",))
    ETER_FIELDS.clear()
    ETER_FIELDS.update({"id": f_id, "name": f_name, "country": f_cc, "category": f_cat, "doctorate right": f_right,
                        "highest degree": f_high, "doctoral counts": ", ".join(f_counts[:4]) or None, "year": f_year})
    if not (f_id and (f_name or f_en)):
        return []
    best = {}
    for r in rows:
        eid = str(r.get(f_id) or "").strip()
        if not eid:
            continue
        year = str(r.get(f_year) or "") if f_year else ""
        if eid in best and best[eid]["year"] >= year:
            continue
        cat = plain(str(r.get(f_cat) or "")) if f_cat else ""
        right = plain(str(r.get(f_right) or "")) if f_right else ""
        high = plain(str(r.get(f_high) or "")) if f_high else ""
        counts = [_num(r.get(k)) for k in f_counts]
        if right in ("1", "yes", "true", "y"):
            doc = "yes"
        elif high and ("doctor" in high or re.search(r"(^|\D)8($|\D)", high)):
            doc = "yes"
        elif any(c is not None and c > 0 for c in counts):
            doc = "yes"
        elif right in ("0", "no", "false", "n") or re.match(r"^(isced )?[5-7]$", high):
            doc = "no"
        else:
            doc = ""
        best[eid] = {"eter_id": eid, "country": str(r.get(f_cc) or "").strip().upper()[:2],
                     "name": str(r.get(f_name) or "") if f_name else "", "name_en": str(r.get(f_en) or "") if f_en else "",
                     "website": str(r.get(f_web) or "") if f_web else "",
                     "category": ("applied" if cat in ("2", "university of applied sciences") or "applied" in cat
                                  else "university" if cat in ("1", "university") else "other" if cat else ""),
                     "doctorate": doc, "year": year}
    return list(best.values())


def read_table(path: Path) -> list[dict]:
    """Rows of a CSV or Excel file as dicts keyed by the header row."""
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        book = load_workbook(path, read_only=True, data_only=True)
        rows = list(book.worksheets[0].iter_rows(values_only=True))
        book.close()
    else:
        text = path.read_text(encoding="utf-8-sig", errors="replace")
        try:
            dialect = csv.Sniffer().sniff(text[:5000], delimiters=",;\t")
        except csv.Error:
            dialect = csv.excel
        rows = list(csv.reader(io.StringIO(text), dialect))
    if not rows:
        return []
    head = [str(h or "").strip() or f"col{i + 1}" for i, h in enumerate(rows[0])]
    return [dict(zip(head, [("" if v is None else v) for v in r])) for r in rows[1:] if any(v not in (None, "") for v in r)]


def load_eter(conn, opts, cfg, log=print, session=None, offline=False) -> str:
    """Fill the eter table from a downloaded ETER file (eter_file) or the public ETER API. Returns status."""
    records, source = [], ""
    path = Path(opts["eter_file"]) if opts["eter_file"] else None
    if path and not path.is_absolute():
        path = HERE / path
    if path and path.exists():
        records, source = eter_records(read_table(path)), f"file {path.name}"
    elif (opts["eter_download"] and not offline) or (db_folder(cfg) / "eter_heis.json").exists():
        cache = db_folder(cfg) / "eter_heis.json"
        fresh = cache.exists() and (offline or (time.time() - cache.stat().st_mtime) < 90 * 86400)
        try:
            if not fresh:
                site = Site(session or _session(cfg), log, base="https://eter-project.com")
                r = site.get(ETER_API, stream=True, timeout=300, headers={"Accept": "application/json"})
                part = cache.with_name(cache.name + ".part")
                with part.open("wb") as fh:
                    for block in r.iter_content(1 << 20):
                        fh.write(block)
                part.replace(cache)
            with cache.open(encoding="utf-8") as fh:
                records = eter_records(iter_json_array(fh))
            source = "ETER API" + (" (saved copy)" if fresh else "")
        except (RuntimeError, requests.RequestException, OSError, ValueError) as exc:
            log(f"ETER could not be read ({exc}). Without it 'can award doctorate' stays empty and "
                "'applied sciences' comes from the names.")
            return f"not used ({str(exc)[:80]})"
    elif get_meta(conn, "eter_source"):
        return get_meta(conn, "eter_source") + " (kept from an earlier run)"
    else:
        return "not used"
    if not records:
        log("ETER data had no usable rows (columns not recognised); not used.")
        return f"not used ({source}: no usable rows)"
    matcher = Matcher(conn.execute("SELECT * FROM org WHERE types LIKE '%education%' OR source = 'list'").fetchall())
    rows = []
    for e in records:
        oid = None
        for nm in (e["name"], e["name_en"]):
            if nm:
                oid, _ = matcher.find(nm, e["country"], e["website"])
                if oid:
                    break
        rows.append((e["eter_id"], e["country"], e["name"], e["name_en"], e["website"], e["category"],
                     e["doctorate"], e["year"], oid or ""))
    stamp = f"{source}, read {date.today():%Y-%m-%d}"
    with conn:
        conn.execute("DELETE FROM eter")
        conn.executemany("INSERT OR REPLACE INTO eter VALUES (?,?,?,?,?,?,?,?,?)", rows)
        set_meta(conn, "eter_source", stamp)
    matched = sum(1 for r in rows if r[-1])
    docs = Counter(r[6] or "empty" for r in rows)
    used = "; ".join(f"{k}: {v}" for k, v in ETER_FIELDS.items() if v)
    log(f"ETER: {len(rows)} institutions, {matched} matched to the database ({source}). Columns used: {used}. "
        f"Doctorate: " + ", ".join(f"{k} {v}" for k, v in docs.most_common()))
    return (f"{stamp}: {len(rows)} institutions, {matched} matched; doctorate "
            + ", ".join(f"{k} {v}" for k, v in docs.most_common()) + f" (columns: {used})")


# ---------------------------------------------------------------- keep rules, category, network
def classify(conn, opts, tkey: str = "", log=print) -> dict:
    """Decide kept, category, applied, network and the rule that kept or left out each row.
    Returns {country: Counter(rule -> rows kept)} for rows the always-kept types would not keep."""
    rows = conn.execute("SELECT * FROM org").fetchall()
    by_id = {r["org_id"]: r for r in rows}
    oa_to_org = {r["openalex_id"]: r["org_id"] for r in rows if r["openalex_id"]}
    field = Counter()
    if tkey:
        for r in conn.execute("SELECT org_id, SUM(works) AS w FROM field_works WHERE topic_key=? GROUP BY org_id",
                              (tkey,)):
            field[r["org_id"]] = int(r["w"] or 0)
    eter = {r["org_id"]: r for r in conn.execute("SELECT * FROM eter WHERE org_id != ''")}
    always = set(opts["types"])
    cond = opts["conditional"]
    rx_research = rx(opts["research_words"] + (opts.get("category_words") or {}).get("research institute", []))
    nets = opts["networks"]
    net_by_id = {n["ror"]: n["name"] for n in nets if n["ror"]}
    members = {}
    for net, ids in (opts.get("network_members") or {}).items():
        for i in ids:
            i = str(i).strip()
            members[i if i.startswith("http") else "https://ror.org/" + i] = net
    net_rx = [(n["name"], re.compile(n["pattern"])) for n in nets if n["pattern"]]
    edu = {r["org_id"] for r in rows if "education" in (r["types"] or "")}
    umbrella_of = {n["ror"]: n.get("umbrella") or "" for n in nets if n["ror"]}
    words = category_words(opts)
    min_oa, min_field = opts["min_openalex_works"], opts["min_field_works"]
    listed = {r["country"] for r in conn.execute("SELECT country FROM oa_list_runs WHERE complete=1")}

    def parent_ids(r):
        try:
            ids = json.loads(r["parents"] or "[]")
        except ValueError:
            ids = []
        return [i if i in by_id else oa_to_org.get(i, "") for i in ids if i]

    def ancestors(oid):
        out, todo, seen = [], [oid], {oid}
        while todo and len(out) < 20:
            cur = todo.pop(0)
            for p in parent_ids(by_id[cur]):
                if p and p not in seen:
                    seen.add(p)
                    out.append(p)
                    todo.append(p)
        return out

    def root(oid):
        cur, seen = oid, {oid}
        while True:
            ps = [p for p in parent_ids(by_id[cur]) if p and p not in seen]
            if not ps:
                return cur
            cur = ps[0]
            seen.add(cur)

    def top_parent_name(oid):
        """Name of the highest parent that is not a ministry or other government body (a ministry is not a
        network: VTT's parent is a ministry, ISCIII's centres show ISCIII)."""
        chain, cur, seen = [], oid, {oid}
        while True:
            ps = [p for p in parent_ids(by_id[cur]) if p and p not in seen]
            if not ps:
                break
            cur = ps[0]
            seen.add(cur)
            chain.append(cur)
        for p in reversed(chain):
            if not words["government body"].search(fold(by_id[p]["name"] or "")):
                return by_id[p]["name"] or ""
        return ""

    added: dict[str, Counter] = defaultdict(Counter)
    moves: dict[str, Counter] = defaultdict(Counter)        # (country) -> (before -> after, rule) -> rows
    changed = []                                            # rows whose category changed
    updates = []
    for r in rows:
        oid = r["org_id"]
        types = {t.strip() for t in (r["types"] or "").split(",") if t.strip()}
        names = fold(" ; ".join([r["name"] or "", r["other_names"] or ""]))
        display = fold(r["name"] or "")
        anc = ancestors(oid)
        network = net_by_id.get(oid, "")
        if not network:
            network = next((net_by_id[a] for a in anc if a in net_by_id), "")
        if not network:
            network = next((n for n, pat in net_rx if pat.search(names)), "")
        if not network:
            network = members.get(oid, "")
        is_net_member = bool(network)
        if not network and anc:
            network = top_parent_name(oid)
        oa_works = int(r["oa_works"] or 0)
        fw = field.get(oid, 0)
        research_name = bool(rx_research.search(names))
        # kept?
        if r["source"] == "list":
            kept, rule = 1, r["keep_rule"] or "added from a check list"
        elif types & always:
            kept, rule = 1, "type " + ", ".join(sorted(types & always))
        else:
            modes = [cond.get(t, "none") for t in types]
            mode = "all" if "all" in modes else "research" if "research" in modes else "none"
            why = ""
            if mode == "all":
                why = "type " + ", ".join(sorted(t for t in types if cond.get(t) == "all")) + " (all kept)"
            elif mode == "research":
                linked = [p for p in parent_ids(r) + json.loads(r["related"] or "[]") if p in edu]
                if "healthcare" in types and RX_HOSPITAL.search(names):
                    why = "university hospital or research clinic (name)"
                elif "healthcare" in types and linked:
                    why = "hospital linked to a university in ROR"
                elif research_name:
                    why = "research words in the name"
                elif "company" in types and RX_COMPANY_FORM.search(names):
                    why = "non-profit company form (gGmbH, gUG)"
                elif is_net_member:
                    why = f"member of {network}"
                elif oa_works >= min_oa:
                    why = f"at least {min_oa} OpenAlex works"
                elif fw >= min_field:
                    why = f"at least {min_field} field works"
            if why:
                kept, rule = 1, why
            else:
                kept = 0
                rule = ("left out: type " + (", ".join(sorted(types)) or "unknown")
                        + (" without research evidence" if mode == "research" else " is not kept"))
        # category
        if r["source"] == "list" and not types:
            category = ("university" if RX_UNI.search(names) else "hospital" if RX_LIST_HOSPITAL.search(names)
                        else "research institute")
        elif "education" in types:
            no_academy = RX_ACADEMY.sub(" ", names)
            if oid in eter:
                category = "university"
            elif rx_research.search(display) and not RX_UNI.search(no_academy):
                category = "research institute"
            elif is_net_member and not RX_UNI_STRONG.search(fold(r["name"] or "")) and not RX_UNI_STRONG.search(
                    no_academy.split(" ; ")[0]):
                category = "research institute"
            elif (RX_UNI_STRONG.search(names) or oid in eter or oa_works >= EDU_MIN_WORKS
                  or r["country"] not in listed):
                category = "university"
            else:
                category = "other"      # a school or college with no research output in OpenAlex
        elif "healthcare" in types:
            category = ("research institute" if rx_research.search(display) and not RX_LIST_HOSPITAL.search(names)
                        else "hospital")
        elif ("facility" in types or research_name or is_net_member
              or ("company" in types and RX_COMPANY_FORM.search(names))
              or (oa_works >= min_oa and types & {"nonprofit", "government", "other", "archive"})):
            category = "research institute"
        else:
            category = "other"
        if oid in net_by_id.keys() and category == "other":
            category = "research institute"         # the umbrella of a research network
        anc_names = fold(" ; ".join(by_id[a]["name"] or "" for a in anc))
        linked_uni = [p for p in parent_ids(r) + json.loads(r["related"] or "[]") if p in edu]
        category, cat_rule = refine_category(category, types, names, display, words=words,
                                             research_name=research_name, network=network if is_net_member else "",
                                             umbrella=umbrella_of.get(oid, ""), ancestor_names=anc_names,
                                             linked_uni=bool(linked_uni), oa_works=oa_works,
                                             research_display=bool(rx_research.search(display)))
        e = eter.get(oid)
        if category == "university":
            if e is not None and e["category"] in ("applied", "university"):
                applied = int(e["category"] == "applied")
            else:
                applied = int(is_applied(names, r["country"]))
        else:
            applied = 0
        eter_doc = (e["doctorate"] if e is not None else "") or ""
        eter_id = e["eter_id"] if e is not None else ""
        doctorate = doctorate_of(r["country"], names, bool(applied), eter_doc) if category == "university" else ""
        # could a doctoral researcher be supervised here? (research institutes and hospitals)
        parent_uni = [p for p in parent_ids(r) if p in edu]
        if category == "research institute" and is_net_member and parent_uni and not cat_rule:
            # a joint unit (French UMR, Spanish centro mixto, VIB centre): doctoral candidates enrol at the university
            unis = "; ".join(by_id[p]["name"] or "" for p in parent_uni[:2])
            cat_rule = f"joint unit of {network} and {unis}: the doctorate is awarded by the university"
        if category == "research institute":
            if is_net_member or linked_uni or e is not None or "intergovernmental" in cat_rule \
                    or "education" in types:            # an institute of ROR type education teaches (ISTA)
                supervision = "yes"
            elif "company" in types and "facility" not in types:
                supervision = "no"
            else:
                supervision = "unclear"
        elif category == "hospital":
            supervision = "yes" if (UNI_HOSPITAL.search(names) or parent_uni) else "unclear" if linked_uni else "no"
        elif category == "university":
            supervision = ""
        else:
            supervision = "no"
        if kept and not (types & always) and r["source"] != "list":
            added[r["country"]][rule.split(" (")[0] if rule.startswith("type") else rule] += 1
        if r["source"] == "OpenAlex" and kept:
            added[r["country"]]["rows only OpenAlex knows (kept)"] += 1
        before = r["category"] or ""
        if kept and before and before != category:
            moves[r["country"]][(before, category, cat_rule or "keep and type rules")] += 1
            changed.append({"country": r["country"], "org_id": oid, "name": r["name"], "before": before,
                            "after": category, "rule": cat_rule or "keep and type rules", "field_works": field.get(oid, 0),
                            "types": r["types"], "network": network})
        updates.append((kept, rule, category, applied, eter_doc, network, eter_id, cat_rule, supervision, doctorate,
                        oid))
    with conn:
        conn.executemany("UPDATE org SET kept=?, keep_rule=?, category=?, applied=?, can_award_doctorate=?, "
                         "network=?, eter_id=?, category_rule=?, supervision_likely=?, doctorate=? WHERE org_id=?",
                         updates)
    classify.moves, classify.changed = moves, changed
    return added


# ---------------------------------------------------------------- check lists and audit
NAME_HEADERS = ("institution", "university", "name", "organisation", "organization", "einrichtung",
                "hochschule", "institut")
HOME_HEADERS = ("homepage", "website", "webseite", "url", "web")


def read_list(path: Path) -> list[dict]:
    """Names (and homepages) from an Excel or CSV list. The name column is found by its header."""
    rows = read_table(path)
    if not rows:
        return []
    head = list(rows[0].keys())
    norm = {h: plain(h) for h in head}
    name_col = next((h for h in head if norm[h] in NAME_HEADERS), None)
    name_col = name_col or next((h for h in head if any(w in norm[h] for w in NAME_HEADERS)), None)
    if not name_col:
        name_col = head[1] if len(head) > 1 and norm[head[0]] in ("", "nr", "no", "number") else head[0]
    home_col = next((h for h in head if any(w in norm[h] for w in HOME_HEADERS) and "search" not in norm[h]
                     and "jobs" not in norm[h]), None)
    out = []
    for r in rows:
        name = str(r.get(name_col) or "").strip()
        if name and not name.isdigit():
            out.append({"name": name, "homepage": str(r.get(home_col) or "").strip() if home_col else ""})
    return out


def check_lists(conn, lists, add_missing: bool, log=print) -> list[dict]:
    """Look up every name of every list. Returns one result row per name. With add_missing, names not
    found are added (source 'list') and found-but-left-out rows are kept (rule 'on a check list')."""
    if not lists:
        return []
    results = []
    rows = conn.execute("SELECT * FROM org").fetchall()
    matcher = Matcher(rows)
    info = {r["org_id"]: r for r in rows}
    countries = sorted({r["country"] for r in rows})
    for spec in lists:
        path = Path(spec["file"])
        if not path.is_absolute():
            path = HERE / path if (HERE / path).exists() else Path.cwd() / path
        if not path.exists():
            log(f"Check list not found: {spec['file']}")
            continue
        add = add_missing if spec.get("add") is None else bool(spec["add"])
        cc = spec.get("country") or ""
        items = read_list(path)
        log(f"Checking {len(items)} names from {path.name} ({cc or 'any country'})")
        for item in items:
            name, home = item["name"], item["homepage"]
            oid, how, where = None, "", cc
            for c in ([cc] if cc else []) + [c for c in countries if c != cc]:
                oid, how = matcher.find(name, c, home, strict=bool(cc) and c != cc)
                if oid:
                    where = c
                    break
            res = {"list": path.name, "country": cc, "name": name, "homepage": home, "status": "",
                   "matched": "", "matched_country": where if oid else "", "category": "", "how": how, "reason": ""}
            if oid:
                o = info[oid]
                res.update(matched=o["name"], category=o["category"])
                if o["kept"] and ("check" in how or "several" in how):
                    res["status"] = "possible match, check it"
                    res["reason"] = o["keep_rule"]
                elif o["kept"]:
                    res["status"] = "in database" + ("" if where == cc or not cc else f" (in {where})")
                    res["reason"] = o["keep_rule"]
                elif add:
                    conn.execute("UPDATE org SET kept=1, keep_rule=? WHERE org_id=?",
                                 (f"on check list {path.name} (was: {o['keep_rule']})", oid))
                    res["status"] = "kept because it is on the list"
                    res["reason"] = o["keep_rule"]
                else:
                    res["status"] = "found but left out"
                    res["reason"] = o["keep_rule"]
            else:
                res["reason"] = "not in ROR or OpenAlex under this name"
                if add and cc:
                    new_id = "list:" + cc + ":" + plain(name)[:120]
                    conn.execute(f"INSERT OR REPLACE INTO org VALUES ({','.join('?' * len(ORG_COLS))})",
                                 org_row(org_id=new_id, name=name, country=cc, domains=host_of(home), source="list",
                                         kept=1, keep_rule=f"added from check list {path.name}"))
                    res["status"] = "added from the list"
                else:
                    res["status"] = "not found"
            results.append(res)
    conn.commit()
    if add_missing or any(s.get("add") for s in lists):
        # rows added from lists get a category like any other row
        for r in conn.execute("SELECT org_id, name, other_names FROM org WHERE source='list'").fetchall():
            names = fold(r["name"] + " " + (r["other_names"] or ""))
            cat = ("university" if RX_UNI.search(names) else "hospital" if RX_LIST_HOSPITAL.search(names)
                   else "research institute")
            conn.execute("UPDATE org SET category=?, applied=? WHERE org_id=?",
                         (cat, int(cat == "university" and is_applied(names, "DE")), r["org_id"]))
        conn.commit()
    return results


def official_counts(conn, specs, networks=NETWORKS) -> list[dict]:
    """Kept rows per official count. For a network: direct members (ROR parent is the umbrella) and all rows
    under it (members plus their departments, branches and joint units)."""
    ror_of = {n["name"]: n["ror"] for n in networks}
    out = []
    for s in specs:
        q, args = "SELECT org_id, parents FROM org WHERE kept=1", []
        if s.get("country"):
            q += " AND country=?"
            args.append(s["country"])
        if s.get("network"):
            q += " AND network=? AND org_id != ?"
            args += [s["network"], ror_of.get(s["network"], "")]
        if s.get("category"):
            q += " AND category=?"
            args.append(s["category"])
        rows = conn.execute(q, args).fetchall()
        res = {**s, "database": len(rows)}
        if s.get("network") and ror_of.get(s["network"]):
            res["direct"] = sum(1 for r in rows if ror_of[s["network"]] in (r["parents"] or ""))
            res["database"] = f"{res['direct']} direct members, {len(rows)} rows in the network"
        out.append(res)
    return out


# ---------------------------------------------------------------- ranking and export
def ranked_rows(conn, country: str, tkey: str, categories=None) -> list[dict]:
    """Kept institutions of `country`, most field works first. Only rows of `categories` get a rank and are
    returned (all kept rows when categories is None; those outside RANK_CATEGORIES have no rank)."""
    q = ("SELECT o.*, COALESCE(SUM(f.works), 0) AS works, GROUP_CONCAT(f.openalex_id) AS openalex_ids "
         "FROM org o LEFT JOIN field_works f ON f.org_id = o.org_id AND f.topic_key = ? AND f.country = o.country "
         "WHERE o.country = ? AND o.kept = 1 GROUP BY o.org_id ORDER BY works DESC, o.name COLLATE NOCASE")
    rankable = set(categories or RANK_CATEGORIES)
    rows, rank = [], 0
    for r in conn.execute(q, (tkey, country)):
        r = dict(r)
        if not r["openalex_ids"] and r["openalex_id"]:
            r["openalex_ids"] = r["openalex_id"]
        if categories is not None and r["category"] not in rankable:
            continue
        if r["works"] > 0 and r["category"] in rankable:
            rank += 1
            r["rank"] = rank
        else:
            r["rank"] = None
        rows.append(r)
    return rows


def ranked(cfg: dict, country: str, name: str = "") -> dict | None:
    """Institutions of `country` ranked by field works for cfg's topics, or None when the database or the
    counts for these topics are missing (institutions.build then falls back to the ROR API)."""
    path = db_path(cfg)
    topics = cfg.get("topic_ids") or []
    if not topics or not path.exists():
        return None
    conn = connect(path)
    try:
        tkey = topic_key(topics, cfg)
        run = conn.execute("SELECT complete FROM field_runs WHERE topic_key=? AND country=?",
                           (tkey, country)).fetchone()
        if run is None:
            return None
        rows = ranked_rows(conn, country, tkey, settings(cfg)["rank_categories"])
    finally:
        conn.close()
    if name:
        want = fold(name)
        rows = [r for r in rows if want in fold(" ".join([r["name"], r["other_names"] or "", r["acronyms"] or ""]))]
    return {"rows": rows, "complete": bool(run["complete"])}


def _row(sheet, values, bold=False):
    sheet.append(values)
    r = sheet._current_row                  # sheet[sheet.max_row] rescans every cell: too slow for 40,000 rows
    for cell in (sheet.cell(row=r, column=c) for c in range(1, len(values) + 1)):
        if bold:
            cell.font = Font(bold=True)
        if isinstance(cell.value, str):
            cell.data_type = "s"            # a name such as "=School" must not become a formula
            if cell.value.startswith(("https://", "http://")):
                cell.hyperlink = cell.value
                cell.style = "Hyperlink"


def country_report(conn, countries, tkey, rank_categories=None):
    out = []
    for cc in countries:
        rows = ranked_rows(conn, cc, tkey)
        if rank_categories:
            rank = 0
            for r in rows:
                r["rank"] = None
                if r["works"] > 0 and r["category"] in rank_categories:
                    rank += 1
                    r["rank"] = rank
        run = conn.execute("SELECT * FROM field_runs WHERE topic_key=? AND country=?", (tkey, cc)).fetchone()
        oa = conn.execute("SELECT * FROM oa_list_runs WHERE country=?", (cc,)).fetchone()
        status = ("Not counted" if run is None else "Complete" if run["complete"] else "First page only")
        cats = Counter(r["category"] for r in rows)
        ranked_only = [r for r in rows if r["rank"]]
        out.append({"country": cc, "rows": rows, "status": status, "pages": run["pages"] if run else 0,
                    "with_works": sum(1 for r in rows if r["works"]), "works": sum(r["works"] for r in rows),
                    "cats": cats, "applied": sum(1 for r in rows if r["applied"]),
                    "top": ranked_only[0]["name"] if ranked_only else "",
                    "openalex": ("not read" if oa is None else f"{oa['rows']} listed"
                                 + ("" if oa["complete"] else " (incomplete)"))})
    return out


def export(report, path: Path, notes: list[str], rules=None, merges=None, checks=None, counts=None,
           left_out=None, catinfo=None) -> Path:
    book = Workbook()
    inst = book.active
    inst.title = "Institutions"
    _row(inst, ["Country", "Rank in country", "Institution", "Category", "Applied sciences", "Can award doctorate",
                "Network", "Parent organisation", "City", "Domain", "Field works", "OpenAlex works", "Type",
                "Source", "Why kept", "Other names", "Acronyms", "ROR", "OpenAlex", "Supervision likely",
                "Doctorate", "Category rule"], bold=True)
    summary = book.create_sheet("Countries")
    _row(summary, ["Country", "Institutions kept", "Universities", "of them applied sciences", "Research institutes",
                   "Hospitals", "Other", "With field works", "Field works (sum)", "Top institution", "Field data",
                   "OpenAlex pages read", "OpenAlex institutions", "Funders", "Government bodies",
                   "Central banks or regulators", "International organisations"], bold=True)
    for c in report:
        for r in c["rows"]:
            oa = (r.get("openalex_ids") or "").split(",")[0]
            ror = r["ror_id"] if str(r["ror_id"]).startswith("https://ror.org/") else ""
            _row(inst, [c["country"], r["rank"], r["name"], r["category"], "yes" if r["applied"] else "",
                        r["can_award_doctorate"], r["network"], r["parent_name"], r["city"],
                        ", ".join((r["domains"] or "").split()), r["works"], r["oa_works"] or None, r["types"],
                        r["source"], r["keep_rule"], r["other_names"], r["acronyms"], ror,
                        f"https://openalex.org/{oa}" if oa else "", r.get("supervision_likely") or "",
                        r.get("doctorate") or "", r.get("category_rule") or ""])
        cats = c["cats"]
        _row(summary, [c["country"], len(c["rows"]), cats.get("university", 0), c["applied"],
                       cats.get("research institute", 0), cats.get("hospital", 0), cats.get("other", 0),
                       c["with_works"], c["works"], c["top"], c["status"], c["pages"], c["openalex"],
                       cats.get("funder", 0), cats.get("government body", 0), cats.get("central bank or regulator", 0),
                       cats.get("international organisation", 0)])
    sheets = [(inst, [9, 10, 55, 18, 10, 12, 28, 40, 18, 28, 11, 11, 22, 16, 40, 45, 14, 30, 32, 12, 22, 45]),
              (summary, [9, 12, 12, 14, 14, 10, 8, 14, 14, 55, 16, 14, 18, 10, 12, 14, 14])]
    if catinfo and (catinfo["changed"] or catinfo["moves"]):
        sh = book.create_sheet("Category changes")
        _row(sh, ["Country", "Category", "Rows before", "Rows after", "Change"], bold=True)
        for cc in catinfo["countries"]:
            for cat in CATEGORIES:
                b, a = catinfo["before"].get((cc, cat), 0), catinfo["after"].get((cc, cat), 0)
                if a or b:
                    _row(sh, [cc, cat, b, a, a - b])
        _row(sh, [])
        _row(sh, ["Country", "From", "To", "Rule", "Rows"], bold=True)
        for cc in catinfo["countries"]:
            for (b, a, rule), n in catinfo["moves"].get(cc, Counter()).most_common():
                _row(sh, [cc, b, a, rule, n])
        _row(sh, [])
        _row(sh, ["Country", "Institution", "Field works", "Before", "After", "Rule", "Type", "Network"], bold=True)
        for c in catinfo["changed"]:
            if c["country"] in catinfo["countries"]:
                _row(sh, [c["country"], c["name"], c["field_works"], c["before"], c["after"], c["rule"], c["types"],
                          c["network"]])
        sheets.append((sh, [9, 55, 14, 22, 26, 60, 22, 30]))
    if rules is not None:
        sh = book.create_sheet("Rules")
        _row(sh, ["Country", "Rule", "Rows kept by this rule (beyond the always-kept types)"], bold=True)
        for cc in sorted(rules):
            for rule, n in rules[cc].most_common():
                _row(sh, [cc, rule, n])
        if merges:
            _row(sh, [])
            _row(sh, ["Country", "OpenAlex institutions", "Rows"], bold=True)
            for cc in sorted(merges):
                for k, n in sorted(merges[cc].items()):
                    _row(sh, [cc, k, n])
        sheets.append((sh, [9, 60, 22]))
    if checks:
        sh = book.create_sheet("Check lists")
        _row(sh, ["List", "Country", "Name on the list", "Status", "Matched institution", "Found in", "Category",
                  "How matched", "Why kept or left out"], bold=True)
        for r in checks:
            _row(sh, [r["list"], r["country"], r["name"], r["status"], r["matched"], r["matched_country"],
                      r["category"], r["how"], r["reason"]])
        sheets.append((sh, [26, 8, 55, 26, 55, 9, 18, 18, 60]))
    if counts:
        sh = book.create_sheet("Official counts")
        _row(sh, ["What", "Country", "Official", "In the database", "Source", "Checked"], bold=True)
        for r in counts:
            _row(sh, [r["label"], r.get("country") or "all", r["official"], r["database"], r["source"], r["checked"]])
        sheets.append((sh, [70, 9, 10, 14, 60, 11]))
    if left_out:
        sh = book.create_sheet("Left out")
        _row(sh, ["Country", "Institution", "Type", "OpenAlex works", "Why left out", "ROR"], bold=True)
        for r in left_out:
            _row(sh, [r["country"], r["name"], r["types"], r["oa_works"], r["keep_rule"],
                      r["ror_id"] if str(r["ror_id"]).startswith("https://") else ""])
        sheets.append((sh, [9, 60, 20, 14, 50, 30]))
    readme = book.create_sheet("Read me")
    for line in notes:
        _row(readme, [line])
    readme.column_dimensions["A"].width = 120
    for sheet, widths in sheets:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for cell, width in zip(sheet[1], widths):
            sheet.column_dimensions[cell.column_letter].width = width
    path.parent.mkdir(parents=True, exist_ok=True)
    try:
        book.save(path)
    except PermissionError:                 # the file is open in Excel
        path = path.with_name(f"{path.stem}_{datetime.now():%H%M%S}{path.suffix}")
        book.save(path)
    return path


def summary_text(report, notes, top=10) -> str:
    lines = list(notes) + [""]
    for c in report:
        cats = c["cats"]
        lines.append(f"{c['country']}: {len(c['rows'])} institutions ({cats.get('university', 0)} universities, "
                     f"{c['applied']} of them applied sciences; {cats.get('research institute', 0)} research "
                     f"institutes; {cats.get('hospital', 0)} hospitals; {cats.get('funder', 0)} funders; "
                     f"{cats.get('government body', 0)} government bodies; {cats.get('central bank or regulator', 0)} "
                     f"central banks or regulators; {cats.get('international organisation', 0)} international "
                     f"organisations; {cats.get('other', 0)} other), "
                     f"{c['with_works']} with field works, {c['works']} field works in total ({c['status']})")
        for r in [r for r in c["rows"] if r["rank"]][:top]:
            lines.append(f"  {r['rank']:>2}. {r['name']} [{r['category']}] {r['works']}")
    return "\n".join(lines) + "\n"


def category_text(before, after, moves, changed, countries, top=30) -> str:
    """Category counts before and after this run's rules, the moves, and the largest changed rows."""
    if not changed and not any(moves.values()):
        return ""
    lines = ["Categories before -> after this run (kept rows):"]
    for cc in countries:
        parts = [f"{cat} {before.get((cc, cat), 0)}->{after.get((cc, cat), 0)}" for cat in CATEGORIES
                 if before.get((cc, cat), 0) or after.get((cc, cat), 0)]
        if parts:
            lines.append(f"  {cc}: " + "; ".join(parts))
    lines += ["", "Moves (rule: rows):"]
    for cc in countries:
        for (b, a, rule), n in moves.get(cc, Counter()).most_common():
            lines.append(f"  {cc}: {b} -> {a} [{rule}]: {n}")
    rows = [c for c in changed if c["country"] in countries][:top]
    lines += ["", f"The {len(rows)} largest changed rows by field works:"]
    for c in rows:
        lines.append(f"  {c['country']} {c['name']} ({c['field_works']} field works): {c['before']} -> {c['after']}"
                     f" [{c['rule']}]")
    return "\n".join(lines) + "\n"


def audit_text(rules, merges, checks, counts, focus=("DE", "AT", "GB", "FR", "NL", "ES", "IT")) -> str:
    lines = ["Coverage audit", ""]
    if rules is not None:
        lines.append("What each rule adds (rows kept beyond the always-kept types), per country:")
        for cc in [c for c in focus if c in rules] + sorted(c for c in rules if c not in focus):
            lines.append(f"  {cc}: " + "; ".join(f"{k} {v}" for k, v in rules[cc].most_common()))
        lines.append("")
    if merges:
        lines.append("OpenAlex as second source, per country:")
        for cc in [c for c in focus if c in merges] + sorted(c for c in merges if c not in focus):
            lines.append(f"  {cc}: " + "; ".join(f"{k} {v}" for k, v in sorted(merges[cc].items())))
        lines.append("")
    if counts:
        lines.append("Official counts:")
        for r in counts:
            lines.append(f"  {r['label']} ({r.get('country') or 'all'}): official {r['official']}, "
                         f"database {r['database']}  [{r['source']}, checked {r['checked']}]")
        lines.append("")
    if checks:
        by_list = defaultdict(list)
        for r in checks:
            by_list[r["list"]].append(r)
        for name, rs in by_list.items():
            st = Counter(r["status"].split(" (")[0] for r in rs)
            lines.append(f"List {name}: {len(rs)} names; " + "; ".join(f"{k} {v}" for k, v in st.most_common()))
            for r in rs:
                if not r["status"].startswith("in database") or "several" in r["how"] or "close" in r["how"]:
                    lines.append(f"  - {r['name']}: {r['status']}"
                                 + (f" -> {r['matched']} [{r['how']}]" if r["matched"] else "")
                                 + (f"; {r['reason']}" if r["reason"] else ""))
            lines.append("")
    return "\n".join(lines) + "\n"


# ---------------------------------------------------------------- command line
class Logger:
    def __init__(self, path: Path):
        path.parent.mkdir(parents=True, exist_ok=True)
        self.fh = path.open("a", encoding="utf-8")

    def __call__(self, msg: str):
        line = f"{datetime.now():%H:%M:%S} {msg}"
        try:
            print(line, flush=True)
        except UnicodeEncodeError:
            print(line.encode("ascii", "replace").decode(), flush=True)
        self.fh.write(line + "\n")
        self.fh.flush()


def main(argv=None, session=None, http=None) -> int:
    ap = argparse.ArgumentParser(prog="professor_finder.institution_db", description=__doc__,
                                 formatter_class=argparse.RawDescriptionHelpFormatter)
    default_cfg = HERE / "professors_config.yaml"
    if not default_cfg.exists():
        default_cfg = HERE / "professors_config.example.yaml"
    ap.add_argument("--config", default=str(default_cfg))
    ap.add_argument("--countries", help="comma-separated ISO codes (default: institution_search.database_countries)")
    ap.add_argument("--topics", help="comma-separated OpenAlex topic IDs instead of the configured topics")
    ap.add_argument("--dump", help="build from this ROR ZIP instead of downloading")
    ap.add_argument("--no-download", action="store_true", help="do not look for a newer ROR dump or ETER data")
    ap.add_argument("--offline", action="store_true", help="no web access: cached OpenAlex answers only")
    ap.add_argument("--refresh", action="store_true", help="ask OpenAlex again even when answers are cached")
    ap.add_argument("--check-list", action="append", default=[],
                    help="CC=file.xlsx or file.csv: check these names against the database (repeatable)")
    ap.add_argument("--add-missing", action="store_true", help="add names from check lists that are missing")
    ap.add_argument("--eter-file", help="an ETER export (CSV or Excel) to use for applied sciences and doctorates")
    ap.add_argument("--reclassify", action="store_true",
                    help="no web at all: apply the keep and category rules again to the stored data and export")
    ap.add_argument("--top-list", type=int, default=10, help="institutions per country in the summary text")
    ap.add_argument("--append-summary", help="also append the summary and the audit to this text file")
    args = ap.parse_args(argv)

    cfg = config_mod.load(Path(args.config))
    opts = settings(cfg)
    if args.eter_file:
        opts["eter_file"] = args.eter_file
    opts["check_lists"] += [parse_list_arg(x) for x in args.check_list]
    add_missing = opts["add_missing"] or args.add_missing
    log = Logger(Path(cfg["output_dir"]) / "institution_db_log.txt")
    log("--- institution database ---")
    try:
        countries = codes(args.countries) or opts["countries"]
        topics = [t.strip() for t in args.topics.split(",") if t.strip()] if args.topics else list(cfg["topic_ids"])
        tkey = topic_key(topics, cfg)
        if args.reclassify:
            args.offline = args.no_download = True
            if not db_path(cfg).exists():
                raise RuntimeError("No institution database yet: run build_institution_db.bat first.")
        conn = connect(db_path(cfg))
        dump_status = ("kept (rules applied again to the stored data)" if args.reclassify else
                       update_orgs(conn, cfg, opts, log, dump=args.dump,
                                   download=not (args.no_download or args.offline), session=session))
        http = http or Http(cfg["cache_dir"], user_agent(cfg), cache_days=float(cfg.get("cache_days", 30)),
                            offline=args.offline, log=log)
        guard = Guard(http, opts["max_share"])
        key = (cfg.get("openalex_api_key") or "").strip() or None
        stopped = ""
        merges = {}
        if args.reclassify:
            log("Reclassify: no web requests; the keep and category rules run again on the stored data.")
        elif opts["openalex_institutions"]:
            log(f"Reading OpenAlex institutions for {len(countries)} countries")
            try:
                list_openalex(conn, http, key, countries, opts["max_pages"], log, guard, args.refresh)
            except BudgetExhausted as exc:
                stopped = "institution list"
                log(f"OpenAlex stopped while listing institutions ({exc}); the rest continues from what was read.")
        if not args.reclassify:
            merges = merge_openalex(conn, countries, log)
        if args.reclassify:
            pass
        elif topics and not stopped:
            res = field_activity(conn, cfg, http, countries, topics, log, opts["max_pages"], args.refresh, guard)
            stopped = res["stopped"]
        elif not topics:
            log("No OpenAlex topics configured: the export lists institutions without field works.")
        eter_status = load_eter(conn, opts, cfg, log, session=session,
                                offline=args.offline or args.no_download)
        cat_q = "SELECT country, category, COUNT(*) AS n FROM org WHERE kept=1 GROUP BY country, category"
        before = Counter({(r["country"], r["category"] or ""): r["n"] for r in conn.execute(cat_q)})
        rules = classify(conn, opts, tkey, log)
        after = Counter({(r["country"], r["category"] or ""): r["n"] for r in conn.execute(cat_q)})
        moves, changed = classify.moves, sorted(classify.changed, key=lambda c: (-c["field_works"], c["name"]))
        checks = check_lists(conn, opts["check_lists"], add_missing, log)
        counts = official_counts(conn, opts["official_counts"], opts["networks"])
        report = country_report(conn, countries, tkey, opts["rank_categories"])
        qs = ",".join("?" * len(countries))
        left_out = [dict(r) for r in conn.execute(
            f"SELECT * FROM org WHERE kept=0 AND country IN ({qs}) AND oa_works > 0 ORDER BY country, oa_works DESC",
            countries)]
        conn.close()
        st = http.stats
        cost = float(st.get("openalex_cost_usd", 0.0))
        keyed = bool(key)
        notes = [f"Institution database, {datetime.now():%Y-%m-%d %H:%M}",
                 f"ROR data: {dump_status}. Every active organisation of the chosen countries is stored; kept are "
                 f"types {', '.join(opts['types'])}, and "
                 + ", ".join(f"{t} ({m})" for t, m in opts["conditional"].items())
                 + f" with research evidence: research words in the name, a university hospital name or a link to "
                   f"a university in ROR, a research network, at least {opts['min_openalex_works']} OpenAlex works "
                   f"or at least {opts['min_field_works']} field works. Sheet 'Rules' shows what each rule adds.",
                 "Category: university (degree-awarding; 'Applied sciences' marks universities of applied sciences), "
                 "research institute (non-university, also institutes run as companies), hospital, other. "
                 f"Only {', '.join(opts['rank_categories'])} get a rank.",
                 f"Topics: {', '.join(topics) or 'none'}; years {cfg.get('from_year')}-{cfg.get('to_year')}; "
                 f"core journals only: {bool(cfg.get('core_journals_only', True))}.",
                 "Field works: works in these topics with an author at the institution (OpenAlex). "
                 + ("All result pages read (OpenAlex key)." if keyed else
                    "No OpenAlex key: first page only, so smaller institutions can show 0."),
                 f"OpenAlex: {st['requests']} requests, {st['cache_hits']} answered from the cache, "
                 f"cost ${cost:.4f} = {cost / DAILY_ALLOWANCE_USD:.1%} of the free daily allowance "
                 f"(limit for this run {opts['max_share']:.0%})."
                 + (f" Stopped at {stopped}." if stopped else ""),
                 f"ETER: {eter_status}."
                 + (" Data source: ETER project (European Tertiary Education Register); modified: matched to "
                    "ROR rows." if "matched" in eter_status else ""),
                 "Sources per row: ROR, ROR + OpenAlex, OpenAlex (only OpenAlex knows it), list (added from a "
                 "check list)."]
        suffix = ("_" + "-".join(topics) if args.topics else "") + ("_" + "-".join(countries) if args.countries else "")
        out = export(report, Path(cfg["output_dir"]) / f"Institutions_Europe_{date.today():%Y-%m-%d}{suffix}.xlsx",
                     notes, rules, merges, checks, counts, left_out,
                     catinfo={"before": before, "after": after, "moves": moves, "changed": changed,
                           "countries": countries})
        text = summary_text(report, notes + [f"Workbook: {out.name}"], args.top_list)
        out.with_name(out.stem + "_summary.txt").write_text(text, encoding="utf-8")
        audit = audit_text(rules, merges, checks, counts) + category_text(before, after, moves, changed, countries)
        out.with_name(out.stem + "_audit.txt").write_text(audit, encoding="utf-8")
        if args.append_summary:
            with open(args.append_summary, "a", encoding="utf-8") as fh:
                fh.write("\n" + text + "\n" + audit)
        log(notes[5])
        log(f"Workbook ready: {out}")
        return 0
    except KeyboardInterrupt:
        log("Stopped by user.")
        return 130
    except Exception:
        import traceback
        log("ERROR, the build stopped:\n" + traceback.format_exc())
        return 1


if __name__ == "__main__":
    sys.exit(main())
