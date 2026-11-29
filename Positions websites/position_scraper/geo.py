"""Country names, ISO codes and country inference from employer names, cities and ad text."""
from __future__ import annotations

import re

# Europe, in registry order: (name, ISO code, Indeed subdomain or "", Academic Positions slug or "")
EUROPE = [
    ("Germany", "DE", "de", "germany"), ("Austria", "AT", "at", "austria"),
    ("Switzerland", "CH", "ch", "switzerland"), ("Netherlands", "NL", "nl", "netherlands"),
    ("Belgium", "BE", "be", "belgium"), ("Luxembourg", "LU", "lu", "luxembourg"),
    ("Denmark", "DK", "dk", "denmark"), ("Sweden", "SE", "se", "sweden"), ("Norway", "NO", "no", "norway"),
    ("Finland", "FI", "fi", "finland"), ("Iceland", "IS", "", "iceland"),
    ("United Kingdom", "GB", "uk", "united-kingdom"), ("Ireland", "IE", "ie", "ireland"),
    ("France", "FR", "fr", "france"), ("Italy", "IT", "it", "italy"), ("Spain", "ES", "es", "spain"),
    ("Portugal", "PT", "pt", "portugal"), ("Poland", "PL", "pl", "poland"), ("Czechia", "CZ", "cz", "czech-republic"),
    ("Slovakia", "SK", "", "slovakia"), ("Hungary", "HU", "hu", "hungary"), ("Slovenia", "SI", "", "slovenia"),
    ("Croatia", "HR", "", "croatia"), ("Estonia", "EE", "", "estonia"), ("Latvia", "LV", "", "latvia"),
    ("Lithuania", "LT", "", "lithuania"), ("Romania", "RO", "ro", "romania"), ("Bulgaria", "BG", "", "bulgaria"),
    ("Greece", "GR", "gr", "greece"), ("Cyprus", "CY", "", "cyprus"), ("Malta", "MT", "", "malta"),
    ("Liechtenstein", "LI", "", ""), ("Serbia", "RS", "", "serbia"), ("Bosnia and Herzegovina", "BA", "", ""),
    ("Montenegro", "ME", "", ""), ("North Macedonia", "MK", "", ""), ("Albania", "AL", "", ""),
    ("Kosovo", "XK", "", ""), ("Ukraine", "UA", "ua", ""), ("Moldova", "MD", "", ""),
    ("Turkiye", "TR", "tr", "turkey"), ("Georgia", "GE", "", ""), ("Andorra", "AD", "", ""),
    ("San Marino", "SM", "", ""),
]
COUNTRY_ORDER = {c[0]: i for i, c in enumerate(EUROPE)}
EUROPEAN_COUNTRIES = frozenset(COUNTRY_ORDER) | {"Monaco", "Vatican City", "Gibraltar", "Isle of Man",
                                               "Jersey", "Guernsey", "Faroe Islands"}
ALIASES = {"czech republic": "Czechia", "the netherlands": "Netherlands", "holland": "Netherlands",
           "deutschland": "Germany", "sverige": "Sweden", "norge": "Norway", "danmark": "Denmark",
           "suomi": "Finland", "österreich": "Austria", "osterreich": "Austria", "schweiz": "Switzerland",
           "suisse": "Switzerland", "uk": "United Kingdom", "great britain": "United Kingdom",
           "england": "United Kingdom", "scotland": "United Kingdom", "wales": "United Kingdom",
           "northern ireland": "United Kingdom", "türkiye": "Turkiye", "turkey": "Turkiye",
           "espana": "Spain", "españa": "Spain", "italia": "Italy", "belgique": "Belgium", "belgie": "Belgium",
           "polska": "Poland", "eesti": "Estonia", "nederland": "Netherlands", "ireland (republic of)": "Ireland"}

# Used when a site gives no country (jobs.ac.uk labels every non-UK ad "Europe").
# Native country names, university cities and schools whose name carries no city.
_NATIVE = {
    "Germany": "deutschland", "Austria": "osterreich|österreich", "Switzerland": "schweiz|suisse|svizzera",
    "Netherlands": "nederland|the netherlands|holland", "Belgium": "belgie|belgië|belgique",
    "Denmark": "danmark", "Sweden": "sverige", "Norway": "norge", "Finland": "suomi",
    "Italy": "italia", "Spain": "espana|españa", "Poland": "polska", "Czechia": "czech republic|cesko|česko",
    "Hungary": "magyarorszag|magyarország", "Turkiye": "turkey|türkiye", "Ireland": "eire|éire",
    "United Kingdom": "northern ireland|england|scotland|wales",
}
_CITIES = {
    "Germany": "berlin|munich|münchen|munchen|hamburg|frankfurt|cologne|köln|koln|heidelberg|mannheim|stuttgart|"
               "leipzig|dresden|bonn|aachen|göttingen|gottingen|freiburg|tübingen|tubingen|karlsruhe|münster|"
               "munster|bremen|hannover|hanover|jena|kiel|mainz|passau|regensburg|bayreuth|bamberg|erlangen|"
               "nuremberg|nürnberg|würzburg|wurzburg|heilbronn|vallendar|witten|potsdam|magdeburg|halle|siegen|"
               "kassel|paderborn|bielefeld|bochum|dortmund|duisburg|düsseldorf|dusseldorf|wuppertal|trier|"
               "saarbrücken|saarbrucken|oldenburg|osnabrück|osnabruck|lüneburg|luneburg|rostock|greifswald|ulm|"
               "konstanz|hohenheim|augsburg|ingolstadt|eichstätt|eichstatt|giessen|gießen|marburg|darmstadt",
    "Austria": "vienna|wien|graz|innsbruck|salzburg|linz|klagenfurt|leoben|krems",
    "Switzerland": "zurich|zürich|geneva|genève|geneve|lausanne|basel|bern|st\\.? ?gallen|lucerne|luzern|lugano|fribourg|neuchâtel|neuchatel",
    "Netherlands": "amsterdam|rotterdam|utrecht|leiden|delft|eindhoven|groningen|tilburg|maastricht|nijmegen|"
                   "enschede|twente|wageningen|breukelen",
    "Belgium": "brussels|bruxelles|brussel|leuven|louvain|ghent|gent|antwerp|antwerpen|liège|liege|namur|hasselt",
    "Luxembourg": "esch-sur-alzette|belval",
    "Denmark": "copenhagen|københavn|kobenhavn|aarhus|odense|aalborg|lyngby|roskilde|kolding",
    "Sweden": "stockholm|gothenburg|göteborg|goteborg|lund|uppsala|umeå|umea|linköping|linkoping|jönköping|"
              "jonkoping|örebro|orebro|malmö|malmo|karlstad|luleå|lulea|växjö|vaxjo|halmstad|sundsvall",
    "Norway": "oslo|bergen|trondheim|stavanger|tromsø|tromso|kristiansand|bodø|bodo|ålesund|alesund",
    "Finland": "helsinki|espoo|tampere|turku|oulu|jyväskylä|jyvaskyla|vaasa|lappeenranta|joensuu|kuopio",
    "Iceland": "reykjavik|reykjavík",
    "Ireland": "dublin|cork|galway|limerick|maynooth",
    "France": "paris|lyon|grenoble|toulouse|bordeaux|marseille|lille|strasbourg|nantes|montpellier|rennes|"
              "fontainebleau|cergy|jouy-en-josas|sophia antipolis",
    "Italy": "milan|milano|rome|roma|turin|torino|bologna|florence|firenze|padua|padova|pisa|naples|napoli|venice|"
             "venezia|trento|bolzano|genoa|genova|pavia|siena|lucca",
    "Spain": "madrid|barcelona|valencia|seville|sevilla|granada|bilbao|pamplona|salamanca|zaragoza",
    "Portugal": "lisbon|lisboa|porto|coimbra|braga|aveiro",
    "Poland": "warsaw|warszawa|krakow|kraków|wroclaw|wrocław|poznan|poznań|gdansk|gdańsk|lodz|łódź",
    "Czechia": "prague|praha|brno|olomouc", "Hungary": "budapest|szeged|debrecen|pécs|pecs",
    "Estonia": "tallinn|tartu", "Latvia": "riga", "Lithuania": "vilnius|kaunas", "Slovenia": "ljubljana|maribor",
    "Croatia": "zagreb|rijeka", "Greece": "athens|thessaloniki|patras|heraklion",
    "Cyprus": "nicosia|limassol", "Malta": "msida|valletta", "Romania": "bucharest|cluj|iasi|iași",
    "Bulgaria": "sofia university", "Slovakia": "bratislava|kosice|košice", "Serbia": "belgrade|novi sad",
    "Turkiye": "istanbul|ankara|izmir|i̇zmir",
}
_SCHOOLS = {
    "Italy": "bocconi|luiss|politecnico di milano|imt lucca|sant'anna",
    "Spain": "esade|iese|ie university|ie business school|deusto|pompeu fabra",
    "France": "insead|hec paris|essec|edhec|em lyon|emlyon|skema|grenoble ecole|neoma|audencia|kedge",
    "Germany": "whu|ebs universit|frankfurt school|kühne logistics|kuhne logistics|zeppelin universit|tum|lmu|"
               "hertie|esmt",
    "Finland": "aalto|hanken", "Norway": "nhh|bi norwegian|ntnu|uit the arctic",
    "Denmark": "copenhagen business school|dtu|technical university of denmark",
    "Sweden": "stockholm school of economics|chalmers|kth|karolinska|jibs|jönköping international",
    "Netherlands": "nyenrode|erasmus university|tu delft|vrije universiteit", "Switzerland": "eth|epfl|usi lugano|imd",
    "Belgium": "ku leuven|vlerick|solvay", "Ireland": "trinity college dublin|ucd", "Portugal": "nova sbe|iscte|catolica-lisbon",
    "Austria": "wu vienna|wirtschaftsuniversität|central european university", "Poland": "kozminski|sgh warsaw",
    "Hungary": "corvinus",
}


def _country_patterns():
    pairs = []
    skip = {"Georgia", "Jersey"}
    for c, *_ in EUROPE:
        if c not in skip:
            pairs.append((c.lower(), c))
    for table in (_NATIVE, _CITIES, _SCHOOLS):
        for c, alts in table.items():
            for a in alts.split("|"):
                pairs.append((a, c))
    pairs.sort(key=lambda x: -len(x[0]))
    return [(re.compile(r"(?<![\w])" + (a if "\\" in a else re.escape(a)) + r"(?![\w])", re.I), c)
            for a, c in pairs]


_COUNTRY_RX = None


def infer_country(*texts: str) -> str:
    """First European country named in the texts (searched in order: employer, city, title, description)."""
    global _COUNTRY_RX
    if _COUNTRY_RX is None:
        _COUNTRY_RX = _country_patterns()
    for t in texts:
        t = (t or "")[:2500]
        best = None
        for rx, c in _COUNTRY_RX:
            m = rx.search(t)
            if m and (best is None or m.start() < best[0]):
                best = (m.start(), c)
        if best:
            return best[1]
    return ""


def normalize_country(name: str) -> str:
    n = (name or "").strip()
    if not n:
        return ""
    if len(n) == 2 and n.isalpha():
        code = n.upper()
        code = "GB" if code == "UK" else code
        for c, cc, *_ in EUROPE:
            if cc == code:
                return c
    low = n.lower()
    if low in ALIASES:
        return ALIASES[low]
    for c, *_ in EUROPE:
        if c.lower() == low:
            return c
    return n[:1].upper() + n[1:]
