"""ISO 3166-1 alpha-2 country names and world regions."""

_DATA = """
AD|Andorra|Europe
AL|Albania|Europe
AT|Austria|Europe
BA|Bosnia and Herzegovina|Europe
BE|Belgium|Europe
BG|Bulgaria|Europe
BY|Belarus|Europe
CH|Switzerland|Europe
CY|Cyprus|Europe
CZ|Czechia|Europe
DE|Germany|Europe
DK|Denmark|Europe
EE|Estonia|Europe
ES|Spain|Europe
FI|Finland|Europe
FO|Faroe Islands|Europe
FR|France|Europe
GB|United Kingdom|Europe
GI|Gibraltar|Europe
GR|Greece|Europe
HR|Croatia|Europe
HU|Hungary|Europe
IE|Ireland|Europe
IS|Iceland|Europe
IT|Italy|Europe
LI|Liechtenstein|Europe
LT|Lithuania|Europe
LU|Luxembourg|Europe
LV|Latvia|Europe
MC|Monaco|Europe
MD|Moldova|Europe
ME|Montenegro|Europe
MK|North Macedonia|Europe
MT|Malta|Europe
NL|Netherlands|Europe
NO|Norway|Europe
PL|Poland|Europe
PT|Portugal|Europe
RO|Romania|Europe
RS|Serbia|Europe
RU|Russia|Europe
SE|Sweden|Europe
SI|Slovenia|Europe
SK|Slovakia|Europe
SM|San Marino|Europe
TR|Turkiye|Europe
UA|Ukraine|Europe
XK|Kosovo|Europe
GE|Georgia|Europe
AM|Armenia|Asia
AZ|Azerbaijan|Asia
US|United States|North America
CA|Canada|North America
MX|Mexico|Latin America
AR|Argentina|Latin America
BO|Bolivia|Latin America
BR|Brazil|Latin America
CL|Chile|Latin America
CO|Colombia|Latin America
CR|Costa Rica|Latin America
CU|Cuba|Latin America
DO|Dominican Republic|Latin America
EC|Ecuador|Latin America
GT|Guatemala|Latin America
HN|Honduras|Latin America
JM|Jamaica|Latin America
NI|Nicaragua|Latin America
PA|Panama|Latin America
PE|Peru|Latin America
PR|Puerto Rico|Latin America
PY|Paraguay|Latin America
SV|El Salvador|Latin America
TT|Trinidad and Tobago|Latin America
UY|Uruguay|Latin America
VE|Venezuela|Latin America
AU|Australia|Oceania
NZ|New Zealand|Oceania
FJ|Fiji|Oceania
PG|Papua New Guinea|Oceania
CN|China|Asia
HK|Hong Kong|Asia
MO|Macao|Asia
TW|Taiwan|Asia
JP|Japan|Asia
KR|South Korea|Asia
KP|North Korea|Asia
MN|Mongolia|Asia
SG|Singapore|Asia
MY|Malaysia|Asia
ID|Indonesia|Asia
TH|Thailand|Asia
VN|Vietnam|Asia
PH|Philippines|Asia
KH|Cambodia|Asia
LA|Laos|Asia
MM|Myanmar|Asia
BN|Brunei|Asia
IN|India|Asia
PK|Pakistan|Asia
BD|Bangladesh|Asia
LK|Sri Lanka|Asia
NP|Nepal|Asia
BT|Bhutan|Asia
MV|Maldives|Asia
AF|Afghanistan|Asia
KZ|Kazakhstan|Asia
KG|Kyrgyzstan|Asia
TJ|Tajikistan|Asia
TM|Turkmenistan|Asia
UZ|Uzbekistan|Asia
AE|United Arab Emirates|Middle East and North Africa
BH|Bahrain|Middle East and North Africa
DZ|Algeria|Middle East and North Africa
EG|Egypt|Middle East and North Africa
IL|Israel|Middle East and North Africa
IQ|Iraq|Middle East and North Africa
IR|Iran|Middle East and North Africa
JO|Jordan|Middle East and North Africa
KW|Kuwait|Middle East and North Africa
LB|Lebanon|Middle East and North Africa
LY|Libya|Middle East and North Africa
MA|Morocco|Middle East and North Africa
OM|Oman|Middle East and North Africa
PS|Palestine|Middle East and North Africa
QA|Qatar|Middle East and North Africa
SA|Saudi Arabia|Middle East and North Africa
SY|Syria|Middle East and North Africa
TN|Tunisia|Middle East and North Africa
YE|Yemen|Middle East and North Africa
AO|Angola|Sub-Saharan Africa
BF|Burkina Faso|Sub-Saharan Africa
BJ|Benin|Sub-Saharan Africa
BW|Botswana|Sub-Saharan Africa
CD|DR Congo|Sub-Saharan Africa
CI|Cote d'Ivoire|Sub-Saharan Africa
CM|Cameroon|Sub-Saharan Africa
ET|Ethiopia|Sub-Saharan Africa
GH|Ghana|Sub-Saharan Africa
KE|Kenya|Sub-Saharan Africa
MG|Madagascar|Sub-Saharan Africa
ML|Mali|Sub-Saharan Africa
MU|Mauritius|Sub-Saharan Africa
MW|Malawi|Sub-Saharan Africa
MZ|Mozambique|Sub-Saharan Africa
NA|Namibia|Sub-Saharan Africa
NG|Nigeria|Sub-Saharan Africa
RW|Rwanda|Sub-Saharan Africa
SD|Sudan|Sub-Saharan Africa
SN|Senegal|Sub-Saharan Africa
TZ|Tanzania|Sub-Saharan Africa
UG|Uganda|Sub-Saharan Africa
ZA|South Africa|Sub-Saharan Africa
ZM|Zambia|Sub-Saharan Africa
ZW|Zimbabwe|Sub-Saharan Africa
"""

COUNTRIES: dict[str, tuple[str, str]] = {}
for _line in _DATA.strip().splitlines():
    _cc, _name, _region = _line.split("|")
    COUNTRIES[_cc] = (_name, _region)

REGIONS = sorted({r for _, r in COUNTRIES.values()})


def name(cc: str) -> str:
    return COUNTRIES.get((cc or "").upper(), (cc or "", ""))[0]


def region(cc: str) -> str:
    return COUNTRIES.get((cc or "").upper(), ("", "Other"))[1]


def codes_in_region(region_name: str) -> list[str]:
    return [cc for cc, (_, r) in COUNTRIES.items() if r.lower() == region_name.lower()]
