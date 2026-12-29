"""Word mappings that make company names and addresses comparable: every way of writing a word is compared as one
form (LIMITED == LTD, MT == MOUNT, FT == FORT, CTR == CENTRE == CENTER). Values are mapped after they are made
upper case ASCII with punctuation turned into spaces ("Int'l" is "INT L", "P.O. Box" is "P O BOX").

Built-in lists below, plus the user's own mappings (data/match/word_maps.json), which win over the built-in ones.
Legal forms (Ltd, GmbH, LLC, ...) are not mapped but left out of names: "Sharma Steel Ltd" == "Sharma Steel Pvt Ltd".
"""

from __future__ import annotations

import itertools
import json
import re
import threading
from functools import lru_cache
from typing import Any, Callable

from app.config import DATA_DIR

KINDS = ("company", "address")
CUSTOM_FILE = DATA_DIR / "match" / "word_maps.json"

# compared as: the ways it is written. The long form is compared, so a typo of it still matches
# fuzzily (SYSTES ~ SYSTEMS) and glued words still match without spaces (NOPOLITEXTILES).
COMPANY: dict[str, list[str]] = {
    "INTERNATIONAL": ["INTL", "INTERNATL", "INT L", "INTNL", "INTERNATIONALE", "INTERNACIONAL", "INTERNAZIONALE"],
    "NATIONAL": ["NATL", "NAT L", "NATNL"],
    "MANUFACTURING": ["MFG", "MANUFACTURERS", "MANUFACTURER", "MANUF", "MANUFACT", "MFRS", "MFR", "MFG CO"],
    "TECHNOLOGIES": ["TECH", "TECHNOLOGY", "TECHNOLOGIE", "TECHNO", "TECHS", "TECHNOL", "TEK"],
    "SERVICES": ["SVC", "SERVICE", "SVCS", "SERV", "SERVS", "SRVCS", "SRVC"],
    "SOLUTIONS": ["SOL", "SOLUTION", "SOLNS", "SOLN", "SOLS"],
    "SYSTEMS": ["SYS", "SYSTEM", "SYSTS"],
    "INDUSTRIES": ["IND", "INDUSTRY", "INDUSTRIAL", "INDUS", "INDS", "INDL", "INDUSTRIE", "INDUSTRIEN"],
    "ENGINEERING": ["ENGG", "ENGINEERS", "ENGINEER", "ENGRG", "ENGR", "ENGRS", "ENGG WORKS", "ENGINEERING WORKS"],
    "ENTERPRISES": ["ENT", "ENTERPRISE", "ENTERP", "ENTP", "ENTPR", "ENTS"],
    "BROTHERS": ["BROS", "BROTHER", "BRO"],
    "ASSOCIATES": ["ASSOC", "ASSOCIATE", "ASSOCS"],
    "ASSOCIATION": ["ASSN", "ASSOCN", "ASSOCIATIONS"],
    "PRODUCTS": ["PROD", "PRODUCT", "PRODS", "PRODUCTION", "PRODUCTIONS"],
    "TRADING": ["TRADERS", "TRADER", "TRADING", "TRDG", "TRADE"],
    "DISTRIBUTORS": ["DIST", "DISTRIBUTOR", "DISTRIBUTION", "DISTRIBUTIONS", "DISTRIB", "DISTR", "DISTBN"],
    "CHEMICALS": ["CHEM", "CHEMICAL", "CHEMIE", "CHEMS"],
    "PHARMACEUTICALS": ["PHARMA", "PHARMACEUTICAL", "PHARMACEUTICA", "PHARM", "PHARMAS"],
    "LABORATORIES": ["LAB", "LABORATORY", "LABS", "LABORATORIO", "LABORATOIRE", "LABORATORIOS"],
    "ELECTRICALS": ["ELEC", "ELECTRICAL", "ELECTRIC", "ELECT", "ELECTRICS"],
    "ELECTRONICS": ["ELECTRONIC", "ELECTRONIQUE", "ELECTRONICA", "ELEKTRONIK", "ELECTR"],
    "CONSTRUCTION": ["CONSTR", "CONSTRUCTIONS", "CONSTRUCT", "CONST", "CONSTRN", "CONSTRUCTORS"],
    "DEVELOPMENT": ["DEV", "DEVELOPMENTS", "DEVELOPERS", "DEVELOPER", "DEVT", "DEVP", "DEVLP"],
    "MANAGEMENT": ["MGMT", "MGT", "MNGT", "MANAGEMENTS"],
    "HOLDINGS": ["HLDG", "HOLDING", "HLDGS", "HOLDG"],
    "INVESTMENTS": ["INV", "INVESTMENT", "INVEST", "INVT", "INVS"],
    "PROPERTIES": ["PROP", "PROPERTY", "PPTY", "PPTYS", "PROPS"],
    "AUTOMOTIVE": ["AUTO", "AUTOMOBILES", "AUTOMOBILE", "AUTOMOTIVES", "AUTOS"],
    "MARKETING": ["MKTG", "MKT", "MARKETINGS"],
    "LOGISTICS": ["LOGISTIC", "LOGISTIK", "LOGISTICA", "LOGISTIQUE", "LOGIS"],
    "COMMUNICATIONS": ["COMM", "COMMUNICATION", "COMMS", "COMMUNICATIONS SVC"],
    "GENERAL": ["GEN", "GENL", "GENERALE"],
    "DEPARTMENT": ["DEPT", "DEPTT", "DEPARTMENTS"],
    "UNIVERSITY": ["UNIV", "UNIVERSITIES", "UNIVERSIDAD", "UNIVERSITE", "UNIVERSITAT"],
    "HOSPITAL": ["HOSP", "HOSPITALS", "HOSPL"],
    "INSTITUTE": ["INST", "INSTITUTION", "INSTITUT", "INSTITUTO", "INSTT"],
    "FOUNDATION": ["FDN", "FOUNDATIONS", "FNDN"],
    "MOTORS": ["MOTOR", "MOTOREN"],
    "EQUIPMENT": ["EQUIP", "EQUIPMENTS", "EQPT", "EQUIPT", "EQUIPS"],
    "MACHINERY": ["MACH", "MACHINERIES", "MACHINES", "MACHINE", "MACHY", "MASCHINEN", "MASCHINENBAU"],
    "MATERIALS": ["MATL", "MATERIAL", "MATLS"],
    "METALS": ["METAL", "METALLS", "METALL"],
    "STEEL": ["STEELS"],
    "PLASTICS": ["PLASTIC", "PLAST"],
    "FOODS": ["FOOD", "FOODSTUFFS"],
    "TEXTILES": ["TEXTILE", "TEXTIL", "TEXTILS"],
    "EXPORTS": ["EXPORT", "EXPORTERS", "EXPORTER", "EXP"],
    "IMPORTS": ["IMPORT", "IMPORTERS", "IMPORTER", "IMP"],
    "EXIM": ["EXPORT IMPORT", "IMPORT EXPORT", "EXP IMP", "IMP EXP", "IMPEX"],
    "AGENCIES": ["AGENCY", "AGCY", "AGNCY"],
    "SUPPLIES": ["SUPPLY", "SUPPLIERS", "SUPPLIER", "SUPPLYS", "SUPPL"],
    "CONSULTANTS": ["CONSULT", "CONSULTANT", "CONSULTING", "CONSULTANCY", "CONSLT", "CONSULTANCIES"],
    "TRANSPORT": ["TRANSPORTS", "TRANSPORTATION", "TRANSPORTERS", "TRANSPORTER", "TRANSP", "TRANS"],
    "FINANCE": ["FIN", "FINANCIAL", "FINANCIALS", "FINL"],
    "INSURANCE": ["INS", "INSURANCES", "INSUR", "ASSURANCE"],
    "PACKAGING": ["PKG", "PACKAGINGS", "PACKING", "PACKERS", "PKGING"],
    "HEALTHCARE": ["HEALTH", "HEALTH CARE", "HLTH"],
    "MEDICAL": ["MED", "MEDICALS", "MEDICARE", "MEDL"],
    "ENERGY": ["ENERGIES", "ENERGIE", "ENERGIA"],
    "POWER": ["POWERS"],
    "GLOBAL": ["GLBL", "GLOBALS"],
    "COOPERATIVE": ["COOP", "CO OPERATIVE", "CO OP", "COOPERATIVA", "COOPERATIEVE", "COOPERATIVES"],
    "SOCIETY": ["SOC", "SOCIETIES", "SOCY"],
    "ST": ["SAINT", "SAINTE", "SANKT"],
    "MOUNT": ["MT", "MNT"],
    "FORT": ["FT"],
    "CENTER": ["CTR", "CENTRE", "CENTRES", "CENTERS", "CNTR", "CENTR"],
    "SQUARE": ["SQ"],
}
# Legal forms: left out of names. Whole words anywhere; dotted letter forms (S.A., B.V.) only at the end.
LEGAL = ("LTD LIMITED PVT PRIVATE PTE PTY INC INCORPORATED INCORP CORP CORPN CORPORATION CO COMPANY "
         "LLC LLP PLLC PLC GMBH MBH AG KG KGAA OHG GBR SE SA SAS SASU SARL EURL SNC SL SLU SRL SRLS SPA "
         "BV BVBA NV AB OY OYJ AS ASA APS KFT ZRT SRO OOO ZAO OAO PAO PJSC JSC BHD SDN KK TBK LTDA EIRELI "
         "GROUP GRP THE AND OF UND ET DE")
LEGAL_END = ["S A", "S A S", "S A R L", "S R L", "S P A", "S L", "B V", "N V", "A G", "A S", "A B", "L L C",
             "L L P", "L P", "P C", "P L C", "P L L C", "P T Y", "P T E", "P V T", "S E", "S DE R L", "S A DE C V",
             "S DE R L DE C V", "C V", "K K", "G K", "O O O", "S R O", "SP Z O O", "SP ZOO", "Z O O", "PVT LTD",
             "PRIVATE LTD", "P LTD", "PTE LTD", "PTY LTD", "CO LTD", "CO INC", "CO LLC", "AND CO", "N CO", "AND SONS",
             "SONS", "AND CO KG", "GMBH AND CO KG", "GMBH CO KG", "LIMITED LIABILITY COMPANY",
             "PUBLIC LIMITED COMPANY", "SDN BHD", "BERHAD", "AKTIENGESELLSCHAFT", "AKTIEBOLAG", "AKTIESELSKAB",
             "GESELLSCHAFT MIT BESCHRANKTER HAFTUNG", "SOCIETE ANONYME", "SOCIEDAD ANONIMA", "SOCIETA PER AZIONI",
             "SOCIEDADE ANONIMA", "BESLOTEN VENNOOTSCHAP", "NAAMLOZE VENNOOTSCHAP", "KABUSHIKI KAISHA"]

ADDRESS: dict[str, list[str]] = {
    # street types (US Postal Service abbreviations, plus British, Indian and European spellings)
    "ST": ["STREET", "STR", "STRT", "STREETS", "STRASSE", "STRAAT", "STRADA", "SAINT", "SAINTE", "SANKT"],
    "ROAD": ["RD", "ROADS", "RAOD"],
    "AVENUE": ["AVE", "AV", "AVEN", "AVENU", "AVN", "AVNUE", "AVENIDA", "AVENUES"],
    "BOULEVARD": ["BLVD", "BOUL", "BOULV", "BOULEVARDS", "BLV"],
    "DRIVE": ["DR", "DRIV", "DRV", "DRIVES"],
    "LANE": ["LN", "LANES"],
    "PLACE": ["PL", "PLATZ", "PLAZ", "PLACES"],
    "PLAZA": ["PLZ", "PLZA"],
    "SQUARE": ["SQ", "SQR", "SQRE", "SQU", "SQUARES"],
    "COURT": ["CT", "CRT", "COURTS"],
    "CIRCLE": ["CIR", "CIRC", "CIRCL", "CRCL", "CRCLE", "CIRCLES"],
    "CRESCENT": ["CRES", "CRSENT", "CRSNT", "CRESENT"],
    "TERRACE": ["TER", "TERR", "TERRACES"],
    "HIGHWAY": ["HWY", "HIGHWY", "HIWAY", "HIWY", "HWAY"],
    "FREEWAY": ["FWY", "FREEWY", "FRWAY", "FRWY"],
    "EXPRESSWAY": ["EXPY", "EXPRESS WAY", "EXPR", "EXPRESS", "EXPW", "EXP WAY"],
    "PARKWAY": ["PKWY", "PARKWY", "PKWAY", "PKY", "PARKWAYS"],
    "TURNPIKE": ["TPKE", "TRNPK", "TURNPK"],
    "ALLEY": ["ALY", "ALLEE", "ALLY"],
    "CROSSING": ["XING", "CRSSNG"],
    "JUNCTION": ["JCT", "JCTION", "JCTN", "JUNCTN", "JUNCTON"],
    "CENTER": ["CTR", "CENTRE", "CENTR", "CENTRES", "CENTERS", "CNTER", "CNTR"],
    "HEIGHTS": ["HTS", "HEIGHT", "HGTS", "HT"],
    "MOUNT": ["MT", "MNT"],
    "MOUNTAIN": ["MTN", "MNTAIN", "MNTN", "MOUNTIN", "MTIN", "MOUNTAINS", "MTNS"],
    "FORT": ["FT", "FRT"],
    "POINT": ["PT", "POINTS", "PNT"],
    "PORT": ["PRT", "PORTS"],
    "STATION": ["STA", "STATN", "STN"],
    "BRANCH": ["BR", "BRNCH"],
    "BRIDGE": ["BRG", "BRDGE"],
    "BYPASS": ["BYP", "BYPA", "BYPAS", "BYPS", "BY PASS"],
    "CAUSEWAY": ["CSWY", "CAUSWA"],
    "CANYON": ["CYN", "CANYN", "CNYN"],
    "CLIFF": ["CLF", "CLIFFS", "CLFS"],
    "CREEK": ["CRK"],
    "ESTATE": ["EST", "ESTATES", "ESTS"],
    "EXTENSION": ["EXT", "EXTN", "EXTNSN", "EXTENSIONS"],
    "FALLS": ["FLS", "FALL"],
    "FERRY": ["FRY", "FRRY"],
    "FIELD": ["FLD", "FIELDS", "FLDS"],
    "FOREST": ["FRST", "FORESTS"],
    "GARDEN": ["GDN", "GARDN", "GRDEN", "GRDN", "GARDENS", "GDNS", "GRDNS"],
    "GATEWAY": ["GTWY", "GATEWY", "GATWAY", "GTWAY"],
    "GLEN": ["GLN", "GLENS"],
    "GREEN": ["GRN", "GREENS"],
    "GROVE": ["GRV", "GROV", "GROVES"],
    "HARBOR": ["HBR", "HARBOUR", "HARB", "HARBR", "HRBOR", "HARBORS"],
    "HAVEN": ["HVN"],
    "HILL": ["HL", "HILLS", "HLS"],
    "HOLLOW": ["HOLW", "HLLW", "HOLLOWS", "HOLWS"],
    "ISLAND": ["IS", "ISLND", "ISLANDS", "ISLNDS"],
    "LAKE": ["LK", "LAKES", "LKS"],
    "LANDING": ["LNDG", "LNDNG"],
    "MANOR": ["MNR", "MANORS"],
    "MEADOWS": ["MDW", "MEADOW", "MDWS", "MEDOWS"],
    "MILL": ["ML", "MILLS"],
    "MISSION": ["MSN", "MISSN", "MSSN"],
    "MOTORWAY": ["MTWY"],
    "ORCHARD": ["ORCH", "ORCHRD", "ORCHARDS"],
    "PARK": ["PARKS", "PRK"],
    "PASSAGE": ["PSGE"],
    "PLAIN": ["PLN", "PLAINS", "PLNS"],
    "RIDGE": ["RDG", "RDGE", "RIDGES"],
    "RIVER": ["RIV", "RVR", "RIVR"],
    "ROUTE": ["RTE"],
    "SHORE": ["SHR", "SHORES", "SHRS"],
    "SPRING": ["SPG", "SPNG", "SPRNG", "SPRINGS", "SPGS"],
    "SUMMIT": ["SMT", "SUMIT", "SUMITT"],
    "TRAIL": ["TRL", "TRAILS", "TRLS"],
    "TUNNEL": ["TUNL", "TUNEL", "TUNLS", "TUNNELS", "TUNNL"],
    "VALLEY": ["VLY", "VALLY", "VLLY", "VALLEYS"],
    "VIEW": ["VW", "VIEWS"],
    "VILLAGE": ["VLG", "VILL", "VILLAG", "VILLG", "VILLIAGE", "VILLAGES"],
    "VISTA": ["VIS", "VIST", "VST", "VSTA"],
    "WAY": ["WAYS"],
    # units and buildings
    "APARTMENT": ["APT", "APARTMENTS", "APPT", "APTS"],
    "SUITE": ["STE", "SUIT", "SUITES"],
    "FLOOR": ["FL", "FLR", "FLOORS"],
    "BUILDING": ["BLDG", "BLD", "BUILDINGS", "BLDGS", "BULDING"],
    "ROOM": ["RM", "ROOMS"],
    "OFFICE": ["OFC", "OFFICES", "OFF"],
    "DEPARTMENT": ["DEPT", "DEPTT"],
    "UNIT": ["UNITS"],
    "BASEMENT": ["BSMT"],
    "BLOCK": ["BLK", "BLOCKS", "BLCK"],
    "SECTOR": ["SEC", "SECT", "SECTION"],
    "TOWER": ["TWR", "TOWERS", "TWRS"],
    "COMPLEX": ["CMPLX", "COMPLEXES"],
    "INDUSTRIAL": ["IND", "INDL", "INDUSTRIES", "INDS"],
    "OPPOSITE": ["OPP", "OPPOSIT", "OPPO"],
    "NEAR": ["NR"],
    "BEHIND": ["BHD"],
    "DISTRICT": ["DIST", "DISTT", "DISTRICTS"],
    "POBOX": ["PO BOX", "P O BOX", "POST BOX", "POST OFFICE BOX", "POB", "P O B", "BOX", "POSTFACH", "BP", "APARTADO", "CASILLA", "CAIXA POSTAL"],
    "": ["NO", "NUMBER", "NUM"],
    # directions and ordinals
    "N": ["NORTH", "NORTHERN", "NOORD", "NORD"],
    "S": ["SOUTH", "SOUTHERN", "ZUID", "SUD"],
    "E": ["EAST", "EASTERN", "OOST", "OST"],
    "W": ["WEST", "WESTERN", "OUEST"],
    "NE": ["NORTHEAST", "NORTH EAST"],
    "NW": ["NORTHWEST", "NORTH WEST"],
    "SE": ["SOUTHEAST", "SOUTH EAST"],
    "SW": ["SOUTHWEST", "SOUTH WEST"],
    "1ST": ["FIRST"],
    "2ND": ["SECOND"],
    "3RD": ["THIRD"],
    "4TH": ["FOURTH"],
    "5TH": ["FIFTH"],
    "6TH": ["SIXTH"],
    "7TH": ["SEVENTH"],
    "8TH": ["EIGHTH"],
    "9TH": ["NINTH"],
    "10TH": ["TENTH"],
    "11TH": ["ELEVENTH"],
    "12TH": ["TWELFTH"],
    # Indian address words
    "NAGAR": ["NGR", "NGAR"],
    "MG": ["MAHATMA GANDHI", "M G"],
    "CROSS": ["CRS", "CROS"],
    "LAYOUT": ["LYT", "LAYT"],
    "COLONY": ["CLNY", "COLONEY"],
    "PENTHOUSE": ["PH"],
}
# The part of ADDRESS that also applies to city and other free-text fields (Ft Lauderdale, St. Louis, Mt Abu).
PLACE_WORDS = ("ST", "MOUNT", "MOUNTAIN", "FORT", "POINT", "PORT", "N", "S", "E", "W", "NE", "NW", "SE", "SW", "HEIGHTS",
               "LAKE", "VALLEY", "VILLAGE", "ISLAND", "SPRING", "CENTER", "1ST", "2ND", "3RD", "4TH", "5TH", "6TH", "7TH",
               "8TH", "9TH", "10TH")
# Words of ADDRESS that are too ambiguous in city names ("SAN" Jose is not Saint).
_PLACE_SKIP = {"NO", "NUMBER", "NUM", "BOX", "BP", "OFF", "STR"}


def key(word: str) -> str:
    """A word or phrase as it appears in a normalized value."""
    from unicodedata import normalize as uni
    text = uni("NFKD", str(word).replace("ß", "SS")).encode("ascii", "ignore").decode("ascii").upper()
    return re.sub(r"[^A-Z0-9]+", " ", text).strip()


# ── The user's own mappings ──────────────────────────────────────────────────────────────────────────────────

_lock = threading.Lock()
_cache: dict[str, Any] = {"version": None}
_listeners: list[Callable[[], None]] = []      # caches elsewhere that hold mapped results


def on_change(clear: Callable[[], None]) -> None:
    """`clear` is called whenever the mappings change (a cache of results computed with them)."""
    _listeners.append(clear)


def _read_custom() -> dict[str, dict[str, str]]:
    try:
        data = json.loads(CUSTOM_FILE.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        data = {}
    return {k: {key(v): key(c) for v, c in (data.get(k) or {}).items() if key(v)} for k in KINDS}


def custom() -> dict[str, dict[str, str]]:
    return _state()["custom"]


def set_custom(kind: str, variant: str, canonical: str) -> dict[str, dict[str, str]]:
    if kind not in KINDS:
        raise ValueError(f"kind must be one of {', '.join(KINDS)}")
    v, c = key(variant), key(canonical)
    if not v:
        raise ValueError("Type the word as it is written.")
    if v == c:
        raise ValueError("The two forms are the same.")
    with _lock:
        data = _read_custom()
        data[kind][v] = c
        _write(data)
    return custom()


def remove_custom(kind: str, variant: str) -> dict[str, dict[str, str]]:
    with _lock:
        data = _read_custom()
        data.get(kind, {}).pop(key(variant), None)
        _write(data)
    return custom()


def _write(data: dict[str, dict[str, str]]) -> None:
    CUSTOM_FILE.parent.mkdir(parents=True, exist_ok=True)
    tmp = CUSTOM_FILE.with_suffix(".tmp")
    tmp.write_text(json.dumps(data, indent=1, sort_keys=True), encoding="utf-8")
    tmp.replace(CUSTOM_FILE)
    _cache["version"] = None


# ── Applying them ────────────────────────────────────────────────────────────────────────────────────────────

def _flat(table: dict[str, list[str]], skip: set[str] = frozenset()) -> dict[str, str]:
    out: dict[str, str] = {}
    for canonical, variants in table.items():
        for v in variants:
            k = key(v)
            if k and k != canonical and k not in skip:
                out.setdefault(k, canonical)
    return out


def _forms_of(table: dict[str, str]) -> dict[str, tuple[str, ...]]:
    """Each mapped-to word with the ways it is written: PHARMACEUTICALS: PHARMACEUTICALS, PHARMA, PHARM, ..."""
    out: dict[str, list[str]] = {}
    for variant, canonical in table.items():
        if canonical and " " not in canonical:
            out.setdefault(canonical, [canonical]).append(variant)
    return {k: tuple(v) for k, v in out.items()}


# per compare method: the mapped words and how else they are written, for typos and glued words
_forms: dict[str, dict[str, tuple[str, ...]]] = {"name": {}, "address": {}, "text": {}}


class _Table:
    """Words and phrases (up to a few words) mapped to their form, longest phrase first."""

    def __init__(self, table: dict[str, str]):
        self.table = table
        self.longest = max((k.count(" ") + 1 for k in table), default=0)

    def words(self, words: list[str]) -> list[str]:
        out, i, n, table = [], 0, len(words), self.table
        while i < n:
            for size in range(min(self.longest, n - i), 0, -1):
                phrase = words[i] if size == 1 else " ".join(words[i:i + size])
                if phrase in table:
                    if table[phrase]:
                        out.extend(table[phrase].split())
                    i += size
                    break
            else:
                out.append(words[i])
                i += 1
        return out


def _state() -> dict[str, Any]:
    try:
        version = CUSTOM_FILE.stat().st_mtime_ns
    except OSError:
        version = 0
    if _cache["version"] == version:
        return _cache
    with _lock:
        mine = _read_custom()
        company = {**_flat(COMPANY), **mine["company"]}
        address = {**_flat(ADDRESS), **mine["address"]}
        place = {k: v for k, v in _flat(ADDRESS, _PLACE_SKIP).items() if v in PLACE_WORDS}
        place.update({k: v for k, v in mine["address"].items() if v in PLACE_WORDS or k in place})
        legal_words = set(LEGAL.split()) | {key(x) for x in LEGAL_END if " " not in key(x)}
        legal_end = sorted({tuple(key(x).split()) for x in LEGAL_END if " " in key(x)}, key=len, reverse=True)
        _cache.update({"version": version, "custom": mine, "company": _Table(company), "address": _Table(address),
                       "place": _Table(place), "legal": legal_words, "legal_end": legal_end,
                       "fingerprint": json.dumps(mine, sort_keys=True)})
        _forms.update(name=_forms_of(company), address=_forms_of(address), text=_forms_of(place))
        spaceless.cache_clear()
        form_sim.cache_clear()
        _company_name.cache_clear()
        _address.cache_clear()
        _place.cache_clear()
        for clear in _listeners:
            clear()
    return _cache


@lru_cache(maxsize=200_000)
def _company_name(text: str) -> str:
    st = _cache
    words = text.split()
    for phrase in st["legal_end"]:                    # S A, B V, PVT LTD, GMBH AND CO KG at the end
        if len(words) > len(phrase) and tuple(words[-len(phrase):]) == phrase:
            words = words[:-len(phrase)]
            break
    return " ".join(w for w in st["company"].words(words) if w not in st["legal"])


@lru_cache(maxsize=200_000)
def _address(text: str) -> str:
    return " ".join(_cache["address"].words(text.split()))


@lru_cache(maxsize=200_000)
def _place(text: str) -> str:
    return " ".join(_cache["place"].words(text.split()))


def company_name(text: str) -> str:
    """A normalized name with its words mapped and its legal form left out."""
    _state()
    return _company_name(text)


def address(text: str) -> str:
    _state()
    return _address(text)


def place(text: str) -> str:
    """City and free text: only the place words (St, Mt, Ft, directions) are mapped."""
    _state()
    return _place(text)


def mapper(method: str) -> Callable[[str], str] | None:
    """The function that maps one normalized value of a compare method, checked against the user's file once."""
    _state()
    return {"name": _company_name, "address": _address, "text": _place}.get(method)


def forms(method: str) -> dict[str, tuple[str, ...]]:
    return _forms.get(method, {})


@lru_cache(maxsize=200_000)
def spaceless(text: str, method: str) -> frozenset[str]:
    """The text without spaces, also with its mapped words written the other ways, so a glued word still matches:
    GOPO PHARMACEUTICALS gives GOPOPHARMA too."""
    table = _forms.get(method, {})
    options = [table.get(w, (w,)) for w in text.split()]
    total = 1
    for o in options:
        total *= len(o)
    if total == 1:
        return frozenset((text.replace(" ", ""),))
    if total <= 64:
        out = {"".join(p) for p in itertools.product(*options)}
    else:                                           # many mapped words: one written differently at a time
        base = [o[0] for o in options]
        out = {"".join(base)}
        for i, o in enumerate(options):
            for v in o[1:]:
                out.add("".join(base[:i] + [v] + base[i + 1:]))
    return frozenset(x.replace(" ", "") for x in out)


@lru_cache(maxsize=200_000)
def form_sim(x: str, y: str, method: str, base: Callable[[str, str], float]) -> float:
    """Two words of which one is mapped: the best `base` similarity over the ways each is written, so a typo of
    a short form still counts (HARMA ~ PHARMA, which is PHARMACEUTICALS)."""
    table = _forms.get(method, {})
    fx = [v for v in table.get(x, (x,)) if " " not in v]
    fy = [v for v in table.get(y, (y,)) if " " not in v]
    return max((base(u, v) for u in fx for v in fy), default=0.0)


def fingerprint() -> str:
    """Changes when the user's mappings change (results must be computed again)."""
    return _state()["fingerprint"]



def listing() -> dict[str, Any]:
    """Every mapping, for the page: canonical form with its variants, the user's own marked."""
    st = _state()
    out: dict[str, Any] = {"legal": sorted(set(LEGAL.split()) - {"THE", "AND", "OF", "UND", "ET", "Y", "E", "DE"})
                           + sorted({x for x in LEGAL_END if " " in x and len(x) > 3})[:40]}
    for kind, table in (("company", COMPANY), ("address", ADDRESS)):
        mine = st["custom"][kind]
        rows: dict[str, dict[str, Any]] = {}
        for canonical, variants in table.items():
            row = rows.setdefault(canonical, {"canonical": canonical, "variants": [], "custom": []})
            row["variants"] += [key(v) for v in variants if key(v) != canonical and key(v) not in mine]
        for v, c in mine.items():
            rows.setdefault(c, {"canonical": c, "variants": [], "custom": []})["custom"].append(v)
        out[kind] = sorted(rows.values(), key=lambda r: (not r["custom"], r["canonical"]))
    return out
