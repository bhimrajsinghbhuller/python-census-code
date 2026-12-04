# match the openalex company list (the census candidates by year workbook) to the census business register
#
# made to run inside the research data center with one click and no arguments, from a terminal, from spyder or by
# double click. it finds the workbook and the register files on its own, reads the register in chunks, keeps only
# the rows that could be one of the companies, and scores those. it needs pandas 1.0 or newer. openpyxl, rapidfuzz,
# pyarrow and pyreadstat are used when they are there and are not required.
#
# what it writes next to this script
#   census_match_CONFIDENTIAL_do_not_release   match tables with register names and ids, the run log, checkpoints
#   census_match_for_disclosure_review         rounded counts only, with a readme for the reviewer
#   census_match_paths.txt                     the files it used. edit it to fix a wrong pick, delete it to search again

import datetime
import gzip
import hashlib
import math
import os
import pickle
import re
import sys
import time
import traceback
import unicodedata
import warnings
import xml.etree.ElementTree as ET
import zipfile
from collections import defaultdict

import pandas as pd

try:
    from rapidfuzz.distance import JaroWinkler as rapid_jaro_winkler
except ImportError:
    rapid_jaro_winkler = None


WORKBOOK_NAME = "Census candidates by year"   # the workbook file name holds this. case, spaces and underscores do not matter
WORKBOOK_PATH = ""                             # set this to skip the workbook search
BR_FILES = []                                  # register files or folders. set this to skip the register search
SEARCH_ROOTS = []                              # folders to search. empty means the project area first, then the machine
SEARCH_TIME_LIMIT_MIN = 20                     # stop searching after this many minutes
REUSE_FOUND_PATHS = True                       # take the files from census_match_paths.txt instead of searching again
YEARS = []                                     # empty reads every register year, otherwise only these years
CHUNK_ROWS = 100_000                           # register rows held in memory at a time
MAX_ROWS_PER_FILE = 0                          # 0 reads whole files. 200000 makes a quick trial run
RESUME = True                                  # reuse the rows kept from register files that an earlier run finished
TOP_PER_COMPANY = 5                            # candidate firms listed per company
COMMON_WORD_FIRMS = 30                         # a word in more register names than this cannot carry a match alone
KEEP_ZIP_AND_EMPLOYMENT = True                 # False leaves register zip codes and employment out of the match tables
OUTPUT_DIR = ""                                # empty means next to this script
SHOW_ERROR_DETAILS = False                     # True shows full error messages, which can quote register values

# names a company goes by in the register that no rule can find, taken from public sources outside the
# research data center. openalex id, then the names
ALIASES = {
    "I1318611468": ["FMR"],                    # Fidelity Investments, legal name FMR LLC
    "I4210108074": ["HCL AMERICA"],            # HCL Technologies
    "I4210137835": ["STARKEY LABORATORIES"],   # Starkey Hearing Technologies
    "I62856769": ["ARAMCO SERVICES"],          # Saudi Aramco, Aramco Services Company in Houston
}

# column names seen in register extracts. the first one present wins
NAME_COLS = ["NAME1", "LEGAL_NAME", "LEGALNAME", "FIRM_NAME", "FIRMNAME", "BUSINESS_NAME", "BUSNAME", "CO_NAME", "COMPANY_NAME", "NAME"]
NAME2_COLS = ["NAME2", "DBA", "DBA_NAME", "TRADE_NAME", "OPNAME", "OPERATING_NAME"]
CITY_COLS = ["PCITY", "PHYS_CITY", "PHYSCITY", "LOC_CITY", "CITY", "MCITY", "MAIL_CITY"]
STATE_COLS = ["PSTATE", "PHYS_STATE", "PHYSST", "ST", "STATE", "FIPSST", "STATE_FIPS", "STFIPS", "MSTATE"]
ZIP_COLS = ["PZIP", "PHYS_ZIP", "ZIP", "ZIPCODE", "ZIP5", "MZIP"]
ID_COLS = ["EIN", "ALPHA", "CFN", "FIRMID", "FIRM_ID", "LBDNUM", "EMPUNITID", "BRID", "ESTABID", "ID"]
NAICS_COLS = ["NAICS", "NAICS6", "NAICS_CODE", "PNAICS", "BEST_NAICS", "NAICS12", "NAICS17", "NAICS22"]
EMP_COLS = ["EMP", "EMPLOYMENT", "MAR_EMP", "TOTEMP"]
YEAR_COLS = ["YEAR", "YR", "SURVEY_YEAR", "SURVYEAR", "REFYR"]

# what the results are called, next to this script
PRIVATE_FOLDER = "census_match_CONFIDENTIAL_do_not_release"
REVIEW_FOLDER = "census_match_for_disclosure_review"
PATHS_FILE = "census_match_paths.txt"

# the same cleaning goes on both sides, so INTERNATIONAL BUSINESS MACHINES CORP and
# International Business Machines (United States) end up as the same string
ABBREV = {
    "CORPORATION": "CORP", "INCORPORATED": "INC", "COMPANY": "CO", "COMPANIES": "COS", "LIMITED": "LTD",
    "INTERNATIONAL": "INTL", "INTERNATL": "INTL", "TECHNOLOGY": "TECH", "TECHNOLOGIES": "TECH", "TECHS": "TECH", "TECHNOL": "TECH",
    "LABORATORY": "LABS", "LABORATORIES": "LABS", "LAB": "LABS", "PHARMACEUTICAL": "PHARM", "PHARMACEUTICALS": "PHARM",
    "PHARMA": "PHARM", "MANUFACTURING": "MFG", "SYSTEMS": "SYS", "SYSTEM": "SYS", "SERVICES": "SVCS", "SERVICE": "SVCS",
    "COMMUNICATIONS": "COMMUN", "COMMUNICATION": "COMMUN", "AMERICAN": "AMER", "AMERICA": "AMER", "NATIONAL": "NATL",
    "INDUSTRIES": "INDS", "INDUSTRY": "INDS", "INDUSTRIAL": "INDL", "HOLDINGS": "HLDGS", "HOLDING": "HLDGS",
    "ENTERPRISES": "ENTPR", "ENTERPRISE": "ENTPR", "ELECTRIC": "ELEC", "ELECTRICAL": "ELEC", "ELECTRONICS": "ELECTRS",
    "ELECTRONIC": "ELECTR", "MEDICAL": "MED", "SCIENCES": "SCI", "SCIENCE": "SCI", "SCIENTIFIC": "SCIEN",
    "ASSOCIATES": "ASSOC", "ASSOCIATION": "ASSN", "MANAGEMENT": "MGMT", "DEVELOPMENT": "DEV", "INSTRUMENTS": "INSTR",
    "GROUP": "GRP", "BROTHERS": "BROS", "CHEMICALS": "CHEM", "CHEMICAL": "CHEM", "PRODUCTS": "PRODS", "FINANCIAL": "FINL",
    "INVESTMENTS": "INVT", "ENGINEERING": "ENGR", "MOTORS": "MTRS", "SEMICONDUCTOR": "SEMICON", "SEMICONDUCTORS": "SEMICON",
    "SOLUTIONS": "SOLTNS", "BIOSCIENCES": "BIOSCI", "THERAPEUTICS": "THERAP", "MATERIALS": "MATLS", "ASSOCS": "ASSOC",
    "ST": "SAINT", "MT": "MOUNT", "CTR": "CENTER", "CENTRE": "CENTER", "RES": "RESEARCH", "SOFTWARE": "SOFTWARE",
    "INSTITUTE": "INST", "INSTITUTES": "INST", "INSTIT": "INST", "INCORPORATION": "INC", "INVESTMENT": "INVT",
    "SYST": "SYS", "SVC": "SVCS", "MGT": "MGMT", "ENG": "ENGR", "ASSOCIATE": "ASSOC",
}
LEGAL = {"INC", "CORP", "CO", "COS", "LTD", "LLC", "LP", "LLP", "PLLC", "PC", "PLC", "AG", "SA", "NV", "BV", "GMBH", "SE",
         "KK", "AB", "AS", "OY", "SPA", "SRL", "SAS", "PTY", "THE", "DBA", "INCORP", "L", "P", "PBC", "LLLP"}
# words a us arm adds to the parent name, as in NEC CORPORATION OF AMERICA or HUAWEI TECHNOLOGIES USA
COUNTRY_TAIL = {"USA", "US", "AMER", "AMERICAS", "OF", "NORTH", "UNITED", "STATES", "AND"} | LEGAL
# words that say nothing about which company it is. they count a little in the score but never decide a block
GENERIC = {"AND", "OF", "THE", "FOR", "IN", "AT", "A", "AN", "DE", "LA", "US", "USA", "AMER", "NATL", "INTL", "GLOBAL",
           "GRP", "HLDGS", "TECH", "SYS", "SVCS", "SOLTNS", "LABS", "RESEARCH", "SCI", "SCIEN", "MED", "PHARM", "CENTER",
           "DATA", "DIGITAL", "SOFTWARE", "NETWORKS", "ENGR", "CONSULTING", "PARTNERS", "ASSOC", "INNOVATIONS", "ANALYTICS",
           "AI", "BIO", "HEALTH", "HEALTHCARE", "ENERGY", "CAPITAL", "INVT", "FINL", "MGMT", "DEV", "NEW", "FIRST", "UNITED",
           "STATES", "NORTH", "SOUTH", "EAST", "WEST", "INDS", "ENTPR", "CO", "COS", "CORP", "INC", "LLC", "LTD", "ROBERT",
           "JOHN", "GENERAL", "APPLIED", "ADVANCED", "SMART", "LIFE", "WORLD", "SOLUTION", "STRATEGIC", "INTEGRATED"}
INITIALS_SKIP = {"AND", "OF", "THE", "FOR", "IN", "AT", "A", "AN"}
TYPO_MIN_LETTERS = 6                           # words this long may match with one letter wrong

PAREN = re.compile(r"\([^)]*\)")
NOT_ALNUM = re.compile(r"[^A-Z0-9 ]")
DBA_SPLIT = re.compile(r" (?:DBA|D/B/A|D B A|AKA|A/K/A|FKA|F/K/A|T/A) ")
CARE_OF = re.compile(r"\s*(C/O|C O |ATTN|%|CARE OF)")
CONTROL_CHARS = r"[\x00-\x08\x0b\x0c\x0e-\x1f]"

TIERS = ["1 exact name, same state", "2 exact name, state differs or missing", "3 all company words, same city",
         "4 possible, check by hand"]

LOG_PATH = ""
SEARCH_STOPPED_EARLY = False


def log(msg, screen=True):
    line = datetime.datetime.now().strftime("%H:%M:%S") + "  " + msg
    # register counts go to the log file only, so the screen never shows anything taken from the register
    if screen:
        print(line, flush=True)
    if LOG_PATH:
        # written line by line, so a crash or a killed job still leaves the log behind
        with open(LOG_PATH, "a", encoding="utf-8") as fh:
            fh.write(line + "\n")


def stop(msg):
    log(msg)
    sys.exit(1)


def script_dir():
    try:
        return os.path.dirname(os.path.abspath(__file__))
    except NameError:
        # pasted into a notebook cell, where there is no file
        return os.getcwd()


def finish_name(text):
    words = [ABBREV.get(w, w) for w in NOT_ALNUM.sub(" ", text).split()]
    while words and words[0] == "THE":
        words = words[1:]
    # a trailing AND is what RIGETTI & CO leaves once CO is gone
    while len(words) > 1 and (words[-1] in LEGAL or words[-1] == "AND"):
        words = words[:-1]
    return " ".join(words)


def name_forms(name):
    # every name a raw string carries, the part before a DBA marker and the trade name after it
    if not isinstance(name, str) or not name.strip():
        return []
    text = unicodedata.normalize("NFKD", name).encode("ascii", "ignore").decode("ascii").upper()
    text = PAREN.sub(" ", text)    # openalex puts the country in parentheses, as in Kitware (United States)
    text = text.replace("&", " AND ").replace("+", " AND ")
    text = text.replace("'", "").replace(".", "").replace("-", "")    # A.B.C. becomes ABC and WAL-MART becomes WALMART
    text = " " + " ".join(text.replace(",", " ").split()) + " "
    forms = []
    for part in DBA_SPLIT.split(text):
        cleaned = finish_name(part)
        if cleaned and cleaned not in forms:
            forms.append(cleaned)
    return forms


def clean_name(name):
    forms = name_forms(name)
    return forms[0] if forms else ""


def core_name(cleaned):
    # NEC CORP OF AMER becomes NEC, HUAWEI TECH USA becomes HUAWEI TECH
    words = cleaned.split()
    while len(words) > 1 and words[-1] in COUNTRY_TAIL:
        words = words[:-1]
    return " ".join(words)


def row_forms(raw1, raw2):
    # NAME2 is often the second line of a long legal name, so the two are also read joined, with and without a space
    forms = name_forms(raw1) + name_forms(raw2)
    if raw1.strip() and raw2.strip() and not CARE_OF.match(raw2.upper()):
        forms += name_forms(raw1.rstrip() + raw2.lstrip())
        forms += name_forms(raw1.rstrip() + " " + raw2.lstrip())
    forms += [core_name(f) for f in forms]
    unique = []
    for f in forms:
        if f and f not in unique:
            unique.append(f)
    return unique


def key_words(cleaned):
    # trailing legal words are already gone, so an inner SAS, SA or PC belongs to the name and stays a key word
    return [w for w in cleaned.split() if w not in GENERIC and w not in ("L", "P", "THE", "DBA") and len(w) >= 2 and not w.isdigit()]


def squashed(cleaned):
    # PEOPLE TEC and PEOPLETEC should meet. inner legal words stay, or SAS INSTITUTE would equal THE INSTITUTE
    return cleaned.replace(" ", "")


def deletions(word):
    # a word and each form of it with one letter taken out. two words that share one of these are near each other
    return {word} | {word[:i] + word[i + 1:] for i in range(len(word))}


def one_edit(a, b):
    # one letter changed, added or dropped, or two neighbours swapped. sharing a one letter out form also lets
    # STORES meet STRESS, which are two edits apart, so the pair is checked here
    if a == b:
        return True
    if len(a) == len(b):
        diff = [i for i in range(len(a)) if a[i] != b[i]]
        if len(diff) == 1:
            return True
        return len(diff) == 2 and diff[1] == diff[0] + 1 and a[diff[0]] == b[diff[1]] and a[diff[1]] == b[diff[0]]
    if abs(len(a) - len(b)) != 1:
        return False
    if len(a) > len(b):
        a, b = b, a
    i = 0
    while i < len(a) and a[i] == b[i]:
        i += 1
    return a[i:] == b[i + 1:]


def clean_city(city):
    if not isinstance(city, str):
        return ""
    text = unicodedata.normalize("NFKD", city).encode("ascii", "ignore").decode("ascii").upper()
    text = NOT_ALNUM.sub(" ", text.replace(".", ""))
    text = re.sub(r"\bSAINT\b", "ST", text)
    text = re.sub(r"\bFORT\b", "FT", text)
    text = re.sub(r"\bMOUNT\b", "MT", text)
    return " ".join(text.split())


STATES = {
    "AL": ("01", "ALABAMA"), "AK": ("02", "ALASKA"), "AZ": ("04", "ARIZONA"), "AR": ("05", "ARKANSAS"), "CA": ("06", "CALIFORNIA"),
    "CO": ("08", "COLORADO"), "CT": ("09", "CONNECTICUT"), "DE": ("10", "DELAWARE"), "DC": ("11", "DISTRICT OF COLUMBIA"),
    "FL": ("12", "FLORIDA"), "GA": ("13", "GEORGIA"), "HI": ("15", "HAWAII"), "ID": ("16", "IDAHO"), "IL": ("17", "ILLINOIS"),
    "IN": ("18", "INDIANA"), "IA": ("19", "IOWA"), "KS": ("20", "KANSAS"), "KY": ("21", "KENTUCKY"), "LA": ("22", "LOUISIANA"),
    "ME": ("23", "MAINE"), "MD": ("24", "MARYLAND"), "MA": ("25", "MASSACHUSETTS"), "MI": ("26", "MICHIGAN"),
    "MN": ("27", "MINNESOTA"), "MS": ("28", "MISSISSIPPI"), "MO": ("29", "MISSOURI"), "MT": ("30", "MONTANA"),
    "NE": ("31", "NEBRASKA"), "NV": ("32", "NEVADA"), "NH": ("33", "NEW HAMPSHIRE"), "NJ": ("34", "NEW JERSEY"),
    "NM": ("35", "NEW MEXICO"), "NY": ("36", "NEW YORK"), "NC": ("37", "NORTH CAROLINA"), "ND": ("38", "NORTH DAKOTA"),
    "OH": ("39", "OHIO"), "OK": ("40", "OKLAHOMA"), "OR": ("41", "OREGON"), "PA": ("42", "PENNSYLVANIA"),
    "RI": ("44", "RHODE ISLAND"), "SC": ("45", "SOUTH CAROLINA"), "SD": ("46", "SOUTH DAKOTA"), "TN": ("47", "TENNESSEE"),
    "TX": ("48", "TEXAS"), "UT": ("49", "UTAH"), "VT": ("50", "VERMONT"), "VA": ("51", "VIRGINIA"), "WA": ("53", "WASHINGTON"),
    "WV": ("54", "WEST VIRGINIA"), "WI": ("55", "WISCONSIN"), "WY": ("56", "WYOMING"), "PR": ("72", "PUERTO RICO"),
}
STATE_BY_FIPS = {fips: postal for postal, (fips, _) in STATES.items()}
STATE_BY_NAME = {name: postal for postal, (_, name) in STATES.items()}


def to_postal(state):
    # the register may hold fips codes, postal codes or full names depending on the extract
    if state is None or (isinstance(state, float) and math.isnan(state)):
        return ""
    text = str(state).strip().upper()
    if text.endswith(".0"):
        text = text[:-2]
    if text.isdigit():
        return STATE_BY_FIPS.get(text.zfill(2), "")
    if text in STATES:
        return text
    return STATE_BY_NAME.get(" ".join(text.split()), "")


def other_state(a, b):
    return bool(a) and bool(b) and a != b


def jaro_winkler(a, b):
    if rapid_jaro_winkler is not None:
        return rapid_jaro_winkler.similarity(a, b)
    if a == b:
        return 1.0
    la, lb = len(a), len(b)
    if not la or not lb:
        return 0.0
    window = max(la, lb) // 2 - 1
    a_hit, b_hit = [False] * la, [False] * lb
    matches = 0
    for i in range(la):
        for j in range(max(0, i - window), min(lb, i + window + 1)):
            if not b_hit[j] and a[i] == b[j]:
                a_hit[i] = b_hit[j] = True
                matches += 1
                break
    if not matches:
        return 0.0
    k = swaps = 0
    for i in range(la):
        if a_hit[i]:
            while not b_hit[k]:
                k += 1
            if a[i] != b[k]:
                swaps += 1
            k += 1
    jaro = (matches / la + matches / lb + (matches - swaps / 2) / matches) / 3
    if jaro <= 0.7:
        return jaro
    prefix = 0
    for x, y in zip(a[:4], b[:4]):
        if x != y:
            break
        prefix += 1
    return jaro + prefix * 0.1 * (1 - jaro)


def triples(text):
    text = "  " + text + " "
    return {text[i:i + 3] for i in range(len(text) - 2)}


def name_score(company_name, register_name):
    # jaro winkler on the cleaned names, overlap of letter triples, and overlap of words, all between 0 and 1
    if not company_name or not register_name:
        return 0.0
    if company_name == register_name or squashed(company_name) == squashed(register_name):
        return 1.0
    ta, tb = triples(company_name), triples(register_name)
    tri = len(ta & tb) / math.sqrt(len(ta) * len(tb))
    wa = {w: (1.0 if w not in GENERIC else 0.3) for w in company_name.split() if w not in LEGAL}
    wb = {w: (1.0 if w not in GENERIC else 0.3) for w in register_name.split() if w not in LEGAL}
    union = sum(max(wa.get(w, 0), wb.get(w, 0)) for w in set(wa) | set(wb))
    overlap = sum(min(wa[w], wb[w]) for w in set(wa) & set(wb)) / union if union else 0.0
    return 0.35 * jaro_winkler(company_name, register_name) + 0.25 * tri + 0.4 * overlap


def all_keys_in(cleaned, words):
    keys = key_words(cleaned)
    return bool(keys) and all(k in words for k in keys)


# system folders, skipped only at the top of a drive or of the home folder, so a project folder called tmp or lib
# is still searched
SKIP_AT_TOP = {"proc", "sys", "dev", "run", "snap", "tmp", "var", "boot", "lib", "lib64", "usr", "bin", "sbin", "etc",
               "opt", "srv", "apps", "net", "afs", "nfs", "misc", "media", "cvmfs", "lost+found", "library",
               "applications", "windows", "program files", "program files (x86)", "programdata", "appdata"}
SKIP_ANYWHERE = {"$recycle.bin", "node_modules", "__pycache__", "anaconda3", "miniconda3", "site-packages"}
REGISTER_PATH = re.compile(r"(?<![a-z])(ssel|ssl|cbpbr|cbp_br|busreg|business_?register|br(su|mu|est|estab|firm)?)(?![a-z])")
DATA_EXTS = (".sas7bdat", ".dta", ".csv", ".csv.gz", ".parquet", ".txt", ".txt.gz")
TEXT_EXTS = (".csv", ".csv.gz", ".txt", ".txt.gz")
MONTHS = ["january", "february", "march", "april", "may", "june", "july", "august", "september", "october",
          "november", "december"]


def project_roots():
    # the project folder is the nearest folder above this script that holds a data folder
    here = script_dir()
    top, folder = here, here
    for _ in range(4):
        if any(os.path.isdir(os.path.join(folder, d)) for d in ("data", "Data", "DATA")):
            top = folder
            break
        parent = os.path.dirname(folder)
        if parent == folder or os.path.dirname(parent) == parent:
            break    # never climb to the top of a drive
        folder = parent
    return [top, os.getcwd(), os.path.expanduser("~")]


def machine_roots():
    roots = [p for p in ["/projects", "/rdcprojects", "/data", "/mnt", "/home", "/scratch"] if os.path.isdir(p)]
    if os.name == "nt":
        roots += [d + ":\\" for d in "DEFGHIJKLMNOPQRSTUVWXYZC" if os.path.isdir(d + ":\\")]
    else:
        roots.append("/")
    return roots


def search_key():
    if SEARCH_ROOTS:
        return os.pathsep.join(SEARCH_ROOTS)
    return os.environ.get("CENSUS_MATCH_SEARCH_ROOTS", "") or "project area, then the machine"


def search_roots(phase):
    # phase 1 is the project area, phase 2 the whole machine. roots set by hand are searched once
    chosen = SEARCH_ROOTS or [p for p in os.environ.get("CENSUS_MATCH_SEARCH_ROOTS", "").split(os.pathsep) if p]
    if chosen:
        roots = chosen if phase == 1 else []
    else:
        roots = project_roots() if phase == 1 else machine_roots()
    unique = []
    for r in roots:
        r = os.path.abspath(r)
        if os.path.isdir(r) and r not in unique:
            unique.append(r)
    return unique


def folder_key(path):
    info = os.stat(path)
    # some network drives report no inode, so the full path stands in for it
    return (info.st_dev, info.st_ino) if info.st_ino else os.path.realpath(path)


def walk_files(roots, deadline):
    global SEARCH_STOPPED_EARLY
    visited = set()
    try:
        home = folder_key(os.path.expanduser("~"))
    except OSError:
        home = None
    for root in roots:
        log("  searching " + root)
        # links are followed because data folders are often links, and visited folders stop link loops
        for folder, subfolders, files in os.walk(root, topdown=True, followlinks=True):
            if time.time() > deadline:
                SEARCH_STOPPED_EARLY = True
                log(f"WARNING the search stopped after {SEARCH_TIME_LIMIT_MIN} minutes, so files may be missing. "
                    "set BR_FILES or SEARCH_ROOTS at the top")
                return
            try:
                key = folder_key(folder)
            except OSError:
                subfolders[:] = []
                continue
            if key in visited:
                subfolders[:] = []
                continue
            visited.add(key)
            at_top = os.path.dirname(folder) == folder or key == home
            subfolders[:] = [d for d in subfolders if not d.startswith(".") and d.lower() not in SKIP_ANYWHERE
                             and not (at_top and d.lower() in SKIP_AT_TOP)]
            for f in files:
                yield os.path.join(folder, f)


def squash_text(text):
    return re.sub(r"[^a-z0-9]", "", text.lower())


def looks_like_workbook(path):
    name = os.path.basename(path)
    if name.startswith("~$") or not name.lower().endswith((".xlsx", ".xls")):
        return False
    # survives renames such as Census_candidates_by_year_2026-12-04.xlsx or a request number in front
    return squash_text(WORKBOOK_NAME) in squash_text(name)


def data_ext(path):
    low = path.lower()
    for ext in DATA_EXTS:
        if low.endswith(ext):
            return ext
    return ""


def head_and_tail(path):
    # the first and last megabyte tell copies apart from two years that happen to share a name and a size
    try:
        size = os.path.getsize(path)
        with open(path, "rb") as fh:
            first = fh.read(1 << 20)
            fh.seek(max(0, size - (1 << 20)))
            last = fh.read(1 << 20)
        return hashlib.sha256(first + last).hexdigest()
    except OSError:
        return path


def looks_like_register(path):
    # the whole path is checked, so data/br/2019/est.sas7bdat counts. word edges keep out russell and vessel
    return bool(data_ext(path)) and REGISTER_PATH.search(path.lower().replace("\\", "/")) is not None


def date_in_name(path):
    # renamed copies use underscores or hyphens, as in Census_candidates_by_year_4_December_2026.xlsx
    name = re.sub(r"[_\-.]+", " ", os.path.basename(path).lower())
    month = "|".join(MONTHS)
    m = re.search(r"(\d{1,2})\s+(" + month + r")\s+(\d{4})", name)
    if m:
        return int(m.group(3)), MONTHS.index(m.group(2)) + 1, int(m.group(1))
    m = re.search(r"(" + month + r")\s+(\d{1,2}),?\s+(\d{4})", name)
    if m:
        return int(m.group(3)), MONTHS.index(m.group(1)) + 1, int(m.group(2))
    m = re.search(r"(20\d\d) ?(\d\d) ?(\d\d)", name)
    if m:
        return int(m.group(1)), int(m.group(2)), int(m.group(3))
    return 0, 0, 0


def modified(path):
    try:
        return os.path.getmtime(path)
    except OSError:
        return 0


def pick_workbook(paths):
    # files brought into the research data center all carry the import time, so the date in the name comes first
    paths = sorted(set(paths), key=lambda p: (date_in_name(p), modified(p)), reverse=True)
    for p in paths:
        y, m, d = date_in_name(p)
        dated = f"{y}-{m:02d}-{d:02d}" if y else "none"
        log(f"  workbook copy {p} (date in name {dated})")
    if len(paths) > 1:
        log("  using the copy with the latest date in its name, then the newest file")
    return paths[0]


def norm_col(name):
    # drops a byte order mark, spaces and underscores, so Legal Name and LEGAL_NAME meet
    return re.sub(r"[^A-Z0-9]", "", str(name).upper())


ID_NAMES = {norm_col(c) for c in ID_COLS}


def pick(columns, wanted):
    by_norm = {}
    for c in columns:
        by_norm.setdefault(norm_col(c), c)
    for w in wanted:
        if norm_col(w) in by_norm:
            return by_norm[norm_col(w)]
    return None


def guess_name_col(columns):
    # last resort when no listed name column is there. a column with NAME or NM that is not a place or a person
    not_names = ("CITY", "STATE", "STREET", "ADDR", "CNTY", "COUNTY", "PLACE", "CONTACT", "FILE", "PERSON", "OWNER",
                 "DBA", "NAME2", "TRADE")
    for c in columns:
        n = norm_col(c)
        if ("NAME" in n or n.endswith("NM")) and not any(b in n for b in not_names):
            return c
    return None


def role_columns(columns):
    cols = dict(name=pick(columns, NAME_COLS), name2=pick(columns, NAME2_COLS), city=pick(columns, CITY_COLS),
                state=pick(columns, STATE_COLS), zip=pick(columns, ZIP_COLS), naics=pick(columns, NAICS_COLS),
                emp=pick(columns, EMP_COLS), year=pick(columns, YEAR_COLS))
    cols["guessed"] = False
    if cols["name"] is None:
        cols["name"] = guess_name_col(columns)
        cols["guessed"] = cols["name"] is not None
    cols["ids"] = [c for c in columns if norm_col(c) in ID_NAMES]
    if not KEEP_ZIP_AND_EMPLOYMENT:
        cols["zip"] = cols["emp"] = None
    return cols


def needed_columns(columns):
    cols = role_columns(columns)
    needed = []
    for c in [cols[r] for r in ("name", "name2", "city", "state", "zip", "naics", "emp", "year")] + cols["ids"]:
        if c is not None and c not in needed:
            needed.append(c)
    return needed


def text_sep(path):
    # the separator is whichever of bar, tab and comma the header line holds most of
    opener = gzip.open if path.lower().endswith(".gz") else open
    with opener(path, "rt", encoding="latin-1") as fh:
        first = fh.readline()
    counts = {sep: first.count(sep) for sep in ("|", "\t", ",")}
    best = max(counts, key=counts.get)
    return best if counts[best] else ","


def peek_columns(path):
    # the header only, to confirm a file is a register extract before reading it
    kind = data_ext(path)
    try:
        if kind == ".sas7bdat":
            reader = pd.read_sas(path, chunksize=1, encoding="latin-1")
            try:
                return list(reader.read(1).columns)
            finally:
                reader.close()
        if kind == ".dta":
            with pd.read_stata(path, chunksize=1, convert_categoricals=False) as reader:
                return list(reader.read(1).columns)
        if kind == ".parquet":
            try:
                import pyarrow.parquet as pq
                return list(pq.read_schema(path).names)
            except ImportError:
                return list(pd.read_parquet(path).columns)
        return list(pd.read_csv(path, nrows=0, sep=text_sep(path), encoding="latin-1").columns)
    except Exception:
        return None


def is_register_header(columns):
    has_name = pick(columns, NAME_COLS) is not None or guess_name_col(columns) is not None
    has_place = pick(columns, STATE_COLS) is not None or pick(columns, CITY_COLS) is not None
    return has_name and has_place


def year_from_path(path):
    name = os.path.basename(path).lower()
    # the first year in the name wins, since a later one is usually an extract date or a version
    years = re.findall(r"(?<!\d)(19[7-9]\d|20[0-4]\d)(?!\d)", name)
    if years:
        return int(years[0])
    short = re.search(r"(?<![a-z])(?:ssel|ssl|cbpbr|br)_?(\d\d)(?!\d)", name)
    if short:
        yy = int(short.group(1))
        return 2000 + yy if yy < 50 else 1900 + yy
    # then the folders, as in br/2019/ssel.sas7bdat or ssel2018/establishments.dta
    for part in reversed(path.replace("\\", "/").split("/")[:-1][-3:]):
        m = re.fullmatch(r"[a-z_ -]*(19[7-9]\d|20[0-4]\d)[a-z_ -]*", part.lower())
        if m:
            return int(m.group(1))
    return None


def confirm_registers(paths):
    # copies in the home folder rank last and sas files first, so a duplicate keeps the project copy
    home = os.path.expanduser("~")
    order = sorted(set(paths), key=lambda p: (DATA_EXTS.index(data_ext(p)), p.startswith(home), p))
    kept, seen = [], {}
    for p in order:
        year = year_from_path(p)
        if YEARS and year is not None and year not in YEARS:
            log(f"  year {year} is not in YEARS, skipped {p}")
            continue
        columns = peek_columns(p)
        if columns is None:
            log("  could not open, skipped " + p)
            continue
        if not is_register_header(columns):
            log("  not a register file (no company name and place columns), skipped " + p)
            continue
        name = os.path.basename(p).lower()
        stem = name[:-len(data_ext(p))]
        try:
            size = os.path.getsize(p)
        except OSError:
            size = -1
        # the same file through a link, ssel2019.sas7bdat next to ssel2019.dta, and a copy in another folder.
        # the stem alone is not enough, since 2019/ssel.sas7bdat and 2020/ssel.sas7bdat are different years
        keys = [os.path.realpath(p), (os.path.dirname(os.path.realpath(p)), stem), (name, size, head_and_tail(p))]
        same = next((seen[k] for k in keys if k in seen), None)
        if same:
            log(f"  same data as {same}, skipped {p}")
            for k in keys:
                seen.setdefault(k, same)
            continue
        for k in keys:
            seen[k] = p
        kept.append(p)
    by_year = defaultdict(list)
    for p in kept:
        by_year[year_from_path(p)].append(p)
    for year, files in sorted(by_year.items(), key=lambda x: str(x[0])):
        if year is not None and len(files) > 1:
            log(f"  note: {len(files)} register files for {year}. fine for single unit and multi unit parts, "
                "otherwise check for a duplicate")
    return kept


def listed_register_files():
    files = []
    for p in BR_FILES:
        if os.path.isdir(p):
            inside = [os.path.join(p, f) for f in sorted(os.listdir(p)) if data_ext(f)]
            files += confirm_registers(inside)
        elif os.path.exists(p):
            files.append(p)
        else:
            log("BR_FILES entry does not exist: " + p)
    return files


def search_files(need_workbook, need_registers):
    # one walk looks for both kinds of file. the machine is searched only for what the project area lacks,
    # because reading files outside the project can break the project agreement
    workbooks, registers = [], []
    deadline = time.time() + SEARCH_TIME_LIMIT_MIN * 60
    for phase in (1, 2):
        want_workbook = need_workbook and not workbooks
        want_registers = need_registers and not registers
        roots = search_roots(phase)
        if not (want_workbook or want_registers) or not roots:
            continue
        log("searching the project area" if phase == 1 else "searching the whole machine")
        found = []
        for path in walk_files(roots, deadline):
            if want_workbook and looks_like_workbook(path):
                workbooks.append(path)
            elif want_registers and looks_like_register(path):
                found.append(path)
        if found:
            registers = confirm_registers(found)
    return workbooks, registers


def read_paths_file(paths_file):
    if not REUSE_FOUND_PATHS or not os.path.exists(paths_file):
        return "", []
    workbook, registers, searched = "", [], None
    with open(paths_file, encoding="utf-8") as fh:
        for line in fh:
            kind, _, value = line.strip().partition(" ")
            if kind == "incomplete":
                log(PATHS_FILE + " comes from a search that hit its time limit, searching again")
                return "", []
            if kind == "searched":
                searched = value.strip()
            elif kind == "workbook":
                workbook = value.strip()
            elif kind == "register":
                registers.append(value.strip())
    if searched is not None and searched != search_key():
        log(PATHS_FILE + " was written for other search folders, searching again")
        return "", []
    if workbook and not os.path.exists(workbook):
        log("the workbook in " + PATHS_FILE + " no longer exists, searching for it again")
        workbook = ""
    missing = [p for p in registers if not os.path.exists(p)]
    if missing:
        log(f"{len(missing)} register files in {PATHS_FILE} no longer exist, searching for register files again")
        registers = []
    if workbook or registers:
        log("taking the files listed in " + paths_file)
    return workbook, registers


def write_paths_file(paths_file, workbook, registers):
    lines = ["# files used by match_candidates_to_br.py on " + datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
             "# the next run takes them from here instead of searching. fix a wrong path, delete a register line,",
             "# or delete this file to search again",
             "searched " + search_key()]
    if SEARCH_STOPPED_EARLY:
        lines.append("incomplete search stopped at the time limit, so this list may miss files")
    lines.append("workbook " + workbook)
    lines += ["register " + p for p in registers]
    try:
        with open(paths_file, "w", encoding="utf-8") as fh:
            fh.write("\n".join(lines) + "\n")
    except OSError:
        log("could not write " + paths_file)


def find_inputs(base):
    paths_file = os.path.join(base, PATHS_FILE)
    workbook, registers = read_paths_file(paths_file)
    if WORKBOOK_PATH:
        if os.path.exists(WORKBOOK_PATH):
            workbook = WORKBOOK_PATH
        else:
            log("WORKBOOK_PATH " + WORKBOOK_PATH + " does not exist, searching instead")
    if BR_FILES:
        registers = listed_register_files()
    workbooks, found = [], []
    if not workbook:
        log("looking for the company workbook")
    if not registers:
        log("looking for business register files")
    if not workbook or not registers:
        workbooks, found = search_files(not workbook, not registers)
    if not workbook:
        if not workbooks:
            stop(f"could not find a file whose name holds '{WORKBOOK_NAME}'. put its path in WORKBOOK_PATH at the top "
                 "and run again")
        workbook = pick_workbook(workbooks)
    registers = registers or found
    if not registers:
        stop("no business register files found. put their paths or folders in BR_FILES at the top and run again")
    log("company list: " + workbook)
    for p in registers:
        log("  register file " + p)
    write_paths_file(paths_file, workbook, registers)
    return workbook, registers


SHEET_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL_NS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
PKG_NS = "{http://schemas.openxmlformats.org/package/2006/relationships}"


def read_xlsx_plain(path):
    # every sheet of an xlsx as rows of text with only the standard library, for machines without openpyxl
    book = zipfile.ZipFile(path)
    shared = []
    if "xl/sharedStrings.xml" in book.namelist():
        for item in ET.fromstring(book.read("xl/sharedStrings.xml")).iter(SHEET_NS + "si"):
            shared.append("".join(t.text or "" for t in item.iter(SHEET_NS + "t")))
    links = {}
    for rel in ET.fromstring(book.read("xl/_rels/workbook.xml.rels")).iter(PKG_NS + "Relationship"):
        links[rel.get("Id")] = rel.get("Target")
    sheets = {}
    for sheet in ET.fromstring(book.read("xl/workbook.xml")).iter(SHEET_NS + "sheet"):
        target = links[sheet.get(REL_NS + "id")].lstrip("/")
        if not target.startswith("xl/"):
            target = "xl/" + target
        rows = []
        for row in ET.fromstring(book.read(target)).iter(SHEET_NS + "row"):
            cells, position = {}, 0
            for cell in row.iter(SHEET_NS + "c"):
                ref = cell.get("r")
                if ref:
                    position = 0
                    for letter in re.match(r"[A-Z]+", ref).group(0):
                        position = position * 26 + ord(letter) - 64
                else:
                    position += 1
                value, kind = cell.find(SHEET_NS + "v"), cell.get("t")
                if kind == "s" and value is not None:
                    cells[position - 1] = shared[int(value.text)]
                elif kind == "inlineStr":
                    cells[position - 1] = "".join(t.text or "" for t in cell.iter(SHEET_NS + "t"))
                elif value is not None:
                    cells[position - 1] = value.text
            rows.append([cells.get(i) for i in range(max(cells) + 1)] if cells else [])
        sheets[sheet.get("name")] = pd.DataFrame(rows)
    return sheets


def read_workbook(path):
    # every sheet with no header applied, so a title row above the header does not matter
    if path.lower().endswith(".xlsx"):
        try:
            import openpyxl  # noqa: F401
        except ImportError:
            log("openpyxl is missing, reading the workbook with the built in reader")
            return read_xlsx_plain(path)
        # the engine is named because pandas 1.1 and older try xlrd for xlsx files
        return pd.read_excel(path, sheet_name=None, header=None, dtype=str, engine="openpyxl")
    try:
        return pd.read_excel(path, sheet_name=None, header=None, dtype=str)
    except ImportError:
        stop("reading an .xls workbook needs xlrd. save the workbook as .xlsx and run again")


def cell_text(value):
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return ""
    text = str(value).strip()
    # older pandas can turn a blank cell into the text nan when every cell is read as text
    return "" if text == "nan" else text


def header_row(raw, labels):
    for h in range(min(10, len(raw))):
        row = [cell_text(v).lower() for v in raw.iloc[h].tolist()]
        if any(label in row for label in labels):
            return h
    return None


def with_header(raw, h):
    table = raw.iloc[h + 1:].reset_index(drop=True)
    table.columns = [cell_text(v) or "column " + str(i + 1) for i, v in enumerate(raw.iloc[h].tolist())]
    return table


def paper_count(value):
    number = pd.to_numeric(cell_text(value), errors="coerce")
    return 0.0 if pd.isna(number) else float(number)


def acronym_from_homepage(homepage, cleaned):
    # a domain that spells the initials of the name (sgt-inc.com, esri.com) gives an acronym the register may use
    # as the legal or trade name. it only counts in the same city or state
    domain = re.sub(r"^https?://(www\.)?", "", homepage.strip().lower()).split("/")[0]
    stem = domain.split(".")[0] if domain else ""
    short = re.sub(r"(inc|corp|hq|usa|us)$", "", stem.split("-")[0])
    initials = "".join(w[0] for w in cleaned.split() if w not in INITIALS_SKIP)
    if len(short) >= 3 and short.upper() == initials:
        return short.upper()
    return ""


def read_companies(path):
    sheets = read_workbook(path)
    by_lower = {s.strip().lower(): s for s in sheets}
    order = ([by_lower["all years"]] if "all years" in by_lower else []) + [s for s in sheets if not s.strip().isdigit()]
    table, used = None, None
    for s in order:
        h = header_row(sheets[s], ("institution name", "company name"))
        if h is not None:
            table, used = with_header(sheets[s], h), s
            break
    if table is None:
        stop("no sheet in " + path + " has an Institution Name column")

    columns = list(table.columns)
    name_col = next(c for c in columns if c.lower() in ("institution name", "company name"))
    id_col = next((c for c in columns if "openalex" in c.lower() and "id" in c.lower()), None)
    city_col = next((c for c in columns if c.lower() == "city"), None)
    state_col = next((c for c in columns if c.lower() in ("state", "state or region")), None)
    home_col = next((c for c in columns if "homepage" in c.lower()), None)
    ai_col = next((c for c in columns if c.lower().startswith("all ai papers")), None)
    log(f"company list read from sheet {used!r}, names in column {name_col!r}")

    # the year sheets say when each company had papers, so a register record from those years ranks first
    years_of = defaultdict(set)
    for s, raw in sheets.items():
        if not (s.strip().isdigit() and id_col):
            continue
        h = header_row(raw, (id_col.lower(),))
        if h is None:
            continue
        year_table = with_header(raw, h)
        year_id_col = next(c for c in year_table.columns if c.lower() == id_col.lower())
        for value in year_table[year_id_col]:
            if cell_text(value):
                years_of[cell_text(value)].add(int(s.strip()))

    companies = []
    for _, r in table.iterrows():
        raw = cell_text(r[name_col])
        cid = cell_text(r[id_col]) if id_col else ""
        if not raw or (not cid and re.match(r"(grand )?totals?\b", raw.lower())):
            continue
        # a blank id would put a matched company on the no match list as well
        cid = cid or raw
        variants = name_forms(raw)
        for alias in ALIASES.get(cid, []):
            variants += name_forms(alias)
        variants = sorted(set(variants))
        city = cell_text(r[city_col]) if city_col else ""
        homepage = cell_text(r[home_col]) if home_col else ""
        acronym = acronym_from_homepage(homepage, clean_name(raw)) if homepage else ""
        companies.append(dict(company_id=cid, company_name=raw, city=city, city_clean=clean_city(city),
                              state=to_postal(cell_text(r[state_col])) if state_col else "",
                              variants=variants, acronyms=[acronym] if acronym else [],
                              keys={w for v in variants for w in key_words(v)},
                              ai_papers=paper_count(r[ai_col]) if ai_col else 0.0,
                              active_years=sorted(years_of.get(cid, []))))
    return companies


def build_blocks(companies):
    # a register row is kept only when it could be one of the companies: the same cleaned name, the same name with
    # the spaces out, the company acronym, or the company words with at most one missing. that keeps the kept rows
    # small even with millions of register rows a year
    by_word = defaultdict(list)
    exact = defaultdict(set)
    typo = defaultdict(set)
    for k, co in enumerate(companies):
        for v in co["variants"]:
            exact[v].add(k)
            if len(squashed(v)) >= 4:
                exact["#" + squashed(v)].add(k)
            keys = key_words(v)
            if not keys:
                continue
            # the longest word is usually the rarest. every other word of five letters or more is a way in too,
            # so RIGETTI & CO still reaches Rigetti Computing
            for word in {max(keys, key=len)} | {w for w in keys if len(w) >= 5}:
                by_word[word].append((k, tuple(keys)))
            for word in keys:
                if len(word) >= TYPO_MIN_LETTERS:
                    for d in deletions(word):
                        typo[d].add(word)
        for a in co["acronyms"]:
            exact["@" + a].add(k)
    vocab = {w for co in companies for w in co["keys"]}
    city_words = {(w, co["city_clean"]) for co in companies if co["city_clean"] for w in co["keys"]}
    return dict(by_word=by_word, exact=exact, typo=typo, vocab=vocab, city_words=city_words,
                company_state=[co["state"] for co in companies], near_cache={})


def near_words(words, blocks):
    # company words one letter away from a register word, so GALIOS still reaches GALOIS
    near = set()
    cache = blocks["near_cache"]
    for word in words:
        if len(word) < TYPO_MIN_LETTERS:
            continue
        if word not in cache:
            if len(cache) > 500_000:
                cache.clear()    # keeps memory flat on long runs
            hits = set()
            for d in deletions(word):
                for target in blocks["typo"].get(d, ()):
                    # same first letter, so DUALITY does not meet QUALITY and DMATRIX does not meet MATRIX
                    if target[0] == word[0] and one_edit(target, word):
                        hits.add(target)
            cache[word] = hits
        near |= cache[word]
    return near - words


def candidates_for(forms, blocks, row_state):
    found = set()
    words = set()
    for name in forms:
        words.update(name.split())
        # an exact name is kept in any state, since it can still be tier 2
        found |= blocks["exact"].get(name, set())
        if len(squashed(name)) >= 4:
            found |= blocks["exact"].get("#" + squashed(name), set())
    states = blocks["company_state"]
    # an acronym or word hit in another known state can never reach a tier, so it is not kept
    for name in forms:
        for k in blocks["exact"].get("@" + name, ()):
            if not other_state(row_state, states[k]):
                found.add(k)
    near = near_words(words, blocks)
    usable = words | near
    checked = set()
    for word in usable:
        for k, keys in blocks["by_word"].get(word, ()):
            if k in found or (k, keys) in checked:
                continue
            checked.add((k, keys))
            missing = sum(1 for x in keys if x not in usable)
            # one missing word is allowed even for two word names, the scoring decides if the row is good enough
            if missing <= 1 and not other_state(row_state, states[k]):
                found.add(k)
    return found, near


def new_counts():
    return dict(names=defaultdict(set), cities=defaultdict(set))


def count_words(forms, raw_city, counts, blocks):
    # how many register names carry each company word, over every row read and not only the rows kept. counting
    # kept rows only made LIBERTY look rare, because rows with LIBERTY alone were never kept
    words = set(" ".join(forms).split()) & blocks["vocab"]
    if not words:
        return
    name = forms[0]
    city = None
    for word in words:
        names = counts["names"][word]
        if len(names) <= COMMON_WORD_FIRMS:
            names.add(name)
        if city is None:
            city = clean_city(raw_city)
        if (word, city) in blocks["city_words"]:
            here = counts["cities"][(word, city)]
            if len(here) <= 3:
                here.add(name)


def merge_counts(total, part):
    for word, names in part["names"].items():
        if len(total["names"][word]) <= COMMON_WORD_FIRMS:
            total["names"][word] |= names
    for key, names in part["cities"].items():
        if len(total["cities"][key]) <= 3:
            total["cities"][key] |= names


def as_text(col):
    if str(col.dtype) == "category":
        col = col.astype(object)
    # sas files often come back as bytes
    if col.dtype == object and col.notna().any() and isinstance(col.dropna().iloc[0], bytes):
        col = col.map(lambda b: b.decode("latin-1", "ignore") if isinstance(b, bytes) else b)
    col = col.fillna("").astype(str)
    # control characters in old latin-1 names stop the excel writer, so they go at read time
    if col.str.contains(CONTROL_CHARS, regex=True).any():
        col = col.str.replace(CONTROL_CHARS, " ", regex=True)
    return col


def as_id(col, name):
    # numeric ids come back as 12345678.0 and lose leading zeros, which will not merge back to the register
    if pd.api.types.is_numeric_dtype(col):
        text = col.map(lambda x: "" if pd.isna(x) else str(int(x)))
        if name == "EIN":
            text = text.map(lambda x: x.zfill(9) if x else x)
        return text
    return as_text(col).str.strip()


PANDAS_VERSION = tuple(int(x) for x in re.findall(r"\d+", pd.__version__)[:2])
# on_bad_lines only exists from pandas 1.3. older versions take the two flags below
BAD_LINES = {"on_bad_lines": "skip"} if PANDAS_VERSION >= (1, 3) else {"error_bad_lines": False, "warn_bad_lines": False}


def text_chunks(path, needed, plain_quotes):
    options = dict(chunksize=CHUNK_ROWS, dtype=str, sep=text_sep(path), encoding="latin-1")
    options.update(BAD_LINES)
    if plain_quotes:
        # quote characters read as plain text, the header may then carry quotes, so every column is read
        options.update(quoting=3, engine="python")
    elif needed:
        options["usecols"] = needed
    return pd.read_csv(path, **options)


def stata_chunks(path, needed):
    with pd.read_stata(path, chunksize=CHUNK_ROWS, convert_categoricals=False, columns=needed or None) as reader:
        for chunk in reader:
            yield chunk


def sas_chunks(path, needed):
    try:
        import pyreadstat
    except ImportError:
        pyreadstat = None
    if pyreadstat is not None:
        # pyreadstat reads only the needed columns and is faster, pandas reads every column
        chunks = pyreadstat.read_file_in_chunks(pyreadstat.read_sas7bdat, path, chunksize=CHUNK_ROWS, usecols=needed or None)
        for chunk, _ in chunks:
            yield chunk
        return
    reader = pd.read_sas(path, chunksize=CHUNK_ROWS, encoding="latin-1")
    try:
        for chunk in reader:
            yield chunk[[c for c in needed if c in chunk.columns]] if needed else chunk
    finally:
        reader.close()


def parquet_chunks(path, needed):
    try:
        import pyarrow.parquet as pq
        batches = pq.ParquetFile(path).iter_batches(batch_size=CHUNK_ROWS, columns=needed or None)
    except (ImportError, AttributeError):
        yield pd.read_parquet(path, columns=needed or None)
        return
    for batch in batches:
        yield batch.to_pandas()


def read_chunks(path, needed, plain_quotes=False):
    kind = data_ext(path)
    if kind == ".sas7bdat":
        return sas_chunks(path, needed)
    if kind == ".dta":
        return stata_chunks(path, needed)
    if kind == ".parquet":
        return parquet_chunks(path, needed)
    return text_chunks(path, needed, plain_quotes)


def short_path(path):
    # the folder and the file, since 2019/ssel.sas7bdat and 2020/ssel.sas7bdat share a name
    return os.path.join(os.path.basename(os.path.dirname(path)), os.path.basename(path))


def scan_chunk(chunk, cols, path, year, blocks, counts):
    n = len(chunk)
    names1 = as_text(chunk[cols["name"]]).tolist()
    names2 = as_text(chunk[cols["name2"]]).tolist() if cols["name2"] else [""] * n
    cities = as_text(chunk[cols["city"]]).tolist() if cols["city"] else [""] * n
    states = [to_postal(s) for s in as_text(chunk[cols["state"]])] if cols["state"] else [""] * n
    keep, forms_kept, near_kept, which = [], [], [], []
    for i in range(n):
        forms = row_forms(names1[i], names2[i])
        if not forms:
            continue
        # counted before the state test, so which words are common does not depend on what the test throws away
        count_words(forms, cities[i], counts, blocks)
        found, near = candidates_for(forms, blocks, states[i])
        if found:
            keep.append(i)
            forms_kept.append("|".join(forms))
            near_kept.append(" ".join(sorted(near)))
            which.append(tuple(sorted(found)))
    if not keep:
        return None
    rows = chunk.iloc[keep]
    out = pd.DataFrame({"br_file": [short_path(path)] * len(keep),
                        "br_name": [names1[i] for i in keep], "br_name2": [names2[i] for i in keep],
                        "forms": forms_kept, "near": near_kept,
                        "br_city": [cities[i] for i in keep], "br_state": [states[i] for i in keep]})
    if KEEP_ZIP_AND_EMPLOYMENT:
        out["br_zip"] = as_text(rows[cols["zip"]]).values if cols["zip"] else ""
    out["br_naics"] = as_text(rows[cols["naics"]]).values if cols["naics"] else ""
    if KEEP_ZIP_AND_EMPLOYMENT:
        out["br_emp"] = pd.to_numeric(as_text(rows[cols["emp"]]), errors="coerce").values if cols["emp"] else float("nan")
    out["br_year"] = pd.to_numeric(as_text(rows[cols["year"]]), errors="coerce").values if cols["year"] else year
    out["companies"] = which
    for c in cols["ids"]:
        out["id_" + norm_col(c)] = as_id(rows[c], norm_col(c)).values
    if YEARS:
        if out["br_year"].isna().all():
            # no year in the name, the folder or the columns, so the rows cannot be filtered by year
            return out
        out = out[out["br_year"].isin(YEARS)]
    return out


def scan_file(path, year, blocks):
    started = time.time()
    name = os.path.basename(path)
    needed = needed_columns(peek_columns(path) or [])
    is_text = data_ext(path) in TEXT_EXTS
    for plain_quotes in ((False, True) if is_text else (False,)):
        parts, counts = [], new_counts()
        rows_read, rows_kept, status, cols = 0, 0, "ok", None
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                for chunk in read_chunks(path, needed, plain_quotes):
                    if cols is None:
                        cols = role_columns(chunk.columns)
                        if cols["name"] is None:
                            status = "skipped, no company name column"
                            heads = [str(c) for c in chunk.columns]
                            # only show the column names when they look like variable names, a file with no header row
                            # would otherwise print its first register record
                            if all(re.match(r"^[A-Za-z_][A-Za-z0-9_]{0,31}$", c) for c in heads):
                                log(f"skipped {name}: no company name column among {heads[:15]}")
                            else:
                                log(f"skipped {name}: no company name column among its {len(heads)} columns, it may have no header row")
                            break
                        if cols["guessed"]:
                            log(f"no listed name column in {name}, using {cols['name']!r}. check it, or add it to NAME_COLS")
                        shown = {r: cols[r] for r in ("name", "name2", "city", "state", "zip", "naics", "emp", "year", "ids")}
                        log(f"reading {name} (year {year}) with columns {shown}")
                        if YEARS and year is None and not cols["year"]:
                            log(f"  note: {name} has no year in its name, folder or columns, so YEARS cannot filter it and all its rows are used")
                        if cols["year"] and year:
                            in_file = pd.to_numeric(as_text(chunk[cols["year"]]), errors="coerce").dropna()
                            if len(in_file) and int(in_file.mode().iloc[0]) != year:
                                log(f"  note: the year column of {name} disagrees with the year in its name, the column is used")
                    if MAX_ROWS_PER_FILE and rows_read + len(chunk) > MAX_ROWS_PER_FILE:
                        chunk = chunk.iloc[:MAX_ROWS_PER_FILE - rows_read]
                    rows_read += len(chunk)
                    part = scan_chunk(chunk, cols, path, year, blocks, counts)
                    if part is not None and len(part):
                        parts.append(part)
                        rows_kept += len(part)
                    if MAX_ROWS_PER_FILE and rows_read >= MAX_ROWS_PER_FILE:
                        break
            break
        except Exception as e:
            # the message is not logged, since a parser error can quote the register value it choked on
            status = f"stopped after {rows_read:,} rows ({type(e).__name__})"
            if SHOW_ERROR_DETAILS:
                log(f"could not read all of {name} ({type(e).__name__}: {e})")
            else:
                log(f"could not read all of {name} ({type(e).__name__}). set SHOW_ERROR_DETAILS = True at the top to see why")
            if is_text and not plain_quotes and "EOF inside string" in str(e):
                log("  reading it again with quote characters treated as plain text")
                continue
            break
    minutes = (time.time() - started) / 60
    log(f"  {name}: {rows_read:,} rows read, {rows_kept:,} kept as possible matches", screen=False)
    log(f"  finished {name} in {minutes:.1f} min ({status})")
    rows = pd.concat(parts, ignore_index=True) if parts else pd.DataFrame()
    report = dict(file=path, year=year, rows_read=rows_read, rows_kept=rows_kept, status=status,
                  minutes=round(minutes, 1), from_checkpoint=False)
    return rows, counts, report


def run_signature(companies):
    # a checkpoint is used only by this exact program file with the same company list, so any edit to the file
    # or a new workbook starts the reading afresh
    try:
        with open(os.path.abspath(__file__), "rb") as fh:
            program = fh.read()
    except (NameError, OSError):
        program = b""
    listing = repr([(c["company_id"], c["variants"], c["acronyms"], c["state"], c["city_clean"]) for c in companies])
    return hashlib.sha256(program + listing.encode("utf-8")).hexdigest()


def checkpoint_file(folder, path):
    tag = hashlib.sha256(os.path.abspath(path).encode("utf-8")).hexdigest()[:10]
    return os.path.join(folder, "kept_" + re.sub(r"[^A-Za-z0-9]+", "_", os.path.basename(path)) + "_" + tag + ".pkl")


def file_stamp(path, signature):
    return (os.path.abspath(path), os.path.getsize(path), os.path.getmtime(path), signature)


def load_checkpoint(folder, path, signature):
    target = checkpoint_file(folder, path)
    if not (RESUME and os.path.exists(target)):
        return None
    try:
        with open(target, "rb") as fh:
            saved = pickle.load(fh)
    except Exception:
        return None
    if saved.get("stamp") != file_stamp(path, signature):
        return None
    return saved


def save_checkpoint(folder, path, signature, rows, counts, report):
    target = checkpoint_file(folder, path)
    try:
        os.makedirs(folder, exist_ok=True)
        with open(target + ".part", "wb") as fh:
            pickle.dump(dict(stamp=file_stamp(path, signature), rows=rows, counts=counts, report=report), fh, protocol=4)
        os.replace(target + ".part", target)
    except Exception as e:
        log(f"could not save a checkpoint for {os.path.basename(path)} ({type(e).__name__}), a rerun will read it again")


def scan_register(paths, blocks, checkpoint_folder, signature):
    kept, reports, counts = [], [], new_counts()
    for path in paths:
        year = year_from_path(path)
        if YEARS and year is not None and year not in YEARS:
            log(f"skipped {os.path.basename(path)}: year {year} is not in YEARS")
            continue
        saved = load_checkpoint(checkpoint_folder, path, signature)
        if saved is not None:
            rows, file_counts, report = saved["rows"], saved["counts"], dict(saved["report"], from_checkpoint=True)
            log(f"took the rows kept from {os.path.basename(path)} in an earlier run (delete the checkpoints folder to reread)")
        else:
            rows, file_counts, report = scan_file(path, year, blocks)
            if report["status"] == "ok":
                save_checkpoint(checkpoint_folder, path, signature, rows, file_counts, report)
        if len(rows):
            kept.append(rows)
        merge_counts(counts, file_counts)
        reports.append(report)
    kept = pd.concat(kept, ignore_index=True) if kept else pd.DataFrame()
    return kept, counts, pd.DataFrame(reports, columns=["file", "year", "rows_read", "rows_kept", "status", "minutes",
                                                        "from_checkpoint"])


def firm_key(r, firm_cols):
    # the first firm level id the row has, so one firm counts once however many offices and years it has
    for c in firm_cols:
        if r[c]:
            return (c, r[c])
    return ("name", r["forms"].split("|")[0], r["br_state"], r["city_clean"])


def score_row(co, r, context):
    names = [n for n in r["forms"].split("|") if n]
    variants, keys_all, common = co["variants"], co["keys"], context["common"]
    s = max(name_score(v, n) for v in variants for n in names)
    exact_on = [v for v in variants if any(v == n or (len(squashed(v)) >= 4 and squashed(v) == squashed(n)) for n in names)]
    exact = bool(exact_on)
    # judged on the name that matched, so a rare alias such as FMR does not make FIDELITY distinctive
    distinctive = any(set(key_words(v)) - common for v in exact_on)
    acronym = any(n in co["acronyms"] for n in names)
    words = set(" ".join(names).split())
    near = set(r["near"].split()) & keys_all
    all_in = any(all_keys_in(v, words) and not set(key_words(v)) <= common for v in variants)
    # every key word there, but one of them off by one letter
    near_all = bool(near) and any(all_keys_in(v, words | near) and not set(key_words(v)) <= common for v in variants)
    # the register name starts with a company word that is rare in the whole register, as RIGETTI & CO does
    # for Rigetti Computing and ARAMCO SERVICES for Saudi Aramco
    rare_anchor = s >= 0.45 and any(n.split()[0] in context["rare_keys"] for n in names)
    # a register name that starts with the whole company name, as LG ELECTRONICS USA does for LG, is a strong hint
    # even when the score is low because the company name is so short
    starts = any(n.startswith(v + " ") for v in variants for n in names)
    # the same, counted in the company city even when the word is common nationally, if few names there carry it
    starts_here = any(n.startswith(v + " ") and set(key_words(v)) & context["rare_here"] for v in variants for n in names)
    same_state = bool(co["state"]) and r["br_state"] == co["state"]
    away = other_state(co["state"], r["br_state"])
    same_city = bool(co["city_clean"]) and r["city_clean"] == co["city_clean"] and not away
    # the same name in another city or state counts as tier 1 or 2 only when the name is distinctive
    if exact and same_state and (same_city or distinctive):
        tier = TIERS[0]
    elif exact and distinctive and not same_state:
        tier = TIERS[1]
    elif (all_in or starts_here) and same_city and (s >= 0.6 or starts):
        tier = TIERS[2]
    elif acronym and same_city:
        tier = TIERS[2]
    elif (exact or (s >= 0.85 and not away) or (all_in and same_state and (s >= 0.7 or starts))
          or (near_all and same_city) or (acronym and same_state) or (rare_anchor and same_city)):
        tier = TIERS[3]
    else:
        return None
    total = s + (0.05 if same_state else 0) + (0.05 if same_city else 0) - (0.15 if away else 0)
    in_years = bool(co["active_years"]) and pd.notna(r["br_year"]) and int(r["br_year"]) in co["active_years"]
    return dict(tier=tier, s=s, total=total, same_state=same_state, same_city=same_city, in_years=in_years)


def score_companies(companies, kept, counts):
    id_cols = [c for c in kept.columns if c.startswith("id_")]
    columns = ["company_id", "company_name", "company_city", "company_state", "ai_papers", "rank", "tier", "name_score",
               "total_score", "same_state", "same_city", "in_active_years", "distinctive", "firms_in_tier", "margin",
               "br_name", "br_name2", "br_city", "br_state"] + (["br_zip"] if KEEP_ZIP_AND_EMPLOYMENT else []) + \
              ["br_naics"] + (["br_emp"] if KEEP_ZIP_AND_EMPLOYMENT else []) + ["br_years_seen", "br_file"] + id_cols
    if kept.empty:
        return pd.DataFrame(columns=columns)
    # words that many different register names share, like COMPUTER or FIDELITY, cannot carry a match on their own
    common = {w for w, names in counts["names"].items() if len(names) > COMMON_WORD_FIRMS}
    kept["city_clean"] = kept["br_city"].map(clean_city)
    for c in id_cols:
        kept[c] = kept[c].fillna("")
    # establishment ids such as CFN would split one firm into its offices, so only firm level ids group rows
    firm_cols = [c for c in ("id_ALPHA", "id_FIRMID", "id_EIN") if c in id_cols]
    pool = defaultdict(list)
    for i, ks in enumerate(kept["companies"]):
        for k in ks:
            pool[k].append(i)
    records = kept.to_dict("records")
    rows = []
    for k, co in enumerate(companies):
        keys_all = co["keys"]
        context = dict(common=common,
                       # a name is distinctive when one of its key words is rare in the register. only then is the
                       # same name in another city or state likely to be the same firm
                       distinctive=bool(keys_all - common),
                       rare_keys={w for w in keys_all if len(w) >= 5 and w not in common},
                       rare_here={w for w in keys_all if len(counts["cities"].get((w, co["city_clean"]), ())) <= 3})
        scored = []
        for i in pool.get(k, ()):
            result = score_row(co, records[i], context)
            if result is not None:
                scored.append(((result["tier"], -result["total"], -int(result["in_years"]), i), result))
        # one line per register firm, so the same firm in ten years does not crowd out the others
        best_by_firm = {}
        for order, result in sorted(scored, key=lambda x: x[0]):
            r = records[order[3]]
            key = firm_key(r, firm_cols)
            if key not in best_by_firm:
                best_by_firm[key] = (order, result, [])
            best_by_firm[key][2].append(r["br_year"])
        firms = sorted(best_by_firm.values(), key=lambda x: x[0][:3])
        if not firms:
            continue
        top_tier = firms[0][1]["tier"]
        firms_in_tier = sum(1 for f in firms if f[1]["tier"] == top_tier)
        margin = round(firms[0][1]["total"] - firms[1][1]["total"], 4) if len(firms) > 1 else float("nan")
        for rank, (order, result, years) in enumerate(firms[:TOP_PER_COMPANY], 1):
            r = records[order[3]]
            seen = sorted({int(y) for y in years if pd.notna(y)})
            row = dict(company_id=co["company_id"], company_name=co["company_name"], company_city=co["city"],
                       company_state=co["state"], ai_papers=co["ai_papers"], rank=rank, tier=result["tier"],
                       name_score=round(result["s"], 4), total_score=round(result["total"], 4),
                       same_state=result["same_state"], same_city=result["same_city"], in_active_years=result["in_years"],
                       distinctive=context["distinctive"], firms_in_tier=firms_in_tier, margin=margin,
                       br_name=r["br_name"], br_name2=r["br_name2"], br_city=r["br_city"], br_state=r["br_state"],
                       br_naics=r["br_naics"], br_years_seen=",".join(map(str, seen)), br_file=r["br_file"])
            if KEEP_ZIP_AND_EMPLOYMENT:
                row.update(br_zip=r["br_zip"], br_emp=r["br_emp"])
            row.update({c: r[c] for c in id_cols})
            rows.append(row)
        if (k + 1) % 200 == 0:
            log(f"  scored {k + 1} of {len(companies)} companies")
    return pd.DataFrame(rows, columns=columns)


def census_round(n):
    # the rounding table commonly used for unweighted counts in research data center output. the current rule
    # has to be confirmed with the administrator before anything is requested for release
    n = int(round(n))
    if n < 15:
        return "<15"
    if n < 100:
        step = 10
    elif n < 1000:
        step = 50
    elif n < 10_000:
        step = 100
    elif n < 100_000:
        step = 500
    elif n < 1_000_000:
        step = 1000
    else:
        step = 10 ** (len(str(n)) - 4)
    return int(n / step + 0.5) * step


REVIEW_README = """README for the disclosure reviewer

What this is
Counts from a name match between a public list of companies and Census Business Register records. The list is
OpenAlex institutions (the workbook Census candidates by year), which is public. The match was made inside the
research data center by match_candidates_to_br.py.

What is in this folder
counts_for_review.csv and this file, nothing else. The unit is a company on the public list. A company counts once,
in the tier of its best register match. There are no register names, ids, places, industries, employment figures,
row counts, file paths or lists of companies. The count of unmatched companies is left out because it equals the
list size minus the matched count.

Rounding
Every count is rounded with the table commonly used for unweighted counts in research data center output: to the
nearest 10 below 100, the nearest 50 below 1,000, the nearest 100 below 10,000, the nearest 500 below 100,000, the
nearest 1,000 below 1,000,000, and to four significant digits above that. Counts under 15 are shown as <15. This
rule must be confirmed with the research data center administrator before release.

Tiers
1 exact name in the same state. 2 exact name in another state. 3 all company words in the same city.
4 possible match, to be checked by hand.
"""


def write_outputs(base, stamp, private_dir, companies, results, files, started):
    best = results[results["rank"] == 1]
    matched = set(best["company_id"])
    unmatched = pd.DataFrame([dict(company_id=c["company_id"], company_name=c["company_name"], city=c["city"],
                                   state=c["state"], ai_papers=c["ai_papers"], name_variants=" | ".join(c["variants"]))
                              for c in companies if c["company_id"] not in matched],
                             columns=["company_id", "company_name", "city", "state", "ai_papers", "name_variants"])
    tier_counts = best["tier"].value_counts()
    counts = [("companies in the list", len(companies)), ("companies with a match in any tier", len(best))]
    counts += [("best match in tier " + t, int(tier_counts.get(t, 0))) for t in TIERS]
    summary = counts + [("companies with no match", len(unmatched)),
                        ("ai papers of matched companies", round(float(best["ai_papers"].sum()), 2)),
                        ("ai papers of all companies", round(sum(c["ai_papers"] for c in companies), 2)),
                        ("register files read", len(files)),
                        ("register rows read", int(files["rows_read"].sum()) if len(files) else 0),
                        ("minutes", round((time.time() - started) / 60, 1))]
    if SEARCH_STOPPED_EARLY:
        summary.append(("search incomplete, it stopped at the time limit", "yes"))
    summary = pd.DataFrame(summary, columns=["item", "value"], dtype=object)

    # every table with a register name, id, place, industry, size or file path stays in the confidential folder.
    # csv first, so a failed excel write loses nothing
    tables = [("summary", "Summary", summary), ("best_match", "Best Match", best), ("top_candidates", "Top Candidates", results),
              ("no_match", "No Match", unmatched), ("files_read", "Files Read", files)]
    for name, _, table in tables:
        table.to_csv(os.path.join(private_dir, name + ".csv"), index=False, encoding="utf-8-sig")
    try:
        with pd.ExcelWriter(os.path.join(private_dir, "matches.xlsx")) as writer:
            for _, sheet, table in tables:
                table.to_excel(writer, sheet_name=sheet, index=False)
    except Exception as e:
        log(f"matches.xlsx not written ({type(e).__name__}), the csv files hold the same tables")

    # rounded counts of public list companies only, nothing else leaves for review
    review_dir = os.path.join(base, REVIEW_FOLDER, "run_" + stamp)
    os.makedirs(review_dir, exist_ok=True)
    rounded = pd.DataFrame([(item, census_round(n)) for item, n in counts], columns=["item", "rounded_count"])
    rounded.to_csv(os.path.join(review_dir, "counts_for_review.csv"), index=False)
    with open(os.path.join(review_dir, "README_for_reviewer.txt"), "w", encoding="utf-8") as fh:
        fh.write(REVIEW_README)
    return review_dir, rounded


def output_base():
    # next to the script if that folder can be written to, otherwise the current folder or home
    candidates = [OUTPUT_DIR] if OUTPUT_DIR else [script_dir(), os.getcwd(), os.path.expanduser("~")]
    for base in candidates:
        try:
            os.makedirs(os.path.join(base, PRIVATE_FOLDER), exist_ok=True)
            probe = os.path.join(base, PRIVATE_FOLDER, ".write_test")
            with open(probe, "w") as fh:
                fh.write("ok")
            os.remove(probe)
            return base
        except OSError:
            continue
    stop("no folder to write the results to. set OUTPUT_DIR at the top to a folder you can write to")


def main():
    global LOG_PATH, SEARCH_STOPPED_EARLY
    started = time.time()
    SEARCH_STOPPED_EARLY = False
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    base = output_base()
    private_dir = os.path.join(base, PRIVATE_FOLDER, "run_" + stamp)
    n = 2
    while os.path.exists(private_dir):
        private_dir = os.path.join(base, PRIVATE_FOLDER, f"run_{stamp}_{n}")
        n += 1
    stamp = os.path.basename(private_dir)[len("run_"):]
    os.makedirs(private_dir, exist_ok=True)
    LOG_PATH = os.path.join(private_dir, "run_log.txt")
    log("confidential results and this log go to " + private_dir)

    workbook, registers = find_inputs(base)
    companies = read_companies(workbook)
    log(f"{len(companies)} companies read, {sum(1 for c in companies if c['state'])} with a state")

    blocks = build_blocks(companies)
    checkpoints = os.path.join(base, PRIVATE_FOLDER, "checkpoints")
    kept, counts, files = scan_register(registers, blocks, checkpoints, run_signature(companies))
    if not len(files) or files["rows_read"].sum() == 0:
        files.to_csv(os.path.join(private_dir, "files_read.csv"), index=False, encoding="utf-8-sig")
        stop("no register rows could be read. files_read.csv in " + private_dir + " says what happened to each file")
    if kept.empty:
        log("WARNING no register row shares a word with any company. check the register files and their name columns")
    log(f"{len(kept):,} register rows kept for scoring", screen=False)

    results = score_companies(companies, kept, counts)
    del kept
    review_dir, rounded = write_outputs(base, stamp, private_dir, companies, results, files, started)

    for _, r in rounded.iterrows():
        log(f"{r['item']}: {r['rounded_count']} (rounded)")
    if SEARCH_STOPPED_EARLY:
        log("WARNING the file search hit its time limit, so some register years may be missing")
    log(f"done in {(time.time() - started) / 60:.1f} min")
    log("confidential match tables: " + private_dir)
    log("rounded counts for disclosure review: " + review_dir)


def process_name(pid):
    import ctypes
    from ctypes import wintypes
    kernel32 = ctypes.windll.kernel32
    handle = kernel32.OpenProcess(0x1000, False, pid)    # query limited information
    if not handle:
        return ""
    try:
        size = wintypes.DWORD(260)
        buffer = ctypes.create_unicode_buffer(260)
        if kernel32.QueryFullProcessImageNameW(handle, 0, buffer, ctypes.byref(size)):
            return os.path.basename(buffer.value).lower()
        return ""
    finally:
        kernel32.CloseHandle(handle)


def opened_by_double_click():
    # a console made just for this run holds only python and maybe the py launcher. a terminal also holds its
    # shell, and spyder has no console at all
    if os.name != "nt" or sys.stdin is None or not sys.stdin.isatty():
        return False
    try:
        import ctypes
        from ctypes import wintypes
        ids = (wintypes.DWORD * 32)()
        count = ctypes.windll.kernel32.GetConsoleProcessList(ids, 32)
        if count == 0 or count > 32:
            return False
        others = [pid for pid in ids[:count] if pid != os.getpid()]
        return all(process_name(pid) in ("py.exe", "pyw.exe", "python.exe", "pythonw.exe") for pid in others)
    except Exception:
        return False


def where_it_failed(error):
    here = os.path.abspath(__file__) if "__file__" in globals() else ""
    frames = [f for f in traceback.extract_tb(error.__traceback__) if os.path.abspath(f.filename) == here]
    return f" at line {frames[-1].lineno} in {frames[-1].name}" if frames else ""


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        log("stopped by hand")
        raise
    except Exception as error:
        # only the kind of error and where, since the message can quote a register value
        log(f"the run stopped with {type(error).__name__}{where_it_failed(error)}. set SHOW_ERROR_DETAILS = True at the "
            "top and run again to see the full message")
        if SHOW_ERROR_DETAILS:
            raise
        sys.exit(1)
    finally:
        if opened_by_double_click():
            try:
                input("press Enter to close this window")
            except EOFError:
                pass
