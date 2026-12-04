# get census firm data for the companies that match_candidates_to_br.py matched to the business register
#
# run it after the matcher, with one click and no arguments, from a terminal, from spyder or idle, or by double click.
# it takes the newest best_match.csv the matcher wrote, keeps the companies in the trusted tiers or marked yes by hand
# in a use column, links them to the longitudinal business database (lbd) through their register ids, and then pulls
# the rows of those firms from the other census datasets of the project: the economic censuses, the annual surveys,
# the firm surveys, and the compustat and patent bridges. it finds the files on its own, reads them in chunks, and
# saves what it took from each file, so a stopped run picks up where it left off. it needs python 3.6 and pandas 1.0
# or newer. openpyxl, pyarrow and pyreadstat are used when they are there and are not required. it uses no internet.
#
# what it writes next to this script
#   firm_data_CONFIDENTIAL_do_not_release   the lbd link, firm by year tables, one extract per dataset, the run log
#                                           and checkpoints. nothing in it may leave without disclosure review
#   firm_data_for_disclosure_review         rounded counts of companies only, with a readme for the reviewer
#   firm_data_paths.txt                     the files it found. edit it to fix a wrong pick, delete it to search again
#
# how a company is linked
#   1. an lbd row whose id equals one of the company's register ids of the same kind (EIN to EIN, establishment id to
#      establishment id, and so on) gives the company's lbd firm, its FIRMID, in that year. a FIRMID made from the
#      register ALPHA (the alpha and 0000) or EIN (0 and the EIN) counts too. only the years the register saw the
#      company count, plus or minus REGISTER_YEAR_WINDOW, and in the years next to them only a FIRMID that was also
#      linked in a register year, since ids move to a buyer and census reuses FIRMIDs
#   2. each linked FIRMID is followed into earlier and later years for as long as it runs without a break of 7 years
#      or more, and keeps its LBDFID when the lbd has one. its rows give the establishment rows and the firm by year
#      table, which flags a FIRMID change, a jump in employment, two FIRMIDs in a year and a FIRMID shared by companies
#   3. a row of another dataset is kept when its LBDNUM, FIRMID, establishment id, EIN or ALPHA belongs to the company
#      in the lbd in the same year, or when its EIN, ALPHA or BRID is the company's register id. a company not found
#      in the lbd is matched on all of its register ids instead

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
import warnings
from collections import Counter, defaultdict


def stop_before_start(msg):
    # used before pandas is there, so a double click on windows keeps its window open long enough to read why
    print(msg)
    if os.name == "nt" and sys.stdin is not None and sys.stdin.isatty():
        try:
            input("press Enter to close this window")
        except EOFError:
            pass
    sys.exit(1)


try:
    import numpy as np
    import pandas as pd
except ImportError:
    stop_before_start("pandas 1.0 or newer is needed and is not installed for " + sys.executable + ". open this file "
                      "in spyder, or run it with the anaconda python")

PANDAS_VERSION = tuple(int(x) for x in re.findall(r"\d+", pd.__version__)[:2])
if PANDAS_VERSION < (1, 0):
    stop_before_start("pandas " + pd.__version__ + " is too old, 1.0 or newer is needed (python " + sys.executable +
                      "). open this file in spyder, or run it with the anaconda python")


MATCH_RUN_DIR = ""                             # a match run folder or its best_match.csv. empty takes the newest run
USE_TIERS = ["1", "2"]                         # match tiers used without a hand check. a use column overrides, see below
DATASET_FILES = {}                             # dataset name to files or folders, as {"LBD": ["/data/lbd"]}. skips its search
DATASETS = ["LBD", "LBDFIRM", "CMF", "CSR", "CRT", "CWT", "CUT", "CFI", "ASM", "MOPS", "SAS", "ARTS", "AWTS", "AIES",
            "ACES", "ABS", "BTOS", "RADS", "CSB", "BDSPF"]   # the datasets to pull. remove any you do not want
SEARCH_ROOTS = []                              # folders to search. empty means the project area, see below
SEARCH_TIME_LIMIT_MIN = 20                     # stop searching after this many minutes
REUSE_FOUND_PATHS = True                       # take the files from firm_data_paths.txt instead of searching again
YEARS = []                                     # empty reads every year, otherwise only these years, as [2017, 2018]
REGISTER_YEAR_WINDOW = 1                       # years around the register years in which register ids link. -1 any year
CHUNK_ROWS = 100_000                           # rows held in memory at a time
MAX_ROWS_PER_FILE = 0                          # 0 reads whole files. 200000 makes a quick trial run
RESUME = True                                  # reuse what an earlier run took from each file. saved after every file
ALSO_MATCH_REGISTER_EIN_ALPHA = True           # also keep rows whose EIN or ALPHA is the company's register id
OUTPUT_DIR = ""                                # empty means next to this script
SHOW_ERROR_DETAILS = False                     # True shows full error messages, which can quote confidential values

# the use column. open best_match.csv, add a column called use, and write yes or no next to a company to keep it or
# drop it whatever its tier. y, 1 and true also mean yes, and n, 0 and false mean no. a blank cell follows USE_TIERS.
# a column whose name starts with use, such as use (yes/no), or is called keep or include works too. save the file as
# csv, since this program does not read the matcher's matches.xlsx
#
# MATCH_RUN_DIR = "search" also looks through the whole machine for a match run when there is none next to this script
#
# the search. the project area is the nearest folder above this script that holds a data folder, the current folder
# and the home folder. the whole machine is searched only when SEARCH_ROOTS is empty and the project area holds no lbd
# file, and only once, since reading another project's files can break the project agreement. every file taken from
# outside the project area is named on screen
#
# REGISTER_YEAR_WINDOW. an EIN or an establishment id moves with a plant or a subsidiary when it is sold, and census
# reuses a FIRMID after a long break, so register ids link a company to an lbd firm only in the years the register saw
# the company (br_years_seen), plus or minus this many years for census year timing. the firm found is then followed
# into earlier and later years for as long as its FIRMID runs. -1 links in every year
#
# LEHD is not pulled. its worker files are keyed by person and state employer ids (PIK and SEIN), not by the firm and
# establishment ids used here, and each state has to approve its use, so it needs a program of its own. QFR (the
# quarterly financial report) and AUX (the census of auxiliary establishments, which covers headquarters and research
# labs) are known by name but are pulled only when added to DATASETS, since the project approval may not cover them
#
# ALSO_MATCH_REGISTER_EIN_ALPHA is there for surveys keyed by employer, such as BTOS and ACES, which may carry an EIN
# and no FIRMID. EIN and ALPHA are firm ids that change little from year to year, so they are matched in any year

# numbers summed by company and year from each dataset extract. each entry is a label and the column names that may
# hold it. the first one present wins, and only whole names count (case, spaces and underscores do not matter), so
# RD never matches RDS. these names are guesses, so check them against each file's documentation. the run log lists,
# for each dataset, the names it lacked and its number columns. values are summed as stored, so units are not
# converted (census dollar items are usually in thousands of dollars). in manufacturing RCPTOT and TVS are both sales,
# so the two can repeat each other
MEASURES = [
    ("employment", ["EMP", "TOTEMP", "EMPLOYMENT", "TE", "FIRMSIZE_EMP"]),
    ("payroll", ["PAY", "PAYANN", "PAY_ANN", "PAYROLL", "AP", "SW"]),
    ("receipts_or_sales", ["RCPT_TOT", "RCPTOT", "RCPT", "SALES", "REV", "REVENUE", "TOTREV"]),
    ("shipments", ["TVS"]),
    ("value_added", ["VA", "VADD", "VALADD"]),
    ("capital_expenditure", ["CEX", "CAPEX", "TOTCEX", "CEXTOT"]),
    ("rd_spending", ["RD", "RDEXP", "TOTRD", "RD_TOTAL"]),
]
# a dataset name to its own list in the same form, used instead of MEASURES for that dataset, as
# {"RADS": [("rd_spending", ["TOTAL_RD"])]}
MEASURES_BY_DATASET = {}

# end of the settings. a checkpoint is tied to the code below this line and to the settings that change what a file
# read keeps, so other edits above it keep the checkpoints

SETTINGS_END = "# end of the settings."

# how each dataset is recognised. a file counts when one of these words is a whole word of its name or of one of
# its three nearest folders, with the extension removed, so cmf2017.csv and econ/cmf/2017/data.dta are both CMF.
# a phrase must appear in that order. when a name holds the words of two datasets, the lbd loses, then the word
# that comes first wins, so csb_lbd_crosswalk.csv is CSB and lbd_firm2017.csv is LBDFIRM. every file found is then
# opened and kept only if its header holds an id
DATASET_WORDS = {
    "LBD": ["lbd", "longitudinal business database"],
    "LBDFIRM": ["lbdfirm", "lbd firm", "lbd firms"],
    "CMF": ["cmf", "census of manufactures"],
    "CSR": ["csr", "census of services"],
    "CRT": ["crt", "census of retail trade"],
    "CWT": ["cwt", "cwh", "census of wholesale trade"],
    "CUT": ["cut", "census of transportation"],
    "CFI": ["cfi", "census of finance"],
    "ASM": ["asm", "annual survey of manufactures"],
    "MOPS": ["mops", "management and organizational practices"],
    "SAS": ["sas", "services annual survey", "service annual survey"],
    "ARTS": ["arts", "annual retail trade survey"],
    "AWTS": ["awts", "annual wholesale trade survey"],
    "AIES": ["aies", "annual integrated economic survey"],
    "ACES": ["aces", "annual capital expenditures survey"],
    "ABS": ["abs", "annual business survey"],
    "BTOS": ["btos", "business trends and outlook survey", "sbps", "small business pulse survey"],
    "RADS": ["rads", "rad", "brdis", "berd", "brds", "sird", "research and development survey"],
    "CSB": ["csb", "compustat ssel", "compustat bridge"],
    "BDSPF": ["bdspf", "bds pf", "bds patent"],
    "QFR": ["qfr", "quarterly financial report"],
    "AUX": ["aux", "auxiliary establishments"],
}
# sas is also the statistics program, so a folder called sas or sas_work holds programs. the word counts in a file
# name unless another dataset's word is there too, and in a folder name only when that folder name also holds a year
WEAK_WORDS = {"sas"}
# bridges, where a year in the path is a delivery date. their rows get a year only from a year column
YEARLESS_DATASETS = {"CSB", "BDSPF"}
# datasets with one row per establishment and year, where a plant held by two files is counted once
ESTABLISHMENT_DATASETS = {"CMF", "CSR", "CRT", "CWT", "CUT", "CFI", "ASM", "MOPS"}
# files such as cmf_tfp2012 or asm_products2017 hold several rows per plant or derived numbers, so their rows go to the
# extract and are not summed into the measures
DETAIL_WORDS = {"tfp", "product", "products", "prod", "material", "materials", "trailer", "trailers"}

# the firm and establishment ids, with the column names they go by. ESTAB is the census establishment id: CFN before
# 2002 and EMPUNIT_ID from 2002, called ESTABID in the lbd and SURVU_ID in some surveys. the first name present is the
# main column of a file, other names of the same id are tried too
KEY_TYPES = ["LBDNUM", "FIRMID", "ESTAB", "EIN", "ALPHA", "BRID"]
KEY_COLS = {"LBDNUM": ["LBDNUM", "LBD_NUM"], "FIRMID": ["FIRMID", "FIRM_ID", "FIRMID_BR"],
            "ESTAB": ["ESTABID", "ESTAB_ID", "CFN", "EMPUNIT_ID", "EMPUNIT_ID_CHAR", "SURVU_ID"],
            "EIN": ["EIN"], "ALPHA": ["ALPHA"], "BRID": ["BRID", "BR_ID"]}
# ids from before a reorganisation, tried after the main columns and never taken as ids a firm holds now
SECOND_CHANCE_COLS = {"ESTAB": ["ESTABID_RORG", "CFN_RORG"], "EIN": ["EIN_RORG"], "FIRMID": ["FIRMID_RORG"],
                      "ALPHA": ["OALPHA"]}
# the id columns of best_match.csv by kind. ID is the register establishment id (CFN before 2002, EMPUNIT_ID after)
REGISTER_ID_TYPES = {"ALPHA": "ALPHA", "EIN": "EIN", "CFN": "ESTAB", "ESTABID": "ESTAB", "EMPUNITID": "ESTAB",
                     "ID": "ESTAB", "FIRMID": "FIRMID", "LBDNUM": "LBDNUM", "BRID": "BRID"}
# a register ALPHA and EIN also give the FIRMID census builds from them, which pass 1 looks for in the lbd
DERIVED_TYPES = ["FIRMID from ALPHA", "FIRMID from EIN"]
LINK_ORDER = KEY_TYPES + DERIVED_TYPES
LBDFID_COLS = ["LBDFID", "LBD_FID"]
# reference year names come first, since a survey year can be a year after the year its numbers are for
YEAR_COLS = ["REFYR", "REF_YEAR", "REFERENCE_YEAR", "YEAR", "YR", "CENSUS_YEAR", "DATA_YEAR", "SURVEY_YEAR", "SURVYEAR"]
# the patent firm data places a firm by the patent grant year
DATASET_YEAR_COLS = {"BDSPF": ["GRANT_YEAR", "GYEAR", "GRANTYEAR"] + YEAR_COLS +
                     ["APP_YEAR", "APPYEAR", "APPLICATION_YEAR", "FILING_YEAR"]}
EMP_COLS = ["EMP", "TOTEMP", "EMPLOYMENT", "TE"]
PAY_COLS = ["PAY", "PAYANN", "PAY_ANN", "PAYROLL", "AP"]
NAICS_COLS = ["FK_NAICS", "BDS_NAICS", "LBD_NAICS", "NAICS", "NAICS6", "BEST_NAICS", "PNAICS", "NAICS_CODE", "NAICS22",
              "NAICS17", "NAICS12", "NAICS07", "NAICS02"]
STATE_COLS = ["ST", "STATE", "FIPSST", "FIPS_STATE", "STATE_FIPS", "STFIPS", "PSTATE", "PHYS_STATE"]
# state codes the lbd uses for no valid state
BAD_STATES = {"AA", "XX", "YY", "ZZ"}
FIRSTYEAR_COLS = ["FIRSTYEAR", "FIRST_YEAR", "FIRSTYR", "FIRSTYEAR_EMP", "FIRSTYEAR_PAY", "BIRTHYEAR", "BIRTH_YEAR",
                  "BYEAR"]
# firm level first year and age on the lbdfirm files, computed the way the business dynamics statistics do
FIRM_FIRSTYEAR_COLS = ["FIRM_INITIALYEAR_EMP", "FIRM_FIRSTYEAR_EMP", "FIRM_INITIALYEAR", "FIRM_FIRSTYEAR"]
FIRM_AGE_COLS = ["FIRMAGE_EMP", "FIRMAGE", "FIRM_AGE"]
# a FIRMID missing this many years in a row or more may belong to another firm when it comes back
FIRMID_GAP_YEARS = 7
# employment this many times above or below the median of the directly linked years is flagged
JUMP_FACTOR = 10
# industries where most firms report research and development, to judge how many linked companies the r and d
# surveys found
RD_NAICS = ("3254", "3341", "3342", "3344", "3345", "3364", "5112", "5182", "5415", "5417")

# what the results are called, next to this script
PRIVATE_FOLDER = "firm_data_CONFIDENTIAL_do_not_release"
REVIEW_FOLDER = "firm_data_for_disclosure_review"
PATHS_FILE = "firm_data_paths.txt"
MATCH_FOLDER = "census_match_CONFIDENTIAL_do_not_release"
MATCH_REVIEW_FOLDER = "census_match_for_disclosure_review"
# result folders of this program and of the matcher hold ids too, so the dataset search never looks inside them
NEVER_SEARCH = {PRIVATE_FOLDER.lower(), REVIEW_FOLDER.lower(), MATCH_FOLDER.lower(), MATCH_REVIEW_FOLDER.lower()}

# the columns the matcher writes into best_match.csv, besides its id_ columns
MATCHER_COLUMNS = ["company_id", "company_name", "company_city", "company_state", "ai_papers", "rank", "tier",
                   "name_score", "total_score", "same_state", "same_city", "in_active_years", "distinctive",
                   "firms_in_tier", "margin", "br_name", "br_name2", "br_city", "br_state", "br_zip", "br_naics",
                   "br_emp", "br_years_seen", "br_file"]

# columns this program adds in front of every extract row
TAGS = ["company_id", "matched_on", "row_year", "link_year", "source_file"]
STEP_NAMES = {"link": "pass 1, lbd link", "lbd": "pass 2, lbd rows of the linked firms", "data": "rows of the linked firms"}

YES = {"yes", "y", "1", "true"}
NO = {"no", "n", "0", "false"}
MISSING_IDS = {"", "NAN", "NONE", "NULL", "NA", "N/A", "<NA>", "NAT", ".", "?", "MISSING", "UNKNOWN"}
NINES = re.compile(r"^9{9,}$")
SCIENTIFIC = re.compile(r"^(\d+)(?:\.(\d*))?E\+?(\d+)$")
CONTROL_CHARS = r"[\x00-\x08\x0b\x0c\x0e-\x1f]"
EXCEL_ROWS = 1_000_000

LOG_PATH = ""
EARLY_LOG = []
SEARCH_STOPPED_EARLY = False
YEARS_WANTED = set()
# ids that could not be trusted, reported once per file, and other counts for the end of the run
ODD_IDS = {"float32": [], "inexact": 0}
COUNTS = Counter()
OUTSIDE = set()


def log(msg, screen=True):
    line = datetime.datetime.now().strftime("%H:%M:%S") + "  " + msg
    # counts taken from the data go to the log file only. the screen gets rounded counts at the end, as in the matcher
    if screen:
        try:
            print(line, flush=True)
        except UnicodeEncodeError:
            # a console that takes plain ascii only, as python 3.6 on linux with no language set
            print(line.encode("ascii", "backslashreplace").decode("ascii"), flush=True)
    if LOG_PATH:
        # written line by line, so a crash or a killed job still leaves the log behind
        with open(LOG_PATH, "a", encoding="utf-8", errors="backslashreplace") as fh:
            fh.write(line + "\n")
    else:
        # lines from before the run folder exists go into the log once it does
        EARLY_LOG.append(line)


def start_log(path):
    global LOG_PATH
    LOG_PATH = path
    with open(LOG_PATH, "a", encoding="utf-8", errors="backslashreplace") as fh:
        fh.write("".join(line + "\n" for line in EARLY_LOG))
    del EARLY_LOG[:]


def stop(msg):
    log(msg)
    sys.exit(1)


def script_dir():
    try:
        return os.path.dirname(os.path.abspath(__file__))
    except NameError:
        # pasted into a notebook cell, where there is no file
        return os.getcwd()


def shown(path):
    # a file name that is not valid utf-8 comes back from linux with stand in characters, which no csv can hold
    return str(path).encode("utf-8", "surrogateescape").decode("utf-8", "replace")


def norm_col(name):
    # drops a byte order mark, spaces and underscores, so Firm Id and FIRM_ID meet
    return re.sub(r"[^A-Z0-9]", "", str(name).upper())


def tidy_col(name):
    # the column name kept in the extracts. upper case with outer spaces gone, so firmid in one year and FIRMID in
    # another land in the same column
    return " ".join(re.sub(r"[^A-Z0-9_ ]", "", str(name).upper()).split())


def tidy_names(columns):
    names, seen = [], {}
    for i, c in enumerate(columns):
        name = tidy_col(c) or "COLUMN_" + str(i + 1)
        seen[name] = seen.get(name, 0) + 1
        names.append(name if seen[name] == 1 else name + "_" + str(seen[name]))
    return names


def pick(columns, wanted):
    by_norm = {}
    for c in columns:
        by_norm.setdefault(norm_col(c), c)
    for w in wanted:
        if norm_col(w) in by_norm:
            return by_norm[norm_col(w)]
    return None


def key_columns(columns, second=True):
    # each id kind a file holds, with its columns: the main one first, then other names of the same id, then the
    # second chance columns
    found = {}
    for t in KEY_TYPES:
        names = KEY_COLS[t] + (SECOND_CHANCE_COLS.get(t, []) if second else [])
        cols = []
        for name in names:
            col = pick(columns, [name])
            if col is not None and col not in cols:
                cols.append(col)
        if cols:
            found[t] = cols
    return found


def establishment_column(columns):
    main = key_columns(columns, second=False)
    for t in ("LBDNUM", "ESTAB"):
        if t in main:
            return main[t][0]
    return None


def register_id_type(name):
    n = norm_col(name)
    if n in REGISTER_ID_TYPES:
        return REGISTER_ID_TYPES[n]
    for t, names in KEY_COLS.items():
        if n in {norm_col(x) for x in names}:
            return t
    return None


def cell_text(value):
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return ""
    text = str(value).strip()
    # older pandas can turn a blank cell into the text nan when every cell is read as text
    return "" if text == "nan" else text


def as_text(col):
    if str(col.dtype) == "category":
        col = col.astype(object)
    # sas files often come back as bytes
    if col.dtype == object and col.notna().any() and isinstance(col.dropna().iloc[0], bytes):
        col = col.map(lambda b: b.decode("latin-1", "ignore") if isinstance(b, bytes) else b)
    col = col.fillna("").astype(str)
    if len(col) and col.str.contains(CONTROL_CHARS, regex=True).any():
        col = col.str.replace(CONTROL_CHARS, " ", regex=True)
    return col


def code_text(col):
    # an industry or other code as written, but a code stored as a number loses its .0 and keeps its digits
    if pd.api.types.is_numeric_dtype(col) and not pd.api.types.is_bool_dtype(col):
        num = pd.to_numeric(col, errors="coerce").astype("float64")
        values = num.values
        out = np.full(len(values), "", dtype=object)
        finite = np.isfinite(values)
        whole = finite & (np.floor(np.where(finite, values, 0)) == np.where(finite, values, 0.5))
        if whole.any():
            out[whole] = values[whole].astype("int64").astype(str)
        if (finite & ~whole).any():
            out[finite & ~whole] = num[finite & ~whole].astype(str).values
        return pd.Series(out, index=col.index)
    return as_text(col).str.strip()


def from_scientific(text):
    # 1.23457E+11 is excel's short form of a 12 digit id and has lost digits, so it is no id at all and gives None.
    # a form that holds every digit, such as 1.23456789012E+11, gives the id back
    m = SCIENTIFIC.match(text)
    whole, frac, power = m.group(1), m.group(2) or "", int(m.group(3))
    if len(frac) < power:
        return None
    if frac[power:].strip("0"):
        return text    # not a whole number, so it matches nothing
    return whole + frac[:power]


def scientific_or_blank(text):
    value = from_scientific(text)
    if value is None:
        ODD_IDS["inexact"] += 1
        return ""
    return value


def canon_id(value):
    # one form for an id however it was stored. 012345678, 12345678, 12345678.0, 12-345678 and " 12345678 " all become
    # 12345678. empty, zero, negative and placeholder ids such as 999999999 become empty, and an empty id never matches
    if value is None:
        return ""
    if isinstance(value, bytes):
        value = value.decode("latin-1", "ignore")
    if isinstance(value, float):
        if not math.isfinite(value):
            return ""
        if value == int(value):
            value = int(value)
    # spaces and quote marks go, since a file read with quotes as plain text keeps them. so does the hyphen of an EIN
    text = re.sub(r"[\s\"']+", "", str(value)).upper()
    if text.startswith("-"):
        return ""
    text = re.sub(r"\.0+$", "", text.replace("-", ""))
    if SCIENTIFIC.match(text):
        text = scientific_or_blank(text)
    text = text.lstrip("0")
    if text in MISSING_IDS or NINES.match(text):
        return ""
    return text


def too_big_for_float32(col):
    values = col.values.astype("float64")
    finite = values[np.isfinite(values)]
    return bool(len(finite)) and float(np.max(np.abs(finite))) > 2 ** 24


def canon_ids(col):
    # canon_id for a whole column at once, which is much faster on millions of rows
    if str(col.dtype) == "category":
        col = col.astype(object)
    if str(col.dtype) == "float32" and too_big_for_float32(col):
        # a 4 byte float holds 7 digits, so a 9 digit EIN comes back as another number. the column is not used
        ODD_IDS["float32"].append(str(col.name))
        return pd.Series("", index=col.index, dtype=object)
    numeric = pd.api.types.is_numeric_dtype(col) and not pd.api.types.is_bool_dtype(col)
    if numeric and pd.api.types.is_integer_dtype(col) and not col.isna().any():
        text = col.astype("int64").astype(str)
    elif numeric:
        num = pd.to_numeric(col, errors="coerce").astype("float64")
        values = num.values
        finite = np.isfinite(values)
        whole = finite & (np.floor(np.where(finite, values, 0)) == np.where(finite, values, 0.5))
        text = pd.Series("", index=col.index, dtype=object)
        if whole.any():
            text[whole] = values[whole].astype("int64").astype(str)
        if (finite & ~whole).any():
            text[finite & ~whole] = num[finite & ~whole].astype(str)
    else:
        text = as_text(col)
    text = text.astype(str).str.replace(r"[\s\"']+", "", regex=True).str.upper()
    negative = text.str.startswith("-")
    text = text.str.replace("-", "", regex=False).str.replace(r"\.0+$", "", regex=True)
    sci = text.str.match(SCIENTIFIC.pattern)
    if sci.any():
        text[sci] = text[sci].map(scientific_or_blank)
    text = text.str.lstrip("0")
    bad = negative | text.isin(MISSING_IDS) | text.str.match(r"^9{9,}$")
    return text.where(~bad, "")


def report_odd_ids(where):
    if ODD_IDS["float32"]:
        names = ", ".join(sorted(set(ODD_IDS["float32"])))
        log(f"WARNING {where}: id column {names} is stored as a 4 byte float, which cannot hold ids over 16,777,216 "
            "exactly, so it is not used. save it as a double, a long or text")
        ODD_IDS["float32"] = []
    if ODD_IDS["inexact"]:
        log(f"WARNING {where}: some ids are in a rounded scientific form such as 1.23457E+11, which excel writes and "
            "which has lost digits, so they count as missing. take the ids from the file as it was, not through excel")
        log(f"  {ODD_IDS['inexact']:,} such ids in {where}", screen=False)
        ODD_IDS["inexact"] = 0


def numbers(col):
    # numbers as stored. text that is not a number, such as a suppression flag, becomes missing
    if pd.api.types.is_numeric_dtype(col) and not pd.api.types.is_bool_dtype(col):
        return pd.to_numeric(col, errors="coerce").astype("float64")
    text = as_text(col).str.replace(r"[\s,\"']+", "", regex=True)
    return pd.to_numeric(text, errors="coerce").astype("float64")


def hash_rows(frame):
    return pd.util.hash_pandas_object(frame, index=False).values.astype("uint64")


# system folders, skipped only at the top of a drive or of the home folder, so a project folder called tmp or lib
# is still searched
SKIP_AT_TOP = {"proc", "sys", "dev", "run", "snap", "tmp", "var", "boot", "lib", "lib64", "usr", "bin", "sbin", "etc",
               "opt", "srv", "apps", "net", "afs", "nfs", "misc", "media", "cvmfs", "lost+found", "library",
               "applications", "windows", "program files", "program files (x86)", "programdata", "appdata"}
SKIP_ANYWHERE = {"$recycle.bin", "node_modules", "__pycache__", "anaconda3", "miniconda3", "site-packages"}
TEXT_EXTS = (".csv", ".csv.gz", ".txt", ".txt.gz", ".tsv", ".tsv.gz", ".tab", ".tab.gz", ".psv", ".psv.gz", ".dat",
             ".dat.gz")
# the order decides which copy is kept when the same data comes in two formats
DATA_EXTS = (".sas7bdat", ".dta", ".csv", ".csv.gz", ".parquet") + TEXT_EXTS[2:]
EXT_NAMES = "sas7bdat, dta, parquet, csv, txt, tsv, tab, psv or dat, the text ones also gzipped"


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


def chosen_roots():
    return SEARCH_ROOTS or [p for p in os.environ.get("FIRM_DATA_SEARCH_ROOTS", "").split(os.pathsep) if p]


def search_key():
    if SEARCH_ROOTS:
        return os.pathsep.join(SEARCH_ROOTS)
    return os.environ.get("FIRM_DATA_SEARCH_ROOTS", "") or "project area"


def search_roots(phase):
    # phase 1 is the project area, phase 2 the whole machine. roots set by hand are searched once
    chosen = chosen_roots()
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


def walk_files(roots, deadline, skip, state):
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
                state["stopped"] = True
                log(f"WARNING the search stopped after {SEARCH_TIME_LIMIT_MIN} minutes, so files may be missing. "
                    "set DATASET_FILES or SEARCH_ROOTS at the top")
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
                             and d.lower() not in skip and not (at_top and d.lower() in SKIP_AT_TOP)]
            for f in files:
                yield os.path.join(folder, f)


def data_ext(path):
    low = path.lower()
    for ext in DATA_EXTS:
        if low.endswith(ext):
            return ext
    return ""


def modified(path):
    try:
        return os.path.getmtime(path)
    except OSError:
        return 0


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


def text_signature(path):
    # the size of the text inside the file and a hash of its first megabyte, the same for a csv and its csv.gz copy
    try:
        if path.lower().endswith(".gz"):
            with open(path, "rb") as fh:
                fh.seek(-4, 2)
                size = int.from_bytes(fh.read(4), "little")
            opener = gzip.open
        else:
            size = os.path.getsize(path) % (1 << 32)
            opener = open
        with opener(path, "rb") as fh:
            first = fh.read(1 << 20)
        return (size, hashlib.sha256(first).hexdigest())
    except (OSError, EOFError, ValueError):
        return None


def row_count(path):
    # the number of rows from a typed file's own header, or None when it cannot be had without reading the file
    kind = data_ext(path)
    try:
        if kind == ".parquet":
            import pyarrow.parquet as pq
            return int(pq.ParquetFile(path).metadata.num_rows)
        if kind == ".dta":
            with pd.read_stata(path, iterator=True) as reader:
                opener = getattr(reader, "_ensure_open", None)
                if opener:
                    opener()
                rows = getattr(reader, "nobs", None)
                return int(rows if rows is not None else getattr(reader, "_nobs"))
        if kind == ".sas7bdat":
            try:
                import pyreadstat
                return int(pyreadstat.read_sas7bdat(path, metadataonly=True)[1].number_rows)
            except ImportError:
                reader = pd.read_sas(path, chunksize=1, encoding="latin-1")
                try:
                    return int(reader.row_count)
                finally:
                    reader.close()
    except Exception:
        return None
    return None


def words(text):
    # cmf2017_extract becomes cmf 2017 extract, so a dataset word is found whole and never inside a longer word
    return re.findall(r"[a-z]+|[0-9]+", text.lower())


def phrases(dataset):
    return [tuple(words(w)) for w in DATASET_WORDS.get(dataset, [dataset.lower()])]


def position(seq, phrase):
    n = len(phrase)
    for i in range(len(seq) - n + 1):
        if tuple(seq[i:i + n]) == phrase:
            return i
    return -1


def dataset_of(path, wanted):
    # the file name first, then the nearest folders, so lbd/cmf2017.csv is CMF and not LBD
    ext = data_ext(path)
    if not ext:
        return None
    parts = [p for p in path.replace("\\", "/").split("/") if p]
    names = [parts[-1][:-len(ext)]] + list(reversed(parts[:-1]))[:3]
    for depth, name in enumerate(names):
        seq = words(name)
        has_year = any(re.match(r"^(19[5-9]\d|20[0-4]\d)$", w) for w in seq)
        hits = []
        for dataset in wanted:
            for phrase in phrases(dataset):
                at = position(seq, phrase)
                if at < 0:
                    continue
                weak = " ".join(phrase) in WEAK_WORDS
                if weak and depth > 0 and not has_year:
                    continue
                # a strong word beats a weak one, any dataset beats the lbd, then the first and the longest word wins
                hits.append((weak, dataset == "LBD", at, -len(phrase), dataset))
        if hits:
            return min(hits)[-1]
    return None


SINGLE_WORDS = sorted({w for ws in DATASET_WORDS.values() for w in ws if " " not in w}, key=len, reverse=True)
SHORT_YEAR = re.compile(r"(?<![a-z])(" + "|".join(SINGLE_WORDS) + r")_?(\d\d)(?!\d)")
FOLDER_YEAR = re.compile(r"^(?:(?:" + "|".join(SINGLE_WORDS + ["year", "yr", "y"]) + r")[_ -]?)?(19[5-9]\d|20[0-4]\d)$")


def year_from_path(path):
    name = os.path.basename(path).lower()
    ext = data_ext(name)
    stem = name[:-len(ext)] if ext else name
    # the first year in the name wins, since a later one is usually an extract date or a version
    years = re.findall(r"(?<!\d)(19[5-9]\d|20[0-4]\d)(?!\d)", stem)
    if years:
        return int(years[0])
    short = SHORT_YEAR.search(stem)
    if short:
        yy = int(short.group(2))
        return 2000 + yy if yy < 50 else 1900 + yy
    # then the file's own folder, but only a folder named for a year, as in cmf/2017/data.sas7bdat or lbd2017/part1.
    # a folder such as delivery_2020 holds a delivery date, not the year of the data
    m = FOLDER_YEAR.match(os.path.basename(os.path.dirname(path.replace("\\", "/"))).lower())
    return int(m.group(1)) if m else None


def path_year(dataset, path):
    # the year a file's name or folder gives. bridges get none. an abs file is named for its survey year, one year after
    # the year its numbers are for, unless the name says it is the reference year
    if dataset in YEARLESS_DATASETS:
        return None
    year = year_from_path(path)
    if year and dataset == "ABS" and not {"ref", "reference", "refyr"} & set(words(os.path.basename(path))):
        return year - 1
    return year


def year_cols(dataset):
    return DATASET_YEAR_COLS.get(dataset, YEAR_COLS)


def text_sep(path):
    # the separator is whichever of bar, tab, comma and semicolon the header line holds most of
    opener = gzip.open if path.lower().endswith(".gz") else open
    with opener(path, "rt", encoding="latin-1") as fh:
        first = fh.readline()
    counts = {sep: first.count(sep) for sep in ("|", "\t", ",", ";")}
    best = max(counts, key=counts.get)
    return best if counts[best] else ","


def peek_columns(path):
    # the header only, to confirm a file is what its name says before reading it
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


def lbd_problem(dataset, columns, year):
    if dataset != "LBD":
        return ""
    main = key_columns(columns, second=False)
    if "FIRMID" not in main:
        return "an lbd file needs a FIRMID column"
    if "LBDNUM" not in main and "ESTAB" not in main:
        return ("an lbd file needs an establishment id (LBDNUM, ESTABID or CFN). a firm level file such as lbdfirm is "
                "read as LBDFIRM")
    if year is None and pick(columns, YEAR_COLS) is None:
        return "an lbd file needs a year column or a year in its name"
    if pick(columns, EMP_COLS) is None and pick(columns, PAY_COLS) is None:
        # a crosswalk such as lbdnum_cfn_xwalk holds the ids but no employment or payroll. read as lbd it would win
        # the copy check over the real rows and leave employment and payroll empty
        return "an lbd file needs an employment or payroll column (EMP or PAY), so a crosswalk is not read as lbd"
    return ""


def copy_keys(dataset, path, columns):
    # the same file through a link, cmf2017.sas7bdat next to cmf2017.dta, a copy in another folder, a csv next to its
    # csv.gz anywhere, and a sas file and a stata file with the same name, year, columns and rows
    name = os.path.basename(path).lower()
    stem = name[:-len(data_ext(path))]
    try:
        size = os.path.getsize(path)
    except OSError:
        size = -1
    real = os.path.realpath(path)
    header = tuple(sorted(norm_col(c) for c in columns))
    keys = [real, (os.path.dirname(real), stem), (name, size, head_and_tail(path))]
    if data_ext(path) in TEXT_EXTS:
        sig = text_signature(path)
        if sig:
            keys.append(("text", header) + sig)
    else:
        rows = row_count(path)
        if rows is not None:
            keys.append(("typed", stem, path_year(dataset, path), header, rows))
    return keys


def confirm_files(dataset, paths):
    # opens every candidate file and gives the files to read, then the files worth listing in the paths file. a file
    # that could not be opened stays listed, so the next run tries it again. copies in the home folder rank last and
    # sas files first, so a duplicate keeps the project copy
    home = os.path.expanduser("~")
    usable = []
    for p in sorted(set(paths)):
        if data_ext(p):
            usable.append(p)
        else:
            log(f"  not a file type this program reads ({EXT_NAMES}), skipped ({dataset}) {p}")
    order = sorted(usable, key=lambda p: (DATA_EXTS.index(data_ext(p)), p.startswith(home), p))
    kept, listable, seen = [], [], {}
    for p in order:
        columns = peek_columns(p)
        if columns is None:
            log(f"  could not open, skipped this run and tried again next run ({dataset}) {p}")
            COUNTS["could not open"] += 1
            listable.append(p)
            continue
        if not key_columns(columns):
            log(f"  no firm or establishment id column, skipped ({dataset}) {p}")
            # the names only, so a missing id name shows after the first run
            log("    its columns: " + ", ".join(str(c) for c in columns[:80]), screen=False)
            continue
        listable.append(p)
        year = path_year(dataset, p)
        problem = lbd_problem(dataset, columns, year)
        if problem:
            log(f"  {problem}, skipped {p}")
            continue
        if YEARS_WANTED and year is not None and year not in YEARS_WANTED and pick(columns, year_cols(dataset)) is None:
            log(f"  year {year} is not in YEARS, skipped ({dataset}) {p}")
            continue
        keys = copy_keys(dataset, p, columns)
        same = next((seen[k] for k in keys if k in seen), None)
        if same:
            log(f"  same data as {same}, skipped {p}")
            for k in keys:
                seen.setdefault(k, same)
            continue
        for k in keys:
            seen[k] = p
        kept.append(p)
    kept.sort(key=lambda p: (path_year(dataset, p) or 0, p))
    if dataset == "LBD":
        by_year = Counter(path_year(dataset, p) for p in kept)
        for year, n in sorted(by_year.items(), key=lambda x: str(x[0])):
            if year is not None and n > 1:
                log(f"  note: {n} lbd files for {year}. fine if they are parts of one year. an establishment held by two "
                    "files is counted once")
    return kept, listable


def dataset_list():
    names = []
    for ds in list(DATASETS) + list(DATASET_FILES):
        ds = norm_col(ds)
        if ds and ds not in names:
            names.append(ds)
    return names


def listed_files(dataset, entries):
    if isinstance(entries, str):
        entries = [entries]
    files = []
    for p in entries:
        p = os.path.abspath(os.path.expanduser(str(p)))
        if os.path.isdir(p):
            for folder, subfolders, names in os.walk(p):
                subfolders[:] = sorted(d for d in subfolders if d.lower() not in NEVER_SEARCH)
                for f in sorted(names):
                    if data_ext(f):
                        files.append(os.path.join(folder, f))
                    elif not f.startswith("."):
                        log(f"  not a file type this program reads, skipped ({dataset}) {os.path.join(folder, f)}",
                            screen=False)
        elif os.path.exists(p):
            files.append(p)
        else:
            log(f"DATASET_FILES entry for {dataset} does not exist: {p}")
    return files


def search_area(names, wanted, phase, deadline):
    # one walk looks for every dataset named. a file goes to the dataset its name fits best among all wanted ones
    roots = search_roots(phase)
    if not names or not roots:
        return {}, False
    log(("searching the project area" if phase == 1 else "searching the whole machine") + " for " + " ".join(names))
    candidates, state = defaultdict(list), dict(stopped=False)
    for path in walk_files(roots, deadline, NEVER_SEARCH, state):
        dataset = dataset_of(path, wanted)
        if dataset in names:
            candidates[dataset].append(path)
    return dict(candidates), state["stopped"]


def read_paths_file(paths_file):
    # the files an earlier run listed, the datasets marked none by hand, and whether the machine was searched
    empty = ({}, set(), "")
    if not REUSE_FOUND_PATHS or not os.path.exists(paths_file):
        return empty
    try:
        with open(paths_file, encoding="utf-8", errors="surrogateescape") as fh:
            lines = fh.read().splitlines()
    except (OSError, UnicodeError):
        log("could not read " + paths_file + ", searching again")
        return empty
    listed, none, machine, searched = defaultdict(list), set(), "", None
    for line in lines:
        kind, _, value = line.strip().partition(" ")
        value = value.strip()
        if kind == "searched":
            searched = value
        elif kind == "machine_search":
            machine = value
        elif kind == "none":
            none.update(norm_col(v) for v in value.split())
        elif kind == "file":
            dataset, _, path = value.partition(" ")
            if path.strip():
                listed[norm_col(dataset)].append(path.strip())
    if searched is not None and searched != search_key():
        log(PATHS_FILE + " was written for other search folders, searching again")
        return empty
    for dataset in list(listed):
        missing = [p for p in listed[dataset] if not os.path.exists(p)]
        if missing:
            log(f"{len(missing)} {dataset} files in {PATHS_FILE} no longer exist, searching for {dataset} again")
            del listed[dataset]
    return dict(listed), none, machine


def write_paths_file(paths_file, listable, none, machine):
    lines = ["# files found by get_firm_data.py on " + datetime.datetime.now().strftime("%Y-%m-%d %H:%M"),
             "# every run checks these files again and searches the project area again for a dataset with no file line.",
             "# fix a wrong path or delete a file line by hand. a line such as: none CWT stops the search for that dataset.",
             "# delete this file to search from scratch, the whole machine included",
             "searched " + search_key()]
    if machine:
        lines.append("machine_search " + machine)
    if none:
        lines.append("none " + " ".join(sorted(none)))
    for dataset, paths in listable.items():
        lines += ["file " + dataset + " " + p for p in paths]
    try:
        with open(paths_file, "w", encoding="utf-8", errors="surrogateescape") as fh:
            fh.write("\n".join(lines) + "\n")
    except (OSError, UnicodeError):
        log("could not write " + paths_file)


def machine_search_needed(wanted, candidates):
    # the machine is searched only when the project area holds no lbd, or nothing at all when the lbd is not wanted
    if "LBD" in wanted:
        return not candidates.get("LBD")
    return not any(candidates.values())


def inside_project(path):
    real = os.path.abspath(path)
    for root in search_roots(1):
        root = os.path.abspath(root).rstrip(os.sep)
        if real == root or real.startswith(root + os.sep):
            return True
    return False


def find_dataset_files(base):
    wanted = dataset_list()
    paths_file = os.path.join(base, PATHS_FILE)
    listed, none, machine = read_paths_file(paths_file)
    by_hand = {norm_col(k): v for k, v in DATASET_FILES.items()}
    candidates = {}
    for dataset in wanted:
        if dataset in by_hand:
            candidates[dataset] = listed_files(dataset, by_hand[dataset])
        elif listed.get(dataset):
            candidates[dataset] = listed[dataset]
    reused = [d for d in wanted if d not in by_hand and listed.get(d)]
    if reused:
        log("taking the files listed in " + paths_file + " for " + " ".join(reused))
    to_search = [d for d in wanted if d not in candidates and d not in none]
    deadline = time.time() + SEARCH_TIME_LIMIT_MIN * 60
    found, _ = search_area(to_search, wanted, 1, deadline)
    candidates.update(found)
    still = [d for d in to_search if not found.get(d)]
    if still and machine_search_needed(wanted, candidates) and search_roots(2):
        if machine:
            log("the whole machine was searched on an earlier run" + (", which hit the time limit," if
                machine == "timed_out" else "") + " so it is not searched again. set DATASET_FILES or SEARCH_ROOTS at "
                "the top, or delete " + paths_file + " to search it again")
        else:
            more, stopped = search_area(still, wanted, 2, deadline)
            candidates.update(more)
            machine = "timed_out" if stopped else "done"
    files, listable = {}, {}
    for dataset in wanted:
        files[dataset], listable[dataset] = confirm_files(dataset, candidates.get(dataset, []))
    write_paths_file(paths_file, listable, none, machine)
    show_found(wanted, files, by_hand, paths_file)
    return files


def show_found(wanted, files, by_hand, paths_file):
    for dataset in wanted:
        if not files[dataset]:
            log(f"{dataset}: no files found")
            continue
        log(f"{dataset}: {len(files[dataset])} files")
        for p in files[dataset]:
            log("  " + p, screen=False)
            if dataset not in by_hand and not inside_project(p):
                OUTSIDE.add(p)
                log(f"WARNING taken from outside the project folder: {dataset} {p}")
    if any(not files[d] for d in wanted):
        log("datasets with no files are looked for again in the project area on the next run. to point at them, set "
            "DATASET_FILES at the top. the files found are listed in " + paths_file)


RUN_NAME = re.compile(r"^run_(\d{8}_\d{6})(?:_(\d+))?$")


def run_order(best_file):
    # the stamp in the run folder name, then the file time, so the newest match run comes first
    m = RUN_NAME.match(os.path.basename(os.path.dirname(best_file)))
    if m:
        return (m.group(1), int(m.group(2) or 1), modified(best_file))
    return ("", 0, modified(best_file))


def runs_in(folder):
    found = []
    try:
        names = os.listdir(folder)
    except OSError:
        return found
    for name in names:
        f = os.path.join(folder, name, "best_match.csv")
        # a run that stopped early has no best_match.csv and is passed over
        if name.startswith("run_") and os.path.isfile(f):
            found.append(f)
    return found


def search_match_runs(machine):
    found = []
    deadline = time.time() + SEARCH_TIME_LIMIT_MIN * 60
    for phase in ((1, 2) if machine else (1,)):
        roots = search_roots(phase)
        if found or not roots:
            continue
        log("searching the project area for a match run" if phase == 1 else "searching the whole machine for a match run")
        skip = {PRIVATE_FOLDER.lower(), REVIEW_FOLDER.lower()}
        for path in walk_files(roots, deadline, skip, dict(stopped=False)):
            low = path.replace("\\", "/").lower()
            if os.path.basename(low) == "best_match.csv" and "census_match" in low:
                found.append(path)
    return found


def find_match_run():
    wanted = MATCH_RUN_DIR.strip()
    if wanted and wanted.lower() != "search":
        place = os.path.abspath(os.path.expanduser(wanted))
        if os.path.isfile(place):
            return place
        if os.path.isfile(os.path.join(place, "best_match.csv")):
            return os.path.join(place, "best_match.csv")
        runs = runs_in(place) + runs_in(os.path.join(place, MATCH_FOLDER))
        if not runs:
            stop("MATCH_RUN_DIR " + wanted + " holds no best_match.csv. point it at a run_ folder the matcher wrote")
    else:
        runs = []
        for base in [OUTPUT_DIR, script_dir(), os.getcwd(), os.path.expanduser("~")]:
            if base:
                runs += runs_in(os.path.join(base, MATCH_FOLDER))
        if not runs:
            log("no match run next to this script, searching for one")
            runs = search_match_runs(machine=bool(wanted))
    if not runs:
        stop("no match run found. run match_candidates_to_br.py first, then run this again. if the match run is "
             "somewhere else, put its folder in MATCH_RUN_DIR at the top, or set MATCH_RUN_DIR = \"search\" to look "
             "through the whole machine")
    runs = sorted(set(os.path.abspath(r) for r in runs), key=run_order, reverse=True)
    if len(runs) > 1:
        log(f"  {len(runs) - 1} older match runs found and not used. set MATCH_RUN_DIR at the top to use another one")
    log("match run: " + runs[0])
    return runs[0]


def read_text_table(path):
    sep = text_sep(path)
    for encoding in ("utf-8-sig", "latin-1"):
        try:
            return pd.read_csv(path, dtype=str, keep_default_na=False, sep=sep, encoding=encoding)
        except UnicodeDecodeError:
            continue
    stop("could not read " + path)


def tier_number(text):
    m = re.match(r"\s*(\d+)", str(text))
    return m.group(1) if m else ""


def split_years(text):
    # br_years_seen may hold 2019,2020 or 2019; 2020 or 2019 2020 or 2019|2020
    return sorted({int(y) for y in re.findall(r"(?<!\d)(\d{4})(?!\d)", text)})


def use_decision(use, tier, wanted):
    if use in YES:
        return True, "use column says yes"
    if use in NO:
        return False, "use column says no"
    number = tier_number(tier)
    if number and number in wanted:
        return True, "tier " + number
    if number:
        return False, "tier " + number + " is not in USE_TIERS"
    return False, "no tier"


def is_use_column(name):
    n = norm_col(name)
    return n.startswith("USE") or n in ("KEEP", "INCLUDE")


def best_match_columns(table, path):
    by_norm = {}
    for c in table.columns:
        by_norm.setdefault(norm_col(c), c)
    cols = dict(id=by_norm.get("COMPANYID"), name=by_norm.get("COMPANYNAME"), tier=by_norm.get("TIER"),
                years=by_norm.get("BRYEARSSEEN"), use=next((c for c in table.columns if is_use_column(c)), None), ids=[])
    if cols["id"] is None:
        stop(os.path.basename(path) + " has no company_id column. is it the best_match.csv the matcher wrote?")
    if cols["tier"] is None and cols["use"] is None:
        stop(os.path.basename(path) + " has no tier column and no use column, so no company can be picked")
    known = {norm_col(c) for c in MATCHER_COLUMNS}
    for c in table.columns:
        text = str(c).strip()
        if text.lower().startswith("id_") and register_id_type(text[3:]):
            cols["ids"].append((register_id_type(text[3:]), c))
        elif norm_col(c) not in known and c != cols["use"]:
            log(f"WARNING column {text} in best_match.csv is not read. to keep or drop companies by hand, name it use")
    return cols


def warn_newer_excel(path):
    # the matcher also writes matches.xlsx, and a use column typed there or in an excel copy is never read
    folder = os.path.dirname(path)
    try:
        names = os.listdir(folder)
    except OSError:
        return
    for name in names:
        low = name.lower()
        if low == "matches.xlsx" or (low.startswith("best_match") and low.endswith((".xlsx", ".xls"))):
            if modified(os.path.join(folder, name)) > modified(path) + 120:
                log(f"WARNING {name} was changed after best_match.csv. this program reads best_match.csv only, so put "
                    "the use column there and save it as csv")


def read_best_match(path):
    # the companies to pull, with their register ids by kind and the register years
    try:
        table = read_text_table(path)
    except OSError:
        stop("could not open " + path + ". close it in excel or check that you can read it, then run again")
    warn_newer_excel(path)
    cols = best_match_columns(table, path)
    wanted = {tier_number(t) for t in USE_TIERS if tier_number(t)}
    companies, rows, odd_use = {}, [], 0
    for r in table.to_dict("records"):
        cid = cell_text(r[cols["id"]])
        if not cid:
            continue
        tier = cell_text(r[cols["tier"]]) if cols["tier"] else ""
        use_raw = cell_text(r[cols["use"]]) if cols["use"] else ""
        use = use_raw.lower()
        if use and use not in YES and use not in NO:
            odd_use += 1
        used, why = use_decision(use, tier, wanted)
        ids = defaultdict(set)
        for t, c in cols["ids"]:
            v = canon_id(r[c])
            if v:
                ids[t].add(v)
        years = split_years(cell_text(r[cols["years"]])) if cols["years"] else []
        name = cell_text(r[cols["name"]]) if cols["name"] else ""
        row = dict(company_id=cid, company_name=name, tier=tier, use=use_raw, used="yes" if used else "no", why=why)
        row.update({"id_" + t: " ".join(sorted(ids.get(t, ()))) for t in KEY_TYPES})
        row["register_years"] = ",".join(str(y) for y in years)
        rows.append(row)
        if not used:
            continue
        co = companies.setdefault(cid, dict(company_id=cid, company_name=name, ids={t: set() for t in KEY_TYPES},
                                            years=set(), why=set()))
        co["why"].add(why)
        co["years"].update(years)
        for t, values in ids.items():
            co["ids"][t] |= values
    report_odd_ids("best_match.csv")
    columns = ["company_id", "company_name", "tier", "use", "used", "why"] + ["id_" + t for t in KEY_TYPES] + ["register_years"]
    used_rows = pd.DataFrame(rows, columns=columns)
    log(f"best_match.csv read. the companies used (tiers {', '.join(sorted(wanted)) or 'none'}, and the use column where "
        "filled in) are listed in companies_used.csv")
    log(f"  {len(set(used_rows['company_id']))} companies in best_match.csv, {len(companies)} used", screen=False)
    if cols["use"]:
        log(f"  the use column ({str(cols['use']).strip()}) decides the rows where it is filled in")
        log(f"  the use column is filled in for {(used_rows['use'] != '').sum()} rows", screen=False)
    if odd_use:
        log("  some rows have a use value that is not yes or no, their tier decides. see run_log.txt")
        log(f"  {odd_use} such rows", screen=False)
    no_ids = [c for c in companies.values() if not any(c["ids"].values())]
    if no_ids:
        log("  some companies used have no register id and cannot be found in any dataset. see run_log.txt")
        log(f"  {len(no_ids)} such companies", screen=False)
    return companies, used_rows


def chunk_years(chunk, year_col, path_year_value):
    # the year of each row from the year column, otherwise from the file name or folder. 0 means unknown
    base = np.full(len(chunk), path_year_value or 0, dtype="int64")
    if year_col is None:
        return base
    values = numbers(chunk[year_col]).values
    ok = np.isfinite(values) & (values >= 1900) & (values <= 2100)
    base[ok] = values[ok].astype("int64")
    return base


def year_mask(years):
    if not YEARS_WANTED:
        return np.ones(len(years), dtype=bool)
    return (years == 0) | np.isin(years, sorted(YEARS_WANTED))


# on_bad_lines only exists from pandas 1.3. older versions take the two flags below
BAD_LINES = {"on_bad_lines": "skip"} if PANDAS_VERSION >= (1, 3) else {"error_bad_lines": False, "warn_bad_lines": False}


def text_chunks(path, needed, plain_quotes):
    options = dict(chunksize=CHUNK_ROWS, dtype=str, sep=text_sep(path), encoding="latin-1")
    options.update(BAD_LINES)
    if plain_quotes:
        # quote characters read as plain text, the header may then carry quotes, so every column is kept
        options.update(quoting=3, engine="python")
    # every column is read even when a few are needed, so a line with too many fields is skipped the same way in every
    # pass. reading only some columns would keep such a line and shift its values
    reader = pd.read_csv(path, **options)
    try:
        for chunk in reader:
            yield chunk[[c for c in needed if c in chunk.columns]] if needed and not plain_quotes else chunk
    finally:
        reader.close()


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
    # the folder and the file, since 2019/lbd.sas7bdat and 2020/lbd.sas7bdat share a name
    return shown(os.path.join(os.path.basename(os.path.dirname(path)), os.path.basename(path)))


def file_info(columns, path_year_value, dataset):
    info = dict(keys=key_columns(columns), main=key_columns(columns, second=False), year=pick(columns, year_cols(dataset)),
                path_year=path_year_value, dataset=dataset, year_note="")
    if dataset == "ABS" and info["year"] is None and path_year_value:
        info["year_note"] = ", abs year from the file name minus one"
    return info


def id_label(t, col, info):
    # an id found in the file's main column of its kind is named by its kind, any other column by its name too
    main = info["main"].get(t, [])
    return t if main and col == main[0] else t + " in " + tidy_col(col)


def describe(info):
    ids = ", ".join(t + " in " + ", ".join(str(c) for c in cols) for t, cols in info["keys"].items()) or "no ids"
    if info["year"] is not None:
        year = "year in " + str(info["year"])
    elif info["path_year"]:
        year = "year " + str(info["path_year"]) + " from the name" + (" minus one (survey year to reference year)" if
                                                                     info["year_note"] else "")
    else:
        year = "no year, so lbd ids match in any year"
    return ids + ", " + year


def id_problem(info, step):
    if not info["keys"]:
        return "no firm or establishment id column"
    if step in ("link", "lbd") and "FIRMID" not in info["main"]:
        return "no FIRMID column"
    if step in ("link", "lbd") and "LBDNUM" not in info["main"] and "ESTAB" not in info["main"]:
        return "no establishment id column"
    return ""


def tagged_part(chunk, positions, tags, source):
    # the kept rows with every column of the file, behind the columns that say which company and how
    part = chunk.iloc[positions].copy()
    part.columns = tidy_names(part.columns)
    for c in part.columns:
        filled = part[c].dropna() if part[c].dtype == object else ()
        if len(filled) and isinstance(filled.iloc[0], bytes):
            part[c] = part[c].map(lambda v: v.decode("latin-1", "ignore") if isinstance(v, bytes) else v)
    part.insert(0, "company_id", [t[0] for t in tags])
    part.insert(1, "matched_on", [t[1] for t in tags])
    part.insert(2, "row_year", np.array([t[2] for t in tags], dtype="int64"))
    part.insert(3, "link_year", np.array([t[3] for t in tags], dtype="int64"))
    part.insert(4, "source_file", source)
    return part.reset_index(drop=True)


def scan_file(path, dataset, step, needed, handler, ctx):
    started = time.time()
    name = os.path.basename(path)
    year_here = path_year(dataset, path)
    is_text = data_ext(path) in TEXT_EXTS
    acc, info, rows_read, status = ctx["new_acc"](path), None, 0, "ok"
    for plain_quotes in ((False, True) if is_text else (False,)):
        acc, info, rows_read, status = ctx["new_acc"](path), None, 0, "ok"
        try:
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                for chunk in read_chunks(path, needed, plain_quotes):
                    if info is None:
                        info = file_info(chunk.columns, year_here, dataset)
                        problem = id_problem(info, step)
                        if problem:
                            status = "skipped, " + problem
                            log(f"skipped {name}: {problem}")
                            break
                        log(f"reading {name} ({dataset}, {STEP_NAMES[step]}) with {describe(info)}")
                    if MAX_ROWS_PER_FILE and rows_read + len(chunk) > MAX_ROWS_PER_FILE:
                        chunk = chunk.iloc[:MAX_ROWS_PER_FILE - rows_read]
                    rows_read += len(chunk)
                    years = chunk_years(chunk, info["year"], year_here)
                    handler(chunk, info, years, year_mask(years), acc, ctx)
                    if MAX_ROWS_PER_FILE and rows_read >= MAX_ROWS_PER_FILE:
                        break
            break
        except Exception as e:
            # the message is not logged, since a parser error can quote the value it choked on
            status = f"stopped after {rows_read:,} rows ({type(e).__name__})"
            if SHOW_ERROR_DETAILS:
                log(f"could not read all of {name} ({type(e).__name__}: {e})")
            else:
                log(f"could not read all of {name} ({type(e).__name__}). set SHOW_ERROR_DETAILS = True at the top to see why")
            if is_text and not plain_quotes and "EOF inside string" in str(e):
                log("  reading it again with quote characters treated as plain text")
                continue
            break
    if "parts" in acc:
        parts = acc.pop("parts")
        acc["part"] = pd.concat(parts, ignore_index=True, sort=False) if parts else pd.DataFrame(columns=TAGS)
    report_odd_ids(name)
    minutes = (time.time() - started) / 60
    log(f"  {name}: {rows_read:,} rows read", screen=False)
    log(f"  finished {name} in {minutes:.1f} min ({status})")
    keys = " ".join(t + "=" + "+".join(str(c) for c in cols) for t, cols in info["keys"].items()) if info else ""
    year_col = str(info["year"]) if info and info["year"] is not None else ""
    report = dict(step=STEP_NAMES[step], dataset=dataset, file=shown(path), year=year_here, rows_read=rows_read,
                  rows_kept=0, companies=0, key_columns=keys, year_column=year_col, status=status,
                  minutes=round(minutes, 1), from_checkpoint=False, outside_project=path in OUTSIDE, saved=False)
    return acc, report


def program_bytes():
    try:
        with open(os.path.abspath(__file__), "rb") as fh:
            data = fh.read()
    except (NameError, OSError):
        return b""
    # only the code below the settings counts, so a settings edit such as SHOW_ERROR_DETAILS keeps the checkpoints.
    # the settings that change what a file read keeps are part of each signature instead
    at = data.find(b"\n" + SETTINGS_END.encode("ascii"))
    return data[at:] if at >= 0 else data


def run_signature(*parts):
    # a checkpoint is used only by this program with the same inputs, so a code edit, another match run, other years
    # or a changed lbd link start the reading afresh
    return hashlib.sha256(program_bytes() + repr(parts).encode("utf-8", "surrogateescape")).hexdigest()


def checkpoint_file(folder, step, path):
    tag = hashlib.sha256(os.path.abspath(path).encode("utf-8", "surrogateescape")).hexdigest()[:10]
    return os.path.join(folder, step + "_" + re.sub(r"[^A-Za-z0-9]+", "_", os.path.basename(path)) + "_" + tag + ".pkl")


def file_stamp(path, signature):
    return (os.path.abspath(path), os.path.getsize(path), os.path.getmtime(path), signature)


def load_saved(folder, step, path, signature):
    target = checkpoint_file(folder, step, path)
    if not os.path.exists(target):
        return None
    try:
        with open(target, "rb") as fh:
            saved = pickle.load(fh)
        if saved.get("stamp") != file_stamp(path, signature):
            return None
    except Exception:
        return None
    return saved


def save_checkpoint(folder, step, path, signature, acc, report):
    target = checkpoint_file(folder, step, path)
    try:
        os.makedirs(folder, exist_ok=True)
        with open(target + ".part", "wb") as fh:
            pickle.dump(dict(stamp=file_stamp(path, signature), acc=acc, report=report), fh, protocol=4)
        os.replace(target + ".part", target)
        return True
    except Exception as e:
        log(f"could not save a checkpoint for {os.path.basename(path)} ({type(e).__name__}), a rerun will read it again")
        return False


def read_or_resume(path, dataset, step, needed, handler, ctx, folder, signature):
    saved = load_saved(folder, step, path, signature) if RESUME else None
    if saved is not None:
        log(f"took what an earlier run kept from {os.path.basename(path)} ({dataset}, {STEP_NAMES[step]}). "
            "delete the checkpoints folder to read it again")
        return saved["acc"], dict(saved["report"], from_checkpoint=True, saved=True, outside_project=path in OUTSIDE)
    acc, report = scan_file(path, dataset, step, needed, handler, ctx)
    if report["status"] == "ok":
        report["saved"] = save_checkpoint(folder, step, path, signature, acc, report)
    return acc, report


def company_ids_by_type(companies):
    found = defaultdict(lambda: defaultdict(set))
    for cid, co in companies.items():
        for t, values in co["ids"].items():
            for v in values:
                found[t][v].add(cid)
        # census builds a multi unit FIRMID from the alpha and 0000, and a single unit FIRMID from 0 and the EIN
        for v in co["ids"].get("ALPHA", ()):
            found["FIRMID from ALPHA"][v + "0000"].add(cid)
        for v in co["ids"].get("EIN", ()):
            found["FIRMID from EIN"][v].add(cid)
    return {t: {v: tuple(sorted(c)) for v, c in m.items()} for t, m in found.items() if m}


def link_columns(info):
    # the id kind, the column and the label for each way an lbd row can be linked
    found = []
    for t, cols in info["keys"].items():
        found += [(t, col, id_label(t, col, info)) for col in cols]
    firm = info["main"]["FIRMID"][0]
    return found + [(t, firm, t) for t in DERIVED_TYPES]


def link_chunk(chunk, info, years, keep, acc, ctx):
    # pass 1. an lbd row whose id equals a company's register id of the same kind gives that company's FIRMID in that
    # year. every year is kept here, and which years count is decided after the pass, so a new REGISTER_YEAR_WINDOW
    # keeps this checkpoint
    acc["years"].update(int(y) for y in np.unique(years[keep]) if y)
    canon = {}
    firm_col = info["main"]["FIRMID"][0]
    for t, col, label in link_columns(info):
        if t not in ctx["ids"]:
            continue
        if col not in canon:
            canon[col] = canon_ids(chunk[col])
        where = np.flatnonzero(canon[col].isin(ctx["arrays"][t]).values & keep)
        if not len(where):
            continue
        if firm_col not in canon:
            canon[firm_col] = canon_ids(chunk[firm_col])
        firms = canon[firm_col].values[where]
        for idv, year, firm in zip(canon[col].values[where], years[where], firms):
            if not firm:
                acc["no_firmid"] += 1
                continue
            for cid in ctx["ids"][t][idv]:
                acc["links"][(cid, int(year), firm, label)] += 1


def link_to_lbd(files, companies, folder, signature, reports):
    ids = company_ids_by_type(companies)
    ctx = dict(ids=ids, arrays={t: np.array(sorted(v), dtype=object) for t, v in ids.items()},
               new_acc=lambda p: dict(links=Counter(), years=set(), no_firmid=0))
    links, years, no_firmid, kinds = Counter(), set(), 0, set()
    for path in files:
        info = file_info(peek_columns(path) or [], None, "LBD")
        kinds.update(info["main"])
        needed = [c for cols in info["keys"].values() for c in cols] + ([info["year"]] if info["year"] is not None else [])
        acc, report = read_or_resume(path, "LBD", "link", needed, link_chunk, ctx, folder, signature)
        links.update(acc["links"])
        years |= acc["years"]
        no_firmid += acc["no_firmid"]
        report.update(rows_kept=sum(acc["links"].values()), companies=len({k[0] for k in acc["links"]}))
        reports.append(report)
    if no_firmid:
        log(f"{no_firmid:,} lbd rows carried a company id but no FIRMID and were not used", screen=False)
    return links, years, kinds


def anchor_years(co, lbd_years):
    # the register years, or the lbd year nearest to them when the lbd does not reach them
    years = co["years"]
    if not years or not lbd_years:
        return set(years)
    low, high = min(lbd_years) - REGISTER_YEAR_WINDOW, max(lbd_years) + REGISTER_YEAR_WINDOW
    if any(low <= y <= high for y in years):
        return set(years)
    return {min(lbd_years, key=lambda y: (min(abs(y - r) for r in years), y))}


def filter_links(raw, companies, lbd_years):
    # the register ids of a company are trusted in the years the register saw them, plus or minus REGISTER_YEAR_WINDOW.
    # in a year next to those only a FIRMID also linked in a register year counts, since an id that moved to a buyer
    # or a reused FIRMID would bring in another firm
    if REGISTER_YEAR_WINDOW < 0:
        return Counter(raw), {}
    anchors = {cid: anchor_years(co, lbd_years) for cid, co in companies.items()}
    clamped = [cid for cid, co in companies.items() if co["years"] and anchors[cid] != set(co["years"])]
    COUNTS["clamped"] = len(clamped)
    if clamped:
        log("some companies were seen by the register only in years the lbd does not reach, so they link in the "
            "nearest lbd year. see run_log.txt")
        log(f"  {len(clamped)} such companies", screen=False)
    firms_seen = defaultdict(set)
    for (cid, year, firm, how) in raw:
        if year in anchors[cid]:
            firms_seen[cid].add(firm)
    kept, dropped = Counter(), {}
    for key, n in raw.items():
        cid, year, firm, how = key
        years = anchors[cid]
        if not years:
            kept[key] = n    # no register years, so every year counts. lbd_link.csv shows in_register_years False
            continue
        gap = min(abs(year - y) for y in years)
        if gap > REGISTER_YEAR_WINDOW:
            dropped[(cid, year, firm)] = "not used, outside the register years"
        elif gap and firms_seen[cid] and firm not in firms_seen[cid]:
            dropped[(cid, year, firm)] = "not used, a new FIRMID next to the register years"
        else:
            kept[key] = n
    return kept, dropped


def link_order(label):
    base = label.split(" in ")[0]
    return (LINK_ORDER.index(base) if base in LINK_ORDER else len(LINK_ORDER), label)


def link_summary(links):
    kinds = defaultdict(set)
    for (cid, year, firm, how) in links:
        kinds[(cid, year, firm)].add(how)
    by_year, direct = defaultdict(dict), defaultdict(set)
    for (cid, year, firm), hows in kinds.items():
        by_year[(year, firm)][cid] = "FIRMID linked this year by " + " and ".join(sorted(hows, key=link_order))
        direct[(cid, firm)].add(year)
    return dict(by_year=dict(by_year), direct=dict(direct), firms={f for (_, f) in direct})


def report_key_use(companies, links, lbd_files):
    # how many companies carry each kind of register id and how many linked through it, so a dead key shows at once
    carried = {t: {c for c, co in companies.items() if co["ids"].get(t)} for t in KEY_TYPES}
    through = defaultdict(set)
    for (cid, year, firm, how) in links:
        base = how.split(" in ")[0]
        through[{"FIRMID from ALPHA": "ALPHA", "FIRMID from EIN": "EIN"}.get(base, base)].add(cid)
    rows = []
    for t in KEY_TYPES:
        if not carried[t]:
            continue
        rows.append((t, len(carried[t]), len(through[t])))
        log(f"  register {t}: {len(carried[t])} companies carry it, {len(through[t])} linked to the lbd through it",
            screen=False)
        if lbd_files and t != "BRID" and not through[t]:
            log(f"WARNING no company was linked to the lbd through its register {t}. check that the lbd files hold that "
                "id under a name this program knows (KEY_COLS)")
    return rows


def lbd_chunk(chunk, info, years, keep, acc, ctx):
    # pass 2. every row of a FIRMID that pass 1 linked, in any year. which company gets which year is decided after the
    # pass, once it is known in which years each FIRMID appears
    canon = canon_ids(chunk[info["main"]["FIRMID"][0]])
    where = np.flatnonzero(canon.isin(ctx["firm_array"]).values & keep)
    if len(where):
        part = chunk.iloc[where].copy()
        part["__firm"] = canon.values[where]
        part["__year"] = years[where]
        acc["parts"].append(part)


def note_presence(presence, est_count, part):
    # the years each FIRMID appears in, with its LBDFIDs, and its establishments in each year
    if not len(part) or "__firm" not in part.columns:
        return
    columns = [c for c in part.columns if not str(c).startswith("__")]
    fid_col = pick(columns, LBDFID_COLS)
    estab_col = establishment_column(columns)
    frame = pd.DataFrame({"firm": part["__firm"].values, "year": part["__year"].values,
                          "fid": canon_ids(part[fid_col]).values if fid_col else "",
                          "estab": canon_ids(part[estab_col]).values if estab_col else ""})
    frame = frame[frame["year"] != 0]
    for firm, year, fid in frame[["firm", "year", "fid"]].drop_duplicates().itertuples(index=False, name=None):
        fids = presence[firm].setdefault(int(year), set())
        if fid:
            fids.add(fid)
    counts = frame[frame["estab"] != ""].groupby(["firm", "year"])["estab"].nunique()
    for (firm, year), n in counts.items():
        est_count[(firm, int(year))] += int(n)


def firm_spells(link, presence):
    # which company gets which FIRMID in which year. a FIRMID linked in some years is followed into the years before and
    # after them for as long as it appears without a break of FIRMID_GAP_YEARS years, and keeps an LBDFID seen in the
    # linked years when the lbd has one, since census gives a FIRMID to another firm after a long break
    assign = defaultdict(dict)
    for (cid, firm), anchors in link["direct"].items():
        seen = presence.get(firm, {})
        present = sorted(set(seen) | set(anchors))
        anchor_fids = set()
        for y in anchors:
            anchor_fids |= seen.get(y, set())
        allowed = set(anchors)
        for start in anchors:
            for step in (1, -1):
                prev = start
                for y in sorted((y for y in present if (y - start) * step > 0), key=lambda y: y * step):
                    if abs(y - prev) - 1 >= FIRMID_GAP_YEARS:
                        break
                    fids = seen.get(y, set())
                    if anchor_fids and fids and not fids & anchor_fids:
                        break
                    allowed.add(y)
                    prev = y
        for y in allowed:
            assign[(firm, y)][cid] = link["by_year"].get((y, firm), {}).get(cid, "FIRMID linked in other years")
    return dict(assign)


def assign_rows(part, assign, source):
    firms, years = part["__firm"].values, part["__year"].values
    positions, tags = [], []
    for pos in range(len(part)):
        owners = assign.get((firms[pos], int(years[pos])))
        if not owners:
            continue
        for cid, how in sorted(owners.items()):
            positions.append(pos)
            tags.append((cid, how, int(years[pos]), int(years[pos])))
    if not positions:
        return pd.DataFrame(columns=TAGS)
    return tagged_part(part.drop(columns=["__firm", "__year"]), positions, tags, source)


def lbd_slim(tagged):
    # the few columns the firm by year table needs, one row per establishment row
    columns = [c for c in tagged.columns if c not in TAGS]
    main = key_columns(columns, second=False)
    cols = dict(estab=establishment_column(columns), firm=main["FIRMID"][0], emp=pick(columns, EMP_COLS),
                pay=pick(columns, PAY_COLS), naics=pick(columns, NAICS_COLS), state=pick(columns, STATE_COLS),
                first=pick(columns, FIRSTYEAR_COLS))
    index = tagged.index
    estab = canon_ids(tagged[cols["estab"]]) if cols["estab"] else pd.Series("", index=index)
    firm = canon_ids(tagged[cols["firm"]])
    emp = numbers(tagged[cols["emp"]]) if cols["emp"] else pd.Series(np.nan, index=index)
    pay = numbers(tagged[cols["pay"]]) if cols["pay"] else pd.Series(np.nan, index=index)
    # a row with no establishment id counts in employment and payroll once and is not counted as an establishment
    key = estab.where(estab != "", "row " + firm + " " + emp.astype(str) + " " + pay.astype(str))
    first = numbers(tagged[cols["first"]]) if cols["first"] else pd.Series(np.nan, index=index)
    first = first.where((first >= 1800) & (first <= 2100))
    state = canon_ids(tagged[cols["state"]]) if cols["state"] else pd.Series("", index=index)
    state = state.where(~state.isin(BAD_STATES), "")
    slim = pd.DataFrame({
        "company_id": tagged["company_id"].values, "year": tagged["row_year"].values, "firmid": firm.values,
        "estab": estab.values, "key": key.values,
        "naics": code_text(tagged[cols["naics"]]).values if cols["naics"] else "",
        "state": state.values, "matched_on": tagged["matched_on"].values, "emp": emp.values, "pay": pay.values,
        "first": first.values})
    return slim, cols


def lbd_rollup(slim):
    # one line per company, year, FIRMID, industry and state, which is small enough to keep for every lbd file
    slim = slim.assign(estab=slim["estab"].where(slim["estab"] != "", np.nan))
    g = slim.groupby(["company_id", "year", "firmid", "naics", "state", "matched_on"], sort=False)
    return pd.DataFrame({"establishments": g["estab"].nunique(), "employment": g["emp"].sum(min_count=1),
                         "payroll": g["pay"].sum(min_count=1), "first_year_column": g["first"].min()}).reset_index()


def add_to_index(index, part, est_count):
    # which company owns each id in each year, for the other datasets
    columns = [c for c in part.columns if c not in TAGS]
    main = key_columns(columns, second=False)
    for t in index:
        for col in main.get(t, []):
            frame = pd.DataFrame({"year": part["row_year"].values, "id": canon_ids(part[col]).values,
                                  "cid": part["company_id"].values}).drop_duplicates()
            for year, idv, cid in frame.itertuples(index=False, name=None):
                if idv:
                    index[t][(int(year), idv)].add(cid)
    if "ALPHA" in index and "ALPHA" not in main and "FIRMID" in main:
        # the lbd has no ALPHA, but a multi unit FIRMID is the alpha followed by 0000. a single unit FIRMID is 0 and
        # the EIN, so a firm with one establishment gives no alpha
        frame = pd.DataFrame({"year": part["row_year"].values, "firm": canon_ids(part[main["FIRMID"][0]]).values,
                              "cid": part["company_id"].values}).drop_duplicates()
        for year, firm, cid in frame.itertuples(index=False, name=None):
            if len(firm) > 4 and firm.endswith("0000") and est_count.get((firm, int(year)), 0) >= 2:
                alpha = firm[:-4].lstrip("0")
                if alpha:
                    index["ALPHA"][(int(year), alpha)].add(cid)


def extract_columns(paths):
    names = []
    for p in paths:
        for name in tidy_names(peek_columns(p) or []):
            if name not in names:
                names.append(name)
    return TAGS + names


def open_extract(folder, dataset, columns):
    path = os.path.join(folder, "extract_" + dataset + ".csv.gz")
    fh = gzip.open(path, "wt", encoding="utf-8", newline="")
    fh.write(pd.DataFrame(columns=columns).to_csv(index=False))
    writer = dict(path=path, fh=fh, columns=columns, rows=0, parquet=None, warned=False)
    try:
        import pyarrow as pa
        import pyarrow.parquet as pq
    except ImportError:
        return writer
    try:
        schema = pa.schema([(c, pa.string()) for c in columns])
        parquet_path = os.path.join(folder, "extract_" + dataset + ".parquet")
        writer["parquet"] = dict(pa=pa, schema=schema, path=parquet_path, writer=pq.ParquetWriter(parquet_path, schema))
    except Exception as e:
        log(f"no parquet copy of the {dataset} extract ({type(e).__name__}), the csv.gz holds the same rows")
    return writer


def output_years(frame, columns):
    frame = frame.copy()
    for c in columns:
        if c in frame.columns:
            frame[c] = [str(int(y)) if (y is not None and not pd.isna(y) and int(y) != 0) else "" for y in frame[c]]
    return frame


def write_extract(writer, part):
    extra = [c for c in part.columns if c not in writer["columns"]]
    if extra and not writer["warned"]:
        log("  note: columns " + ", ".join(str(c) for c in extra[:10]) + " were not in the headers read at the start "
            "and are left out of the extract")
        writer["warned"] = True
    part = output_years(part.reindex(columns=writer["columns"]), ["row_year", "link_year"])
    writer["fh"].write(part.to_csv(index=False, header=False))
    writer["rows"] += len(part)
    if writer["parquet"]:
        try:
            frame = pd.DataFrame({c: as_text(part[c]).values for c in part.columns}, columns=part.columns)
            table = writer["parquet"]["pa"].Table.from_pandas(frame, schema=writer["parquet"]["schema"], preserve_index=False)
            writer["parquet"]["writer"].write_table(table)
        except Exception as e:
            log(f"the parquet copy of {os.path.basename(writer['path'])} stopped ({type(e).__name__}), the csv.gz is complete")
            drop_parquet(writer)


def drop_parquet(writer):
    try:
        writer["parquet"]["writer"].close()
        os.remove(writer["parquet"]["path"])
    except Exception:
        pass
    writer["parquet"] = None


def close_extract(writer):
    writer["fh"].close()
    if writer["parquet"]:
        try:
            writer["parquet"]["writer"].close()
        except Exception:
            drop_parquet(writer)


ROLLUP_COLUMNS = ["company_id", "year", "firmid", "naics", "state", "matched_on", "establishments", "employment",
                  "payroll", "first_year_column"]


def read_lbd_rows(files, link, folder, signature, reports):
    # pass 2, file by file. the rows are kept in the checkpoints, and in memory only for a file whose checkpoint could
    # not be saved, so the whole lbd extract is never held at once
    ctx = dict(firm_array=np.array(sorted(link["firms"]), dtype=object), new_acc=lambda p: dict(parts=[]))
    presence, est_count, held, by_file = defaultdict(dict), Counter(), {}, {}
    for path in files:
        acc, report = read_or_resume(path, "LBD", "lbd", None, lbd_chunk, ctx, folder, signature)
        reports.append(report)
        by_file[path] = report
        note_presence(presence, est_count, acc["part"])
        if not report.get("saved"):
            held[path] = acc["part"]
        del acc
    return presence, est_count, held, by_file


def extract_lbd(files, link, folder, signature, private_dir, reports, need_types):
    result = dict(rollup=pd.DataFrame(columns=ROLLUP_COLUMNS), index={t: {} for t in need_types}, has_first=False,
                  assign={})
    if not files:
        return result
    if not link["firms"]:
        log("no company was linked to a FIRMID, so the lbd rows are not read a second time")
        return result
    presence, est_count, held, by_file = read_lbd_rows(files, link, folder, signature, reports)
    assign = firm_spells(link, presence)
    writer = open_extract(private_dir, "LBD", extract_columns(files))
    rollups, index, used = [], {t: defaultdict(set) for t in need_types}, defaultdict(set)
    seen, copies, no_estab = np.array([], dtype="uint64"), 0, 0
    for path in files:
        part = held.pop(path, None)
        if part is None:
            saved = load_saved(folder, "lbd", path, signature)
            part = saved["acc"]["part"] if saved else pd.DataFrame(columns=TAGS)
        report = by_file[path]
        tagged = assign_rows(part, assign, short_path(path)) if len(part) else pd.DataFrame(columns=TAGS)
        del part
        if len(tagged):
            slim, cols = lbd_slim(tagged)
            # an establishment counts once a year for a company, even when a second file holds the same year
            keys = hash_rows(slim[["company_id", "year", "key"]])
            fresh = ~np.isin(keys, seen) & ~pd.Series(keys).duplicated().values
            seen = np.union1d(seen, keys)
            copies += int((~fresh).sum())
            tagged, slim = tagged[fresh].reset_index(drop=True), slim[fresh]
            no_estab += int((slim["estab"] == "").sum())
        report.update(rows_kept=len(tagged), companies=tagged["company_id"].nunique() if len(tagged) else 0)
        if not len(tagged):
            continue
        write_extract(writer, tagged)
        rollups.append(lbd_rollup(slim))
        for role, col in cols.items():
            if col:
                used[role].add(col)
        add_to_index(index, tagged, est_count)
        report_odd_ids(os.path.basename(path))
    close_extract(writer)
    COUNTS["lbd copies"] = copies
    log(f"lbd extract: {writer['rows']:,} establishment rows", screen=False)
    if copies:
        log("some lbd rows were held by more than one file and were counted once. see run_log.txt")
        log(f"  {copies:,} such rows", screen=False)
    if no_estab:
        log(f"  {no_estab:,} lbd rows have no establishment id. their employment and payroll count, they are not counted "
            "as establishments", screen=False)
    roles = [("emp", "employment"), ("pay", "payroll"), ("naics", "industry"), ("state", "state"), ("first", "first year")]
    for role, label in roles:
        log(f"  lbd {label} taken from " + (" or ".join(sorted(used[role])) if used[role] else "no column, left empty"))
    if rollups and not used["emp"] and not used["pay"]:
        log("WARNING lbd employment and payroll are both empty. check firm_data_paths.txt for a file that is not the lbd")
    result.update(rollup=pd.concat(rollups, ignore_index=True, sort=False) if rollups else result["rollup"],
                  index={t: {k: tuple(sorted(v)) for k, v in m.items()} for t, m in index.items()},
                  has_first=bool(used["first"]), assign=assign)
    return result


def owners_by_firm(assign):
    firm_companies = defaultdict(set)
    for (firm, year), owners in assign.items():
        firm_companies[firm].update(owners)
    return firm_companies


def lbd_link_table(raw, dropped, assign, rollup, companies):
    matched, kinds = Counter(), defaultdict(set)
    for (cid, year, firm, how), n in raw.items():
        matched[(cid, year, firm)] += n
        kinds[(cid, year, firm)].add(how)
    rows = {}
    for (firm, year), owners in assign.items():
        for cid, how in owners.items():
            rows[(cid, year, firm)] = (how[len("FIRMID "):] if how.startswith("FIRMID linked this year") else how, True)
    for key, why in dropped.items():
        if key not in rows:
            rows[key] = (why + ", linked by " + " and ".join(sorted(kinds[key], key=link_order)), False)
    table = pd.DataFrame([dict(company_id=k[0], year=k[1], firmid=k[2], link_key=v[0], used=v[1],
                               lbd_rows_matched=matched.get(k, 0)) for k, v in rows.items()],
                         columns=["company_id", "year", "firmid", "link_key", "used", "lbd_rows_matched"])
    if len(rollup):
        second = rollup.groupby(["company_id", "year", "firmid"])["establishments"].sum().reset_index()
    else:
        second = pd.DataFrame(columns=["company_id", "year", "firmid", "establishments"])
    for frame in (table, second):
        frame["year"] = frame["year"].astype("int64")
        frame["company_id"] = frame["company_id"].astype(object)
        frame["firmid"] = frame["firmid"].astype(object)
    table = table.merge(second, on=["company_id", "year", "firmid"], how="left")
    table["establishments"] = pd.to_numeric(table["establishments"], errors="coerce").fillna(0).astype("int64")
    table["in_register_years"] = [int(y) in companies[c]["years"] for c, y in zip(table["company_id"], table["year"])]
    table["used"] = table["used"].astype(bool)
    used = table[table["used"]]
    per_year = used.groupby(["company_id", "year"])["firmid"].nunique()
    table["several_firmids_in_year"] = [bool(u) and per_year.get((c, y), 0) > 1 for c, y, u in
                                        zip(table["company_id"], table["year"], table["used"])]
    firm_companies = owners_by_firm(assign)
    table["companies_on_firmid"] = table["firmid"].map(lambda f: len(firm_companies.get(f, ())))
    table["firmid_shared_with_other_company"] = table["companies_on_firmid"] > 1
    table.insert(1, "company_name", table["company_id"].map(lambda c: companies[c]["company_name"]))
    table = table.sort_values(["company_id", "year", "firmid"]).reset_index(drop=True)
    return table[["company_id", "company_name", "year", "firmid", "link_key", "used", "establishments",
                  "lbd_rows_matched", "in_register_years", "several_firmids_in_year", "companies_on_firmid",
                  "firmid_shared_with_other_company"]]


def main_naics(rollup):
    # the industry with the most employment, then the most establishments, then the lowest code
    g = rollup.groupby(["company_id", "year", "naics"])
    by = pd.DataFrame({"emp": g["employment"].sum(min_count=1), "est": g["establishments"].sum()}).reset_index()
    by["has_code"] = by["naics"] != ""
    by["emp_sort"] = by["emp"].fillna(-1.0)
    by = by.sort_values(["company_id", "year", "has_code", "emp_sort", "est", "naics"],
                        ascending=[True, True, False, False, False, True])
    return by.drop_duplicates(["company_id", "year"])[["company_id", "year", "naics"]].rename(columns={"naics": "main_naics"})


FIRM_YEAR_COLUMNS = ["company_id", "company_name", "year", "firmids", "number_of_firmids", "establishments",
                     "employment", "payroll", "main_naics", "states", "first_year", "first_year_source", "link_key",
                     "in_register_years", "firmid_not_linked_in_register_years", "firmids_changed_from_last_year",
                     "employment_jump", "several_firmids_in_year", "firmid_shared_with_other_company"]
FIRM_YEAR_FLAGS = ["in_register_years", "firmid_not_linked_in_register_years", "firmids_changed_from_last_year",
                   "employment_jump", "several_firmids_in_year", "firmid_shared_with_other_company"]


def changed_from_last_year(table):
    # True when the FIRMIDs of a year differ from those of the company's previous year in the lbd
    changed, last = [], {}
    for cid, firms in zip(table["company_id"], table["firmids"]):
        changed.append(cid in last and last[cid] != firms)
        last[cid] = firms
    return changed


def employment_jumps(table):
    # employment far above or below the median of the years linked directly, which an acquisition or a wrong link gives
    direct = table[table["link_key"].str.contains("linked this year", regex=False)]
    base = direct.groupby("company_id")["employment"].median()
    jumps = []
    for cid, emp in zip(table["company_id"], table["employment"]):
        ref = base.get(cid, np.nan)
        if pd.isna(ref) or ref <= 0 or pd.isna(emp):
            jumps.append(False)
        else:
            jumps.append(bool(emp > ref * JUMP_FACTOR or emp < ref / JUMP_FACTOR))
    return jumps


def firm_year_table(rollup, link, assign, companies, has_first_column):
    if not len(rollup):
        types = {"year": "int64"}
        types.update({f: bool for f in FIRM_YEAR_FLAGS})
        return pd.DataFrame(columns=FIRM_YEAR_COLUMNS).astype(types)
    g = rollup.groupby(["company_id", "year"])
    table = pd.DataFrame({
        "firmids": g["firmid"].agg(lambda s: " ".join(sorted(set(s)))),
        "number_of_firmids": g["firmid"].nunique(),
        "establishments": g["establishments"].sum(),
        "employment": g["employment"].sum(min_count=1),
        "payroll": g["payroll"].sum(min_count=1),
        "states": g["state"].agg(lambda s: len({x for x in s if x})),
        "first_year": g["first_year_column"].min(),
        "link_key": g["matched_on"].agg(lambda s: "; ".join(sorted(set(s)))),
    }).reset_index()
    table = table.merge(main_naics(rollup), on=["company_id", "year"], how="left")
    # the oldest establishment's first year when the lbd has such a column, otherwise the first year in the files.
    # neither is the business dynamics firm age, which an lbdfirm file gives when it is read
    source = "FIRSTYEAR column, oldest establishment (not the BDS firm age)" if has_first_column else ""
    table["first_year_source"] = np.where(table["first_year"].notna(), source, "")
    seen = table[table["year"] > 0].groupby("company_id")["year"].min()
    missing = table["first_year"].isna()
    table.loc[missing, "first_year"] = table.loc[missing, "company_id"].map(seen)
    table.loc[missing & table["first_year"].notna(), "first_year_source"] = "first year seen in the files read"
    table = table.sort_values(["company_id", "year"]).reset_index(drop=True)
    register_firms = defaultdict(set)
    for (cid, firm), years in link["direct"].items():
        if set(years) & companies[cid]["years"]:
            register_firms[cid].add(firm)
    firm_companies = owners_by_firm(assign)
    shared = {f for f, c in firm_companies.items() if len(c) > 1}
    table["in_register_years"] = [int(y) in companies[c]["years"] for c, y in zip(table["company_id"], table["year"])]
    table["firmid_not_linked_in_register_years"] = [not set(f.split()) & register_firms.get(c, set())
                                                    for c, f in zip(table["company_id"], table["firmids"])]
    table["firmids_changed_from_last_year"] = changed_from_last_year(table)
    table["employment_jump"] = employment_jumps(table)
    table["several_firmids_in_year"] = table["number_of_firmids"] > 1
    table["firmid_shared_with_other_company"] = table["firmids"].map(lambda s: any(f in shared for f in s.split()))
    table["company_name"] = table["company_id"].map(lambda c: companies[c]["company_name"])
    return table[FIRM_YEAR_COLUMNS]


def lbdfirm_first_years(part):
    # the business dynamics firm first year, or the year less the firm age, from an lbdfirm file
    columns = [c for c in part.columns if c not in TAGS]
    col = pick(columns, FIRM_FIRSTYEAR_COLS)
    if col is not None:
        first, how = numbers(part[col]), "lbdfirm " + col + ", oldest linked firm"
    else:
        col = pick(columns, FIRM_AGE_COLS)
        if col is None:
            return None
        first, how = part["row_year"].astype("float64") - numbers(part[col]), "lbdfirm year less " + col + ", oldest linked firm"
    first = first.where((first >= 1800) & (first <= 2100))
    frame = pd.DataFrame({"company_id": part["company_id"].values, "year": part["row_year"].values,
                          "first": first.values, "how": how})
    return frame[frame["first"].notna()]


def use_lbdfirm_first_years(firm_year, parts):
    parts = [p for p in parts if p is not None and len(p)]
    if not parts or not len(firm_year):
        return firm_year
    found = pd.concat(parts, ignore_index=True).sort_values("first")
    found = found.drop_duplicates(["company_id", "year"]).set_index(["company_id", "year"])
    keys = list(zip(firm_year["company_id"], firm_year["year"].astype("int64")))
    firm_year = firm_year.copy()
    for i, key in enumerate(keys):
        if key in found.index:
            firm_year.loc[i, "first_year"] = found.loc[key, "first"]
            firm_year.loc[i, "first_year_source"] = found.loc[key, "how"]
    return firm_year


def nearest_lbd_year(year, ctx):
    if year not in ctx["nearest"]:
        ctx["nearest"][year] = min(ctx["lbd_years"], key=lambda y: (abs(y - year), y))
    return ctx["nearest"][year]


def lbd_any(t, ctx):
    if t not in ctx["lbd_any"]:
        found = defaultdict(set)
        for (_, idv), cids in ctx["lbd_index"][t].items():
            found[idv].update(cids)
        ctx["lbd_any"][t] = {k: tuple(sorted(v)) for k, v in found.items()}
    return ctx["lbd_any"][t]


def lookup(source, t, label, idv, year, ctx):
    if source == "register":
        return [(cid, label + " from the register", 0) for cid in ctx["register"][t].get(idv, ())]
    if year and ctx["lbd_years"]:
        # the same year, or the nearest lbd year for a survey year the lbd does not cover yet
        link_year = nearest_lbd_year(year, ctx)
        how = label + " in the lbd that year" if link_year == year else label + " in the lbd in the nearest lbd year"
        return [(cid, how, link_year) for cid in ctx["lbd_index"][t].get((link_year, idv), ())]
    return [(cid, label + " in the lbd in any year", 0) for cid in lbd_any(t, ctx).get(idv, ())]


def data_chunk(chunk, info, years, keep, acc, ctx):
    # a row is kept for a company through the first id that leads to it, lbd ids before register ids
    canon, found = {}, {}
    for source, t in ctx["plan"]:
        for col in info["keys"].get(t, []):
            if col not in canon:
                canon[col] = canon_ids(chunk[col])
            values = canon[col].values
            label = id_label(t, col, info)
            for pos in np.flatnonzero(canon[col].isin(ctx["arrays"][(source, t)]).values & keep):
                for cid, how, link_year in lookup(source, t, label, values[pos], int(years[pos]), ctx):
                    found.setdefault((pos, cid), (how + info["year_note"], link_year))
    if found:
        pairs = sorted(found)
        tags = [(cid, found[(pos, cid)][0], int(years[pos]), found[(pos, cid)][1]) for pos, cid in pairs]
        acc["parts"].append(tagged_part(chunk, [pos for pos, _ in pairs], tags, acc["source"]))


def lbd_covers(lbd_kinds):
    # the id kinds the lbd index can give, ALPHA included when it can be read off a multi unit FIRMID
    return set(lbd_kinds) | ({"ALPHA"} if "FIRMID" in lbd_kinds else set())


def data_context(index, lbd_years, companies, linked, lbd_kinds):
    # register ids are used for a company not found in the lbd, for EIN and ALPHA when ALSO_MATCH_REGISTER_EIN_ALPHA,
    # and for any id kind the lbd files do not hold, such as BRID, or CFN when the lbd has no CFN column
    covered = lbd_covers(lbd_kinds)
    register = {t: defaultdict(set) for t in KEY_TYPES}
    for cid, co in companies.items():
        for t, values in co["ids"].items():
            firm_wide = ALSO_MATCH_REGISTER_EIN_ALPHA and t in ("EIN", "ALPHA")
            if cid in linked and not firm_wide and t in covered:
                continue
            for v in values:
                register[t][v].add(cid)
    register = {t: {v: tuple(sorted(c)) for v, c in m.items()} for t, m in register.items() if m}
    plan = [("lbd", t) for t in KEY_TYPES if index.get(t)] + [("register", t) for t in KEY_TYPES if t in register]
    arrays = {}
    for source, t in plan:
        ids = {idv for _, idv in index[t]} if source == "lbd" else set(register[t])
        arrays[(source, t)] = np.array(sorted(ids), dtype=object)
    return dict(plan=plan, lbd_index=index, lbd_any={}, lbd_years=sorted(lbd_years), nearest={}, register=register,
                arrays=arrays)


def measure_list(dataset):
    return MEASURES_BY_DATASET.get(dataset, MEASURES)


def establishment_units(part, columns):
    # the LBDNUM of a row, otherwise its establishment id, so a plant held twice is counted once. empty when neither
    main = key_columns(columns, second=False)
    unit = pd.Series("", index=part.index, dtype=object)
    for t in ("ESTAB", "LBDNUM"):
        if t in main:
            ids = canon_ids(part[main[t][0]])
            unit = unit.where(ids == "", t + " " + ids)
    return unit.values


def measure_rows(part, dataset, partial):
    columns = [c for c in part.columns if c not in TAGS]
    unit = ""
    if dataset in ESTABLISHMENT_DATASETS:
        unit = establishment_units(part, columns)
    rows = []
    for label, names in measure_list(dataset):
        col = pick(columns, names)
        if col is None:
            continue
        rows.append(pd.DataFrame({"company_id": part["company_id"].values, "year": part["row_year"].values,
                                  "dataset": dataset, "measure": label, "source_column": col,
                                  "value": numbers(part[col]).values, "unit": unit,
                                  "matched_on": part["matched_on"].values, "partial": int(partial)}))
    return rows


def row_hashes(part):
    # one number per row from the company, the year, the column names and every value, each written the same way
    # whatever the file type, so a row that two files hold gets the same number
    cols = sorted(c for c in part.columns if c not in TAGS)
    frame = pd.DataFrame({str(i): as_text(part[c]).str.strip().str.replace(r"\.0+$", "", regex=True).values
                          for i, c in enumerate(cols)})
    frame["names"] = "|".join(cols)
    frame["company"] = part["company_id"].values
    frame["year"] = part["row_year"].values
    return hash_rows(frame)


def is_detail_file(path):
    return bool(DETAIL_WORDS & set(words(os.path.basename(path)[:-len(data_ext(path))])))


def log_measure_names(dataset, parts):
    # names only, so the measure names can be matched to the codebook after the first run
    sample = pd.concat([p.head(1000) for p in parts], ignore_index=True, sort=False) if parts else None
    if sample is None or not len(sample):
        return
    columns = [c for c in sample.columns if c not in TAGS]
    for label, names in measure_list(dataset):
        col = pick(columns, names)
        log(f"  {dataset} {label}: " + (str(col) if col is not None else "none of " + ", ".join(names)), screen=False)
    number_cols = [c for c in columns if numbers(sample[c]).notna().mean() > 0.5]
    log(f"  {dataset} number columns: " + ", ".join(str(c) for c in number_cols[:120]), screen=False)


def pull_dataset(dataset, files, ctx, folder, signature, private_dir, reports):
    writer = open_extract(private_dir, dataset, extract_columns(files))
    ctx = dict(ctx, new_acc=lambda p: dict(parts=[], source=short_path(p)))
    out = dict(rows=[], found=set(), first_years=[])
    seen, copies, samples = np.array([], dtype="uint64"), 0, []
    for path in files:
        acc, report = read_or_resume(path, dataset, "data", None, data_chunk, ctx, folder, signature)
        reports.append(report)
        part = acc["part"]
        if len(part):
            # a row two files hold, as in a copy under another name, is kept once
            keys = row_hashes(part)
            fresh = ~np.isin(keys, seen)
            seen = np.union1d(seen, keys)
            copies += int((~fresh).sum())
            part = part[fresh].reset_index(drop=True)
        report.update(rows_kept=len(part), companies=part["company_id"].nunique() if len(part) else 0)
        if not len(part):
            continue
        write_extract(writer, part)
        samples.append(part.head(1000))
        if is_detail_file(path):
            log(f"  {os.path.basename(path)} looks like a tfp, product or material file, its rows are in the extract "
                "and are not summed into the measures")
        else:
            out["rows"] += measure_rows(part, dataset, report["status"] != "ok")
        if dataset == "LBDFIRM":
            out["first_years"].append(lbdfirm_first_years(part))
        out["found"] |= set(part["company_id"])
    close_extract(writer)
    if copies:
        log(f"{dataset}: some rows were held by more than one file and were kept once. see run_log.txt")
        log(f"  {copies:,} such {dataset} rows", screen=False)
    log_measure_names(dataset, samples)
    log(f"{dataset}: {len(out['found'])} companies found", screen=False)
    log(f"  {dataset} extract: {writer['rows']:,} rows", screen=False)
    return out


MEASURE_COLUMNS = ["company_id", "company_name", "year", "dataset", "measure", "source_column", "value", "rows_summed",
                   "rows_missing", "rows_from_partly_read_files", "units", "note", "how_matched"]


def measure_units(dataset, label):
    if dataset in ("CSB", "BDSPF"):
        return "as stored. a compustat item keeps compustat units (EMP in thousands, dollars in millions)"
    if label == "employment":
        return "employees as stored"
    return "as stored, not converted. census dollar items are usually in $1,000, check the codebook"


def measure_note(dataset):
    notes = {"ASM": "sampled plants only, not the whole firm",
             "ACES": "a company year can hold industry rows and a total row, check rows_summed and the codebook",
             "AIES": "a company year can hold company, industry and establishment rows, check rows_summed and the codebook",
             "RADS": "the r and d survey ids are often missing or in another format (CES technical note 23-08), so a "
                     "company not found here may still have done research"}
    return notes.get(dataset, "")


def measures_table(rows, companies):
    if not rows:
        return pd.DataFrame(columns=MEASURE_COLUMNS)
    long = pd.concat(rows, ignore_index=True, sort=False)
    # an establishment held by two files of one dataset, or twice in a file, is counted once for each measure
    dup = (long["unit"] != "") & long.duplicated(["company_id", "year", "dataset", "measure", "unit"])
    if dup.any():
        for dataset, n in long[dup].groupby("dataset").size().items():
            log(f"{dataset}: some establishments appear more than once in a year and were counted once. see run_log.txt")
            log(f"  {n:,} {dataset} measure rows dropped as repeats of an establishment", screen=False)
        long = long[~dup]
    g = long.groupby(["company_id", "year", "dataset", "measure"])
    table = pd.DataFrame({
        "source_column": g["source_column"].agg(lambda s: " or ".join(sorted(set(s)))),
        "value": g["value"].sum(min_count=1),
        "rows_summed": g["value"].count(),
        "rows_missing": g["value"].size() - g["value"].count(),
        "rows_from_partly_read_files": g["partial"].sum(),
        "how_matched": g["matched_on"].agg(lambda s: "; ".join(sorted(set(s)))),
    }).reset_index()
    table["units"] = [measure_units(d, m) for d, m in zip(table["dataset"], table["measure"])]
    table["note"] = [measure_note(d) for d in table["dataset"]]
    for dataset in ("ACES", "AIES"):
        if (table.loc[table["dataset"] == dataset, "rows_summed"] > 1).any():
            log(f"{dataset}: some company years hold more than one row, such as one per industry or a total next to the "
                "detail. check rows_summed in measures_long.csv and the codebook before using the sums")
    table["company_name"] = table["company_id"].map(lambda c: companies[c]["company_name"])
    order = {d: i for i, d in enumerate(dataset_list())}
    labels = {m: i for i, (m, _) in enumerate(MEASURES)}
    table["_d"] = table["dataset"].map(lambda d: order.get(d, 99))
    table["_m"] = table["measure"].map(lambda m: labels.get(m, 99))
    table = table.sort_values(["company_id", "year", "_d", "_m", "measure"]).reset_index(drop=True)
    return table[MEASURE_COLUMNS]


def panel_table(firm_year, measures, companies):
    base = firm_year.drop(columns=["company_name"]).rename(
        columns={c: "LBD_" + c for c in ["firmids", "number_of_firmids", "establishments", "employment", "payroll",
                                         "main_naics", "states"]})
    base["in_lbd"] = True
    base["year"] = base["year"].astype("int64")
    if len(measures):
        m = measures.copy()
        m["year"] = m["year"].astype("int64")
        m["column"] = m["dataset"] + "_" + m["measure"]
        wide = m.set_index(["company_id", "year", "column"])["value"].unstack("column").reset_index()
        wide.columns.name = None
        ordered = []
        labels = []
        for d in dataset_list():
            for label, _ in measure_list(d):
                labels.append(d + "_" + label)
        ordered = [c for c in labels if c in wide.columns] + sorted(c for c in wide.columns if c not in labels and
                                                                     c not in ("company_id", "year"))
        wide = wide[["company_id", "year"] + ordered]
        panel = base.merge(wide, on=["company_id", "year"], how="outer")
    else:
        panel = base
    panel["in_lbd"] = panel["in_lbd"].eq(True)
    # counts stay whole numbers on rows that come only from a survey, where they are blank
    for c in ("LBD_number_of_firmids", "LBD_establishments", "LBD_states"):
        panel[c] = [("" if pd.isna(v) else int(v)) for v in panel[c]]
    panel.insert(1, "company_name", panel["company_id"].map(lambda c: companies[c]["company_name"]))
    front = ["company_id", "company_name", "year", "in_lbd"]
    panel = panel[front + [c for c in panel.columns if c not in front]]
    return panel.sort_values(["company_id", "year"]).reset_index(drop=True)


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
Counts of companies from a public list that were found in Census business datasets inside the research data center.
The list is OpenAlex institutions that publish AI papers (the workbook Census candidates by year), which is public.
The companies were first matched by name to the Business Register by match_candidates_to_br.py, then linked to the
Longitudinal Business Database and the other datasets of the project by get_firm_data.py.

What is in this folder
counts_for_review.csv and this file, nothing else. The unit is a company on the public list. The counts say how many
companies were used, how many were linked to the Longitudinal Business Database, and how many were found in each
dataset named. There are no company names, ids, places, industries, dollar amounts, employment figures, row counts,
file paths or lists of companies.

Rounding
Every count is rounded with the table commonly used for unweighted counts in research data center output: to the
nearest 10 below 100, the nearest 50 below 1,000, the nearest 100 below 10,000, the nearest 500 below 100,000, the
nearest 1,000 below 1,000,000, and to four significant digits above that. Counts under 15 are shown as <15. This
rule must be confirmed with the research data center administrator before release.

One run only
Request the counts of one run only. Runs with other settings (tiers, years, hand decisions) count overlapping sets of
companies, and counts from two runs must not be released together, since their differences could narrow a count
shown as <15.
"""


def review_name(dataset, number):
    # a dataset name typed by hand could hold anything, so only a short plain name goes to the review folder
    if dataset in DATASET_WORDS or (dataset.isalnum() and len(dataset) <= 8):
        return dataset
    return "other dataset " + str(number)


def write_review(base, stamp, counts):
    review_dir = os.path.join(base, REVIEW_FOLDER, "run_" + stamp)
    os.makedirs(review_dir, exist_ok=True)
    rounded = pd.DataFrame([(item, census_round(n)) for item, n in counts], columns=["item", "rounded_count"])
    rounded.to_csv(os.path.join(review_dir, "counts_for_review.csv"), index=False)
    with open(os.path.join(review_dir, "README_for_reviewer.txt"), "w", encoding="utf-8") as fh:
        fh.write(REVIEW_README)
    return review_dir, rounded


def write_csv(table, folder, name, year_columns=("year",)):
    output_years(table, list(year_columns)).to_csv(os.path.join(folder, name), index=False, encoding="utf-8-sig")


def write_excel(folder, tables):
    try:
        import openpyxl  # noqa: F401
    except ImportError:
        log("openpyxl is missing, so there is no firm_data.xlsx. the csv files hold the same tables")
        return
    try:
        with pd.ExcelWriter(os.path.join(folder, "firm_data.xlsx")) as writer:
            for sheet, table, years in tables:
                if len(table) > EXCEL_ROWS:
                    log(f"  {sheet} is too long for excel, it is in the csv file only")
                    continue
                output_years(table, list(years)).to_excel(writer, sheet_name=sheet, index=False)
    except Exception as e:
        log(f"firm_data.xlsx not written ({type(e).__name__}), the csv files hold the same tables")


def write_outputs(private_dir, tables):
    # csv first, so a failed excel write loses nothing. every table here holds ids and stays in the confidential folder
    for name, sheet, table, years in tables:
        write_csv(table, private_dir, name, years)
    write_excel(private_dir, [(sheet, table, years) for name, sheet, table, years in tables])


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


def new_run_folder(base):
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    private_dir = os.path.join(base, PRIVATE_FOLDER, "run_" + stamp)
    n = 2
    while os.path.exists(private_dir):
        private_dir = os.path.join(base, PRIVATE_FOLDER, f"run_{stamp}_{n}")
        n += 1
    os.makedirs(private_dir, exist_ok=True)
    return private_dir, os.path.basename(private_dir)[len("run_"):]


def wanted_years():
    # YEARS may be written as [2017] or ["2017"]. anything that is not a year stops the run before it starts
    years = set()
    for y in YEARS:
        text = str(y).strip()
        if not re.match(r"^\d{4}(\.0+)?$", text):
            stop("YEARS holds " + repr(y) + ", which is not a year. write it as YEARS = [2017, 2018], or [] for every year")
        years.add(int(float(text)))
    return years


def file_kinds(paths):
    kinds = set()
    for p in paths:
        kinds.update(key_columns(peek_columns(p) or [], second=False))
    return kinds


def need_key_types(files):
    # only the id kinds the other datasets carry are indexed from the lbd, which keeps memory down
    kinds = set()
    for dataset, paths in files.items():
        if dataset != "LBD":
            kinds |= file_kinds(paths)
    return [t for t in KEY_TYPES if t in kinds and t != "BRID"]


def warn_uncovered(files, lbd_kinds):
    if not files.get("LBD"):
        log("no lbd files, so the other datasets are matched on the register ids only")
        return
    covered = lbd_covers(lbd_kinds)
    for dataset, paths in files.items():
        if dataset == "LBD" or not paths:
            continue
        lacking = [t for t in KEY_TYPES if t in file_kinds(paths) and t not in covered and t != "BRID"]
        if lacking:
            log(f"note: {dataset} files hold {' and '.join(lacking)} ids, which the lbd files do not have, so those are "
                "matched on the register ids")


def summary_table(facts, used_rows, companies, link, firm_year, reports, found):
    reports = pd.DataFrame(reports)
    items = [("match run used", facts["match_file"]),
             ("companies in best_match.csv", used_rows["company_id"].nunique()),
             ("companies used", len(companies)),
             ("companies used because of their tier", sum(1 for c in companies.values() if any(w.startswith("tier") for w in c["why"]))),
             ("companies used because the use column says yes", sum(1 for c in companies.values() if "use column says yes" in c["why"])),
             ("companies used with no register id", sum(1 for c in companies.values() if not any(c["ids"].values())))]
    items += [(f"companies with a register {t}, linked to the LBD through it", f"{n}, {k}") for t, n, k in facts["key_use"]]
    items += [("companies linked to the LBD", firm_year["company_id"].nunique()),
              ("FIRMIDs linked", len(owners_by_firm(facts["assign"]))),
              ("company years in the LBD", len(firm_year)),
              ("direct register id links not used, outside the register years or a new FIRMID next to them. some of these "
               "company years are still linked by following the FIRMID", len(facts["dropped"])),
              ("companies seen by the register only in years the lbd does not reach, linked in the nearest lbd year",
               COUNTS["clamped"]),
              ("lbd rows held by more than one file, counted once", COUNTS["lbd copies"]),
              ("companies with more than one FIRMID in a year", firm_year.loc[firm_year["several_firmids_in_year"].astype(bool), "company_id"].nunique()),
              ("companies whose FIRMIDs change between years", firm_year.loc[firm_year["firmids_changed_from_last_year"].astype(bool), "company_id"].nunique()),
              ("companies with an employment jump", firm_year.loc[firm_year["employment_jump"].astype(bool), "company_id"].nunique()),
              ("FIRMIDs linked to more than one company", sum(1 for c in owners_by_firm(facts["assign"]).values() if len(c) > 1))]
    rd = set(firm_year.loc[firm_year["main_naics"].astype(str).str.startswith(RD_NAICS), "company_id"])
    items += [("linked companies in research intensive industries (main NAICS " + " ".join(RD_NAICS) + ")", len(rd)),
              ("of those, found in RADS", len(rd & set(found.get("RADS", ()))))]
    for dataset in dataset_list():
        mine = reports[reports["dataset"] == dataset] if len(reports) else reports
        if not len(mine):
            items.append((dataset + " files read", 0))
            continue
        main_step = mine[mine["step"] == STEP_NAMES["link"]] if dataset == "LBD" else mine
        items.append((dataset + " files read", len(main_step)))
        items.append((dataset + " rows read", int(main_step["rows_read"].sum())))
        if dataset == "LBD":
            items.append(("LBD establishment rows kept", int(mine.loc[mine["step"] == STEP_NAMES["lbd"], "rows_kept"].sum())))
        else:
            items.append((dataset + " rows kept", int(mine["rows_kept"].sum())))
            items.append(("companies found in " + dataset, len(found.get(dataset, ()))))
    items += [("files found that could not be opened", COUNTS["could not open"]),
              ("files read only in part or skipped while reading", facts["not_ok"]),
              ("files taken from outside the project folder", len(OUTSIDE)),
              ("minutes", round(facts["minutes"], 1))]
    if SEARCH_STOPPED_EARLY:
        items.append(("search incomplete, it stopped at the time limit", "yes"))
    return pd.DataFrame(items, columns=["item", "value"], dtype=object)


FILES_COLUMNS = ["step", "dataset", "file", "year", "rows_read", "rows_kept", "companies", "key_columns", "year_column",
                 "status", "minutes", "from_checkpoint", "outside_project"]


def link_lbd(lbd_files, companies, checkpoints, match_file, reports):
    with open(match_file, "rb") as fh:
        match_hash = hashlib.sha256(fh.read()).hexdigest()
    company_key = sorted((c, sorted((t, sorted(v)) for t, v in co["ids"].items())) for c, co in companies.items())
    sig_link = run_signature("link", match_hash, company_key, sorted(YEARS_WANTED), MAX_ROWS_PER_FILE)
    raw, lbd_years, lbd_kinds = link_to_lbd(lbd_files, companies, checkpoints, sig_link, reports)
    links, dropped = filter_links(raw, companies, lbd_years)
    link = link_summary(links)
    log(f"{len({k[0] for k in links})} of {len(companies)} companies used were linked to {len(link['firms'])} lbd "
        "FIRMIDs", screen=False)
    key_use = report_key_use(companies, links, lbd_files)
    sig_lbd = run_signature("lbd", sig_link, sorted(link["firms"]))
    return dict(raw=raw, links=links, dropped=dropped, link=link, lbd_years=lbd_years, lbd_kinds=lbd_kinds,
                key_use=key_use, sig_lbd=sig_lbd)


def pull_datasets(files, ctx, checkpoints, sig_data, private_dir, reports):
    measure_parts, found, first_years = [], {}, []
    for dataset in dataset_list():
        if dataset == "LBD" or not files.get(dataset):
            continue
        out = pull_dataset(dataset, files[dataset], ctx, checkpoints, sig_data, private_dir, reports)
        measure_parts += out["rows"]
        found[dataset] = out["found"]
        first_years += out["first_years"]
    if files.get("RADS"):
        log("note: the r and d surveys often lack standard ids or hold them in another format (CES technical note "
            "23-08). summary.csv compares the linked companies in research intensive industries with those found in RADS")
    return measure_parts, found, first_years


def end_message(started, rounded, private_dir, review_dir, not_ok):
    if SEARCH_STOPPED_EARLY:
        log("WARNING the file search hit its time limit, so some datasets or years may be missing")
    log(f"done in {(time.time() - started) / 60:.1f} min")
    for _, r in rounded.iterrows():
        log(f"{r['item']}: {r['rounded_count']} (rounded)")
    if not_ok:
        log(f"WARNING {not_ok} files were skipped or read only in part. files_read.csv and run_log.txt say which, and "
            "measures_long.csv counts the rows taken from them")
    if COUNTS["could not open"]:
        log(f"WARNING {COUNTS['could not open']} files found could not be opened and are tried again on the next run. "
            "run_log.txt says which")
    log("confidential tables and extracts (firm_year_panel.csv is the main table): " + private_dir)
    log("rounded counts for disclosure review: " + review_dir)


def main():
    global SEARCH_STOPPED_EARLY, YEARS_WANTED
    started = time.time()
    SEARCH_STOPPED_EARLY = False
    YEARS_WANTED = wanted_years()
    base = output_base()
    # the match run is found before the run folder is made, so a run with no match leaves no empty folder behind
    match_file = find_match_run()
    SEARCH_STOPPED_EARLY = False
    private_dir, stamp = new_run_folder(base)
    start_log(os.path.join(private_dir, "run_log.txt"))
    log("confidential results and this log go to " + private_dir)

    companies, used_rows = read_best_match(match_file)
    write_csv(used_rows, private_dir, "companies_used.csv", ())
    if not companies:
        stop("no company in best_match.csv is used. check USE_TIERS at the top or the use column in best_match.csv")

    files = find_dataset_files(base)
    if not any(files.values()):
        stop("no census dataset files found. delete " + PATHS_FILE + " next to this script, or put the paths or folders "
             "of the files in DATASET_FILES at the top, and run again")
    lbd_files = files.get("LBD", [])
    checkpoints = os.path.join(base, PRIVATE_FOLDER, "checkpoints")
    reports = []
    linking = link_lbd(lbd_files, companies, checkpoints, match_file, reports)
    warn_uncovered(files, linking["lbd_kinds"])
    need_types = need_key_types(files)
    lbd = extract_lbd(lbd_files, linking["link"], checkpoints, linking["sig_lbd"], private_dir, reports, need_types)
    firm_year = firm_year_table(lbd["rollup"], linking["link"], lbd["assign"], companies, lbd["has_first"])
    link_table = lbd_link_table(linking["raw"], linking["dropped"], lbd["assign"], lbd["rollup"], companies)
    if len(firm_year):
        ok = firm_year[(firm_year["employment"] > 0) & firm_year["payroll"].notna()]
        if len(ok):
            median = float((ok["payroll"] / ok["employment"]).median())
            log(f"lbd payroll per employee, median over company years: {median:,.1f}. about 30 to 150 means payroll is "
                "in thousands of dollars", screen=False)

    linked = set(firm_year["company_id"]) | {k[0] for k in linking["links"]}
    ctx = data_context(lbd["index"], linking["lbd_years"], companies, linked, linking["lbd_kinds"])
    assign_key = sorted((k, sorted(v.items())) for k, v in lbd["assign"].items())
    sig_data = run_signature("data", linking["sig_lbd"], assign_key, sorted(linking["lbd_years"]), need_types,
                             ALSO_MATCH_REGISTER_EIN_ALPHA, sorted((t, sorted(m.items())) for t, m in ctx["register"].items()))
    measure_parts, found, first_years = pull_datasets(files, ctx, checkpoints, sig_data, private_dir, reports)
    del ctx, lbd["index"]

    firm_year = use_lbdfirm_first_years(firm_year, first_years)
    measures = measures_table(measure_parts, companies)
    panel = panel_table(firm_year, measures, companies)
    files_read = pd.DataFrame(reports, columns=FILES_COLUMNS)
    not_ok = files_read.loc[~files_read["status"].isin(["ok"]), "file"].nunique()
    facts = dict(match_file=match_file, key_use=linking["key_use"], assign=lbd["assign"], dropped=linking["dropped"],
                 not_ok=not_ok, minutes=(time.time() - started) / 60)
    summary = summary_table(facts, used_rows, companies, linking["link"], firm_year, reports, found)
    write_outputs(private_dir, [("summary.csv", "Summary", summary, ()),
                                ("companies_used.csv", "Companies Used", used_rows, ()),
                                ("firm_year_panel.csv", "Firm Year Panel", panel, ("year", "first_year")),
                                ("measures_long.csv", "Measures Long", measures, ("year",)),
                                ("lbd_link.csv", "LBD Link", link_table, ("year",)),
                                ("firm_year_lbd.csv", "Firm Year LBD", firm_year, ("year", "first_year")),
                                ("files_read.csv", "Files Read", files_read, ())])

    # rounded counts of public list companies only, nothing else leaves for review
    counts = [("companies used", len(companies)), ("companies linked to the LBD", firm_year["company_id"].nunique())]
    counts += [("companies found in " + review_name(d, i + 1), len(c)) for i, (d, c) in enumerate(found.items())]
    review_dir, rounded = write_review(base, stamp, counts)
    end_message(started, rounded, private_dir, review_dir, not_ok)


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
        # only the kind of error and where, since the message can quote a confidential value
        log(f"the run stopped with {type(error).__name__}{where_it_failed(error)}. set SHOW_ERROR_DETAILS = True at the "
            "top and run again to see the full message. the checkpoints are kept")
        if SHOW_ERROR_DETAILS:
            raise
        sys.exit(1)
    finally:
        if opened_by_double_click():
            try:
                input("press Enter to close this window")
            except EOFError:
                pass
