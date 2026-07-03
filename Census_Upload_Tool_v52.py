# ============================================================
# Acquisition Census File Migration Tool  ·  v3.3
# ============================================================
# CHANGES FROM v3.2:
#  [E1] Company (Organisation) creation logic absorbed from
#       create_company.py — runs FIRST when the
#       "Create Org Detail Dashboard Info" button is pressed.
#  [E2] Module-level: COMPANY CONSTANTS added
#  [E3] Module-level: COMPANY SOAP HELPERS added
#       (pure requests/lxml — no zeep dependency required)
#  [E4] _run_cc_import rewritten:
#         STEP A → Company get-or-create  (Human_Resources API)
#         STEP B → Cost-center loop       (Financial_Management API)
#  [E5] Confirmation dialog updated to reflect company-first flow
#  [E6] CSV execution report now includes a COMPANY row
#  [E7] _save_cc_report() helper extracted to avoid duplication
#  [FIX] SyntaxError in process_data bare-try loop corrected
# ============================================================

import customtkinter as ctk
import tkinter as tk
import sys
from tkinter import filedialog, messagebox, ttk
import pandas as pd
import numpy as np
import re
import openpyxl
from openpyxl.formula.translate import Translator
import threading
import os
import json
import datetime
import logging
import platform
import subprocess
import time
import copy
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

# ── Optional PIL ──────────────────────────────────────────────
try:
    from PIL import Image as PilImage
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False

# ── Optional Workday libs ─────────────────────────────────────
try:
    import requests
    from lxml import etree
    WORKDAY_LIBS_AVAILABLE = True
except ImportError:
    WORKDAY_LIBS_AVAILABLE = False

# ============================================================
# CONSTANTS
# ============================================================
NULL_VALUES  = {'', 'nan', 'none', 'nat', 'null', '<na>',
                '-', 'n/a', '#n/a', 'na'}
DATE_FORMATS = ["%Y-%m-%d", "%d-%m-%Y", "%m-%d-%Y",
                "%Y/%m/%d", "%d/%m/%Y", "%m/%d/%Y"]

APP_TITLE         = "Acquisition Census File Migration Tool"
APP_VERSION       = "v3.3"
LOGO_FILENAME     = "company_logo.png"
LOGO_DISPLAY_W    = 160
LOGO_DISPLAY_H    = 50
LOGO_FALLBACK_TXT = "🏢  HRBP Suite"

# Static Cost Center import constants
CC_ORG_SUBTYPE_ID    = "Cost_Center"
CC_AVAILABILITY_DATE = "1990-01-01"
CC_IS_ACTIVE         = True

# ★ [E2] Company (Organisation) constants
COMPANY_ORG_SUBTYPE_NAME  = "Company"
COMPANY_AVAILABILITY_DATE = "1990-01-01"
INCLUDED_IN_REFERENCE_ID  = "CH_ALL"
BU_ORG_TYPE_NAME     = "Business Units"
BU_ORG_SUBTYPE_NAME  = "Business Units"
BU_AVAILABILITY_DATE = "1990-01-01"
LOCATION_TYPE_WID_OFFICE   = "7d078e66967b1055fd9042079a3b06c2"
# ★ Location constants
LOCATION_PHONE_DEVICE_WID  = "7d078e66967b1054fef4e1a6810ac09c"
LOCATION_DEFAULT_USAGE     = "BUSINESS SITE"
LOCATION_DEFAULT_TIME_PROFILE = "Standard_Hours_40"
LOCATION_DEFAULT_LOCALE    = "en_US"
LOCATION_SHEET_NAME        = "New Location Details"
_LOC_COUNTRY_ALPHA3 = {
	"US": "USA", "CA": "CAN", "MX": "MEX", "GB": "GBR",
	"IN": "IND", "AU": "AUS", "FR": "FRA", "DE": "DEU",
	"ES": "ESP", "SG": "SGP", "NZ": "NZL", "IE": "IRL",
	"ZA": "ZAF", "PH": "PHL", "BR": "BRA", "FI": "FIN",
	"DK": "DNK", "CH": "CHE", "AT": "AUT", "BE": "BEL",
	"NL": "NLD", "NO": "NOR", "SE": "SWE", "PL": "POL",
	"IL": "ISR", "AE": "ARE",
}
_LOC_TZ_MAP = {
	"Eastern":  "EST5EDT",
	"Central":  "CST6CDT",
	"Mountain": "MST7MDT",
	"Pacific":  "PST8PDT",
	"Alaska":   "AKST9AKDT",
	"Hawaii":   "HST10",
}
_LOC_LANG_MAP = {
	"English": "en_US",
	"French":  "fr_FR",
	"Spanish": "es_ES",
	"German":  "de_DE",
}

# ============================================================
# ACQ JOB REQUISITION SEQUENCE GENERATOR CONSTANTS
# ============================================================
#
#  Sequence Name         : ACQ Job Requisition ID
#  Sequence_Generator_ID : SEQUENCE_GENERATOR-3-226  ← Named ID (NOT WID)
#  Format                : ACQ_JR[Seq]
#  Padding               : 6   →  ACQ_JR000001, ACQ_JR000002 …
#  Increment By          : 1
#
#  NOTE: "SEQUENCE_GENERATOR-3-226" is a Named Sequence_Generator_ID.
#        A real WID is always a 32-char hex string.
#        type = "Sequence_Generator_ID"  ← correct
#        type = "WID"                    ← WRONG (causes SOAP Fault)
#
ACQ_SEQUENCE_NAMED_ID  = "SEQUENCE_GENERATOR-3-226"
ACQ_FORMAT_EXPECTED    = "ACQ_JR[Seq]"
ACQ_PADDING_EXPECTED   = 6
ACQ_INCREMENT_EXPECTED = 1
ACQ_PREFIX_EXPECTED    = "ACQ_JR"
# ============================================================
# ACQ POSITION ID SEQUENCE GENERATOR CONSTANTS
# ============================================================
ACQ_POSITION_NAMED_ID  = "SEQUENCE_GENERATOR-3-216"
ACQ_POSITION_FORMAT    = "ACQ_P[Seq]"
ACQ_POSITION_PADDING   = 6
ACQ_POSITION_INCREMENT = 1
ACQ_POSITION_PREFIX    = "ACQ_P"
# ============================================================
# ACQUISITION REPORT — RaaS CONSTANTS
# ============================================================
ACQ_REPORT_NAMESPACE  = (
    "urn:com.workday.report/"
    "NEW_Acquisition_-_Review_by_Acquired_Company"
)
ACQ_REPORT_NAME       = (
    "NEW_Acquisition_-_Review_by_Acquired_Company"
)
# ── Prompt parameter names as defined in the Workday report ──
# To verify exact names: in Workday open the report →
# Actions → Web Service → View URLs → copy the URL with
# prompts filled in. The query-string keys ARE the param names.
ACQ_REPORT_PARAM_ACQUIRED_FROM = (
    "Acquired_From"
)
ACQ_REPORT_PARAM_EFFECTIVE_DATE = "Effective_as_of_Date"

# ============================================================
# WORKDAY DYNAMIC CONFIG
# ============================================================
WD_CONFIG_FILE       = "workday_config.json"
WD_API_VERSION_ORDER = [
    "v44.1", "v44.0", "v43.2", "v43.1", "v43.0",
    "v42.2", "v42.1", "v42.0", "v45.0", "v46.0", "v46.1",
]

WD_DEFAULT_CONFIG = {
    "SANDBOX": {
        "tenant":            "harriscomputer",
        "username":          "ISU_API_CENSUS",
        "password":          "",
        "availability_date": CC_AVAILABILITY_DATE,
        "is_active":         CC_IS_ACTIVE,
        "org_subtype_id":    CC_ORG_SUBTYPE_ID,
        "hosts": [
            "wd3-impl-services1.workday.com",
            "wd2-impl-services1.workday.com",
            "wd5-impl-services1.workday.com",
            "wd10-impl-services1.workday.com",
        ],
    },
    "PRODUCTION": {
        "tenant":            "harriscomputer",
        "username":          "ISU_API_CENSUS",
        "password":          "",
        "availability_date": CC_AVAILABILITY_DATE,
        "is_active":         CC_IS_ACTIVE,
        "org_subtype_id":    CC_ORG_SUBTYPE_ID,
        "hosts": [
            "wd3-services1.myworkday.com",
            "wd5-services1.myworkday.com",
            "wd2-services1.myworkday.com",
            "services1.myworkday.com",
        ],
    },
    "api_version_order":    WD_API_VERSION_ORDER,
    "remember_credentials": False,
}


def load_wd_config() -> dict:
    if not os.path.exists(WD_CONFIG_FILE):
        try:
            with open(WD_CONFIG_FILE, "w") as fh:
                json.dump(WD_DEFAULT_CONFIG, fh, indent=2)
        except Exception as exc:
            logging.error(f"[WD Config] Write error: {exc}")
        return copy.deepcopy(WD_DEFAULT_CONFIG)
    try:
        with open(WD_CONFIG_FILE, "r") as fh:
            loaded = json.load(fh)
        for env in ("SANDBOX", "PRODUCTION"):
            loaded.setdefault(env, {})
            for k, v in WD_DEFAULT_CONFIG[env].items():
                loaded[env].setdefault(k, v)
        loaded.setdefault("api_version_order",    WD_API_VERSION_ORDER)
        loaded.setdefault("remember_credentials", False)
        return loaded
    except Exception as exc:
        logging.error(f"[WD Config] Parse error: {exc}")
        return copy.deepcopy(WD_DEFAULT_CONFIG)


def save_wd_config(config: dict) -> bool:
    try:
        with open(WD_CONFIG_FILE, "w") as fh:
            json.dump(config, fh, indent=2)
        return True
    except Exception as exc:
        logging.error(f"[WD Config] Save error: {exc}")
        return False


# ============================================================
# LOGGING
# ============================================================
logging.basicConfig(
    filename="app_debug.log",
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] (Line: %(lineno)d) - %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S"
)
ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")


# ============================================================
# MODULE-LEVEL UTILITIES
# ============================================================
def standardize_header(text):
    if pd.isna(text) or text is None:
        return ""
    return re.sub(r'\s+', ' ', str(text).lower().strip())


def parse_date(val_str):
    if not val_str:
        return None
    date_clean = str(val_str).strip().split(' ')[0]
    for fmt in DATE_FORMATS:
        try:
            return datetime.datetime.strptime(date_clean, fmt).date()
        except ValueError:
            continue
    return None


def clean_cell_value(val):
    if pd.isna(val):
        return np.nan
    v_str = str(val).strip()
    return np.nan if v_str.lower() in NULL_VALUES else v_str


def _get_report_dir(file_path: str) -> str:
    try:
        abs_path = os.path.abspath(file_path)
        dir_path = os.path.dirname(abs_path)
        if dir_path and os.path.isdir(dir_path):
            return dir_path
    except Exception:
        pass
    return os.path.expanduser("~")


# ============================================================
# ★ [E3] COMPANY (ORGANISATION) SOAP HELPERS
# ============================================================


def company_generate_reference_id(company_name: str) -> str:
    """
    Derive a Workday-safe Organization_Reference_ID.
    Example: 'ClearData Networks, Inc.' → 'CLEARDATA_NETWORKS_INC'
    """
    cleaned = re.sub(r"[^\w\s]", "", company_name)
    ref_id  = re.sub(r"\s+", "_", cleaned.strip()).upper()
    return ref_id[:60]


def company_extract_from_excel(file_path: str) -> str:
    """
    Parse the 'Org Detail Dashboard' tab and return the Company Name.
    Expected layout:
        Row N   : 'Company'
        Row N+1 : 'Name'
        Row N+2 : <Company Name>   ← returned
    """
    if file_path.lower().endswith(".csv"):
        df = pd.read_csv(file_path, header=None)
    else:
        df = pd.read_excel(
            file_path,
            sheet_name="Org Detail Dashboard",
            header=None,
            engine="openpyxl",
        )

    num_rows = len(df)
    num_cols = len(df.columns)

    for row_i in range(num_rows):
        for col_j in range(num_cols):
            cell = str(df.iloc[row_i, col_j]).strip()
            if cell != "Company":
                continue
            for r in range(row_i, min(row_i + 10, num_rows)):
                for c in range(num_cols):
                    if str(df.iloc[r, c]).strip() != "Name":
                        continue
                    for m in range(r + 1, min(r + 10, num_rows)):
                        for n in range(num_cols):
                            val = str(df.iloc[m, n]).strip()
                            if val and val.lower() != "nan":
                                return val

    raise ValueError(
        "Could not find the Company Name in 'Org Detail Dashboard'.\n"
        "Expected pattern:\n"
        "  Row N  : 'Company'\n"
        "  Row N+1: 'Name'\n"
        "  Row N+2: <Company Name>"
    )


def _company_wsse_header(username: str, password: str, tenant: str) -> str:
    """Build a WS-Security UsernameToken SOAP header block."""
    pw_type = (
        "http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-"
        "username-token-profile-1.0#PasswordText"
    )
    return (
        "  <soapenv:Header>\n"
        "    <wsse:Security soapenv:mustUnderstand=\"1\">\n"
        "      <wsse:UsernameToken>\n"
        f"        <wsse:Username>{username}@{tenant}</wsse:Username>\n"
        f"        <wsse:Password Type=\"{pw_type}\">{password}</wsse:Password>\n"
        "      </wsse:UsernameToken>\n"
        "    </wsse:Security>\n"
        "  </soapenv:Header>"
    )


def _company_envelope(header: str, body: str) -> str:
    """Wrap header + body in a SOAP Envelope."""
    return (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<soapenv:Envelope\n'
        '  xmlns:soapenv="http://schemas.xmlsoap.org/soap/envelope/"\n'
        '  xmlns:bsvc="urn:com.workday/bsvc"\n'
        '  xmlns:wsse="http://docs.oasis-open.org/wss/2004/01/'
        'oasis-200401-wss-wssecurity-secext-1.0.xsd">\n'
        f"{header}\n"
        "  <soapenv:Body>\n"
        f"{body}\n"
        "  </soapenv:Body>\n"
        "</soapenv:Envelope>"
    )


def company_build_get_soap_by_name(
        api_version: str,
        org_name:    str,       # kept for signature compat
        username:    str,
        password:    str,
        tenant:      str,
        page:        int = 1,
) -> str:
    """
    [FIX v3.7] — REMOVE ALL Request_Criteria

    HISTORY OF FAILURES:
      v3.4  Added Organization_Name to Request_Criteria     → HTTP 500
      v3.5  Added Response_Group                            → HTTP 500
      v3.6  Added Organization_Subtype_Reference            → HTTP 500

    ROOT CAUSE (FINAL):
      ANY element added to Request_Criteria or Response_Group
      for Get_Organizations in Workday HR API v44.1 causes HTTP 500.

      The ONLY working form is a bare paginated request —
      proven by v3.3 which returned HTTP 200, 9 pages, 8,435 orgs.

    FIX v3.7:
      [FIX-11] REMOVED Organization_Subtype_Reference from
               Request_Criteria. It caused HTTP 500 in v3.6.
      [FIX-12] Restored pure pagination-only request (v3.3 structure).
      [FIX-13] Parser debug logging (first 5 names) will now
               actually execute since HTTP 200 is restored.
               This tells us EXACTLY what Workday is returning.
    """
    header = _company_wsse_header(username, password, tenant)
    body = (
        f'    <bsvc:Get_Organizations_Request'
        f' bsvc:version="{api_version}">\n'
        # ── NO Request_Criteria — ANY element here causes HTTP 500 ──
        # ── NO Response_Group  — ANY element here causes HTTP 500 ──
        # ── Pagination ONLY — the only form that returns HTTP 200  ──
        "      <bsvc:Response_Filter>\n"
        "        <bsvc:Count>999</bsvc:Count>\n"
        f"        <bsvc:Page>{page}</bsvc:Page>\n"
        "      </bsvc:Response_Filter>\n"
        "    </bsvc:Get_Organizations_Request>"
    )
    return _company_envelope(header, body)

def company_parse_get_by_name_response(
        xml_text:    str,
        search_name: str,
        log_fn=print,
) -> dict:
    """
    [FIX v3.6]
    Match by BOTH Organization_Name AND Organization_Reference_ID.
    Logs first 5 org names/IDs seen so mismatches are visible in log.

    [FIX-9] Added Reference_ID match:
            Derives expected ref_id from search_name
            (e.g. 'ClearData Networks, Inc.' → 'CLEARDATA_NETWORKS_INC')
            and checks each org's Reference_ID against it.
            This catches cases where the name casing or punctuation
            in Workday differs from the source file.

    [FIX-10] Added "first 5 names seen" debug log so the operator can
             confirm what Workday IS returning and diagnose mismatches.
    """
    result = {
        "found":              False,
        "wid":                None,
        "org_name":           "",
        "included_in_ch_all": False,
    }

    if not xml_text or not xml_text.strip():
        return result

    _not_found = (
        "invalid id value",
        "is not a valid id value",
        "not a valid id value for type",
    )
    if any(p in xml_text.lower() for p in _not_found):
        return result

    if not WORKDAY_LIBS_AVAILABLE:
        return result

    # ── Derive expected Reference_ID from search_name ──────────────────
    # e.g. 'ClearData Networks, Inc.' → 'CLEARDATA_NETWORKS_INC'
    _expected_ref_id = re.sub(r"[^\w\s]", "", search_name)
    _expected_ref_id = re.sub(
        r"\s+", "_", _expected_ref_id.strip()
    ).upper()[:60]

    try:
        root = etree.fromstring(xml_text.encode("utf-8"))
        bns  = "urn:com.workday/bsvc"
        ns   = {"bsvc": bns}

        total_el = root.find(".//bsvc:Total_Results", ns)
        if total_el is None or int(total_el.text or "0") == 0:
            log_fn("    ℹ️  Total_Results = 0 — no orgs returned.")
            return result

        _total_count = int(total_el.text or "0")
        log_fn(
            f"    ℹ️  Total Company orgs returned: {_total_count}"
            f" — searching for '{search_name}'…"
        )
        log_fn(
            f"    ℹ️  Expected Reference_ID: '{_expected_ref_id}'"
        )

        _search_lower = search_name.strip().lower()
        _debug_seen   = []   # first 5 names for diagnostic log

        for org_el in root.findall(".//bsvc:Organization", ns):

            # ── Read org Reference_IDs ─────────────────────────────────
            _org_ref_id  = ""
            _org_wid     = None

            for id_el in org_el.findall(
                ".//bsvc:Organization_Reference/bsvc:ID", ns
            ):
                _id_type = id_el.get(f"{{{bns}}}type", "")
                if _id_type == "WID":
                    _org_wid = id_el.text
                elif _id_type in (
                    "Organization_Reference_ID",
                    "Company_Reference_ID"
                ):
                    _org_ref_id = (id_el.text or "").strip()

            # ── Read org name (may be absent in some responses) ────────
            name_el   = org_el.find(".//bsvc:Organization_Name", ns)
            _org_name = (name_el.text or "").strip() if name_el is not None else ""

            # ── Debug: collect first 5 for log ─────────────────────────
            if len(_debug_seen) < 5:
                _debug_seen.append(
                    f"Name='{_org_name}'  RefID='{_org_ref_id}'"
                )

            # ── Match by NAME (exact, then partial) ────────────────────
            _name_match = False
            if _org_name:
                _fn_clean  = _org_name.lower().strip()
                _src_clean = _search_lower.strip()
                _fn_words  = set(
                    re.sub(r"[^a-z0-9 ]", "", _fn_clean).split()
                )
                _src_words = set(
                    re.sub(r"[^a-z0-9 ]", "", _src_clean).split()
                )
                _common    = _fn_words & _src_words
                _name_match = (
                    _fn_clean == _src_clean
                    or (
                        len(_src_words) > 0
                        and len(_common) >= max(1, len(_src_words) - 1)
                    )
                )

            # ── Match by REFERENCE_ID ──────────────────────────────────
            _ref_match = (
                _org_ref_id.upper() == _expected_ref_id
                if _org_ref_id else False
            )

            if not _name_match and not _ref_match:
                continue

            # ── Match found ────────────────────────────────────────────
            _match_by = (
                "NAME+REFID" if (_name_match and _ref_match)
                else "NAME"  if _name_match
                else "REFID"
            )
            log_fn(
                f"    ✅ Match found (by {_match_by}):\n"
                f"       Workday Name  : '{_org_name}'\n"
                f"       Search Name   : '{search_name}'\n"
                f"       Workday RefID : '{_org_ref_id}'\n"
                f"       Expected RefID: '{_expected_ref_id}'"
            )

            result["found"]    = True
            result["org_name"] = _org_name or search_name
            result["wid"]      = _org_wid

            # ── WID fallback B: any ID with type=WID ──────────────────
            if result["wid"] is None:
                for id_el in org_el.findall(".//bsvc:ID", ns):
                    if (id_el.get(f"{{{bns}}}type") == "WID"
                            and id_el.text):
                        result["wid"] = id_el.text
                        break

            # ── WID fallback C: regex 32-char hex ─────────────────────
            if result["wid"] is None:
                _m = re.search(r'\b([0-9a-fA-F]{32})\b', xml_text)
                if _m:
                    result["wid"] = _m.group(1)
                    log_fn(
                        f"    ℹ️  WID from regex fallback: {result['wid']}"
                    )

            # ── Check Included In CH_ALL ───────────────────────────────
            for id_el in org_el.findall(
                ".//bsvc:Included_In_Organization_Reference/bsvc:ID",
                ns
            ):
                if (
                    id_el.get(f"{{{bns}}}type")
                    == "Organization_Reference_ID"
                    and id_el.text == INCLUDED_IN_REFERENCE_ID
                ):
                    result["included_in_ch_all"] = True
                    break

            log_fn(
                f"    ℹ️  WID={result['wid']}  "
                f"IncludedIn={result['included_in_ch_all']}"
            )
            break   # stop after first match

        # ── Debug: show first 5 names seen ────────────────────────────
        if _debug_seen:
            log_fn(
                "    🔬 First 5 orgs in response (debug):\n"
                + "\n".join(f"       [{i+1}] {v}"
                            for i, v in enumerate(_debug_seen))
            )

        if not result["found"]:
            log_fn(
                f"    ℹ️  '{search_name}' not found by name or "
                f"RefID '{_expected_ref_id}' "
                f"among {_total_count} Company orgs."
            )

    except Exception as exc:
        log_fn(f"    ⚠ Parse error (Get_Organizations by name): {exc}")

    return result
    
def company_build_get_soap(
        api_version: str,
        org_ref_id:  str,
        username:    str,
        password:    str,
        tenant:      str,
        id_type:     str = "Organization_Reference_ID",
) -> str:
    """
    [FIX v3.7] Removed Response_Group entirely.
    Request_References alone is sufficient — Workday returns
    Organization_Data by default for a direct reference lookup.
    Response_Group causes HTTP 500 on Get_Organizations.
    """
    header = _company_wsse_header(username, password, tenant)
    body = (
        f'    <bsvc:Get_Organizations_Request'
        f' bsvc:version="{api_version}">\n'
        "      <bsvc:Request_References>\n"
        "        <bsvc:Organization_Reference>\n"
        f'          <bsvc:ID bsvc:type="{id_type}">'
        f"{org_ref_id}</bsvc:ID>\n"
        "        </bsvc:Organization_Reference>\n"
        "      </bsvc:Request_References>\n"
        # ── NO Response_Group — causes HTTP 500 ──────────────────
        "    </bsvc:Get_Organizations_Request>"
    )
    return _company_envelope(header, body)


def company_build_upsert_soap(
        api_version: str,
        company_name: str,
        org_ref_id: str,
        username: str,
        password: str,
        tenant: str,
        include_in_ref_id: str = None,
) -> str:
    """
    Build Add_Update_Organization SOAP request.
    Pass include_in_ref_id to set 'Included in' container.
    """
    header   = _company_wsse_header(username, password, tenant)
    esc_name = (
        company_name
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )
    included_in_xml = ""
    if include_in_ref_id:
        included_in_xml = (
            "\n        <bsvc:Add_Container_Organization_Reference>\n"
            f'          <bsvc:ID bsvc:type="Organization_Reference_ID">'
            f"{include_in_ref_id}</bsvc:ID>\n"
            "        </bsvc:Add_Container_Organization_Reference>"
        )
    body = (
        f'    <bsvc:Organization_Add_Update bsvc:version="{api_version}">\n'
        f'      <bsvc:Organization_Data bsvc:Effective_Date="{COMPANY_AVAILABILITY_DATE}">\n'
        f"        <bsvc:Organization_Reference_ID>{org_ref_id}"
        f"</bsvc:Organization_Reference_ID>\n"
        f"        <bsvc:Organization_Name>{esc_name}</bsvc:Organization_Name>\n"
        f"        <bsvc:Organization_Code>{esc_name}</bsvc:Organization_Code>\n"
        "        <bsvc:Include_Organization_Code_In_Name>false"
        "</bsvc:Include_Organization_Code_In_Name>\n"
        "        <bsvc:Include_Organization_ID_in_Name>false"
        "</bsvc:Include_Organization_ID_in_Name>\n"
        "        <bsvc:Include_Leader_In_Name>false"
        "</bsvc:Include_Leader_In_Name>\n"
        "        <bsvc:Frozen_Status>false</bsvc:Frozen_Status>\n"
        "        <bsvc:Job_Management_Enabled>false"
        "</bsvc:Job_Management_Enabled>\n"
        "        <bsvc:Position_Management_Enabled>false"
        "</bsvc:Position_Management_Enabled>\n"
        f"        <bsvc:Availability_Date>{COMPANY_AVAILABILITY_DATE}"
        f"</bsvc:Availability_Date>\n"        
        "        <bsvc:Organization_Type_Reference>\n"
        "          <bsvc:Organization_Type_Name>Company"
        "</bsvc:Organization_Type_Name>\n"
        "        </bsvc:Organization_Type_Reference>\n"
        "        <bsvc:Organization_Subtype_Reference>\n"
        f"          <bsvc:Organization_Subtype_Name>"
        f"{COMPANY_ORG_SUBTYPE_NAME}</bsvc:Organization_Subtype_Name>\n"
        "        </bsvc:Organization_Subtype_Reference>\n"
        "        <bsvc:Organization_Visibility_Reference>\n"
        "          <bsvc:Organization_Visibility_Name>Everyone"
        "</bsvc:Organization_Visibility_Name>\n"
        "        </bsvc:Organization_Visibility_Reference>"
        f"{included_in_xml}\n"
        "      </bsvc:Organization_Data>\n"
        "    </bsvc:Organization_Add_Update>"
    )
    return _company_envelope(header, body)


def company_parse_get_response(xml_text: str, log_fn=print) -> dict:
    result = {
        "found":              False,
        "wid":                None,
        "org_name":           "",
        "included_in_ch_all": False,
    }
    _not_found_phrases = (
        "invalid id value",
        "is not a valid id value",
        "not a valid id value for type",
    )
    if any(p in xml_text.lower() for p in _not_found_phrases):
        # ── Log the raw fault so we know WHICH type failed ────────────
        log_fn(
            f"    ℹ️  Workday returned 'Invalid ID' — "
            f"record NOT found with this ID type.\n"
            f"    Raw (first 300 chars): {xml_text[:300]}"
        )
        return result

    if not WORKDAY_LIBS_AVAILABLE:
        return result

    try:
        root = etree.fromstring(xml_text.encode("utf-8"))
        bns  = "urn:com.workday/bsvc"
        ns   = {"bsvc": bns}

        total_el = root.find(".//bsvc:Total_Results", ns)
        if total_el is None or int(total_el.text or "0") == 0:
            log_fn("    ℹ️  Total_Results = 0 — record not found.")
            return result

        result["found"] = True

        # ── Priority 1: standard bsvc:type="WID" ──────────────────────
        for id_el in root.findall(
                ".//bsvc:Organization_Reference/bsvc:ID", ns):
            if id_el.get(f"{{{bns}}}type") == "WID":
                result["wid"] = id_el.text
                log_fn(f"    ℹ️  WID from bsvc:type=WID: {id_el.text}")
                break

        # ── Priority 2: ANY ID element with type="WID" ────────────────
        if result["wid"] is None:
            for id_el in root.findall(".//bsvc:ID", ns):
                if id_el.get(f"{{{bns}}}type") == "WID" and id_el.text:
                    result["wid"] = id_el.text
                    log_fn(f"    ℹ️  WID from .//bsvc:ID[@type=WID]: {id_el.text}")
                    break

        # ── Priority 3: System_ID="WD-I" fallback ─────────────────────
        if result["wid"] is None:
            for id_el in root.findall(".//bsvc:ID", ns):
                sys_id = id_el.get(f"{{{bns}}}System_ID", "")
                if sys_id == "WD-I" and id_el.text:
                    result["wid"] = id_el.text
                    log_fn(
                        f"    ℹ️  WID from System_ID=WD-I "
                        f"(fallback): {id_el.text}"
                    )
                    break

        # ── Priority 4: Regex — 32-char hex WID ───────────────────────
        if result["wid"] is None:
            import re as _re
            _wid_match = _re.search(
                r'\b([0-9a-fA-F]{32})\b', xml_text
            )
            if _wid_match:
                result["wid"] = _wid_match.group(1)
                log_fn(
                    f"    ℹ️  WID from regex 32-char hex: {result['wid']}"
                )

        name_el = root.find(".//bsvc:Organization_Name", ns)
        if name_el is not None:
            result["org_name"] = (name_el.text or "").strip()

        for id_el in root.findall(
                ".//bsvc:Included_In_Organization_Reference/bsvc:ID", ns):
            if (id_el.get(f"{{{bns}}}type") == "Organization_Reference_ID"
                    and id_el.text == INCLUDED_IN_REFERENCE_ID):
                result["included_in_ch_all"] = True
                break

    except Exception as exc:
        log_fn(f"⚠ Parse error (Get_Organizations): {exc}")

    return result


def company_parse_upsert_response(xml_text: str, log_fn=print) -> dict:
    result = {"success": False, "wid": None, "error": ""}
    if not WORKDAY_LIBS_AVAILABLE:
        result["error"] = "lxml not available"
        return result
    try:
        root = etree.fromstring(xml_text.encode("utf-8"))
        bns  = "urn:com.workday/bsvc"
        ns   = {"bsvc": bns}

        fault_el = root.find(".//faultstring")
        if fault_el is not None:
            result["error"] = (fault_el.text or "Unknown SOAP fault").strip()
            return result

        # ── Try standard bsvc:type="WID" first ─────────────────────────
        for id_el in root.findall(".//bsvc:Organization_Reference/bsvc:ID", ns):
            if id_el.get(f"{{{bns}}}type") == "WID":
                result["wid"] = id_el.text
                break

        # ── Fallback: Integration_ID_Reference System_ID="WD-I" ─────────
        # Workday v44+ returns <wd:ID wd:System_ID="WD-I">2501$966</wd:ID>
        # instead of bsvc:type="WID" — this IS the internal Workday ID.
        if result["wid"] is None:
            for id_el in root.findall(
                    ".//bsvc:Integration_ID_Reference/bsvc:ID", ns):
                sys_id = id_el.get(f"{{{bns}}}System_ID", "")
                if sys_id == "WD-I" and id_el.text:
                    result["wid"] = id_el.text
                    break

        if result["wid"] is None:
            all_ids = root.findall(".//bsvc:ID", ns)
            available = [
                f"type={el.get(f'{{{bns}}}type')} "
                f"sys={el.get(f'{{{bns}}}System_ID')} "
                f"val={el.text}"
                for el in all_ids
            ]
            log_fn(
                f"    ⚠️  No WID found in response.\n"
                f"    Available IDs: {available}"
            )

        result["success"] = True

    except Exception as exc:
        result["error"] = str(exc)
    return result


def company_get_hr_endpoint(fm_endpoint: str) -> str:
    """
    Derive the Human_Resources SOAP endpoint from the
    Financial_Management endpoint discovered at login.
    """
    return fm_endpoint.replace(
        "/Financial_Management/", "/Human_Resources/"
    )

# ============================================================
# ★ BU (BUSINESS UNIT) SOAP HELPERS
# ============================================================

def bu_extract_from_excel(file_path: str) -> list:
    """
    Parse the 'Org Detail Dashboard' tab and return Business Units.
    Expected layout:
        Row N   : 'Business Unit'
        Row N+1 : 'Name'  |  'M Code'  | ...
        Row N+2+: <BU data rows>
    Stops at an empty first cell or a known section header.
    """
    if file_path.lower().endswith(".csv"):
        df = pd.read_csv(file_path, header=None)
    else:
        df = pd.read_excel(
            file_path,
            sheet_name="Org Detail Dashboard",
            header=None,
            engine="openpyxl",
        )

    business_units = []
    in_bu_section  = False
    headers        = []
    STOP_SECTIONS  = {"Acquired From", "Company", "Countries", "Cost Center"}

    for row_i in range(len(df)):
        row_vals = [
            str(df.iloc[row_i, c]).strip()
            if not pd.isna(df.iloc[row_i, c]) else ""
            for c in range(len(df.columns))
        ]
        first_cell = row_vals[0] if row_vals else ""

        if first_cell == "Business Unit" and not in_bu_section:
            in_bu_section = True
            continue

        if in_bu_section and first_cell in STOP_SECTIONS:
            break

        if in_bu_section:
            # Capture the header row — only requires "Name" as first cell
            # Remaps Excel placeholder names (Column1 → M Code, etc.)
            if not headers and first_cell == "Name":
                cleaned = []
                # ── Only remap Column1 → M Code when NO real
                # ── M Code column already exists in this row.
                # ── If both exist, Column1 → "" (skip it) so
                # ── the real M Code value is NOT overwritten.
                _real_mcode_exists = "M Code" in row_vals
                for h in row_vals:
                    if h == "Column1" and not _real_mcode_exists:
                        # Bridge files only: remap Column1 to M Code
                        cleaned.append("M Code")
                    elif h in (
                        "Column1", "Column2",
                        "Column3", "Column4"
                    ):
                        # Skip all placeholder Excel column names
                        cleaned.append("")
                    else:
                        cleaned.append(h)
                headers = cleaned
                continue

            # Capture data rows — only requires Name (first cell) to be non-blank
            if headers and first_cell:
                row_dict = {
                    headers[c]: row_vals[c]
                    for c in range(min(len(headers), len(row_vals)))
                    if headers[c]
                }
                business_units.append(row_dict)
            elif headers and not first_cell:
                break   # blank row → end of section

    return business_units


def bu_build_get_soap(
        api_version: str,
        m_code: str,
        username: str,
        password: str,
        tenant: str,
) -> str:
    """Build Get_Organizations SOAP request for a BU existence check."""
    header = _company_wsse_header(username, password, tenant)
    body = (
        f'    <bsvc:Get_Organizations_Request bsvc:version="{api_version}">\n'
        "      <bsvc:Request_References>\n"
        "        <bsvc:Organization_Reference>\n"
        f'          <bsvc:ID bsvc:type="Organization_Reference_ID">'
        f"{m_code}</bsvc:ID>\n"
        "        </bsvc:Organization_Reference>\n"
        "      </bsvc:Request_References>\n"        
        "    </bsvc:Get_Organizations_Request>"
    )
    return _company_envelope(header, body)


def bu_build_create_soap(
        api_version: str,
        bu_name: str,
        m_code: str,
        superior_m_code: str,
        username: str,
        password: str,
        tenant: str,
) -> str:
    """Build Add_Update_Organization SOAP request for BU creation."""
    header   = _company_wsse_header(username, password, tenant)
    esc_name = (
        bu_name
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )
    superior_xml = ""
    if superior_m_code:
        superior_xml = (
            "\n        <bsvc:Superior_Organization_Reference>\n"
            f'          <bsvc:ID bsvc:type="Organization_Reference_ID">'
            f"{superior_m_code}</bsvc:ID>\n"
            "        </bsvc:Superior_Organization_Reference>"
        )
    body = (
        f'    <bsvc:Organization_Add_Update bsvc:version="{api_version}">\n'
        f'      <bsvc:Organization_Data bsvc:Effective_Date="{BU_AVAILABILITY_DATE}">\n'
        f"        <bsvc:Organization_Reference_ID>{m_code}"
        f"</bsvc:Organization_Reference_ID>\n"
        f"        <bsvc:Organization_Name>{esc_name}</bsvc:Organization_Name>\n"
        f"        <bsvc:Organization_Code>{m_code}</bsvc:Organization_Code>\n"
        "        <bsvc:Include_Organization_Code_In_Name>false"
        "</bsvc:Include_Organization_Code_In_Name>\n"
        "        <bsvc:Include_Organization_ID_in_Name>false"
        "</bsvc:Include_Organization_ID_in_Name>\n"
        "        <bsvc:Include_Leader_In_Name>false"
        "</bsvc:Include_Leader_In_Name>\n"
        "        <bsvc:Frozen_Status>false</bsvc:Frozen_Status>\n"
        "        <bsvc:Job_Management_Enabled>false"
        "</bsvc:Job_Management_Enabled>\n"
        "        <bsvc:Position_Management_Enabled>false"
        "</bsvc:Position_Management_Enabled>\n"
        f"        <bsvc:Availability_Date>{BU_AVAILABILITY_DATE}"
        f"</bsvc:Availability_Date>\n"        
        "        <bsvc:Organization_Type_Reference>\n"
        f"          <bsvc:Organization_Type_Name>"
        f"{BU_ORG_TYPE_NAME}</bsvc:Organization_Type_Name>\n"
        "        </bsvc:Organization_Type_Reference>\n"
        "        <bsvc:Organization_Subtype_Reference>\n"
        f"          <bsvc:Organization_Subtype_Name>"
        f"{BU_ORG_SUBTYPE_NAME}</bsvc:Organization_Subtype_Name>\n"
        "        </bsvc:Organization_Subtype_Reference>\n"
        "        <bsvc:Organization_Visibility_Reference>\n"
        "          <bsvc:Organization_Visibility_Name>Everyone"
        "</bsvc:Organization_Visibility_Name>\n"
        "        </bsvc:Organization_Visibility_Reference>"
        f"{superior_xml}\n"
        "      </bsvc:Organization_Data>\n"
        "    </bsvc:Organization_Add_Update>"
    )
    return _company_envelope(header, body)


def bu_parse_get_response(xml_text: str, log_fn=print) -> dict:
    result = {"found": False, "wid": None, "org_name": ""}
    if not xml_text or not xml_text.strip():
        return result
    _not_found = (
        "invalid id value",
        "is not a valid id value",
        "not a valid id value for type",
    )
    if any(p in xml_text.lower() for p in _not_found):
        return result
    if not WORKDAY_LIBS_AVAILABLE:
        return result
    try:
        root = etree.fromstring(xml_text.encode("utf-8"))
        bns  = "urn:com.workday/bsvc"
        ns   = {"bsvc": bns}
        total_el = root.find(".//bsvc:Total_Results", ns)
        if total_el is None or int(total_el.text or "0") == 0:
            return result
        result["found"] = True

        # ── Try standard WID ──────────────────────────────────────────
        for id_el in root.findall(
                ".//bsvc:Organization_Reference/bsvc:ID", ns):
            if id_el.get(f"{{{bns}}}type") == "WID":
                result["wid"] = id_el.text
                break

        # ── Fallback: System_ID="WD-I" ────────────────────────────────
        if result["wid"] is None:
            for id_el in root.findall(
                    ".//bsvc:Integration_ID_Reference/bsvc:ID", ns):
                sys_id = id_el.get(f"{{{bns}}}System_ID", "")
                if sys_id == "WD-I" and id_el.text:
                    result["wid"] = id_el.text
                    break

        name_el = root.find(".//bsvc:Organization_Name", ns)
        if name_el is not None:
            result["org_name"] = (name_el.text or "").strip()
    except Exception as exc:
        log_fn(f"⚠ Parse error (BU Get_Organizations): {exc}")
    return result


def bu_parse_get_response(xml_text: str, log_fn=print) -> dict:
    result = {"found": False, "wid": None, "org_name": ""}
    if not xml_text or not xml_text.strip():
        return result
    _not_found = (
        "invalid id value",
        "is not a valid id value",
        "not a valid id value for type",
    )
    if any(p in xml_text.lower() for p in _not_found):
        return result
    if not WORKDAY_LIBS_AVAILABLE:
        return result
    try:
        root = etree.fromstring(xml_text.encode("utf-8"))
        bns  = "urn:com.workday/bsvc"
        ns   = {"bsvc": bns}

        total_el = root.find(".//bsvc:Total_Results", ns)
        if total_el is None or int(total_el.text or "0") == 0:
            return result

        # ── NEW: Verify the returned org IS a Business Unit ───────────
        # Without this check, a Company or Cost Center with the same
        # Reference_ID would cause a FALSE POSITIVE "EXISTS" result.
        _type_confirmed = False
        for _org_el in root.findall(".//bsvc:Organization", ns):
            # ── Check Organization_Type_Name ───────────────────────────
            _type_name_el = _org_el.find(
                ".//bsvc:Organization_Type_Reference"
                "/bsvc:Organization_Type_Name", ns
            )
            _type_name = (
                (_type_name_el.text or "").strip().lower()
                if _type_name_el is not None else ""
            )

            # ── Check Organization_Subtype_Name ────────────────────────
            _subtype_name_el = _org_el.find(
                ".//bsvc:Organization_Subtype_Reference"
                "/bsvc:Organization_Subtype_Name", ns
            )
            _subtype_name = (
                (_subtype_name_el.text or "").strip().lower()
                if _subtype_name_el is not None else ""
            )

            # Accept if type OR subtype contains "business unit"
            _is_bu = (
                "business unit" in _type_name
                or "business unit" in _subtype_name
            )

            # ── Accept if type OR subtype contains "business unit" ────────
            _is_bu = (
                "business unit" in _type_name
                or "business unit" in _subtype_name
            )

            # ── KEY FIX ────────────────────────────────────────────────────
            # Workday's Request_References lookup (Get by Reference_ID)
            # does NOT always return Organization_Type/Subtype fields.
            # Empty type string = Workday simply omitted it from response.
            # Only REJECT if type data IS present AND confirms a non-BU type.
            # (e.g. Type='Company' or Type='Cost_Center' → genuine mismatch)
            # Empty type + Total_Results > 0 = the org EXISTS — trust it.
            _type_is_present = bool(_type_name or _subtype_name)

            if _type_is_present and not _is_bu:
                log_fn(
                    f"    ⚠️  Org found — type CONFIRMED not Business Units:\n"
                    f"       Type    : '{_type_name}'\n"
                    f"       Subtype : '{_subtype_name}'\n"
                    f"       → Treated as NOT FOUND (confirmed wrong type)."
                )
                return result   # ← confirmed wrong type — reject

            # ── If type is empty: Workday omitted it — trust Total_Results ─
            if not _type_is_present:
                log_fn(
                    "    ℹ️  Type/Subtype not returned by Workday "
                    "(normal for Request_References lookup) "
                    "— trusting Total_Results > 0."
                )

            # ── KEY FIX 1: Extract WID from THIS org element ──────────────
            # Must be done INSIDE the loop while _org_el is in scope.
            # Searching from root AFTER the loop misses this scoped data.
            for id_el in _org_el.findall(
                    ".//bsvc:Organization_Reference/bsvc:ID", ns):
                if id_el.get(f"{{{bns}}}type") == "WID":
                    result["wid"] = id_el.text
                    break

            # ── Fallback A: any ID element with type=WID inside this org ──
            if result["wid"] is None:
                for id_el in _org_el.findall(".//bsvc:ID", ns):
                    if (id_el.get(f"{{{bns}}}type") == "WID"
                            and id_el.text):
                        result["wid"] = id_el.text
                        break

            log_fn(
                f"    ℹ️  WID extracted from org element: "
                f"{result['wid']}"
            )
            break  # ← KEY FIX 2: stop after first <Organization>

        result["found"] = True

        # ── Fallback B: search entire root for WID ────────────────────
        if result["wid"] is None:
            for id_el in root.findall(
                    ".//bsvc:Organization_Reference/bsvc:ID", ns):
                if id_el.get(f"{{{bns}}}type") == "WID":
                    result["wid"] = id_el.text
                    log_fn(
                        f"    ℹ️  WID from root search: "
                        f"{result['wid']}"
                    )
                    break

        # ── Fallback C: System_ID="WD-I" ─────────────────────────────
        if result["wid"] is None:
            for id_el in root.findall(
                    ".//bsvc:Integration_ID_Reference/bsvc:ID", ns):
                sys_id = id_el.get(f"{{{bns}}}System_ID", "")
                if sys_id == "WD-I" and id_el.text:
                    result["wid"] = id_el.text
                    log_fn(
                        f"    ℹ️  WID from WD-I fallback: "
                        f"{result['wid']}"
                    )
                    break

        # ── Fallback D: regex 32-char hex WID ─────────────────────────
        if result["wid"] is None:
            _wid_match = re.search(
                r'\b([0-9a-fA-F]{32})\b', xml_text
            )
            if _wid_match:
                result["wid"] = _wid_match.group(1)
                log_fn(
                    f"    ℹ️  WID from regex: {result['wid']}"
                )

        name_el = root.find(".//bsvc:Organization_Name", ns)
        if name_el is not None:
            result["org_name"] = (name_el.text or "").strip()

        log_fn(
            f"    ✅ BU found — "
            f"WID={result['wid']}  "
            f"Name='{result['org_name']}'"
        )

    except Exception as exc:
        log_fn(f"⚠ Parse error (BU Get_Organizations): {exc}")
    return result

def bu_parse_create_response(xml_text: str, log_fn=print) -> dict:
    """Parse Add_Update_Organization response for a Business Unit."""
    result = {"success": False, "wid": None, "error": ""}
    if not WORKDAY_LIBS_AVAILABLE:
        result["error"] = "lxml not available"
        return result
    try:
        root = etree.fromstring(xml_text.encode("utf-8"))
        bns  = "urn:com.workday/bsvc"
        ns   = {"bsvc": bns}

        fault_el = root.find(".//faultstring")
        if fault_el is not None:
            result["error"] = (fault_el.text or "Unknown SOAP fault").strip()
            return result

        # ── Try standard bsvc:type="WID" ──────────────────────────────
        for id_el in root.findall(
                ".//bsvc:Organization_Reference/bsvc:ID", ns):
            if id_el.get(f"{{{bns}}}type") == "WID":
                result["wid"] = id_el.text
                break

        # ── Fallback: System_ID="WD-I" ─────────────────────────────────
        if result["wid"] is None:
            for id_el in root.findall(
                    ".//bsvc:Integration_ID_Reference/bsvc:ID", ns):
                sys_id = id_el.get(f"{{{bns}}}System_ID", "")
                if sys_id == "WD-I" and id_el.text:
                    result["wid"] = id_el.text
                    break

        result["success"] = True

    except Exception as exc:
        result["error"] = str(exc)
    return result
    
# ============================================================
# ★ ACQUIRED FROM ORG SOAP HELPERS
# ============================================================

def acquired_from_extract_from_excel(file_path: str) -> dict:
    """
    Parse the 'Org Detail Dashboard' tab and return Acquired From data.
    Expected layout:
        Row N   : 'Acquired From'             ← section label
        Row N+1 : 'Name'  | (optional 'Ref ID') ← header row
        Row N+2+: <org_name> | (optional <ref_id>) ← data row
    Returns: {"org_name": str, "reference_id": str}
    NOTE: 'Ref ID' column is OPTIONAL.
          If missing, reference_id is auto-generated from org_name.
    """

    if file_path.lower().endswith(".csv"):
        df = pd.read_csv(file_path, header=None)
    else:
        df = pd.read_excel(
            file_path,
            sheet_name="Org Detail Dashboard",
            header=None,
            engine="openpyxl",
        )

    num_rows = len(df)
    num_cols = len(df.columns)
    # ── Accepted variants of the Ref ID column header ─────────────
    _REF_ID_VARIANTS = {
        "ref id", "reference id", "ref_id",
        "reference_id", "refid", "ref. id",
    }

    for row_i in range(num_rows):
        for col_j in range(num_cols):
            cell = str(df.iloc[row_i, col_j]).strip()
            if cell != "Acquired From":
                continue
            # ── Found section label — scan for header row ─────────
            for r in range(row_i + 1, min(row_i + 8, num_rows)):
                header_row = [
                    str(df.iloc[r, c]).strip()
                    for c in range(num_cols)
                ]
                name_col   = None
                ref_id_col = None
                for c, hdr in enumerate(header_row):
                    _h = hdr.lower().strip()
                    if _h == "name":
                        name_col = c
                    elif _h in _REF_ID_VARIANTS:
                        ref_id_col = c
                # ── 'Name' column required; 'Ref ID' is optional ──
                if name_col is None:
                    continue
                # ── Scan multiple data rows below header ──────────
                for m in range(r + 1, min(r + 8, num_rows)):
                    org_name = str(
                        df.iloc[m, name_col]
                    ).strip()
                    # Skip blank / nan rows
                    if not org_name or org_name.lower() in (
                        "nan", "none", "nat", "null", "<na>",
                        "", "name"
                    ):

                        continue
                    # ── Get Ref ID if column exists ────────────────
                    ref_id = ""
                    if ref_id_col is not None:
                        ref_id = str(
                            df.iloc[m, ref_id_col]
                        ).strip()
                        if ref_id.lower() in (
                            "nan", "none", "nat", "null", "<na>", ""
                        ):
                            ref_id = ""
                    # ── Auto-generate Ref ID from org_name ─────────
                    if not ref_id:
                        _cleaned = re.sub(r"[^\w\s]", "", org_name)
                        ref_id = re.sub(
                            r"\s+", "_",
                            _cleaned.strip()
                        ).upper()[:60]
                    return {
                        "org_name":     org_name,
                        "reference_id": ref_id,
                    }

    raise ValueError(
        "Could not find 'Acquired From' section with a 'Name' "
        "column in 'Org Detail Dashboard' tab.\n"
        "Expected layout:\n"
        "  Row N   : 'Acquired From'\n"
        "  Row N+1 : 'Name'  (optionally 'Ref ID')\n"
        "  Row N+2+: <company name>"
    )


def acquired_from_build_create_soap(
        api_version: str,
        org_name:    str,
        reference_id: str,
        username:    str,
        password:    str,
        tenant:      str,
) -> str:
    """
    Build Organization_Add_Update SOAP envelope for Acquired From org.
    Org Type    : Acquired From (Do Not Change)
    Org Subtype : Product
    Visibility  : Everyone
    """
    header   = _company_wsse_header(username, password, tenant)
    esc_name = (
        org_name
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )
    body = (
        f'    <bsvc:Organization_Add_Update'
        f' bsvc:version="{api_version}">\n'
        '      <bsvc:Organization_Data'
        ' bsvc:Effective_Date="1990-01-01">\n'
        f"        <bsvc:Organization_Reference_ID>"
        f"{reference_id}</bsvc:Organization_Reference_ID>\n"
        f"        <bsvc:Organization_Name>{esc_name}"
        f"</bsvc:Organization_Name>\n"
        f"        <bsvc:Organization_Code>{reference_id}"
        f"</bsvc:Organization_Code>\n"
        "        <bsvc:Include_Organization_ID_in_Name>false"
        "</bsvc:Include_Organization_ID_in_Name>\n"
        "        <bsvc:Availability_Date>1990-01-01"
        "</bsvc:Availability_Date>\n"
        "        <bsvc:Include_Organization_Code_In_Name>false"
        "</bsvc:Include_Organization_Code_In_Name>\n"
        "        <bsvc:Include_Leader_In_Name>false"
        "</bsvc:Include_Leader_In_Name>\n"
        "        <bsvc:Frozen_Status>false</bsvc:Frozen_Status>\n"
        "        <bsvc:Organization_Type_Reference>\n"
        "          <bsvc:Organization_Type_Name>"
        "Acquired From (Do Not Change)"
        "</bsvc:Organization_Type_Name>\n"
        "        </bsvc:Organization_Type_Reference>\n"
        "        <bsvc:Organization_Subtype_Reference>\n"
        "          <bsvc:Organization_Subtype_Name>Product"
        "</bsvc:Organization_Subtype_Name>\n"
        "        </bsvc:Organization_Subtype_Reference>\n"
        "        <bsvc:Organization_Visibility_Reference>\n"
        "          <bsvc:Organization_Visibility_Name>Everyone"
        "</bsvc:Organization_Visibility_Name>\n"
        "        </bsvc:Organization_Visibility_Reference>\n"
        "      </bsvc:Organization_Data>\n"
        "    </bsvc:Organization_Add_Update>"
    )
    return _company_envelope(header, body)


def acquired_from_parse_create_response(
        xml_text: str,
        log_fn=print,
) -> dict:
    result = {"success": False, "wid": None, "error": ""}
    if not WORKDAY_LIBS_AVAILABLE:
        result["error"] = "lxml not available"
        return result
    try:
        root = etree.fromstring(xml_text.encode("utf-8"))
        bns  = "urn:com.workday/bsvc"
        ns   = {"bsvc": bns}

        fault_el = root.find(".//faultstring")
        if fault_el is not None:
            result["error"] = (
                fault_el.text or "Unknown SOAP fault"
            ).strip()
            return result

        # ── Try all standard paths ───────────────────────────────────────
        for path in (
            ".//bsvc:Integration_ID_Reference/bsvc:ID",
            ".//bsvc:Organization_Reference/bsvc:ID",
        ):
            for id_el in root.findall(path, ns):
                if id_el.get(f"{{{bns}}}type") == "WID":
                    result["wid"] = id_el.text
                    break
            if result["wid"]:
                break

        # ── Fallback: System_ID="WD-I" ──────────────────────────────────
        if result["wid"] is None:
            for id_el in root.findall(
                    ".//bsvc:Integration_ID_Reference/bsvc:ID", ns):
                sys_id = id_el.get(f"{{{bns}}}System_ID", "")
                if sys_id == "WD-I" and id_el.text:
                    result["wid"] = id_el.text
                    break

        result["success"] = True
    except Exception as exc:
        result["error"] = str(exc)
    return result
    
# ============================================================
# ★ LOCATION SOAP HELPERS
# ============================================================

def location_get_val(row, keys, default=""):
    """
    Safely retrieve a value from a pandas Series/dict row
    by trying multiple possible column names.
    """
    for k in keys:
        if k in row.index if hasattr(row, "index") else k in row:
            v = str(row[k]).strip()
            if v and v.lower() != "nan":
                return v
    return default


def location_extract_from_excel(file_path: str) -> list:
    """
    Parse the 'New Location Details' tab and return a list of row dicts.
    Finds the header row that contains 'Name' / 'Location Name', then
    reads every non-blank row below it as one location.
    """
    if file_path.lower().endswith(".csv"):
        raw = pd.read_csv(file_path, header=None, dtype=str)
    else:
        raw = pd.read_excel(
            file_path,
            sheet_name=LOCATION_SHEET_NAME,
            header=None,
            dtype=str,
            engine="openpyxl",
        )
    raw = raw.fillna("")

    # ── locate the header row ────────────────────────────────
    header_idx = None
    for r in range(len(raw)):
        row_vals = [str(v).strip().lower() for v in raw.iloc[r]]
        if any(v in ("name", "location name", "location") for v in row_vals):
            header_idx = r
            break

    if header_idx is None:
        raise ValueError(
            f"Could not find a header row in '{LOCATION_SHEET_NAME}'.\n"
            "Expected a row containing 'Name' or 'Location Name'."
        )

    if file_path.lower().endswith(".csv"):
        df = pd.read_csv(file_path, dtype=str, skiprows=header_idx)
    else:
        df = pd.read_excel(
            file_path,
            sheet_name=LOCATION_SHEET_NAME,
            dtype=str,
            skiprows=header_idx,
            engine="openpyxl",
        )

    df.fillna("", inplace=True)
    df.columns = (
        df.columns.astype(str)
        .str.replace(r"\n|\r", " ", regex=True)
        .str.strip()
    )

    # de-duplicate column names (handles duplicate "Reference ID" columns)
    cols  = list(df.columns)
    seen  = {}
    for i, c in enumerate(cols):
        if c in seen:
            cols[i] = f"{c}.{seen[c]}"
            seen[c] += 1
        else:
            seen[c] = 1
    df.columns = cols

    locations = []
    for _, row in df.iterrows():
        loc_name = location_get_val(
            row, ["Name", "Location Name", "Location"]
        )
        if not loc_name:
            continue
        locations.append(row.to_dict())

    return locations


def location_check_exists(
    hr_endpoint: str,
    api_version: str,
    username: str,
    password: str,
    tenant: str,
    location_name: str,
    log_fn=print,
) -> dict:
    """
    Call Get_Locations_Request to check whether a location already exists.
    Returns: found (bool), wid (str|None)
    """
    result = {"found": False, "wid": None}
    esc = (
        location_name
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )
    header = _company_wsse_header(username, password, tenant)
    body = (
        f'    <bsvc:Get_Locations_Request bsvc:version="{api_version}">\n'
        "      <bsvc:Request_Criteria>\n"
        f"        <bsvc:Location_Name>{esc}</bsvc:Location_Name>\n"
        "      </bsvc:Request_Criteria>\n"
        "      <bsvc:Response_Group>\n"
        "        <bsvc:Include_Reference>true</bsvc:Include_Reference>\n"
        "        <bsvc:Include_Location_Data>true"
        "</bsvc:Include_Location_Data>\n"
        "      </bsvc:Response_Group>\n"
        "    </bsvc:Get_Locations_Request>"
    )
    soap = _company_envelope(header, body)
    try:
        resp = cc_send_soap_request(
            hr_endpoint, soap, "Get_Locations",
            max_retries=2, log_fn=log_fn,
        )
        if resp is None or resp.status_code != 200:
            return result
        if not WORKDAY_LIBS_AVAILABLE:
            return result
        root = etree.fromstring(resp.text.encode("utf-8"))
        bns  = "urn:com.workday/bsvc"
        ns   = {"bsvc": bns}
        for loc in root.findall(".//bsvc:Location", ns):
            name_el = loc.find(".//bsvc:Location_Name", ns)
            if (name_el is not None
                    and name_el.text
                    and name_el.text.strip().lower()
                    == location_name.strip().lower()):
                result["found"] = True
                for id_el in root.findall(
                    ".//bsvc:Location_Reference/bsvc:ID", ns
                ):
                    if id_el.get(f"{{{bns}}}type") == "WID":
                        result["wid"] = id_el.text
                        break
                break
    except Exception as exc:
        log_fn(f"⚠ location_check_exists error: {exc}")
    return result


def location_create(
    hr_endpoint: str,
    api_version: str,
    username: str,
    password: str,
    tenant: str,
    row_dict: dict,
    log_fn=print,
) -> dict:
    """
    Call Put_Location_Request (Add_Only) to create a new location.
    Returns: success (bool), wid (str|None), error (str)
    """
    result = {"success": False, "wid": None, "error": ""}
    row = pd.Series(row_dict)

    loc_name  = location_get_val(row, ["Name", "Location Name", "Location"])
    addr1     = location_get_val(row, ["Address Line 1", "Address 1"])
    addr2     = location_get_val(row, ["Address Line 2", "Address 2"])
    city      = location_get_val(row, ["City", "Municipality"])
    state     = location_get_val(row, ["Province/State", "State", "Province"])
    zip_code  = location_get_val(row, ["Zip/Postal Code", "Postal Code",
                                        "Zip Code"])
    country_2 = location_get_val(row, ["Country"], "US")
    phone_raw = location_get_val(row, ["Phone Number", "Phone"])
    email     = location_get_val(row, ["Office E-mail", "Office Email",
                                        "Email Address", "Email"])
    web       = location_get_val(row, ["Web Address", "Website"])
    tz_lbl    = location_get_val(row, ["Time Zone"], "Eastern")
    lang_lbl  = location_get_val(row, ["Display Language", "Language"],
                                  "English")
    currency  = location_get_val(row, ["Default Currency", "Currency"], "USD")
    ws_ref    = location_get_val(row, ["Reference ID"], "LH_OFFICE")
    geo_ref   = location_get_val(
        row,
        ["Reference ID.1", "Geographical Hierarchy Reference ID"],
        "",
    )

    country3 = _LOC_COUNTRY_ALPHA3.get(country_2.strip().upper(), "USA")
    tz_id    = _LOC_TZ_MAP.get(tz_lbl, "EST5EDT")
    lang_id  = _LOC_LANG_MAP.get(lang_lbl, "en_US")

    addr2_xml = (
        f'<bsvc:Address_Line_Data bsvc:Type="ADDRESS_LINE_2">'
        f"{addr2}</bsvc:Address_Line_Data>"
        if addr2 else ""
    )

    # ── phone (digits only) ──────────────────────────────────
    phone_xml = ""
    if phone_raw:
        clean = re.sub(r"[^\d]", "", phone_raw)
        if country3 in ("USA", "CAN") and len(clean) == 11 and clean[0] == "1":
            clean = clean[1:]
        if clean:
            phone_xml = (
                "\n        <bsvc:Phone_Data>\n"
                f"          <bsvc:Country_ISO_Code>{country3}"
                f"</bsvc:Country_ISO_Code>\n"
                f"          <bsvc:Phone_Number>{clean}"
                f"</bsvc:Phone_Number>\n"
                "          <bsvc:Phone_Device_Type_Reference>\n"
                f'            <bsvc:ID bsvc:type="WID">'
                f"{LOCATION_PHONE_DEVICE_WID}</bsvc:ID>\n"
                "          </bsvc:Phone_Device_Type_Reference>\n"
                '          <bsvc:Usage_Data bsvc:Public="true">'
                '<bsvc:Type_Data bsvc:Primary="true">'
                "<bsvc:Type_Reference>"
                '<bsvc:ID bsvc:type="Communication_Usage_Type_ID">'
                "BUSINESS</bsvc:ID>"
                "</bsvc:Type_Reference>"
                "</bsvc:Type_Data>"
                "</bsvc:Usage_Data>\n"
                "        </bsvc:Phone_Data>"
            )

    email_xml = ""
    if email:
        email_xml = (
            "\n        <bsvc:Email_Address_Data>\n"
            f"          <bsvc:Email_Address>{email}"
            f"</bsvc:Email_Address>\n"
            '          <bsvc:Usage_Data bsvc:Public="true">'
            '<bsvc:Type_Data bsvc:Primary="true">'
            "<bsvc:Type_Reference>"
            '<bsvc:ID bsvc:type="Communication_Usage_Type_ID">'
            "BUSINESS</bsvc:ID>"
            "</bsvc:Type_Reference>"
            "</bsvc:Type_Data>"
            "</bsvc:Usage_Data>\n"
            "        </bsvc:Email_Address_Data>"
        )

    web_xml = ""
    if web:
        web_xml = (
            "\n        <bsvc:Web_Address_Data>\n"
            f"          <bsvc:Web_Address>{web}"
            f"</bsvc:Web_Address>\n"
            '          <bsvc:Usage_Data bsvc:Public="true">'
            '<bsvc:Type_Data bsvc:Primary="true">'
            "<bsvc:Type_Reference>"
            '<bsvc:ID bsvc:type="Communication_Usage_Type_ID">'
            "BUSINESS</bsvc:ID>"
            "</bsvc:Type_Reference>"
            "</bsvc:Type_Data>"
            "</bsvc:Usage_Data>\n"
            "        </bsvc:Web_Address_Data>"
        )

    geo_ref_xml = (
        "\n        <bsvc:Location_Hierarchy_Reference>"
        f'<bsvc:ID bsvc:type="Organization_Reference_ID">{geo_ref}</bsvc:ID>'
        "</bsvc:Location_Hierarchy_Reference>"
        if geo_ref else ""
    )

    today_str = datetime.datetime.today().strftime("%Y-%m-%d")
    header = _company_wsse_header(username, password, tenant)
    body = (
        f'    <bsvc:Put_Location_Request bsvc:Add_Only="true"'
        f' bsvc:version="{api_version}">\n'
        "      <bsvc:Location_Data>\n"
        f"        <bsvc:Location_Name>{loc_name}</bsvc:Location_Name>\n"
        "        <bsvc:Location_Type_Reference>\n"
        f'          <bsvc:ID bsvc:type="WID">{LOCATION_TYPE_WID_OFFICE}'
        f"</bsvc:ID>\n"
        "        </bsvc:Location_Type_Reference>\n"
        "        <bsvc:Default_Currency_Reference>\n"
        f'          <bsvc:ID bsvc:type="Currency_ID">{currency}</bsvc:ID>\n'
        "        </bsvc:Default_Currency_Reference>\n"
        "        <bsvc:Locale_Reference>\n"
        f'          <bsvc:ID bsvc:type="Locale_ID">'
        f"{LOCATION_DEFAULT_LOCALE}</bsvc:ID>\n"
        "        </bsvc:Locale_Reference>\n"
        "        <bsvc:Display_Language_Reference>\n"
        f'          <bsvc:ID bsvc:type="User_Language_ID">{lang_id}'
        f"</bsvc:ID>\n"
        "        </bsvc:Display_Language_Reference>\n"
        "        <bsvc:Time_Zone_Reference>\n"
        f'          <bsvc:ID bsvc:type="Time_Zone_ID">{tz_id}</bsvc:ID>\n'
        "        </bsvc:Time_Zone_Reference>\n"
        "        <bsvc:Location_Hierarchy_Reference>\n"
        f'          <bsvc:ID bsvc:type="Organization_Reference_ID">{ws_ref}'
        f"</bsvc:ID>\n"
        "        </bsvc:Location_Hierarchy_Reference>"
        f"{geo_ref_xml}\n"
        "        <bsvc:Location_Usage_Reference>\n"
        f'          <bsvc:ID bsvc:type="Location_Usage_ID">'
        f"{LOCATION_DEFAULT_USAGE}</bsvc:ID>\n"
        "        </bsvc:Location_Usage_Reference>\n"
        "        <bsvc:Time_Profile_Reference>\n"
        f'          <bsvc:ID bsvc:type="Time_Profile_ID">'
        f"{LOCATION_DEFAULT_TIME_PROFILE}</bsvc:ID>\n"
        "        </bsvc:Time_Profile_Reference>\n"
        "        <bsvc:Contact_Data>\n"
        f'          <bsvc:Address_Data bsvc:Effective_Date="{today_str}">\n'
        "            <bsvc:Country_Reference>\n"
        f'              <bsvc:ID bsvc:type="ISO_3166-1_Alpha-3_Code">'
        f"{country3}</bsvc:ID>\n"
        "            </bsvc:Country_Reference>\n"
        f'            <bsvc:Address_Line_Data bsvc:Type="ADDRESS_LINE_1">'
        f"{addr1}</bsvc:Address_Line_Data>\n"
        f"            {addr2_xml}\n"
        f"            <bsvc:Municipality>{city}</bsvc:Municipality>\n"
        "            <bsvc:Country_Region_Reference>\n"
        f'              <bsvc:ID bsvc:type="Country_Region_ID">'
        f"{country3}-{state}</bsvc:ID>\n"
        "            </bsvc:Country_Region_Reference>\n"
        f"            <bsvc:Postal_Code>{zip_code}</bsvc:Postal_Code>\n"
        "            <bsvc:Usage_Data>"
        '<bsvc:Type_Data bsvc:Primary="true">'
        "<bsvc:Type_Reference>"
        '<bsvc:ID bsvc:type="Communication_Usage_Type_ID">BUSINESS</bsvc:ID>'
        "</bsvc:Type_Reference></bsvc:Type_Data></bsvc:Usage_Data>\n"
        "          </bsvc:Address_Data>"
        f"{phone_xml}{email_xml}{web_xml}\n"
        "        </bsvc:Contact_Data>\n"
        "      </bsvc:Location_Data>\n"
        "    </bsvc:Put_Location_Request>"
    )
    soap = _company_envelope(header, body)

    try:
        resp = cc_send_soap_request(
            hr_endpoint, soap, "Put_Location",
            max_retries=3, log_fn=log_fn,
        )
        if resp is None:
            result["error"] = "No response from Workday (Put_Location)."
            return result
        if resp.status_code == 200 and (
            "Put_Location_Response" in resp.text
            or "Location_Reference" in resp.text
        ):
            if WORKDAY_LIBS_AVAILABLE:
                root = etree.fromstring(resp.text.encode("utf-8"))
                bns  = "urn:com.workday/bsvc"
                ns   = {"bsvc": bns}
                for id_el in root.findall(
                    ".//bsvc:Location_Reference/bsvc:ID", ns
                ):
                    if id_el.get(f"{{{bns}}}type") == "WID":
                        result["wid"] = id_el.text
                        break
            result["success"] = True
        else:
            try:
                _root = etree.fromstring(resp.text.encode("utf-8"))
                fault = _root.find(".//faultstring")
                result["error"] = (
                    fault.text if fault is not None
                    else f"HTTP {resp.status_code}"
                )
            except Exception:
                result["error"] = (
                    f"HTTP {resp.status_code}: "
                    f"{resp.text[:200]}"
                )
    except Exception as exc:
        result["error"] = str(exc)

    return result

# ============================================================
# ACQ JOB REQUISITION ID FETCHER
#
#   Replaces the old 3-method _fetch_job_req_from_workday().
#
#   Single clean SOAP call:
#     API      : Integrations  (Get_Sequence_Generators)
#     Ref Type : Sequence_Generator_ID  ← NOT WID
#     Ref Value: SEQUENCE_GENERATOR-3-226
#     Endpoint : derived from fm_endpoint
#                  /Financial_Management/ → /Integrations/
#
#   Formula:
#     next_number = Last_Number_Used + Increment_By
#     next_id     = prefix + str(next_number).zfill(Padding_With_Zero)
#     e.g. last=0, incr=1, pad=6, prefix="ACQ_JR"
#          → "ACQ_JR000001"
# ============================================================

def _fetch_acq_job_req_from_workday(
    fm_endpoint: str,
    api_version: str,
    username:    str,
    password:    str,
    tenant:      str,
    log_fn=print
) -> dict:
    """
    Fetches the next ACQ Job Requisition ID from Workday via
    Get_Sequence_Generators (Integrations API).

    Returns
    -------
    dict
        success      bool   True if ID was resolved
        job_req_id   str    Next ACQ Job Req ID  e.g. "ACQ_JR000001"
        last_number  int    Last_Number_Used from Workday
        next_number  int    last_number + increment
        prefix       str    Parsed prefix from Format  e.g. "ACQ_JR"
        padding      int    Padding_With_Zero from Workday
        format       str    Full format string  e.g. "ACQ_JR[Seq]"
        error        str    Error message (empty on success)
    """
    result = {
        "success":     False,
        "job_req_id":  "",
        "last_number": 0,
        "next_number": 0,
        "prefix":      "",
        "padding":     0,
        "format":      "",
        "error":       ""
    }

    if not WORKDAY_LIBS_AVAILABLE:
        result["error"] = "Missing libraries (requests/lxml)."
        return result

    # ── Derive Integrations endpoint from Financial_Management ──
    integrations_endpoint = fm_endpoint.replace(
        "/Financial_Management/", "/Integrations/"
    )

    pw_type = (
        "http://docs.oasis-open.org/wss/2004/01/"
        "oasis-200401-wss-username-token-profile-1.0#PasswordText"
    )

    # ── Build SOAP envelope ──────────────────────────────────────
    soap_body = (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<soapenv:Envelope\n'
        '  xmlns:soapenv="http://schemas.xmlsoap.org/soap/envelope/"\n'
        '  xmlns:bsvc="urn:com.workday/bsvc"\n'
        '  xmlns:wsse="http://docs.oasis-open.org/wss/2004/01/'
        'oasis-200401-wss-wssecurity-secext-1.0.xsd">\n'
        '  <soapenv:Header>\n'
        '    <wsse:Security soapenv:mustUnderstand="1">\n'
        '      <wsse:UsernameToken>\n'
        f'        <wsse:Username>{username}@{tenant}</wsse:Username>\n'
        f'        <wsse:Password Type="{pw_type}">'
        f'{password}</wsse:Password>\n'
        '      </wsse:UsernameToken>\n'
        '    </wsse:Security>\n'
        '  </soapenv:Header>\n'
        '  <soapenv:Body>\n'
        f'    <bsvc:Get_Sequence_Generators_Request'
        f' bsvc:version="{api_version}">\n'
        '      <bsvc:Request_References>\n'
        '        <bsvc:Sequence_Generator_Reference>\n'
        '          <bsvc:ID bsvc:type="Sequence_Generator_ID">'
        f'{ACQ_SEQUENCE_NAMED_ID}</bsvc:ID>\n'
        '        </bsvc:Sequence_Generator_Reference>\n'
        '      </bsvc:Request_References>\n'
        '      <bsvc:Response_Filter>\n'
        '        <bsvc:Count>1</bsvc:Count>\n'
        '      </bsvc:Response_Filter>\n'
        '    </bsvc:Get_Sequence_Generators_Request>\n'
        '  </soapenv:Body>\n'
        '</soapenv:Envelope>'
    )

    log_fn("🔎 Fetching Next ACQ Job Req ID…")
    log_fn(f"    API       : Integrations / Get_Sequence_Generators")
    log_fn(f"    Endpoint  : {integrations_endpoint}")
    log_fn(f"    Ref Type  : Sequence_Generator_ID")
    log_fn(f"    Ref Value : {ACQ_SEQUENCE_NAMED_ID}")

    try:
        resp = cc_send_soap_request(
            integrations_endpoint,
            soap_body,
            "Get_Sequence_Generators",
            max_retries=2,
            log_fn=log_fn
        )

        # ── No response ──────────────────────────────────────────
        if resp is None:
            result["error"] = (
                "No response from Workday (Get_Sequence_Generators).\n"
                "Check network / VPN connectivity."
            )
            log_fn(f"❌ {result['error']}")
            return result

        log_fn(f"    HTTP Status : {resp.status_code}")

        # ── Auth errors ──────────────────────────────────────────
        if resp.status_code == 401:
            result["error"] = (
                "HTTP 401 — Invalid credentials.\n"
                "Check ISU username and password."
            )
            log_fn(f"❌ {result['error']}")
            return result

        if resp.status_code == 403:
            result["error"] = (
                "HTTP 403 — Access denied.\n"
                "ISU account may lack Integrations API permission.\n"
                "Required permission: Get_Sequence_Generators"
            )
            log_fn(f"❌ {result['error']}")
            return result

        # ── Non-200 ──────────────────────────────────────────────
        if resp.status_code != 200:
            result["error"] = (
                f"HTTP {resp.status_code} — "
                f"Unexpected response.\n"
                f"Snippet: {resp.text[:250].strip()}"
            )
            log_fn(f"❌ {result['error']}")
            return result

        # ── Parse XML ────────────────────────────────────────────
        try:
            root = etree.fromstring(resp.text.encode("utf-8"))
        except etree.XMLSyntaxError as xml_exc:
            result["error"] = f"XML parse error: {xml_exc}"
            log_fn(f"❌ {result['error']}")
            return result

        bns = "urn:com.workday/bsvc"
        ns  = {"bsvc": bns}

        # ── Check for SOAP Fault ─────────────────────────────────
        fault_el = root.find(".//faultstring")
        if fault_el is not None:
            fault_msg = (fault_el.text or "Unknown SOAP fault").strip()
            if "not a valid ID value for type = 'WID'" in fault_msg:
                result["error"] = (
                    f"SOAP Fault: {fault_msg}\n\n"
                    "Diagnosis: The reference was sent as WID type.\n"
                    "Fix: Use type='Sequence_Generator_ID' (already set).\n"
                    f"If this persists, verify {ACQ_SEQUENCE_NAMED_ID}\n"
                    "exists in Workday: Maintain Sequence Generators."
                )
            elif "Invalid_Reference_ID" in fault_msg:
                result["error"] = (
                    f"SOAP Fault: {fault_msg}\n\n"
                    f"Diagnosis: '{ACQ_SEQUENCE_NAMED_ID}' was not found.\n"
                    "Fix: Verify the Sequence Generator ID in Workday UI:\n"
                    "  Menu → Maintain Sequence Generators → Search."
                )
            else:
                result["error"] = f"SOAP Fault: {fault_msg}"
            log_fn(f"❌ {result['error']}")
            return result

        # ── Find Sequence_Generator_Data ─────────────────────────
        sg_data = root.find(".//bsvc:Sequence_Generator_Data", ns)
        if sg_data is None:
            result["error"] = (
                "Sequence_Generator_Data element not found in response.\n"
                f"Response snippet: {resp.text[:300].strip()}"
            )
            log_fn(f"❌ {result['error']}")
            return result

        # ── Extract fields ───────────────────────────────────────
        def _get_text(parent, tag: str) -> str:
            el = parent.find(f"bsvc:{tag}", ns)
            return (el.text or "").strip() if el is not None else ""

        last_num_str  = _get_text(sg_data, "Last_Number_Used")
        increment_str = _get_text(sg_data, "Increment_By")
        padding_str   = _get_text(sg_data, "Padding_With_Zero")
        fmt           = _get_text(sg_data, "Format") or ACQ_FORMAT_EXPECTED

        def _safe_int(s, default):
            try:
                return int(s)
            except (ValueError, TypeError):
                return default

        last_num  = _safe_int(last_num_str,  0)
        increment = _safe_int(increment_str, ACQ_INCREMENT_EXPECTED)
        padding   = _safe_int(padding_str,   ACQ_PADDING_EXPECTED)

        # ── Compute next ACQ Job Req ID ──────────────────────────
        next_num = last_num + increment

        prefix_match = re.match(
            r'^(.*?)\[seq\]', fmt.strip(), re.IGNORECASE
        )
        prefix = (
            prefix_match.group(1)
            if prefix_match
            else ACQ_PREFIX_EXPECTED
        )

        padded  = str(next_num).zfill(padding) if padding > 0 else str(next_num)
        next_id = f"{prefix}{padded}"

        # ── Log full audit trail ─────────────────────────────────
        log_fn(
            f"    ── Sequence Generator Data ──────────────────\n"
            f"    Last_Number_Used    : {last_num}\n"
            f"    Increment_By        : {increment}\n"
            f"    Padding_With_Zero   : {padding}\n"
            f"    Format              : '{fmt}'\n"
            f"    ── Computed ─────────────────────────────────\n"
            f"    Next Number (raw)   : {next_num}\n"
            f"    Prefix              : '{prefix}'\n"
            f"    Padded Number       : '{padded}'\n"
            f"    ─────────────────────────────────────────────"
        )

        # ── UI validation warnings ───────────────────────────────
        if fmt and fmt != ACQ_FORMAT_EXPECTED:
            log_fn(
                f"    ⚠ Format mismatch — "
                f"Expected: '{ACQ_FORMAT_EXPECTED}' | Live: '{fmt}'"
            )
        if padding != ACQ_PADDING_EXPECTED:
            log_fn(
                f"    ⚠ Padding mismatch — "
                f"Expected: {ACQ_PADDING_EXPECTED} | Live: {padding}"
            )
        if increment != ACQ_INCREMENT_EXPECTED:
            log_fn(
                f"    ⚠ Increment mismatch — "
                f"Expected: {ACQ_INCREMENT_EXPECTED} | Live: {increment}"
            )

        log_fn(f"✅ Next ACQ Job Req ID: {next_id}")

        result.update({
            "success":     True,
            "job_req_id":  next_id,
            "last_number": last_num,
            "next_number": next_num,
            "prefix":      prefix,
            "padding":     padding,
            "format":      fmt,
            "error":       ""
        })
        return result

    except Exception as exc:
        result["error"] = f"{type(exc).__name__}: {exc}"
        log_fn(f"❌ ACQ Job Req fetch exception: {result['error']}")
        return result
        
# ============================================================
# WORKDAY AUTHENTICATION HELPER
# ============================================================
def _fetch_acq_position_from_workday(
    fm_endpoint: str,
    api_version: str,
    username:    str,
    password:    str,
    tenant:      str,
    log_fn=print
) -> dict:
    """
    Fetches the next ACQ Position ID from Workday via
    Get_Sequence_Generators (Integrations API).
    Ref ID : SEQUENCE_GENERATOR-3-216  (type = Sequence_Generator_ID)
    """
    result = {
        "success":     False,
        "position_id": "",
        "last_number": 0,
        "next_number": 0,
        "prefix":      "",
        "padding":     0,
        "format":      "",
        "error":       ""
    }

    if not WORKDAY_LIBS_AVAILABLE:
        result["error"] = "Missing libraries (requests/lxml)."
        return result

    integrations_endpoint = fm_endpoint.replace(
        "/Financial_Management/", "/Integrations/"
    )

    pw_type = (
        "http://docs.oasis-open.org/wss/2004/01/"
        "oasis-200401-wss-username-token-profile-1.0#PasswordText"
    )

    soap_body = (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<soapenv:Envelope\n'
        '  xmlns:soapenv="http://schemas.xmlsoap.org/soap/envelope/"\n'
        '  xmlns:bsvc="urn:com.workday/bsvc"\n'
        '  xmlns:wsse="http://docs.oasis-open.org/wss/2004/01/'
        'oasis-200401-wss-wssecurity-secext-1.0.xsd">\n'
        '  <soapenv:Header>\n'
        '    <wsse:Security soapenv:mustUnderstand="1">\n'
        '      <wsse:UsernameToken>\n'
        f'        <wsse:Username>{username}@{tenant}</wsse:Username>\n'
        f'        <wsse:Password Type="{pw_type}">'
        f'{password}</wsse:Password>\n'
        '      </wsse:UsernameToken>\n'
        '    </wsse:Security>\n'
        '  </soapenv:Header>\n'
        '  <soapenv:Body>\n'
        f'    <bsvc:Get_Sequence_Generators_Request'
        f' bsvc:version="{api_version}">\n'
        '      <bsvc:Request_References>\n'
        '        <bsvc:Sequence_Generator_Reference>\n'
        '          <bsvc:ID bsvc:type="Sequence_Generator_ID">'
        f'{ACQ_POSITION_NAMED_ID}</bsvc:ID>\n'
        '        </bsvc:Sequence_Generator_Reference>\n'
        '      </bsvc:Request_References>\n'
        '      <bsvc:Response_Filter>\n'
        '        <bsvc:Count>1</bsvc:Count>\n'
        '      </bsvc:Response_Filter>\n'
        '    </bsvc:Get_Sequence_Generators_Request>\n'
        '  </soapenv:Body>\n'
        '</soapenv:Envelope>'
    )

    log_fn("🔎 Fetching Next ACQ Position ID…")
    log_fn(f"    API       : Integrations / Get_Sequence_Generators")
    log_fn(f"    Endpoint  : {integrations_endpoint}")
    log_fn(f"    Ref Type  : Sequence_Generator_ID")
    log_fn(f"    Ref Value : {ACQ_POSITION_NAMED_ID}")

    try:
        resp = cc_send_soap_request(
            integrations_endpoint,
            soap_body,
            "Get_Sequence_Generators",
            max_retries=2,
            log_fn=log_fn
        )

        if resp is None:
            result["error"] = (
                "No response from Workday (Get_Sequence_Generators).\n"
                "Check network / VPN connectivity."
            )
            log_fn(f"❌ {result['error']}")
            return result

        log_fn(f"    HTTP Status : {resp.status_code}")

        if resp.status_code == 401:
            result["error"] = (
                "HTTP 401 — Invalid credentials.\n"
                "Check ISU username and password."
            )
            log_fn(f"❌ {result['error']}")
            return result

        if resp.status_code == 403:
            result["error"] = (
                "HTTP 403 — Access denied.\n"
                "ISU account may lack Integrations API permission."
            )
            log_fn(f"❌ {result['error']}")
            return result

        if resp.status_code != 200:
            result["error"] = (
                f"HTTP {resp.status_code} — Unexpected response.\n"
                f"Snippet: {resp.text[:250].strip()}"
            )
            log_fn(f"❌ {result['error']}")
            return result

        try:
            root = etree.fromstring(resp.text.encode("utf-8"))
        except etree.XMLSyntaxError as xml_exc:
            result["error"] = f"XML parse error: {xml_exc}"
            log_fn(f"❌ {result['error']}")
            return result

        bns = "urn:com.workday/bsvc"
        ns  = {"bsvc": bns}

        fault_el = root.find(".//faultstring")
        if fault_el is not None:
            fault_msg = (fault_el.text or "Unknown SOAP fault").strip()
            result["error"] = f"SOAP Fault: {fault_msg}"
            log_fn(f"❌ {result['error']}")
            return result

        sg_data = root.find(".//bsvc:Sequence_Generator_Data", ns)
        if sg_data is None:
            result["error"] = (
                "Sequence_Generator_Data element not found.\n"
                f"Response snippet: {resp.text[:300].strip()}"
            )
            log_fn(f"❌ {result['error']}")
            return result

        def _get_text(parent, tag: str) -> str:
            el = parent.find(f"bsvc:{tag}", ns)
            return (el.text or "").strip() if el is not None else ""

        last_num_str  = _get_text(sg_data, "Last_Number_Used")
        increment_str = _get_text(sg_data, "Increment_By")
        padding_str   = _get_text(sg_data, "Padding_With_Zero")
        fmt           = _get_text(sg_data, "Format") or ACQ_POSITION_FORMAT

        def _safe_int(s, default):
            try:
                return int(s)
            except (ValueError, TypeError):
                return default

        last_num  = _safe_int(last_num_str,  0)
        increment = _safe_int(increment_str, ACQ_POSITION_INCREMENT)
        padding   = _safe_int(padding_str,   ACQ_POSITION_PADDING)

        next_num = last_num + increment

        prefix_match = re.match(
            r'^(.*?)\[seq\]', fmt.strip(), re.IGNORECASE
        )
        prefix = (
            prefix_match.group(1)
            if prefix_match
            else ACQ_POSITION_PREFIX
        )

        padded  = str(next_num).zfill(padding) if padding > 0 else str(next_num)
        next_id = f"{prefix}{padded}"

        log_fn(
            f"    ── Position Sequence Generator Data ─────────\n"
            f"    Last_Number_Used    : {last_num}\n"
            f"    Increment_By        : {increment}\n"
            f"    Padding_With_Zero   : {padding}\n"
            f"    Format              : '{fmt}'\n"
            f"    ── Computed ─────────────────────────────────\n"
            f"    Next Number (raw)   : {next_num}\n"
            f"    Prefix              : '{prefix}'\n"
            f"    Padded Number       : '{padded}'\n"
            f"    ─────────────────────────────────────────────"
        )

        if fmt and fmt != ACQ_POSITION_FORMAT:
            log_fn(
                f"    ⚠ Format mismatch — "
                f"Expected: '{ACQ_POSITION_FORMAT}' | Live: '{fmt}'"
            )

        log_fn(f"✅ Next ACQ Position ID: {next_id}")

        result.update({
            "success":     True,
            "position_id": next_id,
            "last_number": last_num,
            "next_number": next_num,
            "prefix":      prefix,
            "padding":     padding,
            "format":      fmt,
            "error":       ""
        })
        return result

    except Exception as exc:
        result["error"] = f"{type(exc).__name__}: {exc}"
        log_fn(f"❌ ACQ Position fetch exception: {result['error']}")
        return result

def verify_workday_credentials(environment: str, tenant: str,
                                username: str, password: str,
                                hosts: list,
                                api_version_order: list,
                                log_fn=print) -> dict:
    if not WORKDAY_LIBS_AVAILABLE:       
        return {
            "success": False,
            "message": "Missing libraries.\nRun:  pip install requests lxml"
        }

    log_fn("🔎 Searching for reachable Workday host…")
    live_host = None
    probe_ver = api_version_order[0]

    for host in hosts:
        probe_url = (
            f"https://{host}/ccx/service/{tenant}"
            f"/Financial_Management/{probe_ver}?wsdl"
        )
        try:
            resp = requests.get(probe_url, timeout=10)
            if resp.status_code in (200, 401, 403, 500):
                live_host = host
                log_fn(f"    ✓ Host reachable: {host}")
                break
        except requests.exceptions.RequestException:
            pass
        time.sleep(0.3)

    if not live_host:
        return {
            "success": False,
            "message": "No reachable Workday host found.\n"
                       "Check your network / VPN and try again."
        }

    log_fn("🔎 Discovering API version…")
    api_version = None
    for ver in api_version_order:
        wsdl_url = (
            f"https://{live_host}/ccx/service"
            f"/{tenant}/Financial_Management/{ver}?wsdl"
        )
        try:
            resp = requests.get(wsdl_url, timeout=10)
            if resp.status_code == 200 and (
                "workday" in resp.text.lower() or
                "wsdl"    in resp.text.lower()
            ):
                api_version = ver
                log_fn(f"    ✓ API version: {ver}")
                break
        except Exception:
            pass
        time.sleep(0.2)

    if not api_version:
        return {
            "success": False,
            "message": "Could not determine a valid API version.\n"
                       "Check the tenant name and try again."
        }

    log_fn("🔎 Verifying credentials with Workday…")
    endpoint = (
        f"https://{live_host}/ccx/service"
        f"/{tenant}/Financial_Management/{api_version}"
    )

    test_soap = f"""<?xml version="1.0" encoding="UTF-8"?>
<soapenv:Envelope
  xmlns:soapenv="http://schemas.xmlsoap.org/soap/envelope/"
  xmlns:bsvc="urn:com.workday/bsvc"
  xmlns:wsse="http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd">
  <soapenv:Header>
    <wsse:Security soapenv:mustUnderstand="1">
      <wsse:UsernameToken>
        <wsse:Username>{username}@{tenant}</wsse:Username>
        <wsse:Password Type="http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-username-token-profile-1.0#PasswordText">{password}</wsse:Password>
      </wsse:UsernameToken>
    </wsse:Security>
  </soapenv:Header>
  <soapenv:Body>
    <bsvc:Get_Cost_Centers_Request bsvc:version="{api_version}">
      <bsvc:Response_Filter><bsvc:Count>1</bsvc:Count></bsvc:Response_Filter>
    </bsvc:Get_Cost_Centers_Request>
  </soapenv:Body>
</soapenv:Envelope>"""

    try:
        resp = requests.post(
            endpoint,
            data=test_soap.encode("utf-8"),
            headers={
                "Content-Type": "text/xml; charset=utf-8",
                "SOAPAction":   "Get_Cost_Centers"
            },
            timeout=30
        )
        if resp.status_code == 401:
            return {
                "success": False,
                "message": "❌ Invalid credentials (HTTP 401).\n"
                           "Please check your username and password."
            }
        if resp.status_code == 403:
            return {
                "success": False,
                "message": "❌ Access denied (HTTP 403).\n"
                           "Your ISU account may not have permission."
            }
        return {
            "success":     True,
            "host":        live_host,
            "version":     api_version,
            "endpoint":    endpoint,
            "environment": environment,
            "tenant":      tenant,
            "username":    username,
            "password":    password,
            "message": (
                f"✅ Authenticated successfully!\n"
                f"   Host    : {live_host}\n"
                f"   Version : {api_version}"
            )
        }
    except Exception as exc:
        return {"success": False, "message": f"Connection error: {exc}"}


# ============================================================
# WORKDAY SOAP HELPERS (Cost Center)
# ============================================================
def cc_build_soap_envelope(
        api_version, cost_center_id, cost_center_name,
        cost_center_code, organization_subtype_id,
        hierarchy_ref_id, availability_date, is_active,
        username: str, password: str, tenant: str) -> str:
    org_active_str = "true" if is_active else "false"
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<soapenv:Envelope
  xmlns:soapenv="http://schemas.xmlsoap.org/soap/envelope/"
  xmlns:bsvc="urn:com.workday/bsvc"
  xmlns:wsse="http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd">
  <soapenv:Header>
    <wsse:Security soapenv:mustUnderstand="1">
      <wsse:UsernameToken>
        <wsse:Username>{username}@{tenant}</wsse:Username>
        <wsse:Password Type="http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-username-token-profile-1.0#PasswordText">{password}</wsse:Password>
      </wsse:UsernameToken>
    </wsse:Security>
  </soapenv:Header>
  <soapenv:Body>
    <bsvc:Put_Cost_Center_Request bsvc:version="{api_version}">
      <bsvc:Cost_Center_Data>
        <bsvc:Organization_Subtype_Reference>
          <bsvc:ID bsvc:type="Organization_Subtype_ID">{organization_subtype_id}</bsvc:ID>
        </bsvc:Organization_Subtype_Reference>
        <bsvc:Organization_Data>
          <bsvc:ID>{cost_center_id}</bsvc:ID>
          <bsvc:Organization_Name>{cost_center_name}</bsvc:Organization_Name>
          <bsvc:Organization_Code>{cost_center_code}</bsvc:Organization_Code>
          <bsvc:Include_Organization_Code_in_Name>false</bsvc:Include_Organization_Code_in_Name>
          <bsvc:Organization_Active>{org_active_str}</bsvc:Organization_Active>
          <bsvc:Availability_Date>{availability_date}</bsvc:Availability_Date>
        </bsvc:Organization_Data>
        <bsvc:Organization_Container_Reference>
          <bsvc:ID bsvc:type="Organization_Reference_ID">{hierarchy_ref_id}</bsvc:ID>
        </bsvc:Organization_Container_Reference>
      </bsvc:Cost_Center_Data>
    </bsvc:Put_Cost_Center_Request>
  </soapenv:Body>
</soapenv:Envelope>"""



def cc_send_soap_request(endpoint_url: str, soap_body: str,
                         soap_action: str, max_retries: int = 3,
                         log_fn=print):
    headers = {
        "Content-Type": "text/xml; charset=utf-8",
        "SOAPAction":   soap_action,
        "Accept":       "text/xml",
    }
    for attempt in range(1, max_retries + 1):
        try:
            response = requests.post(
                url=endpoint_url,
                data=soap_body.encode("utf-8"),
                headers=headers,
                timeout=60,
            )
            if response.status_code >= 500:
                if ("faultcode" in response.text or
                        "Fault" in response.text):
                    return response
                if attempt < max_retries:
                    time.sleep(3)
                    continue
            return response
        except requests.exceptions.RequestException as exc:
            log_fn(f"⚠ SOAP attempt {attempt}/{max_retries} failed: {exc}")
            if attempt < max_retries:
                time.sleep(3)
    log_fn(f"❌ SOAP request failed after {max_retries} attempts.")
    return None

           
def cc_check_exists(api_version: str, endpoint_url: str,
                    cost_center_id: str,
                    username: str, password: str, tenant: str,
                    log_fn=print) -> dict:
    soap_body = f"""<?xml version="1.0" encoding="UTF-8"?>
<soapenv:Envelope
  xmlns:soapenv="http://schemas.xmlsoap.org/soap/envelope/"
  xmlns:bsvc="urn:com.workday/bsvc"
  xmlns:wsse="http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd">
  <soapenv:Header>
    <wsse:Security soapenv:mustUnderstand="1">
      <wsse:UsernameToken>
        <wsse:Username>{username}@{tenant}</wsse:Username>
        <wsse:Password Type="http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-username-token-profile-1.0#PasswordText">{password}</wsse:Password>
      </wsse:UsernameToken>
    </wsse:Security>
  </soapenv:Header>
  <soapenv:Body>
    <bsvc:Get_Cost_Centers_Request bsvc:version="{api_version}">
      <bsvc:Request_References>
        <bsvc:Cost_Center_Reference>
          <bsvc:ID bsvc:type="Cost_Center_Reference_ID">{cost_center_id}</bsvc:ID>
        </bsvc:Cost_Center_Reference>
      </bsvc:Request_References>
    </bsvc:Get_Cost_Centers_Request>
  </soapenv:Body>
</soapenv:Envelope>"""
    response = cc_send_soap_request(
        endpoint_url, soap_body, "Get_Cost_Centers",
        max_retries=2, log_fn=log_fn
    )
    if response is None:
        return {"found": False, "wid": None}
    if not (response.status_code == 200 and
            "Cost_Center_Data" in response.text):
        return {"found": False, "wid": None}
    # ── CC exists — extract WID from response ─────────────────────────
    result = {"found": True, "wid": None}
    if WORKDAY_LIBS_AVAILABLE:
        try:
            root = etree.fromstring(response.text.encode("utf-8"))
            bns  = "urn:com.workday/bsvc"
            ns   = {"bsvc": bns}
            # Priority 1: Cost_Center_Reference/ID[@type=WID]
            for id_el in root.findall(
                    ".//bsvc:Cost_Center_Reference/bsvc:ID", ns):
                if id_el.get(f"{{{bns}}}type") == "WID":
                    result["wid"] = id_el.text
                    break
            # Priority 2: any ID element with type=WID
            if result["wid"] is None:
                for id_el in root.findall(".//bsvc:ID", ns):
                    if (id_el.get(f"{{{bns}}}type") == "WID"
                            and id_el.text):
                        result["wid"] = id_el.text
                        break
            # Priority 3: regex 32-char hex WID
            if result["wid"] is None:
                _m = re.search(
                    r'\b([0-9a-fA-F]{32})\b', response.text
                )
                if _m:
                    result["wid"] = _m.group(1)
        except Exception as _parse_exc:
            log_fn(
                f"    ⚠ WID parse error for CC "
                f"'{cost_center_id}': {_parse_exc}"
            )
    return result


def cc_parse_success(xml_text: str, cc_name: str,
                     log_fn=print) -> str:
    try:
        root   = etree.fromstring(xml_text.encode("utf-8"))
        ns     = {"bsvc": "urn:com.workday/bsvc"}
        wid_el = root.find(
            ".//bsvc:Cost_Center_Reference"
            "/bsvc:ID[@bsvc:type='WID']", ns
        )
        return wid_el.text if wid_el is not None else "Not returned"
    except etree.XMLSyntaxError as exc:
        log_fn(f"⚠️ XML parse error (success): {exc}")
        return "Parse Error"


def cc_parse_error(xml_text: str, cc_id: str, log_fn=print) -> str:
    try:
        root         = etree.fromstring(xml_text.encode("utf-8"))
        ns           = {"wd": "urn:com.workday/bsvc"}
        fault_string = root.find(".//faultstring")
        fs = fault_string.text if fault_string is not None else "N/A"
        error_list = [
            err.find("wd:Message", ns).text
            for err in root.findall(".//wd:Validation_Error", ns)
            if err.find("wd:Message", ns) is not None
        ]
        error_msgs = " | ".join(error_list)
        return (f"Fault: {fs}. Errors: {error_msgs}"
                if error_msgs else f"Fault: {fs}")
    except etree.XMLSyntaxError as exc:
        log_fn(f"⚠️ XML parse error (fault): {exc}")
        return "Parse Error"

def cc_extract_from_file(file_path: str) -> list:
    """Read cost centers from 'Org Detail Dashboard' tab or CSV.
    Uses header row to detect column positions — handles any column order."""
    if file_path.lower().endswith(".csv"):
        df = pd.read_csv(file_path, header=None)
    else:
        df = pd.read_excel(
            file_path,
            sheet_name="Org Detail Dashboard",
            header=None
        )

    cost_centers           = []
    in_cost_center_section = False
    header_read            = False

    # ── Default column positions (fallback if header not found) ──────
    col_name_idx = 0
    col_code_idx = 1
    col_id_idx   = 2
    col_hier_idx = 3
    col_href_idx = 4

    # ── Accepted column name variants (case-insensitive) ─────────────
    _NAME_V  = {"name", "cost center name", "cc name"}
    _CODE_V  = {"cost center code", "cc code", "code"}
    _ID_V    = {"cost center id", "cc id", "id",
                "reference id", "ref id", "org id"}
    _HIER_V  = {"cost center hierarchy", "cc hierarchy",
                "hierarchy", "cost_center_hierarchy",
                "cc_hierarchy"}
    _HREF_V  = {"hierarchy ref id", "hierarchy reference id",
                "hier ref id", "hierarchy_ref_id",
                "hier_ref_id", "ref id"}

    for _, row in df.iterrows():
        row_vals = [
            str(x).strip() if pd.notna(x) else "" for x in row
        ]
        if not row_vals:
            continue

        # ── Detect section label ──────────────────────────────────────
        if (row_vals[0] == "Cost Center" and
                not in_cost_center_section):
            in_cost_center_section = True
            continue

        if in_cost_center_section:

            # ── Read header row — detect column positions by name ─────
            if not header_read and row_vals[0].lower() == "name":
                for ci, hdr in enumerate(row_vals):
                    h = hdr.lower().strip()
                    if h in _NAME_V:
                        col_name_idx = ci
                    elif h in _CODE_V:
                        col_code_idx = ci
                    elif h in _ID_V and "name" not in h:
                        col_id_idx = ci
                    elif h in _HIER_V:
                        col_hier_idx = ci
                    elif h in _HREF_V:
                        col_href_idx = ci
                header_read = True
                continue

            # ── Stop at blank first cell ──────────────────────────────
            if not row_vals[0]:
                break

            # ── Safe column reader ────────────────────────────────────
            def _v(idx, fallback=""):
                if idx < len(row_vals) and row_vals[idx]:
                    return row_vals[idx]
                return fallback

            name = _v(col_name_idx)
            if not name:
                continue

            cost_centers.append({
                "COST_CENTER_NAME":
                    name,
                "COST_CENTER_CODE":
                    _v(col_code_idx, name),
                "COST_CENTER_ID":
                    _v(col_id_idx,   name),
                "COST_CENTER_HIERARCHY":
                    _v(col_hier_idx, ""),
                "HIERARCHY_REF_ID":
                    _v(col_href_idx, ""),
            })

    # ── Deduplicate by COST_CENTER_NAME (keep first occurrence only) ──
    seen_names = set()
    unique_cost_centers = []
    for _cc in cost_centers:
        _key = _cc.get("COST_CENTER_NAME", "").strip().lower()
        if _key and _key not in seen_names:
            seen_names.add(_key)
            unique_cost_centers.append(_cc)
    return unique_cost_centers


# ============================================================
# TOOLTIP
# ============================================================
class ToolTip:
    def __init__(self, widget, text):
        self.widget         = widget
        self.text           = text
        self.tooltip_window = None
        self.widget.bind("<Enter>", self.show_tooltip)
        self.widget.bind("<Leave>", self.hide_tooltip)

    def show_tooltip(self, event=None):
        try:
            x, y, _, cy = self.widget.bbox("insert")
            x = x + self.widget.winfo_rootx() + 25
            y = y + cy + self.widget.winfo_rooty() + 25
        except Exception:
            x = self.widget.winfo_rootx() + 25
            y = self.widget.winfo_rooty() + 25
        self.tooltip_window = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        tw.wm_geometry(f"+{x}+{y}")
        tk.Label(
            tw, text=self.text, justify='left',
            background="#ffffe0", relief='solid', borderwidth=1,
            font=("Segoe UI", 9, "normal")
        ).pack(ipadx=5, ipady=3)

    def hide_tooltip(self, event=None):
        if self.tooltip_window:
            self.tooltip_window.destroy()
            self.tooltip_window = None


# ============================================================
# WORKDAY LOGIN WINDOW
# ============================================================
class WorkdayLoginWindow:
    ENV_COLORS = {
        "SANDBOX": {
            "active": "#1A5276", "hover": "#154360",
            "label":  "SANDBOX  (TEST)"
        },
        "PRODUCTION": {
            "active": "#922B21", "hover": "#7B241C",
            "label":  "PRODUCTION  (LIVE)"
        },
    }

    def __init__(self, root):
        self.root          = root
        self._pw_visible   = False
        self._auth_running = False
        self._selected_env    = tk.StringVar(value="SANDBOX")
        self._prod_warn_lbl   = None
        self._help_tip_lbl    = None
        self._auth_progress   = None
        self._caps_warn_lbl   = None
        root.title(f"{APP_TITLE}  —  Login")
        root.geometry("520x660")
        root.resizable(False, False)
        root.update_idletasks()
        _sw = root.winfo_screenwidth()
        _sh = root.winfo_screenheight()
        _cx = (_sw // 2) - (520 // 2)
        _cy = (_sh // 2) - (660 // 2)
        root.geometry(f"520x660+{_cx}+{_cy}")
        root.grid_columnconfigure(0, weight=1)
        root.grid_rowconfigure(0, weight=1)
        self._build()

    def _build(self):
        cfg   = load_wd_config()
        outer = ctk.CTkFrame(self.root, corner_radius=0,
                             fg_color="transparent")
        outer.grid(row=0, column=0, sticky="nsew")
        outer.grid_columnconfigure(0, weight=1)

        # Banner
        banner = ctk.CTkFrame(outer, corner_radius=0,
                              fg_color="#1F4E78", height=100)
        banner.grid(row=0, column=0, sticky="ew")
        banner.grid_columnconfigure(0, weight=1)
        banner.grid_propagate(False)

        ctk.CTkLabel(
            banner, text="🏢  HRBP Suite",
            font=ctk.CTkFont(size=26, weight="bold"),
            text_color="#FFFFFF"
        ).grid(row=0, column=0, pady=(18, 2))

        ctk.CTkLabel(
            banner,
            text="Workday Integration  ·  ISU Authentication",
            font=ctk.CTkFont(size=12),
            text_color="#AED6F1"
        ).grid(row=1, column=0, pady=(0, 14))

        # Card
        card = ctk.CTkFrame(outer, corner_radius=12)
        card.grid(row=1, column=0, padx=35, pady=25, sticky="ew")
        card.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            card, text="Select Environment",
            font=ctk.CTkFont(size=12, weight="bold"), anchor="w"
        ).grid(row=0, column=0, padx=20, pady=(20, 6), sticky="w")

        env_row = ctk.CTkFrame(card, fg_color="transparent")
        env_row.grid(row=2, column=0, padx=20, pady=(0, 16), sticky="ew")
        env_row.grid_columnconfigure(0, weight=1)
        env_row.grid_columnconfigure(1, weight=1)

        self._env_btns = {}
        for col, env in enumerate(("SANDBOX", "PRODUCTION")):
            clr = self.ENV_COLORS[env]
            btn = ctk.CTkButton(
                env_row, text=clr["label"],
                height=42, corner_radius=8,
                font=ctk.CTkFont(size=11, weight="bold"),
                fg_color=clr["active"], hover_color=clr["hover"],
                command=lambda e=env: self._select_env(e)
            )
            btn.grid(row=0, column=col,
                     padx=(0, 6) if col == 0 else (6, 0),
                     sticky="ew")
            self._env_btns[env] = btn
        self._select_env("SANDBOX", init=True)

       # ── Production warning banner (hidden by default) ─────
        self._prod_warn_lbl = ctk.CTkLabel(
        card,
        text=(
        "🔴  WARNING: You are connecting to PRODUCTION.\n"
        "     All changes will be LIVE and cannot be undone."
        ),
        font=ctk.CTkFont(size=11, weight="bold"),
        text_color="#FFFFFF",
        fg_color="#7B241C",
        corner_radius=6,
        justify="left",
        anchor="w"
        )
        # hidden until PRODUCTION is selected
        ctk.CTkFrame(card, height=1, fg_color="#404040").grid(
        row=3, column=0, padx=20, pady=(0, 16), sticky="ew"
        )

        ctk.CTkLabel(
            card, text="Tenant:",
            font=ctk.CTkFont(weight="bold"), anchor="w"
        ).grid(row=4, column=0, padx=20, pady=(0, 4), sticky="w")
        self.tenant_entry = ctk.CTkEntry(
            card, height=36,
            placeholder_text="e.g. harriscomputer"
        )
        self.tenant_entry.insert(
            0, cfg.get("SANDBOX", {}).get("tenant", "")
        )
        self.tenant_entry.grid(
        row=5, column=0, padx=20, pady=(0, 12), sticky="ew"
        )
        self.tenant_entry.bind(
        "<Return>", lambda e: self.user_entry.focus_set()
        )

        ctk.CTkLabel(
            card, text="Username (ISU):",
            font=ctk.CTkFont(weight="bold"), anchor="w"
        ).grid(row=6, column=0, padx=20, pady=(0, 4), sticky="w")
        self.user_entry = ctk.CTkEntry(
            card, height=36,
            placeholder_text="e.g. ISU_API_CENSUS"
        )
        self.user_entry.insert(
            0, cfg.get("SANDBOX", {}).get("username", "")
        )
        self.user_entry.grid(
        row=7, column=0, padx=20, pady=(0, 12), sticky="ew"
        )
        self.user_entry.bind(
        "<Return>", lambda e: self.pw_entry.focus_set()
        )

        ctk.CTkLabel(
            card, text="Password:",
            font=ctk.CTkFont(weight="bold"), anchor="w"
        ).grid(row=8, column=0, padx=20, pady=(0, 4), sticky="w")

        pw_row = ctk.CTkFrame(card, fg_color="transparent")
        pw_row.grid(row=9, column=0, padx=20, pady=(0, 12), sticky="ew")
        pw_row.grid_columnconfigure(0, weight=1)

        self.pw_entry = ctk.CTkEntry(
            pw_row, show="●", height=36,
            placeholder_text="Enter ISU password"
        )
        if cfg.get("remember_credentials"):
            saved_pw = cfg.get("SANDBOX", {}).get("password", "")
            if saved_pw:
                self.pw_entry.insert(0, saved_pw)
        self.pw_entry.grid(row=0, column=0, sticky="ew", padx=(0, 8))
        self.pw_entry.bind(
        "<Return>", lambda e: self._authenticate_threaded()
        )
        # ── Caps Lock warning ─────────────────────────────────
        self._caps_warn_lbl = ctk.CTkLabel(
        card,
        text="⚠️  Caps Lock is ON — password may be incorrect",
        font=ctk.CTkFont(size=10),
        text_color="#E67E22",
        anchor="w"
        )
        def _check_caps(event=None):
            try:
                import ctypes
                if ctypes.WinDLL("User32.dll").GetKeyState(0x14) & 0x0001:
                    self._caps_warn_lbl.grid(
                        row=10, column=0,
                        padx=20, pady=(0, 4),
                        sticky="w"
                    )
                else:
                    self._caps_warn_lbl.grid_remove()
            except Exception:
                pass

        self.pw_entry.bind("<KeyRelease>", _check_caps)
        self.pw_entry.bind("<FocusIn>",    _check_caps)
        self.pw_entry.bind(
            "<FocusOut>",
            lambda e: self._caps_warn_lbl.grid_remove()
        )
        ctk.CTkButton(
            pw_row, text="👁", width=42, height=36,
            fg_color="#34495E", hover_color="#2C3E50",
            command=self._toggle_password
        ).grid(row=0, column=1)

        self.remember_var = ctk.IntVar(
            value=1 if cfg.get("remember_credentials") else 0
        )
        ctk.CTkCheckBox(
            card,
            text="Remember credentials for this environment",
            variable=self.remember_var,
            font=ctk.CTkFont(size=11)
        ).grid(row=10, column=0, padx=20, pady=(0, 18), sticky="w")

        self.auth_btn = ctk.CTkButton(
            card, text="🔐  Authenticate",
            font=ctk.CTkFont(size=13, weight="bold"),
            height=46, corner_radius=10,
            fg_color="#1A5276", hover_color="#154360",
            command=self._authenticate_threaded
        )
        self.auth_btn.grid(
            row=11, column=0, padx=20, pady=(0, 10), sticky="ew"
        )

        _bypass_btn = ctk.CTkButton(
        card,
        text="📋  Excel Migration Only  (no Workday connection)",
        font=ctk.CTkFont(size=10),
        height=30, corner_radius=8,
        fg_color="transparent", hover_color="#2C3E50",
        border_width=1, border_color="#555555",
        command=self._bypass
        )
        _bypass_btn.grid(
        row=12, column=0, padx=20, pady=(0, 10), sticky="ew"
        )

        ToolTip(
        _bypass_btn,
        "Use this mode to migrate data between Excel files\n"
        "without connecting to Workday.\n\n"
        "Workday validation and creation features\n"
        "will be disabled in this mode."
        )

        # ── Auth progress bar (hidden until auth starts) ──────
        self._auth_progress = ctk.CTkProgressBar(
        card, mode="indeterminate", height=8, corner_radius=4
        )
        # hidden — shown only during authentication
        # ── Help tip (hidden until auth fails) ────────────────
        self._help_tip_lbl = ctk.CTkLabel(
        card,
        text=(
        "💡  Check:\n"
        "  • VPN is connected\n"
        "  • ISU account is not locked in Workday\n"
        "  • Tenant name is lowercase with no spaces\n"
        "  • Contact your Workday admin to reset the ISU password"
        ),
        font=ctk.CTkFont(size=10),
        text_color="#F0B27A",
        justify="left",
        anchor="w"
        )
        # hidden by default
        # ── Last login display ────────────────────────────────
        _last_login_txt = "No previous login recorded."
        try:
            _cfg = load_wd_config()
            _ll  = _cfg.get("last_login", "")
            if _ll:
                _last_login_txt = f"Last login: {_ll}"
        except Exception:
            pass
        ctk.CTkLabel(
        card,
        text=_last_login_txt,
        font=ctk.CTkFont(size=11),
        text_color="#E74C3C",
        anchor="w"
        ).grid(
        row=13, column=0,
        padx=20, pady=(0, 16),
        sticky="w"
        )

        # ── Status label ──────────────────────────────────────
        self._status_lbl = ctk.CTkLabel(
        outer, text="● Ready to connect",
        font=ctk.CTkFont(size=11),
        text_color="#AED6F1", anchor="w"
        )
        self._status_lbl.grid(
        row=2, column=0, padx=40, pady=(0, 8), sticky="w"
        )
        ctk.CTkLabel(
        outer,
        text=f"{APP_VERSION}  |  HRBP Migration Suite",
        font=ctk.CTkFont(size=10), text_color="gray"
        ).grid(row=3, column=0, pady=(0, 10))

        if not WORKDAY_LIBS_AVAILABLE:
            ctk.CTkLabel(
                outer,
                text="⚠️  pip install requests lxml  (required for Workday)",
                font=ctk.CTkFont(size=10), text_color="#E74C3C"
            ).grid(row=4, column=0, pady=(0, 6))

    def _select_env(self, env: str, init: bool = False):
        self._selected_env.set(env)
        if not init:
            cfg     = load_wd_config()
            env_cfg = cfg.get(env, {})
            self.tenant_entry.delete(0, tk.END)
            self.tenant_entry.insert(0, env_cfg.get("tenant", ""))
            self.user_entry.delete(0, tk.END)
            self.user_entry.insert(0, env_cfg.get("username", ""))
            self.pw_entry.delete(0, tk.END)
            if cfg.get("remember_credentials"):
                self.pw_entry.insert(0, env_cfg.get("password", ""))
                
        for e, btn in self._env_btns.items():
            clr = self.ENV_COLORS[e]
            if e == env:
                btn.configure(
                    fg_color=clr["active"],
                    border_width=2, border_color="#FFFFFF"
                )
            else:
                btn.configure(fg_color="#2C3E50", border_width=0)

        # ── Show / hide production warning ────────────────────
        if self._prod_warn_lbl is not None:
            if env == "PRODUCTION":
                self._prod_warn_lbl.grid(
                    row=1, column=0,
                    padx=20, pady=(0, 10),
                    sticky="ew"
                )
            else:
                self._prod_warn_lbl.grid_remove()

    def _toggle_password(self):
        self._pw_visible = not self._pw_visible
        self.pw_entry.configure(show="" if self._pw_visible else "●")

    def _set_status(self, msg: str, color: str = "#AED6F1"):
        self.root.after(
            0,
            lambda: self._status_lbl.configure(
                text=msg, text_color=color
            )
        )

    def _authenticate_threaded(self):
        if self._auth_running:
            return
        tenant   = self.tenant_entry.get().strip()
        username = self.user_entry.get().strip()
        password = self.pw_entry.get().strip()
        env      = self._selected_env.get()
        # ── Reset all field borders to normal first ────────────
        self.tenant_entry.configure(
            border_color=["#979DA2", "#565B5E"]
        )
        self.user_entry.configure(
            border_color=["#979DA2", "#565B5E"]
        )
        self.pw_entry.configure(
            border_color=["#979DA2", "#565B5E"]
        )
        # ── Field-level validation ─────────────────────────────
        _missing_fields = []
        if not tenant:
            _missing_fields.append("Tenant Name")
            self.tenant_entry.configure(border_color="#E74C3C")
        if not username:
            _missing_fields.append("Username (ISU)")
            self.user_entry.configure(border_color="#E74C3C")
        if not password:
            _missing_fields.append("Password")
            self.pw_entry.configure(border_color="#E74C3C")
        # ── If any fields are empty — show clear error ─────────
        if _missing_fields:
            _field_list = "\n".join(
                f"  ❌  {f}" for f in _missing_fields
            )
            _count  = len(_missing_fields)
            _plural = "field" if _count == 1 else "fields"
            # ── Update status bar ──────────────────────────────
            self._set_status(
                f"⚠️  {_count} required {_plural} missing: "
                f"{', '.join(_missing_fields)}",
                "#E74C3C"
            )

            # ── Show clear popup messagebox ────────────────────
            messagebox.showerror(
                f"Missing Required {_plural.title()}",
                f"Please fill in the following required "
                f"{_plural} before connecting:\n\n"
                f"{_field_list}\n\n"
                f"{'─' * 44}\n"
                f"All three fields are required to\n"
                f"authenticate with Workday.\n\n"
                f"💡 Tip:\n"
                f"  • Tenant    e.g.  harriscomputer\n"
                f"  • Username  e.g.  ISU_API_CENSUS\n"
                f"  • Password  —  your ISU account password"
            )
            return
        # ── All fields filled — proceed with authentication ────
        self._auth_running = True
        self.auth_btn.configure(
            state="disabled", text="⏳  Connecting…",
            fg_color="gray"
        )

        # ── Start indeterminate progress bar ───────────────────
        if self._auth_progress is not None:
            self._auth_progress.grid(
                row=14, column=0,
                padx=20, pady=(0, 8),
                sticky="ew"
            )

            self._auth_progress.start()
        # ── Hide any previous help tip ─────────────────────────
        if self._help_tip_lbl is not None:
            self._help_tip_lbl.grid_remove()
        self._set_status(
            f"🔎  Connecting to Workday {env}…", "#F0B27A"
        )
        cfg      = load_wd_config()
        env_cfg  = cfg.get(env, {})
        hosts    = env_cfg.get(
            "hosts", WD_DEFAULT_CONFIG[env]["hosts"]
        )
        versions = cfg.get(
            "api_version_order", WD_API_VERSION_ORDER
        )
        threading.Thread(
            target=self._do_auth,
            args=(env, tenant, username, password, hosts, versions),
            daemon=True
        ).start()

    def _do_auth(self, env, tenant, username,
                 password, hosts, versions):
        result = verify_workday_credentials(
            environment       = env,
            tenant            = tenant,
            username          = username,
            password          = password,
            hosts             = hosts,
            api_version_order = versions,
            log_fn            = lambda m: self._set_status(
                m, "#F0B27A"
            )
        )

        if result["success"]:
            self.root.after(
                0,
                lambda: self._on_auth_success(
                    result, env, tenant, username, password
                )
            )

        else:
            self._auth_running = False

            # ── Stop progress bar ─────────────────────────────
            if self._auth_progress is not None:
                self.root.after(
                    0, lambda: self._auth_progress.stop()
                )
                self.root.after(
                    0, lambda: self._auth_progress.grid_remove()
                )

            # ── Categorise error ──────────────────────────────
            _raw_msg = result.get("message", "Unknown error.")

            if "401" in _raw_msg or "Invalid credentials" in _raw_msg:
                _category   = "INVALID_CREDENTIALS"
                _short_msg  = "❌  Invalid username or password (HTTP 401)"
                _status_clr = "#E74C3C"

            elif "403" in _raw_msg or "Access denied" in _raw_msg:
                _category   = "ACCESS_DENIED"
                _short_msg  = "❌  Access denied — ISU lacks permission (HTTP 403)"
                _status_clr = "#E74C3C"

            elif (
                "No reachable" in _raw_msg
                or "host" in _raw_msg.lower()
                or "network" in _raw_msg.lower()
                or "VPN" in _raw_msg
            ):
                _category   = "NO_HOST"
                _short_msg  = "❌  No Workday host reachable — check VPN"
                _status_clr = "#E67E22"

            elif (
                "version" in _raw_msg.lower()
                or "wsdl" in _raw_msg.lower()
                or "tenant" in _raw_msg.lower()
            ):
                _category   = "BAD_TENANT"
                _short_msg  = "❌  Tenant / API version not found"
                _status_clr = "#E67E22"

            elif (
                "Connection error" in _raw_msg
                or "timeout" in _raw_msg.lower()
                or "timed out" in _raw_msg.lower()
            ):
                _category   = "TIMEOUT"
                _short_msg  = "❌  Connection timed out — check network"
                _status_clr = "#E67E22"

            else:
                _category   = "UNKNOWN"
                _short_msg  = "❌  Authentication failed"
                _status_clr = "#E74C3C"

            # ── Update status bar ─────────────────────────────
            self._set_status(_short_msg, _status_clr)

            # ── Re-enable authenticate button ─────────────────
            _clr = self.ENV_COLORS[env]["active"]
            self.root.after(
                0,
                lambda: self.auth_btn.configure(
                    state="normal",
                    text="🔐  Authenticate",
                    fg_color=_clr
                )
            )

            # ── Show help tip ─────────────────────────────────
            if self._help_tip_lbl is not None:
                self.root.after(
                    0,
                    lambda: self._help_tip_lbl.grid(
                        row=14, column=0,
                        padx=20, pady=(0, 8),
                        sticky="ew"
                    )
                )

            # ── Show detailed error popup ─────────────────────
            self.root.after(
                200,
                lambda c=_category, m=_raw_msg, e=env,
                t=tenant, u=username: self._show_auth_error_popup(
                    c, m, e, t, u
                )
            )

    def _show_auth_error_popup(
        self,
        category:  str,
        raw_msg:   str,
        env:       str,
        tenant:    str,
        username:  str,
    ) -> None:
        """
        Shows a detailed, categorised authentication error popup
        with specific troubleshooting steps based on error type.
        """
        # ── Build category-specific content ──────────────────
        _CATEGORIES = {
            "INVALID_CREDENTIALS": {
                "icon":    "🔑",
                "title":   "Invalid Credentials (HTTP 401)",
                "color":   "#E74C3C",
                "summary": (
                    "Workday rejected the username or password.\n"
                    "The ISU account credentials are incorrect."
                ),
                "steps": [
                    "Re-type the password carefully — avoid copy-paste "
                    "with leading/trailing spaces",
                    "Check Caps Lock is OFF (the ⚠️ warning appears "
                    "when Caps Lock is on)",
                    "Confirm the Username is exactly: ISU_API_CENSUS "
                    "(no extra spaces)",
                    "Log into Workday UI manually with these credentials "
                    "to verify they work",
                    "If locked out: contact your Workday admin to reset "
                    "the ISU account password",
                    "Check the environment — SANDBOX and PRODUCTION use "
                    "DIFFERENT passwords",
                ],
            },
            "ACCESS_DENIED": {
                "icon":    "🚫",
                "title":   "Access Denied (HTTP 403)",
                "color":   "#E67E22",
                "summary": (
                    "Workday accepted the credentials but blocked access.\n"
                    "The ISU account lacks the required API permissions."
                ),
                "steps": [
                    "Contact your Workday administrator",
                    "The ISU account needs access to: "
                    "Financial_Management API (Get/Put Cost Centers)",
                    "Also required: Human_Resources API "
                    "(Get/Add_Update Organizations)",
                    "Ask admin to check Security Policy for "
                    "ISU_API_CENSUS in Workday",
                    f"Environment: {env}  |  Tenant: {tenant}",
                    "Try running in Guest mode (Excel Only) if Workday "
                    "access is still being set up",
                ],
            },
            "NO_HOST": {
                "icon":    "🌐",
                "title":   "No Workday Host Reachable",
                "color":   "#E67E22",
                "summary": (
                    "The tool could not reach any Workday server.\n"
                    "This is almost always a network or VPN issue."
                ),
                "steps": [
                    "Connect to your corporate VPN first, then retry",
                    "Check you have an active internet connection",
                    "Try opening this URL in a browser: "
                    f"https://wd3-impl-services1.workday.com",
                    "If VPN is connected but still failing — "
                    "try disconnecting and reconnecting VPN",
                    "Check if Workday is under maintenance "
                    "(status.workday.com)",
                    f"Tenant name entered: '{tenant}' — "
                    "confirm it is spelled correctly (all lowercase)",
                ],
            },
            "BAD_TENANT": {
                "icon":    "🏢",
                "title":   "Tenant or API Version Not Found",
                "color":   "#E67E22",
                "summary": (
                    "Workday was reachable but the tenant name or\n"
                    "API version could not be confirmed."
                ),
                "steps": [
                    f"Tenant entered: '{tenant}' — "
                    "check for typos (must be lowercase, no spaces)",
                    "Example correct tenant: harriscomputer "
                    "(not 'HarrisComputer' or 'harris computer')",
                    "Make sure you selected the correct environment "
                    f"— currently: {env}",
                    "Sandbox tenants usually end with '-impl' or are "
                    "separate from production",
                    "Ask your Workday admin for the exact tenant name",
                    "Check your browser URL when logged into Workday "
                    "— the tenant is in the URL",
                ],
            },
            "TIMEOUT": {
                "icon":    "⏱️",
                "title":   "Connection Timed Out",
                "color":   "#E67E22",
                "summary": (
                    "The connection to Workday timed out.\n"
                    "The server did not respond within 30 seconds."
                ),
                "steps": [
                    "Check your internet connection speed",
                    "Disconnect and reconnect to VPN, then retry",
                    "Workday may be under maintenance — "
                    "check status.workday.com",
                    "Try again in 2–3 minutes",
                    "If timeout persists: contact your network team "
                    "to check firewall rules for Workday hosts",
                    "You can use 'Excel Migration Only' mode while "
                    "the connection issue is resolved",
                ],
            },
            "UNKNOWN": {
                "icon":    "❓",
                "title":   "Authentication Failed",
                "color":   "#E74C3C",
                "summary": (
                    "An unexpected error occurred during authentication.\n"
                    "See the technical details below."
                ),
                "steps": [
                    "Check VPN is connected and retry",
                    "Verify tenant, username and password are correct",
                    "Try the other environment (SANDBOX vs PRODUCTION)",
                    "Use 'Excel Migration Only' mode if Workday is "
                    "not needed right now",
                    "Save the error details below and share with your "
                    "Workday administrator",
                    "Check app_debug.log in the tool folder for "
                    "full traceback details",
                ],
            },
        }

        _info = _CATEGORIES.get(category, _CATEGORIES["UNKNOWN"])

        # ── Build popup window ────────────────────────────────
        _win = ctk.CTkToplevel(self.root)
        _win.title(f"❌  Authentication Error  —  {_info['title']}")
        _win.geometry("580x560")
        _win.resizable(False, False)
        _win.attributes("-topmost", True)
        _win.grab_set()
        _win.grid_columnconfigure(0, weight=1)

        # ── Colour banner ─────────────────────────────────────
        _banner = ctk.CTkFrame(
            _win,
            corner_radius=0,
            fg_color=_info["color"],
            height=70
        )
        _banner.grid(row=0, column=0, sticky="ew")
        _banner.grid_propagate(False)
        _banner.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            _banner,
            text=f"{_info['icon']}  {_info['title']}",
            font=ctk.CTkFont(size=15, weight="bold"),
            text_color="#FFFFFF"
        ).grid(row=0, column=0, pady=(14, 2))

        ctk.CTkLabel(
            _banner,
            text=f"Environment: {env}  |  Tenant: {tenant}  "
                 f"|  User: {username}",
            font=ctk.CTkFont(size=10),
            text_color="#FADBD8"
        ).grid(row=1, column=0, pady=(0, 10))

        # ── Summary box ───────────────────────────────────────
        _sum_frame = ctk.CTkFrame(
            _win, corner_radius=8, fg_color="#2C0A0A"
        )
        _sum_frame.grid(
            row=1, column=0, padx=20, pady=(14, 6), sticky="ew"
        )
        ctk.CTkLabel(
            _sum_frame,
            text=_info["summary"],
            font=ctk.CTkFont(size=12),
            text_color="#F1948A",
            justify="left",
            anchor="w",
            wraplength=510
        ).grid(row=0, column=0, padx=14, pady=10, sticky="w")

        # ── Troubleshooting steps ─────────────────────────────
        ctk.CTkLabel(
            _win,
            text="🔧  Troubleshooting Steps:",
            font=ctk.CTkFont(size=12, weight="bold"),
            anchor="w"
        ).grid(row=2, column=0, padx=20, pady=(8, 4), sticky="w")

        _steps_frame = ctk.CTkScrollableFrame(
            _win, corner_radius=8, height=160
        )
        _steps_frame.grid(
            row=3, column=0, padx=20, pady=(0, 8), sticky="ew"
        )
        _steps_frame.grid_columnconfigure(0, weight=1)

        for _i, _step in enumerate(_info["steps"], start=1):
            ctk.CTkLabel(
                _steps_frame,
                text=f"  {_i}.  {_step}",
                font=ctk.CTkFont(size=11),
                anchor="w",
                justify="left",
                wraplength=490,
                text_color="#D5DBDB"
            ).grid(
                row=_i, column=0,
                padx=8, pady=(2, 2),
                sticky="w"
            )

        # ── Technical detail (collapsible text) ──────────────
        ctk.CTkLabel(
            _win,
            text="🛠️  Technical Detail:",
            font=ctk.CTkFont(size=11, weight="bold"),
            anchor="w"
        ).grid(row=4, column=0, padx=20, pady=(4, 2), sticky="w")

        _tech_box = tk.Text(
            _win,
            bg="#1e1e1e", fg="#888888",
            font=("Consolas", 9),
            relief="flat", padx=8, pady=6,
            height=4, wrap="word",
            state="normal"
        )
        _tech_box.insert(tk.END, raw_msg)
        _tech_box.configure(state="disabled")
        _tech_box.grid(
            row=5, column=0, padx=20, pady=(0, 10), sticky="ew"
        )

        # ── Buttons ───────────────────────────────────────────
        _btn_row = ctk.CTkFrame(_win, fg_color="transparent")
        _btn_row.grid(
            row=6, column=0, padx=20, pady=(0, 16), sticky="ew"
        )
        _btn_row.grid_columnconfigure(0, weight=1)
        _btn_row.grid_columnconfigure(1, weight=1)

        def _copy_error():
            _win.clipboard_clear()
            _win.clipboard_append(
                f"Environment : {env}\n"
                f"Tenant      : {tenant}\n"
                f"Username    : {username}\n"
                f"Category    : {category}\n"
                f"Error       : {raw_msg}"
            )
            ctk.CTkButton(
                _btn_row,
                text="✅ Copied!",
                state="disabled",
                fg_color="#27AE60",
                width=140, height=36
            ).grid(row=0, column=0, padx=(0, 6), sticky="ew")

        ctk.CTkButton(
            _btn_row,
            text="📋  Copy Error Info",
            font=ctk.CTkFont(size=11),
            fg_color="#5D6D7E",
            hover_color="#34495E",
            width=140, height=36,
            command=_copy_error
        ).grid(row=0, column=0, padx=(0, 6), sticky="ew")

        ctk.CTkButton(
            _btn_row,
            text="✅  Close",
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color=_info["color"],
            hover_color="#922B21",
            width=140, height=36,
            command=_win.destroy
        ).grid(row=0, column=1, padx=(6, 0), sticky="ew")

        _win.bind("<Escape>", lambda e: _win.destroy())
        _win.protocol("WM_DELETE_WINDOW", _win.destroy)
    
    def _on_auth_success(self, result: dict, env: str,
                         tenant: str, username: str, password: str):
        self._set_status(
            "✅  Authentication successful! Loading…", "#27AE60"
        )
        # ── Stop progress bar on success ──────────────────────
        if self._auth_progress is not None:
            self._auth_progress.stop()
            self._auth_progress.grid_remove()

        # ── Save last login timestamp ─────────────────────────
        try:
            _cfg = load_wd_config()
            _cfg["last_login"] = (
                f"{env}  —  "
                f"{datetime.datetime.now().strftime('%Y-%m-%d %H:%M')}"
            )
            save_wd_config(_cfg)
        except Exception:
            pass

        if self.remember_var.get():
            cfg                         = load_wd_config()
            cfg[env]["tenant"]          = tenant
            cfg[env]["username"]        = username
            cfg[env]["password"]        = password
            cfg["remember_credentials"] = True
            save_wd_config(cfg)

        auth_data = {
            "environment": env,
            "tenant":      tenant,
            "username":    username,
            "password":    password,
            "live_host":   result["host"],
            "api_version": result["version"],
            "fm_endpoint": result["endpoint"],
            "bypassed":    False,
        }
        self.root.after(800, lambda: self._launch_main_app(auth_data))

    def _bypass(self):
        auth_data = {
            "environment": "N/A",
            "tenant":      "",
            "username":    "Guest",
            "password":    "",
            "live_host":   "",
            "api_version": "",
            "fm_endpoint": "",
            "bypassed":    True,
        }
        self._launch_main_app(auth_data)

    def _launch_main_app(self, auth_data: dict):
        for widget in self.root.winfo_children():
            widget.destroy()
        self.root.title(APP_TITLE)
        self.root.geometry("1280x920")
        self.root.resizable(True, True)
        self.root.grid_columnconfigure(0, weight=1)
        self.root.grid_rowconfigure(0, weight=1)
        ExcelMapperApp(self.root, auth_data)


# ============================================================
# MAIN APPLICATION CLASS
# ============================================================
class ExcelMapperApp:

    def __init__(self, root, auth_data: dict):
        self.root      = root
        self.auth_data = auth_data

        self.source_var  = tk.StringVar()
        self.target_var  = tk.StringVar()

        self._cancel_requested = False
        self._logo_image       = None

        self.source_var.trace_add("write", self.validate_inputs)
        self.target_var.trace_add("write", self.validate_inputs)

        self._build_main_layout()
        self._build_header()
        self._build_file_card()
        self._build_split_layout()
        self._build_left_panel()
        self._build_right_panel()
        self._build_status_bar()
        self.load_settings()

    # ==========================================================
    # LOGO LOADER
    # ==========================================================
    def open_step_2_acquisition_load(self):
        """
        Opens the separate Acquisition Load UI.
        """

        base_dir = os.path.dirname(
            os.path.abspath(__file__)
        )

        acquisition_ui_path = os.path.join(
            base_dir,
            "ui_v2_run_acquisition_load.py"
        )

        if not os.path.isfile(acquisition_ui_path):
            messagebox.showerror(
                "Step 2 Not Found",
                "Could not find:\n\n"
                f"{acquisition_ui_path}"
            )
            return

        try:
            subprocess.Popen(
                [sys.executable, acquisition_ui_path],
                cwd=base_dir
            )

        except Exception as error:
            messagebox.showerror(
                "Unable to Open Step 2",
                f"Could not start the Acquisition Load UI.\n\n"
                f"Error: {error}"
            )
    def _load_logo(self):
        if not PIL_AVAILABLE:
            return None
        script_dir   = os.path.dirname(os.path.abspath(__file__))
        search_paths = [
            os.path.join(script_dir, LOGO_FILENAME),
            os.path.join(os.getcwd(), LOGO_FILENAME),
        ]
        logo_path = next(
            (p for p in search_paths if os.path.isfile(p)), None
        )
        if logo_path is None:
            return None
        try:
            pil_img = PilImage.open(logo_path).convert("RGBA")
            pil_img = pil_img.resize(
                (LOGO_DISPLAY_W, LOGO_DISPLAY_H), PilImage.LANCZOS
            )
            return ctk.CTkImage(
                light_image=pil_img, dark_image=pil_img,
                size=(LOGO_DISPLAY_W, LOGO_DISPLAY_H)
            )
        except Exception as exc:
            logging.error(f"Logo load failed: {exc}")
            return None

    # ==========================================================
    # UI BUILDERS
    # ==========================================================
    def _build_main_layout(self):
        self.main_frame = ctk.CTkScrollableFrame(
            self.root, corner_radius=0
        )
        self.main_frame.grid(row=0, column=0, sticky="nsew")
        self.main_frame.grid_columnconfigure(0, weight=1)
        self.main_frame.grid_rowconfigure(2, weight=1)

        # ── Environment colour top border ──────────────────────
        _env = self.auth_data.get("environment", "N/A")
        _border_color = (
            "#922B21" if _env == "PRODUCTION"
            else "#117A65"
        )
        _border_text = (
            "🔴  PRODUCTION ENVIRONMENT  —  "
            "All changes are LIVE"
            if _env == "PRODUCTION"
            else f"🟢  SANDBOX  —  {self.auth_data.get('tenant','')}"
        )
        _env_strip = ctk.CTkFrame(
            self.main_frame,
            corner_radius=0,
            fg_color=_border_color,
            height=26
        )
        _env_strip.grid(
            row=0, column=0,
            sticky="ew",
            pady=(0, 0)
        )
        _env_strip.grid_propagate(False)
        _env_strip.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(
            _env_strip,
            text=_border_text,
            font=ctk.CTkFont(size=10, weight="bold"),
            text_color="#FFFFFF"
        ).grid(row=0, column=0, pady=4)

    def _build_header(self):
        self.header_frame = ctk.CTkFrame(
            self.main_frame, fg_color="transparent"
        )
        self.header_frame.grid(
            row=0, column=0, sticky="ew", padx=20, pady=(20, 10)
        )
        self.header_frame.grid_columnconfigure(0, weight=1)
        self.header_frame.grid_columnconfigure(1, weight=0)

        title_frame = ctk.CTkFrame(
            self.header_frame, fg_color="transparent"
        )
        title_frame.grid(row=0, column=0, sticky="w")

        ctk.CTkLabel(
            title_frame,
            text="📊 Acquisition Census File Migration",
            font=ctk.CTkFont(size=24, weight="bold")
        ).grid(row=0, column=0, sticky="w")

        help_btn = ctk.CTkButton(
            title_frame, text="❓ Help", width=91, height=35,            
            fg_color="#5D6D7E", hover_color="#34495E",
            font=ctk.CTkFont(size=11, weight="bold"),
            corner_radius=6,
            command=self.show_help
        )
        help_btn.grid(row=0, column=1, padx=(20, 5), sticky="w")
        ToolTip(help_btn, "Click for instructions.")      

        self._build_user_badge(title_frame)

        # Logo
        self._logo_image = self._load_logo()
        logo_container   = ctk.CTkFrame(
            self.header_frame, fg_color="transparent"
        )
        logo_container.grid(row=0, column=1, padx=(10, 5), sticky="e")
        if self._logo_image is not None:
            lw = ctk.CTkLabel(
                logo_container, image=self._logo_image, text=""
            )
            lw.pack(anchor="e")
        else:
            fb = ctk.CTkFrame(
                logo_container, corner_radius=8,
                fg_color="#1F4E78",
                border_width=1, border_color="#2E86C1"
            )
            fb.pack(anchor="e")
            ctk.CTkLabel(
                fb, text=LOGO_FALLBACK_TXT,
                font=ctk.CTkFont(size=13, weight="bold"),
                text_color="#FFFFFF"
            ).pack(padx=14, pady=8)

    def _build_user_badge(self, parent):
        ad  = self.auth_data
        env = ad.get("environment", "N/A")

        # ── Determine colour and label for the connected pill ──
        if ad.get("bypassed"):
            pill_color = "#5D6D7E"
            pill_text  = "👤 Guest  |  Excel Only"
        elif env == "PRODUCTION":
            pill_color = "#922B21"
            pill_text  = (
                f"🔴 Connected: PRODUCTION  |  "
                f"{ad.get('tenant', '')}  |  "
                f"{ad.get('username', '')}  "
            )
        else:
            pill_color = "#1A5276"
            pill_text  = (
                f"🟢 Connected: SANDBOX  |  "
                f"{ad.get('tenant', '')}  |  "
                f"{ad.get('username', '')}  "
            )

        # ── Connected pill — now sits beside the Logout button ──
        connected_pill = ctk.CTkFrame(
            parent, corner_radius=6, fg_color=pill_color
        )
        connected_pill.grid(row=0, column=3, padx=(20, 5), sticky="w")
        ctk.CTkLabel(
            connected_pill, text=pill_text,
            font=ctk.CTkFont(size=10, weight="bold"),
            text_color="#FFFFFF"
        ).pack(padx=10, pady=5)

        # ── Logout button ──────────────────────────────────────
        ctk.CTkButton(
            parent, text="🔓 Logout", width=91, height=35,
            fg_color="#E67E22", hover_color="#CA6F1E",
            font=ctk.CTkFont(size=11),
            command=self._logout
        ).grid(row=0, column=4, padx=(4, 0), sticky="w")
        
    def _fetch_all_ids(self):
        """Fetch both Job Req ID and Position ID in parallel."""
        if self.auth_data.get("bypassed"):
            messagebox.showerror(
                "Not Connected",
                "Please log in to Workday first."
            )
            return
        self.log(
            f"\n{'─' * 50}\n"
            f"🔄  FETCH ALL IDs — STARTED\n"
            f"{'─' * 50}"
        )
        threading.Thread(
            target=self._fetch_job_req_id_for_display,
            daemon=True
        ).start()
        threading.Thread(
            target=self._fetch_position_id_for_display,
            daemon=True
        ).start()
    def _fetch_job_req_id_for_display(self):
        """
        Fetches the next ACQ Job Requisition ID from Workday
        via Get_Sequence_Generators (SEQUENCE_GENERATOR-3-226)
        and displays it in the left panel field.
        """
        if self.auth_data.get("bypassed"):
            messagebox.showerror(
                "Not Connected",
                "Please log in to Workday first to fetch "
                "the Next ACQ Job Requisition ID."
            )
            return

        # ── Lock button + show progress in entry ────────────────
        if hasattr(self, "job_req_fetch_btn"):
            self.job_req_fetch_btn.configure(
                state="disabled",
                text="⏳ Fetching…",
                fg_color="gray"
            )

        if hasattr(self, "job_req_display"):
            self.job_req_display.configure(state="normal")
            self.job_req_display.delete(0, tk.END)
            self.job_req_display.insert(
                0, "🔎 Connecting to Workday…"
            )
            self.job_req_display.configure(state="readonly")

        self.log(
            f"\n{'─' * 50}\n"
            f"🔢  NEXT ACQ JOB REQUISITION ID — FETCH STARTED\n"
            f"{'─' * 50}\n"
            f"    Sequence ID : {ACQ_SEQUENCE_NAMED_ID}\n"
            f"    Expected    : {ACQ_FORMAT_EXPECTED}  "
            f"(prefix={ACQ_PREFIX_EXPECTED}, pad={ACQ_PADDING_EXPECTED})"
        )

        # ── Background fetch ─────────────────────────────────────
        def _bg_fetch():
            result = _fetch_acq_job_req_from_workday(
                fm_endpoint = self.auth_data.get("fm_endpoint", ""),
                api_version = self.auth_data.get("api_version", "v44.1"),
                username    = self.auth_data.get("username", ""),
                password    = self.auth_data.get("password", ""),
                tenant      = self.auth_data.get("tenant", ""),
                log_fn      = self.log
            )
            self.root.after(0, lambda: _update_ui(result))

        # ── UI update on main thread ─────────────────────────────
        def _update_ui(result: dict):
            if hasattr(self, "job_req_display"):
                self.job_req_display.configure(state="normal")
                self.job_req_display.delete(0, tk.END)

                if result["success"]:
                    display_text = result["job_req_id"]
                    self.job_req_display.insert(0, display_text)
                    if hasattr(self, "job_req_id_var"):
                        self.job_req_id_var.set(display_text)
                    self.log(
                        f"✅ Next ACQ Job Req ID  : {display_text}\n"
                        f"   Last Number Used    : {result['last_number']}\n"
                        f"   Next Number (raw)   : {result['next_number']}\n"
                        f"   Prefix              : '{result['prefix']}'\n"
                        f"   Padding             : {result['padding']}\n"
                        f"   Format              : {result['format']}\n"
                        f"{'─' * 50}"
                    )
                else:
                    err_display = (
                        result["error"][:60] + "…"
                        if len(result["error"]) > 60
                        else result["error"]
                    )
                    self.job_req_display.insert(
                        0, f"❌ {err_display}"
                    )
                    self.log(
                        f"❌ ACQ Job Req fetch failed:\n"
                        f"   {result['error']}\n"
                        f"{'─' * 50}"
                    )

                self.job_req_display.configure(state="readonly")

            # ── Re-enable button ──────────────────────────────────
            if hasattr(self, "job_req_fetch_btn"):
                self.job_req_fetch_btn.configure(
                    state="normal",
                    text="🔄 Fetch",
                    fg_color="#1A5276"
                )

        threading.Thread(target=_bg_fetch, daemon=True).start()
    
    def _fetch_position_id_for_display(self):
        """
        Fetches the next ACQ Position ID from Workday
        via Get_Sequence_Generators (SEQUENCE_GENERATOR-3-216)
        and displays it in the left panel field.
        """
        if self.auth_data.get("bypassed"):
            messagebox.showerror(
                "Not Connected",
                "Please log in to Workday first to fetch "
                "the Next ACQ Position ID."
            )
            return

        if hasattr(self, "position_fetch_btn"):
            self.position_fetch_btn.configure(
                state="disabled",
                text="⏳ Fetching…",
                fg_color="gray"
            )

        if hasattr(self, "position_id_display"):
            self.position_id_display.configure(state="normal")
            self.position_id_display.delete(0, tk.END)
            self.position_id_display.insert(
                0, "🔎 Connecting to Workday…"
            )
            self.position_id_display.configure(state="readonly")

        self.log(
            f"\n{'─' * 50}\n"
            f"🔢  NEXT ACQ POSITION ID — FETCH STARTED\n"
            f"{'─' * 50}\n"
            f"    Sequence ID : {ACQ_POSITION_NAMED_ID}\n"
            f"    Expected    : {ACQ_POSITION_FORMAT}  "
            f"(prefix={ACQ_POSITION_PREFIX}, pad={ACQ_POSITION_PADDING})"
        )

        def _bg_fetch():
            result = _fetch_acq_position_from_workday(
                fm_endpoint = self.auth_data.get("fm_endpoint", ""),
                api_version = self.auth_data.get("api_version", "v44.1"),
                username    = self.auth_data.get("username", ""),
                password    = self.auth_data.get("password", ""),
                tenant      = self.auth_data.get("tenant", ""),
                log_fn      = self.log
            )
            self.root.after(0, lambda: _update_ui(result))

        def _update_ui(result: dict):
            if hasattr(self, "position_id_display"):
                self.position_id_display.configure(state="normal")
                self.position_id_display.delete(0, tk.END)

                if result["success"]:
                    display_text = result["position_id"]
                    self.position_id_display.insert(0, display_text)
                    if hasattr(self, "position_id_var"):
                        self.position_id_var.set(display_text)
                    self.log(
                        f"✅ Next ACQ Position ID  : {display_text}\n"
                        f"   Last Number Used     : {result['last_number']}\n"
                        f"   Next Number (raw)    : {result['next_number']}\n"
                        f"   Prefix               : '{result['prefix']}'\n"
                        f"   Padding              : {result['padding']}\n"
                        f"   Format               : {result['format']}\n"
                        f"{'─' * 50}"
                    )
                else:
                    err_display = (
                        result["error"][:60] + "…"
                        if len(result["error"]) > 60
                        else result["error"]
                    )
                    self.position_id_display.insert(
                        0, f"❌ {err_display}"
                    )
                    self.log(
                        f"❌ ACQ Position fetch failed:\n"
                        f"   {result['error']}\n"
                        f"{'─' * 50}"
                    )

                self.position_id_display.configure(state="readonly")

            if hasattr(self, "position_fetch_btn"):
                self.position_fetch_btn.configure(
                    state="normal",
                    text="🔄 Fetch",
                    fg_color="#1A5276"
                )

        threading.Thread(target=_bg_fetch, daemon=True).start()
    
    def _run_health_check(self):
        """
        Runs a quick background health check on both files
        and shows a compact ✅ / ⚠️ / ❌ summary popup.
        """
        src = self.source_var.get().strip()
        tgt = self.target_var.get().strip()

        checks = []

        # ── Check 1: Source file accessible ───────────────────
        if not src:
            checks.append(("❌", "Census Bridge File not selected"))
        elif not os.path.isfile(src):
            checks.append(("❌", "Census Bridge File not found"))
        else:
            try:
                with open(src, 'rb'):
                    pass
                checks.append(("✅", "Census Bridge File accessible"))
            except PermissionError:
                checks.append(("⚠️", "Census Bridge File is locked"))

        # ── Check 2: Target file accessible ───────────────────
        if not tgt:
            checks.append(("❌", "Acq Census File not selected"))
        elif not os.path.isfile(tgt):
            checks.append(("❌", "Acq Census File not found"))
        else:
            try:
                with open(tgt, 'rb'):
                    pass
                checks.append(("✅", "Acq Census File accessible"))
            except PermissionError:
                checks.append(("⚠️", "Acq Census File is locked"))

        # ── Check 3: Sheet names ───────────────────────────────
        if src and os.path.isfile(src):
            try:
                xl   = pd.ExcelFile(src)
                shs  = xl.sheet_names
                xl.close()
                checks.append((
                    "✅",
                    f"Source has {len(shs)} sheet(s): "
                    f"{', '.join(shs[:3])}"
                    + ("…" if len(shs) > 3 else "")
                ))
            except Exception as _e:
                checks.append((
                    "❌", f"Source unreadable: {_e}"
                ))

        if tgt and os.path.isfile(tgt):
            try:
                xl   = pd.ExcelFile(tgt)
                _t1  = self.sheet1_entry.get().strip()
                _t1_ok = _t1 in xl.sheet_names
                xl.close()
                checks.append((
                    "✅" if _t1_ok else "⚠️",
                    (f"Tab '{_t1}' found in Target"
                     if _t1_ok
                     else f"Tab '{_t1}' NOT found in Target")
                ))
            except Exception as _e:
                checks.append((
                    "❌", f"Target unreadable: {_e}"
                ))

        # ── Check 4: Duplicate paths ───────────────────────────
        if (src and tgt and
                os.path.normpath(src).lower() ==
                os.path.normpath(tgt).lower()):
            checks.append((
                "❌",
                "Both files point to the SAME path!"
            ))

        # ── Check 5: IDs fetched ───────────────────────────────
        jr_val = (
            self.job_req_id_var.get().strip()
            if hasattr(self, "job_req_id_var") else ""
        )
        checks.append((
            "✅" if jr_val and "❌" not in jr_val
            else "⚠️",
            (f"Job Req ID: {jr_val}"
             if jr_val
             else "Job Req ID: not fetched yet")
        ))

        pos_val = (
            self.position_id_var.get().strip()
            if hasattr(self, "position_id_var") else ""
        )
        checks.append((
            "✅" if pos_val and "❌" not in pos_val
            else "⚠️",
            (f"Position ID: {pos_val}"
             if pos_val
             else "Position ID: not fetched yet")
        ))

        # ── Build popup ────────────────────────────────────────
        _win = ctk.CTkToplevel(self.root)
        _win.title("🩺 Quick Health Check")
        _win.geometry("460x360")
        _win.resizable(False, False)
        _win.attributes("-topmost", True)
        _win.grab_set()
        _win.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            _win,
            text="🩺  Quick Health Check",
            font=ctk.CTkFont(size=14, weight="bold")
        ).grid(
            row=0, column=0,
            padx=20, pady=(18, 8)
        )

        _card = ctk.CTkFrame(_win, corner_radius=10)
        _card.grid(
            row=1, column=0,
            padx=20, pady=(0, 12),
            sticky="ew"
        )
        _card.grid_columnconfigure(0, weight=1)

        _all_ok = all(ic == "✅" for ic, _ in checks)

        for _ci, (_icon, _msg) in enumerate(checks):
            _color = (
                "#27AE60" if _icon == "✅"
                else "#E67E22" if _icon == "⚠️"
                else "#E74C3C"
            )
            ctk.CTkLabel(
                _card,
                text=f"  {_icon}  {_msg}",
                font=ctk.CTkFont(size=11),
                text_color=_color,
                anchor="w"
            ).grid(
                row=_ci, column=0,
                padx=12, pady=5,
                sticky="w"
            )

        _summary_color = "#27AE60" if _all_ok else "#E67E22"
        _summary_text  = (
            "✅  All checks passed — ready to migrate!"
            if _all_ok
            else "⚠️  Some checks need attention before migrating."
        )
        ctk.CTkLabel(
            _win,
            text=_summary_text,
            font=ctk.CTkFont(size=11, weight="bold"),
            text_color=_summary_color
        ).grid(row=2, column=0, padx=20, pady=(0, 8))

        ctk.CTkButton(
            _win, text="✅  Close",
            width=120, height=36,
            fg_color="#1A5276",
            hover_color="#154360",
            command=_win.destroy
        ).grid(row=3, column=0, padx=20, pady=(0, 20))

        _win.bind("<Escape>", lambda e: _win.destroy())
        _win.protocol("WM_DELETE_WINDOW", _win.destroy)
        
    def _reset_session(self):
        """Clear all file paths, IDs, log — fresh slate."""
        if not messagebox.askyesno(
            "Reset Session",
            "🗑️  Clear all files, fields and log?\n\n"
            "This cannot be undone."
        ):
            return

        # Clear file paths
        self.source_var.set("")
        self.target_var.set("")
        self.project_entry.delete(0, tk.END)

        # Clear status labels
        if hasattr(self, "_src_status_lbl"):
            self._src_status_lbl.configure(text="")
        if hasattr(self, "_tgt_status_lbl"):
            self._tgt_status_lbl.configure(text="")
        if hasattr(self, "_dup_warn_lbl"):
            self._dup_warn_lbl.configure(text="")
        if hasattr(self, "_status_strip_lbl"):
            self._status_strip_lbl.configure(
                text="⚪  Select both files to begin",
                text_color="#888888"
            )

        # Clear IDs
        if hasattr(self, "job_req_id_var"):
            self.job_req_id_var.set("")
        if hasattr(self, "position_id_var"):
            self.position_id_var.set("")

        # Clear progress
        self.progress.set(0)
        self.progress_label.configure(text="")

        # Clear log
        self.clear_log()

        # Disable run button
        self.run_btn.configure(state="disabled")

        self.set_status("🗑️ Session reset — select files to begin.")
        self.log("ℹ️ Session reset by user.")
        
    def _logout(self):
        if messagebox.askyesno(
            "Confirm Logout",
            "Return to the login screen?\n\n"
            "Unsaved progress will be lost."
        ):
            for widget in self.root.winfo_children():
                widget.destroy()
            self.root.title(f"{APP_TITLE}  —  Login")
            self.root.geometry("520x660")
            self.root.resizable(False, False)
            self.root.grid_columnconfigure(0, weight=1)
            self.root.grid_rowconfigure(0, weight=1)
            WorkdayLoginWindow(self.root)

    # ----------------------------------------------------------
    # FILE CARD
    # ----------------------------------------------------------
    def _build_file_card(self):
        # ── File card directly in main frame ──────────────────
        self.frame_files = ctk.CTkFrame(
        self.main_frame, corner_radius=10
        )
        self.frame_files.grid(
        row=1, column=0, padx=20, pady=10, sticky="ew"
        )
        self.frame_files.grid_columnconfigure(1, weight=1)

        # Row 0: Project Name
        acq_lbl = ctk.CTkLabel(
            self.frame_files,
            text="🏢 Acquisition Company:",
            font=ctk.CTkFont(weight="bold")
        )
        acq_lbl.grid(row=0, column=0, padx=15,
                     pady=(15, 8), sticky="w")
        ToolTip(
            acq_lbl,
            "Name of the company being acquired.\n"
            "Stamped on all audit reports, logs and CSV exports.\n\n"
            "Example:  ClearData Networks Inc."
        )

        self.project_entry = ctk.CTkEntry(
        self.frame_files,
        placeholder_text="e.g. ClearData Networks Inc.",
        width=280
        )

        self.project_entry.grid(
            row=0, column=1, padx=10, pady=(15, 8),
            sticky="w"
        )

        _reset_btn_card = ctk.CTkButton(
            self.frame_files,
            text="🗑️  Reset",
            width=80,
            fg_color="#C0392B",
            hover_color="#922B21",
            command=self._reset_session
        )
        _reset_btn_card.grid(
            row=0, column=2,
            padx=15, pady=(15, 8)
        )

        ToolTip(
            _reset_btn_card,
            "Clear all files, fields and log\n"
            "for a fresh session."
        )
                # Row 1: Census Bridge File
        src_lbl = ctk.CTkLabel(
            self.frame_files, text="📁 Census Bridge File:",
            font=ctk.CTkFont(weight="bold")
        )
        src_lbl.grid(row=1, column=0, padx=15,
                     pady=(0, 6), sticky="w")
        ToolTip(
            src_lbl,
            "The file exported from Workday.\n"
            "Also used as source for Org Detail Dashboard import."
        )

        self.source_entry = ctk.CTkEntry(
            self.frame_files,
            placeholder_text="Select your bridge file… (.xlsx)",
            textvariable=self.source_var
        )
        self.source_entry.grid(
            row=1, column=1, padx=10, pady=(0, 6), sticky="ew"
        )
        ctk.CTkButton(
            self.frame_files, text="Browse", width=80,
            command=self.browse_source
        ).grid(row=1, column=2, padx=15, pady=(0, 6))

        self._src_status_lbl = ctk.CTkLabel(
            self.frame_files,
            text="",
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color="#E74C3C",
            anchor="w"
        )
        self._src_status_lbl.grid(
            row=1, column=3,
            padx=(0, 10), pady=(0, 6),
            sticky="w"
        )

        # Row 3: Acq Census File
        tgt_lbl = ctk.CTkLabel(
            self.frame_files, text="🎯 Acq Census File:",
            font=ctk.CTkFont(weight="bold")
        )
        tgt_lbl.grid(row=2, column=0, padx=15,
                     pady=(0, 15), sticky="w")
        ToolTip(tgt_lbl, "The master tracker file to update.")

        self.target_entry = ctk.CTkEntry(
            self.frame_files,
            placeholder_text="Select the Acq Census file… (.xlsx)",
            textvariable=self.target_var
        )
        self.target_entry.grid(
            row=2, column=1, padx=10, pady=(0, 15), sticky="ew"
        )
        ctk.CTkButton(
            self.frame_files, text="Browse", width=80,
            command=self.browse_target
        ).grid(row=2, column=2, padx=15, pady=(0, 15))

        self._tgt_status_lbl = ctk.CTkLabel(
            self.frame_files,
            text="",
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color="#E74C3C",
            anchor="w"
        )
        self._tgt_status_lbl.grid(
            row=2, column=3,
            padx=(0, 10), pady=(0, 15),
            sticky="w"
        )

    # ── Duplicate warning label ───────────────────────────
        self._dup_warn_lbl = ctk.CTkLabel(
            self.frame_files,
            text="",
            font=ctk.CTkFont(size=10, weight="bold"),
            anchor="w"
        )
        self._dup_warn_lbl.grid(
            row=3, column=0, columnspan=3,
            padx=15, pady=(0, 4),
            sticky="w"
        )

        # ── Inline validation status strip ────────────────────
        _strip_frame = ctk.CTkFrame(
            self.frame_files,
            corner_radius=6,
            fg_color="#154360",
            height=36
        )
        _strip_frame.grid(
            row=4, column=0, columnspan=3,
            padx=15, pady=(0, 10),
            sticky="ew"
        )

        _strip_frame.grid_columnconfigure(0, weight=1)
        _strip_frame.grid_propagate(False)
        self._status_strip_lbl = ctk.CTkLabel(
            _strip_frame,
            text="⚪  Select both files to begin",
            font=ctk.CTkFont(size=12, weight="bold"),
            text_color="#AED6F1",
            anchor="w"
        )
        self._status_strip_lbl.grid(
            row=0, column=0,
            padx=12, pady=6,
            sticky="w"
        )
    
    def _build_split_layout(self):
        self.body_frame = ctk.CTkFrame(
            self.main_frame, fg_color="transparent"
        )
        self.body_frame.grid(
            row=2, column=0, sticky="nsew",
            padx=20, pady=(5, 20)
        )
        self.body_frame.grid_columnconfigure(0, weight=1)
        self.body_frame.grid_columnconfigure(1, weight=1)
        self.body_frame.grid_rowconfigure(0, weight=1)

    def _build_left_panel(self):
        self.left_panel = ctk.CTkFrame(
            self.body_frame, fg_color="transparent"
        )
        self.left_panel.grid(
            row=0, column=0, sticky="nsew", padx=(0, 10)
        )
        self.left_panel.grid_columnconfigure(0, weight=1)

        # Hidden config card
        self.frame_config = ctk.CTkFrame(
            self.left_panel, corner_radius=10
        )
        self.frame_config.grid_columnconfigure(1, weight=1)
        self.frame_row_settings = ctk.CTkFrame(
            self.left_panel, corner_radius=10
        )
        self.frame_row_settings.grid_columnconfigure(1, weight=1)
        ctk.CTkLabel(
            self.frame_row_settings, text="⚙️ File Row Settings",
            font=ctk.CTkFont(size=13, weight="bold")
        ).grid(row=0, column=0, columnspan=2, padx=15, pady=(10, 5), sticky="w")

        def _cfg_row(parent, label, row, placeholder="", width=0):
            ctk.CTkLabel(parent, text=label).grid(
                row=row, column=0, padx=15, pady=5, sticky="w"
            )
            kwargs = ({"placeholder_text": placeholder}
                      if placeholder else {})
            if width:
                kwargs["width"] = width
            e = ctk.CTkEntry(parent, **kwargs)
            e.grid(row=row, column=1, padx=10, pady=5,
                   sticky="w" if width else "ew")
            return e

        self.sheet1_entry     = _cfg_row(self.frame_config,
                                         "📑 Target Tab 1:", 1)
        self.sheet2_entry     = _cfg_row(self.frame_config,
                                         "📑 Target Tab 2:", 2,
                                         "Leave blank to skip")
        self.other_tabs_entry = _cfg_row(self.frame_config,
                                         "📑 Formula Tabs:", 3,
                                         "e.g. Calc1, Calc2")
        self.unique_key_entry = _cfg_row(self.frame_config,
                                         "🔑 Unique Key Col:", 4,
                                         "e.g. Position ID")
        self.source_row_entry = _cfg_row(self.frame_row_settings,
                                         "🔢 Source Header Row:", 1,
                                         width=80)
        self.target_row_entry = _cfg_row(self.frame_row_settings,
                                         "🔢 Target Header Row:", 2,
                                         width=80)       
               
        # Run Options card
        self.options_frame = ctk.CTkFrame(
            self.left_panel, corner_radius=10
        )
        self.options_frame.grid(
            row=1, column=0, pady=(0, 10), sticky="ew"
        )
        self.options_frame.grid_columnconfigure(1, weight=1)

       
         # ── IDs row — Job Req ID + Position ID side by side ───
        _ids_frame = ctk.CTkFrame(
            self.options_frame,
            fg_color="transparent"
        )
        _ids_frame.grid(
            row=2, column=0, columnspan=2,
            padx=15, pady=(8, 6),
            sticky="ew"
        )
        _ids_frame.grid_columnconfigure(0, weight=0)
        _ids_frame.grid_columnconfigure(1, weight=1)
        _ids_frame.grid_columnconfigure(2, weight=0)
        _ids_frame.grid_columnconfigure(3, weight=1)

        # ── Job Requisition ID — Label ─────────────────────────
        ctk.CTkLabel(
            _ids_frame,
            text="🔢 Job Req ID:",
            font=ctk.CTkFont(size=11, weight="bold"),
            anchor="w"
        ).grid(
            row=0, column=0,
            padx=(0, 6),
            pady=(0, 2),
            sticky="w"
        )

        # ── Job Requisition ID — Entry ─────────────────────────
        self.job_req_id_var = tk.StringVar()
        self.job_req_display = ctk.CTkEntry(
            _ids_frame,
            textvariable=self.job_req_id_var,
            placeholder_text="ACQ_JR000001",
            state="readonly",
            height=32
        )
        self.job_req_display.grid(
            row=0, column=1,
            padx=(0, 14),
            pady=(0, 2),
            sticky="ew"
        )

        # ── Position ID — Label ────────────────────────────────
        ctk.CTkLabel(
            _ids_frame,
            text="🔢 Position ID:",
            font=ctk.CTkFont(size=11, weight="bold"),
            anchor="w"
        ).grid(
            row=0, column=2,
            padx=(0, 6),
            pady=(0, 2),
            sticky="w"
        )

        # ── Position ID — Entry ────────────────────────────────
        self.position_id_var = tk.StringVar()
        self.position_id_display = ctk.CTkEntry(
            _ids_frame,
            textvariable=self.position_id_var,
            placeholder_text="ACQ_P000000",
            state="readonly",
            height=32
        )
        self.position_id_display.grid(
            row=0, column=3,
            padx=0,
            pady=(0, 2),
            sticky="ew"
        )

        # ── Fetch All IDs master button ────────────────────────
        ctk.CTkButton(
            self.options_frame,
            text="🔄  Fetch All IDs",
            font=ctk.CTkFont(size=11, weight="bold"),
            fg_color="#117A65",
            hover_color="#0E6655",
            height=34,
            corner_radius=8,
            command=self._fetch_all_ids
        ).grid(
            row=3, column=0, columnspan=2,
            padx=15, pady=(6, 4),
            sticky="ew"
        )

        # ── Quick Health Check button ──────────────────────────
        self.health_btn = ctk.CTkButton(
            self.options_frame,
            text="🩺  Health Check",
            font=ctk.CTkFont(size=11, weight="bold"),
            fg_color="#1A5276",
            hover_color="#154360",
            height=34,
            corner_radius=8,
            command=self._run_health_check
        )
        self.health_btn.grid(
            row=4, column=0, columnspan=2,
            padx=15, pady=(0, 4),
            sticky="ew"
        )
        ToolTip(
            self.health_btn,
            "Quick 3-second check:\n"
            "  • Are both files accessible?\n"
            "  • Are sheet names correct?\n"
            "  • Are header rows found?\n"
            "  • Are Job Req / Position IDs fetched?"
        )

        # ── Simulation switch ──────────────────────────────────
        self.sim_switch_var = ctk.IntVar(value=0)
        ctk.CTkSwitch(
            self.options_frame,
            text="🧪 Simulation Mode (Test Run Only)",
            variable=self.sim_switch_var,
            font=ctk.CTkFont(weight="bold")
        ).grid(
            row=5, column=0, columnspan=2,
            padx=15, pady=(4, 10),
            sticky="w"
        )

        # Action button matrix
        self.action_btn_frame = ctk.CTkFrame(
            self.left_panel, fg_color="transparent"
        )
        self.action_btn_frame.grid(
            row=2, column=0, pady=(5, 5), sticky="ew"
        )
        for i in range(3):
            self.action_btn_frame.grid_columnconfigure(i, weight=1)

        self.val_btn = ctk.CTkButton(
            self.action_btn_frame, text="🔍 1. VALIDATE FILE",
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color="#E67E22", hover_color="#CA6F1E",
            height=38, corner_radius=8,
            command=self.run_validation
        )
        self.val_btn.grid(row=0, column=0, padx=(0, 4), sticky="ew")

        self.preview_btn = ctk.CTkButton(
            self.action_btn_frame, text="👁️ PREVIEW",
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color="#2980B9", hover_color="#1F618D",
            height=38, corner_radius=8,
            command=self.preview_source_data
        )
        self.preview_btn.grid(row=0, column=1, padx=4, sticky="ew")

        self.map_btn = ctk.CTkButton(
            self.action_btn_frame, text="🗂️ MAP COLS",
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color="#8E44AD", hover_color="#6C3483",
            height=38, corner_radius=8,
            command=self.show_column_mapping
        )
        self.map_btn.grid(row=0, column=2, padx=(4, 0), sticky="ew")
        ToolTip(self.map_btn, "Preview source ↔ target column alignment.")       

        self.run_btn = ctk.CTkButton(
            self.left_panel, text="🚀 START MIGRATION",
            font=ctk.CTkFont(size=14, weight="bold"),
            height=45, corner_radius=8,
            command=self.start_processing, state="disabled"
        )
        self.run_btn.grid(row=3, column=0, pady=(8, 4), sticky="ew")

        self.cancel_btn = ctk.CTkButton(
            self.left_panel, text="⛔ CANCEL MIGRATION",
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color="#C0392B", hover_color="#922B21",
            height=35, corner_radius=8,
            command=self.cancel_processing, state="disabled"
        )
        self.cancel_btn.grid(row=4, column=0, pady=(0, 4), sticky="ew")        
        
        self.progress = ctk.CTkProgressBar(
            self.left_panel,
            mode="determinate", height=8, corner_radius=4
        )

        # ── Hidden — progress tracked internally, not displayed ──
        self.progress.set(0)
        self.progress_label = ctk.CTkLabel(
            self.left_panel, text="",
            font=ctk.CTkFont(size=11)
        )        

        # ── Workday Data Creation Page Button ───────────────────
        _tenant_display = self.auth_data.get("tenant", "Workday")
        self.wd_creation_btn = ctk.CTkButton(
            self.left_panel,
            text=f"🏢  Data Creation in Workday\n({_tenant_display})",
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color="#117A65", hover_color="#0E6655",
            height=55, corner_radius=8,
            command=self._open_workday_creation_page
        )
        self.wd_creation_btn.grid(
            row=8, column=0, pady=(4, 10), sticky="ew"
        )
        ToolTip(
            self.wd_creation_btn,
            "Opens the Workday Data Creation page.\n"
            "Contains:\n"
            "  • Org Info Validation\n"
            "  • Create Org Information"
        ) 

    def _build_right_panel(self):
        self.right_panel = ctk.CTkFrame(
            self.body_frame, fg_color="transparent"
        )
        self.right_panel.grid(
            row=0, column=1, sticky="nsew", padx=(10, 0)
        )
        self.right_panel.grid_columnconfigure(0, weight=1)
        self.right_panel.grid_rowconfigure(0, weight=1)

        self.frame_log = ctk.CTkFrame(
            self.right_panel, corner_radius=10
        )
        self.frame_log.grid(row=0, column=0, sticky="nsew")
        self.frame_log.grid_columnconfigure(0, weight=1)
        self.frame_log.grid_rowconfigure(2, weight=1)

        log_hdr = ctk.CTkFrame(
            self.frame_log, fg_color="transparent"
        )
        log_hdr.grid(row=0, column=0, padx=15,
                     pady=(10, 5), sticky="ew")
        log_hdr.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            log_hdr, text="📜 Live Audit Log:",
            font=ctk.CTkFont(size=14, weight="bold")
        ).grid(row=0, column=0, sticky="w")

        ctk.CTkButton(
            log_hdr, text="🗑️ Clear", width=65, height=24,
            fg_color="#7F8C8D", hover_color="#5D6D7E",
            command=self.clear_log
        ).grid(row=0, column=1, padx=(5, 2))

        ctk.CTkButton(
            log_hdr, text="💾 Save", width=65, height=24,
            fg_color="#27AE60", hover_color="#1E8449",
            command=self.save_log
        ).grid(row=0, column=2, padx=(2, 2))

        def _copy_log_to_clipboard():
            content = self.log_text.get(1.0, tk.END).strip()
            if content:
                self.root.clipboard_clear()
                self.root.clipboard_append(content)
                messagebox.showinfo(
                    "Copied",
                    "✅ Log copied to clipboard!"
                )
            else:
                messagebox.showinfo(
                    "Empty",
                    "Log is empty — nothing to copy."
                )

        ctk.CTkButton(
            log_hdr, text="📋 Copy", width=65, height=24,
            fg_color="#2471A3", hover_color="#1A5276",
            command=_copy_log_to_clipboard
        ).grid(row=0, column=3, padx=(2, 0))

        

        # ── Log text widget ─────────────────────────────────────
        self.log_text = tk.Text(
            self.frame_log,
            bg="#1e1e1e", fg="#d4d4d4",
            font=("Consolas", 10),
            relief="flat", padx=10, pady=10,
            state='disabled'
        )
        self.log_text.grid(
            row=1, column=0, padx=15, pady=(0, 15), sticky="nsew"
        )
        self.frame_log.grid_rowconfigure(1, weight=1)
        
        self.log_text.tag_config('error',   foreground='#ff5555',
                                 font=("Consolas", 10, "bold"))
        self.log_text.tag_config('warning', foreground='#ffb86c',
                                 font=("Consolas", 10, "bold"))
        self.log_text.tag_config('success', foreground='#50fa7b')
        self.log_text.tag_config('stage',   foreground='#8be9fd',
                                 font=("Consolas", 10, "bold"))
        self.log_text.tag_config('sim',     foreground='#bd93f9',
                                 font=("Consolas", 10, "bold"))
        self.log_text.tag_config('workday', foreground='#f1c40f',
                                 font=("Consolas", 10, "bold"))
        
        # ── Dark Mode switch — bottom right ───────────────────
        self.theme_switch_var = ctk.IntVar(
            value=1 if ctk.get_appearance_mode() == "Dark" else 0
        )
        ctk.CTkSwitch(
            self.right_panel, text="🌓 Dark Mode",
            variable=self.theme_switch_var,
            command=self.toggle_theme,
            font=ctk.CTkFont(weight="bold")
        ).grid(row=1, column=0, padx=(0, 15), pady=(5, 10), sticky="e")
            
    
    def _build_status_bar(self):
        self.status_bar = ctk.CTkFrame(
            self.root, height=28, corner_radius=0
        )
        # self.status_bar.grid(row=1, column=0, sticky="ew")
        self.status_bar.grid_columnconfigure(0, weight=1)

        self.status_label = ctk.CTkLabel(
            self.status_bar, text="✅ Ready",
            font=ctk.CTkFont(size=11), anchor="w"
        )
        self.status_label.grid(row=0, column=0,
                               padx=15, sticky="w")

        env    = self.auth_data.get("environment", "N/A")
        tenant = self.auth_data.get("tenant", "")
        ctk.CTkLabel(
            self.status_bar,
            text=f"{env}  |  {tenant}  |  {APP_VERSION}",
            font=ctk.CTkFont(size=10), anchor="e"
        ).grid(row=0, column=1, padx=15, sticky="e")

    # ==========================================================
    # STATUS / THEME / FILE OPENER
    # ==========================================================
    def set_status(self, message: str):
        self.root.after(
            0, lambda: self.status_label.configure(text=message)
        )

    def toggle_theme(self):
        ctk.set_appearance_mode(
            "Dark" if self.theme_switch_var.get() == 1 else "Light"
        )

    def auto_open_file(self, file_path: str):
        try:
            if platform.system() == "Windows":
                os.startfile(file_path)
            elif platform.system() == "Darwin":
                subprocess.Popen(["open", file_path])
            else:
                subprocess.Popen(["xdg-open", file_path])
        except Exception as exc:
            logging.error(f"Auto-open failed: {exc}")

    # ==========================================================
    # SCHEMA LOADER
    # ==========================================================
    def load_schema(self):
        schema_path = "census_schema.json"
        standard_default_profile = [
            "Legal First Name", "Legal Last Name",
            "Employee Status", "Gender",
            "Birth Date (YYYY-MM-DD)",
            "National ID Number (SSN/SIN)",
            "Worker Type", "Employee Type",
            "Job Title", "Job Profile", "Pay Rate Type",
            "Base Rate of Pay at 100% FTE", "Currency",
            "Frequency", "Time Type",
            "Employee Scheduled Weekly Hours", "Manager",
            "Work Location", "Work Email",
            "Company (Entity)", "BU", "Cost Center",
            "Pay Group", 
            "Home Province/State/Territory/Region"
        ]
        if not os.path.exists(schema_path):
            try:
                with open(schema_path, "w") as f:
                    json.dump(
                        {"mandatory_columns": standard_default_profile},
                        f, indent=4
                    )
            except Exception as e:
                logging.error(f"Schema init error: {e}")
            return standard_default_profile
        try:
            with open(schema_path, "r") as f:
                return json.load(f).get(
                    "mandatory_columns", standard_default_profile
                )
        except Exception as e:
            logging.error(f"Schema parse error: {e}")
            return standard_default_profile

    # ==========================================================
    # SETTINGS
    # ==========================================================
    def load_settings(self):
        defaults = {
            "source":       "",
            "target":       "",
            "sheet1":       "WD EE Census Master",
            "sheet2":       "WD Contingent Census Master",
            "s_row":        "3",
            "t_row":        "2",
            "other_tabs":   "",            
            "project_name": "",
            "unique_key":   "Position ID",
        }
        if os.path.exists("mapper_config.json"):
            try:
                with open("mapper_config.json", "r") as f:
                    defaults.update(json.load(f))
            except Exception:
                pass

        self.source_entry.insert(0, defaults["source"])
        self.target_entry.insert(0, defaults["target"])
        self.project_entry.insert(0, defaults["project_name"])
        self.sheet1_entry.insert(0,     defaults["sheet1"])
        self.sheet2_entry.insert(0,     defaults["sheet2"])
        self.source_row_entry.insert(0, defaults["s_row"])
        self.target_row_entry.insert(0, defaults["t_row"])
        self.other_tabs_entry.insert(0, defaults["other_tabs"])
        self.unique_key_entry.insert(0, defaults["unique_key"])

    def save_settings(self):
        config = {
            "source":       self.source_entry.get().strip(),
            "target":       self.target_entry.get().strip(),
            "sheet1":       self.sheet1_entry.get().strip(),
            "sheet2":       self.sheet2_entry.get().strip(),
            "s_row":        self.source_row_entry.get().strip(),
            "t_row":        self.target_row_entry.get().strip(),
            "other_tabs":   self.other_tabs_entry.get().strip(),
            "project_name": self.project_entry.get().strip(),
            "unique_key":   self.unique_key_entry.get().strip(),
        }
        try:
            with open("mapper_config.json", "w") as f:
                json.dump(config, f, indent=2)
        except Exception as exc:
            logging.error(f"Save settings error: {exc}")

    # ==========================================================
    # FILE BROWSE
    # ==========================================================
    def browse_source(self):
        curr = (os.path.dirname(self.source_entry.get())
                if self.source_entry.get() else "")
        fn = filedialog.askopenfilename(
            initialdir=curr,
            filetypes=[("Excel Files", "*.xlsx *.xlsm")]
        )
        if fn:
            self.source_var.set(fn)
            self._update_file_status(fn, "source")
            self._read_row_count_badge(fn, "source")

    def _update_file_status(self, file_path: str,
                             which: str):
        """Set a ✅/⚠️/❌ label next to a file entry."""
        lbl = (self._src_status_lbl
               if which == "source"
               else self._tgt_status_lbl)
        if not hasattr(self, "_src_status_lbl"):
            return
        try:
            if not os.path.isfile(file_path):
                lbl.configure(
                    text="❌ Not found",
                    text_color="#E74C3C"
                )
                return
            # Try opening to check for lock
            with open(file_path, 'rb'):
                pass
            lbl.configure(
                text="✅ Ready",
                text_color="#27AE60"
            )
        except PermissionError:
            lbl.configure(
                text="⚠️ Locked",
                text_color="#E67E22"
            )
        except Exception:
            lbl.configure(
                text="⚠️ Check file",
                text_color="#E67E22"
            )

    def _read_row_count_badge(self, file_path: str,
                              which: str) -> None:
        """
        Background thread: reads sheet row counts and
        updates the status label with EE / CW counts.

        Source file: counts rows where ANY of the first 5
        columns has a real value — handles files where the
        first column (e.g. Current Employee ID) is always
        blank.

        Target file: counts rows where the FIRST column has
        a real value — excludes template rows that only have
        Position ID / Job Req ID pre-filled at the end.
        """

        def _bg():
            try:
                xl  = pd.ExcelFile(file_path)
                shs = xl.sheet_names

                if which == "source":
                    hdr      = int(self.source_row_entry.get()) - 1
                    sheet_ee = shs[0] if shs else None
                    sheet_cw = shs[1] if len(shs) > 1 else None
                else:
                    hdr      = int(self.target_row_entry.get()) - 1
                    t1       = self.sheet1_entry.get().strip()
                    t2       = self.sheet2_entry.get().strip()
                    sheet_ee = (
                        t1 if t1 in shs
                        else (shs[0] if shs else None)
                    )
                    sheet_cw = (
                        t2 if t2 in shs
                        else (shs[1] if len(shs) > 1 else None)
                    )

                _BLANK = {
                    '', 'nan', 'none', 'nat', 'null', '<na>',
                    'n/a', '#n/a', '-'
                }

                def _count_real_rows(_sheet):
                    """
                    Source  → any of the first 5 columns must be
                              non-blank (handles blank EE ID column)
                    Target  → only the first column is checked
                              (ignores template rows with only
                               Position ID / Job Req ID filled in)
                    """
                    _df = pd.read_excel(
                        file_path,
                        sheet_name=_sheet,
                        header=hdr,
                        dtype=str
                    )
                    if _df.empty or len(_df.columns) == 0:
                        return 0

                    if which == "source":
                        _check_cols = list(
                            _df.columns[:min(5, len(_df.columns))]
                        )
                        return int(
                            _df[_check_cols].apply(
                                lambda _row: any(
                                    str(_v).strip().lower()
                                    not in _BLANK
                                    for _v in _row
                                ),
                                axis=1
                            ).sum()
                        )
                    else:
                        _first = _df.columns[0]
                        return int(
                            _df[_first].apply(
                                lambda _v: str(_v).strip().lower()
                                not in _BLANK
                            ).sum()
                        )

                ee = _count_real_rows(sheet_ee) if sheet_ee else 0
                cw = _count_real_rows(sheet_cw) if sheet_cw else 0

                xl.close()

                _badge = f"✅ EE: {ee} | CW: {cw}"
                lbl = (
                    self._src_status_lbl
                    if which == "source"
                    else self._tgt_status_lbl
                )
                if hasattr(self, "_src_status_lbl"):
                    self.root.after(
                        0,
                        lambda: lbl.configure(
                            text=_badge,
                            text_color="#E74C3C",
                            font=ctk.CTkFont(size=13, weight="bold")
                        )
                    )

            except Exception:
                pass

        threading.Thread(target=_bg, daemon=True).start()

    def browse_target(self):
        curr = (os.path.dirname(self.target_entry.get())
                if self.target_entry.get() else "")
        fn = filedialog.askopenfilename(
            initialdir=curr,
            filetypes=[("Excel Files", "*.xlsx *.xlsm")]
        )
        if fn:
            self.target_var.set(fn)
            self._update_file_status(fn, "target")
            self._read_row_count_badge(fn, "target")

    # ==========================================================
    # INPUT VALIDATION
    # ==========================================================
    def validate_inputs(self, *args):
        src = self.source_var.get().strip()
        tgt = self.target_var.get().strip()
        ok  = (src.lower().endswith(('.xlsx', '.xlsm')) and
               tgt.lower().endswith(('.xlsx', '.xlsm')))

        # ── Duplicate file warning ────────────────────────────
        if (src and tgt and
                os.path.normpath(src).lower() ==
                os.path.normpath(tgt).lower()):
            if hasattr(self, "_dup_warn_lbl"):
                self._dup_warn_lbl.configure(
                    text=(
                        "❌ Both files are the same path — "
                        "this may overwrite source data!"
                    ),
                    text_color="#E74C3C"
                )
            ok = False
        else:
            if hasattr(self, "_dup_warn_lbl"):
                self._dup_warn_lbl.configure(text="")

        # ── Inline status strip update ────────────────────────
        if hasattr(self, "_status_strip_lbl"):
            if not src or not tgt:
                self._status_strip_lbl.configure(
                    text="⚪  Select both files to begin",
                    text_color="#888888"
                )
            elif (src and tgt and
                  os.path.normpath(src).lower() ==
                  os.path.normpath(tgt).lower()):
                self._status_strip_lbl.configure(
                    text="❌  Duplicate file paths detected",
                    text_color="#E74C3C"
                )
            elif ok:
                self._status_strip_lbl.configure(
                    text="🟡  Files ready — run Validate first",
                    text_color="#FFFFFF"
                )

        self.run_btn.configure(
            state="normal" if ok else "disabled"
        )

    # ==========================================================
    # LOG UTILITIES
    # ==========================================================
    def log(self, message: str):
        logging.info(message)
        self.root.after(0, self._write_log, message)

    def _write_log(self, message: str):
        self.log_text.config(state='normal')
        tag = None
        if any(k in message for k in
               ("❌", "ERROR", "BLANK", "FAIL")):
            tag = 'error'
        elif any(k in message for k in ("⚠", "WARNING")):
            tag = 'warning'
        elif any(k in message for k in
                 ("✅", "✓", "NEW", "UPDATED")):
            tag = 'success'
        elif any(k in message for k in ("▶", "🔄")):
            tag = 'stage'
        elif "🧪" in message:
            tag = 'sim'
        elif any(k in message for k in (
            "🏢", "WID", "SOAP", "WORKDAY",
            "SKIPPING", "SANDBOX", "PRODUCTION"
        )):
            tag = 'workday'
        self.log_text.insert(tk.END, message + "\n", tag)
        self.log_text.see(tk.END)
        self.log_text.config(state='disabled')
        # ── Mirror log to WD Data Creation page if open ──────────
        if (hasattr(self, '_wd_page_log_text')
                and self._wd_page_log_text is not None):
            try:
                self._wd_page_log_text.config(state='normal')
                self._wd_page_log_text.insert(
                    tk.END, message + "\n", tag
                )
                self._wd_page_log_text.see(tk.END)
                self._wd_page_log_text.config(state='disabled')
            except Exception:
                self._wd_page_log_text = None
        # ── End page log mirror ───────────────────────────────────
        
        self.root.update_idletasks()

    def clear_log(self):
        self.log_text.config(state='normal')
        self.log_text.delete(1.0, tk.END)
        self.log_text.config(state='disabled')

    def save_log(self):
        content = self.log_text.get(1.0, tk.END).strip()
        if not content:
            messagebox.showinfo("Save Log",
                                "Log is empty — nothing to save.")
            return
        path = filedialog.asksaveasfilename(
            defaultextension=".txt",
            filetypes=[("Text Files", "*.txt")],
            initialfile=(
                f"MigrationLog_"
                f"{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}"
                f".txt"
            )
        )
        if path:
            try:
                with open(path, "w", encoding="utf-8") as f:
                    f.write(content)
                messagebox.showinfo("Log Saved", f"Saved to:\n{path}")
            except Exception as exc:
                messagebox.showerror("Save Failed", str(exc))

    # ==========================================================
    # CANCEL & RESTORE
    # ==========================================================
    def cancel_processing(self):
        if messagebox.askyesno(
            "Confirm Cancel",
            "Stop after the current row completes?"
        ):
            self._cancel_requested = True
            self.log("⚠ CANCELLATION REQUESTED…")
            self.set_status("⚠️ Cancellation requested…")
 

    # ==========================================================
    # UI STATE
    # ==========================================================
    def set_buttons_running(self, is_running: bool):
        if is_running:
            self.run_btn.configure(
                state="disabled", text="⏳ MIGRATING…",
                fg_color="gray"
            )
            self.val_btn.configure(state="disabled")
            self.preview_btn.configure(state="disabled")
            self.map_btn.configure(state="disabled")
            self.cancel_btn.configure(state="normal")
            if hasattr(self, "wd_creation_btn"):
                try:
                    self.wd_creation_btn.configure(state="disabled")
                except Exception:
                    pass
            if hasattr(self, "cc_btn"):
                try:
                    self.cc_btn.configure(state="disabled")
                except Exception:
                    pass
            if hasattr(self, "cc_sim_btn"):
                try:
                    self.cc_sim_btn.configure(state="disabled")
                except Exception:
                    pass
            if hasattr(self, "loc_btn"):
                try:
                    self.loc_btn.configure(state="disabled")
                except Exception:
                    pass
            if hasattr(self, "loc_sim_btn"):
                try:
                    self.loc_sim_btn.configure(state="disabled")
                except Exception:
                    pass
        else:
            self.run_btn.configure(
                state="normal", text="🚀 START MIGRATION",
                fg_color=["#3B8ED0", "#1F6AA5"]
            )
            self.val_btn.configure(state="normal")
            self.preview_btn.configure(state="normal")
            self.map_btn.configure(state="normal")
            self.cancel_btn.configure(state="disabled")
            if hasattr(self, "wd_creation_btn"):
                try:
                    self.wd_creation_btn.configure(
                        state="normal",
                        fg_color="#117A65"
                    )
                except Exception:
                    pass
            if hasattr(self, "cc_btn"):
                try:
                    self.cc_btn.configure(
                        state="normal",
                        text="🏢  Create Org Information",
                        fg_color="#1A5276"
                    )
                except Exception:
                    pass
            if hasattr(self, "cc_sim_btn"):
                try:
                    self.cc_sim_btn.configure(
                        state="normal",
                        text="🔍  Org Info Validation",
                        fg_color="#7D3C98"
                    )
                except Exception:
                    pass
            if hasattr(self, "loc_btn"):
                try:
                    self.loc_btn.configure(
                        state="normal",
                        text="📍  Location Creation",
                        fg_color="#2980B9"
                    )
                except Exception:
                    pass
            if hasattr(self, "loc_sim_btn"):
                try:
                    self.loc_sim_btn.configure(
                        state="normal",
                        text="🔍  Location Validation",
                        fg_color="#7D3C98"
                    )
                except Exception:
                    pass

    def update_entry_fields(self, source_path: str,
                            target_path: str):
        if source_path:
            self.source_var.set(source_path)
        if target_path:
            self.target_var.set(target_path)

    def finish_processing(self, added: int, updated: int,
                          report_msg: str, env: str):
        self.progress.set(1.0)
        self.progress_label.configure(text="✅ Complete!")
        self.set_buttons_running(False)
        self.set_status("✅ Migration complete.")
        # ── Migration Summary Card in log ──────────────────────
        _ts_display = datetime.datetime.now().strftime(
            "%Y-%m-%d %H:%M"
        )
        self.log(
            f"\n{'═' * 50}\n"
            f"📋  MIGRATION SUMMARY CARD\n"
            f"{'═' * 50}\n"
            f"  ✅ Completed     : {_ts_display}\n"
            f"  ➕ New Records   : {added}\n"
            f"  🔄 Updated       : {updated}\n"
            + (
                f"  📋 Audit Report  : {report_msg.strip()}\n"
                if report_msg.strip()
                else ""
            )
            + f"{'═' * 50}"
        )

        messagebox.showinfo(
            "Migration Complete",
            f"✅  Migration Finished!\n\n"
            f"  ➕ New Records Added   :  {added}\n"
            f"  🔄 Records Updated     :  {updated}\n"
            f"  🕐 Completed At        :  {_ts_display}\n"
            f"{report_msg}"
        )

    def show_error(self, exc):
        self.progress.set(0)
        self.progress_label.configure(text="❌ Failed.")
        self.set_buttons_running(False)
        self.set_status("❌ An error occurred.")
        messagebox.showerror(
            "Runtime Error", f"Critical error:\n{exc}"
        )

    # ==========================================================
    # HELP DIALOG
    # ==========================================================
    def show_help(self):
                """
                Opens a tabbed, scrollable Help & Troubleshooting dialog.
                Tabs: Getting Started | File Migration | Workday Data Creation | Troubleshooting
                """
                help_win = ctk.CTkToplevel(self.root)
                help_win.title("📖  Help & Troubleshooting Guide")
                help_win.geometry("820x780")
                help_win.resizable(True, True)
                help_win.attributes("-topmost", True)
                help_win.grab_set()
                help_win.grid_columnconfigure(0, weight=1)
                help_win.grid_rowconfigure(1, weight=1)

                # ── Banner ────────────────────────────────────────────────
                _hdr = ctk.CTkFrame(
                        help_win, corner_radius=0,
                        fg_color="#1F4E78", height=70
                )
                _hdr.grid(row=0, column=0, sticky="ew")
                _hdr.grid_propagate(False)
                _hdr.grid_columnconfigure(0, weight=1)

                ctk.CTkLabel(
                        _hdr,
                        text="📖  HRBP Suite  —  Help & Troubleshooting Guide",
                        font=ctk.CTkFont(size=17, weight="bold"),
                        text_color="#FFFFFF"
                ).grid(row=0, column=0, pady=10)

                ctk.CTkLabel(
                        _hdr,
                        text=f"{APP_VERSION}  |  Acquisition Census File Migration Tool",
                        font=ctk.CTkFont(size=10),
                        text_color="#AED6F1"
                ).grid(row=1, column=0, pady=(0, 10))

                # ── Tabview ───────────────────────────────────────────────
                _tabs = ctk.CTkTabview(
                        help_win,
                        corner_radius=10,
                        fg_color="transparent"
                )
                _tabs.grid(
                        row=1, column=0,
                        padx=15, pady=(10, 5),
                        sticky="nsew"
                )

                _t1 = _tabs.add("🚀 Getting Started")
                _t2 = _tabs.add("📁 File Migration")
                _t3 = _tabs.add("🏢 Workday Creation")
                _t4 = _tabs.add("🔧 Troubleshooting")

                for _t in [_t1, _t2, _t3, _t4]:
                        _t.grid_columnconfigure(0, weight=1)
                        _t.grid_rowconfigure(0, weight=1)

                def _scrollable(parent):
                        """Return a scrollable text widget inside parent."""
                        _sf = ctk.CTkScrollableFrame(
                                parent, corner_radius=8,
                                fg_color="#1C2833"
                        )
                        _sf.grid(row=0, column=0, sticky="nsew", padx=5, pady=5)
                        _sf.grid_columnconfigure(0, weight=1)
                        return _sf

                def _section(parent, row, title, color="#AED6F1"):
                        """Add a bold coloured section heading."""
                        ctk.CTkLabel(
                                parent,
                                text=title,
                                font=ctk.CTkFont(size=13, weight="bold"),
                                text_color=color,
                                anchor="w"
                        ).grid(row=row, column=0, padx=10,
                               pady=(14, 2), sticky="w")
                        ctk.CTkFrame(
                                parent, height=1, fg_color=color
                        ).grid(row=row + 1, column=0,
                               padx=10, pady=(0, 6), sticky="ew")
                        return row + 2

                def _para(parent, row, text, color="#D5DBDB"):
                        """Add a paragraph of wrapped text."""
                        ctk.CTkLabel(
                                parent,
                                text=text,
                                font=ctk.CTkFont(size=11),
                                text_color=color,
                                anchor="w",
                                justify="left",
                                wraplength=680
                        ).grid(row=row, column=0,
                               padx=16, pady=(0, 6), sticky="w")
                        return row + 1

                def _bullet(parent, row, items, color="#D5DBDB"):
                        """Add a bulleted list."""
                        for _item in items:
                                ctk.CTkLabel(
                                        parent,
                                        text=f"  •  {_item}",
                                        font=ctk.CTkFont(size=11),
                                        text_color=color,
                                        anchor="w",
                                        justify="left",
                                        wraplength=665
                                ).grid(row=row, column=0,
                                       padx=20, pady=1, sticky="w")
                                row += 1
                        return row

                def _tip(parent, row, text):
                        """Add a highlighted tip box."""
                        _box = ctk.CTkFrame(
                                parent, corner_radius=6,
                                fg_color="#1A3A1A"
                        )
                        _box.grid(row=row, column=0,
                                  padx=10, pady=(4, 8), sticky="ew")
                        _box.grid_columnconfigure(0, weight=1)
                        ctk.CTkLabel(
                                _box,
                                text=f"💡  {text}",
                                font=ctk.CTkFont(size=11),
                                text_color="#58D68D",
                                anchor="w",
                                justify="left",
                                wraplength=660
                        ).grid(row=0, column=0,
                               padx=12, pady=8, sticky="w")
                        return row + 1

                def _warn(parent, row, text):
                        """Add a warning box."""
                        _box = ctk.CTkFrame(
                                parent, corner_radius=6,
                                fg_color="#3A1A1A"
                        )
                        _box.grid(row=row, column=0,
                                  padx=10, pady=(4, 8), sticky="ew")
                        _box.grid_columnconfigure(0, weight=1)
                        ctk.CTkLabel(
                                _box,
                                text=f"⚠️  {text}",
                                font=ctk.CTkFont(size=11),
                                text_color="#E74C3C",
                                anchor="w",
                                justify="left",
                                wraplength=660
                        ).grid(row=0, column=0,
                               padx=12, pady=8, sticky="w")
                        return row + 1

                # ══════════════════════════════════════════════════════════
                # TAB 1 — GETTING STARTED
                # ══════════════════════════════════════════════════════════
                _sf1 = _scrollable(_t1)
                _r   = 0

                _r = _section(_sf1, _r, "🔐  Step 1 — Login & Authentication")
                _r = _para(
                        _sf1, _r,
                        "When the application starts you will see the Login screen. "
                        "Choose your environment (SANDBOX for testing, PRODUCTION for live data) "
                        "then enter your Workday ISU credentials."
                )
                _r = _bullet(_sf1, _r, [
                        "Tenant  —  your company's Workday tenant name  (e.g. harriscomputer)",
                        "Username  —  the Integration System User account  (e.g. ISU_API_CENSUS)",
                        "Password  —  the ISU account password",
                        "Tick 'Remember credentials' to avoid re-entering them each session",
                        "Click '🔐 Authenticate' — the tool will discover the live host and API version automatically",
                        "Use 'Continue without Workday' for Excel-only migration (no Workday API calls)",
                ])
                _r = _tip(
                        _sf1, _r,
                        "Always test in SANDBOX before running against PRODUCTION. "
                        "The environment banner at the top of every screen shows which environment is active."
                )

                _r = _section(_sf1, _r, "📁  Step 2 — Select Your Files")
                _r = _para(
                        _sf1, _r,
                        "After login the main Migration page opens. Two files are required:"
                )
                _r = _bullet(_sf1, _r, [
                        "Census Bridge File  —  the Excel file exported from Workday that contains your current HR data",
                        "Acq Census File  —  the master tracker / target file that will be updated with migrated records",
                        "Both files must be .xlsx or .xlsm format",
                        "Close both files in Excel before browsing — open files cannot be written to",
                ])
                _r = _tip(
                        _sf1, _r,
                        "After selecting each file you will see a ✅ EE: ## | CW: ## badge "
                        "showing how many Employee and Contingent Worker rows were detected."
                )

                _r = _section(_sf1, _r, "⚙️  Step 3 — Configure Settings")
                _r = _bullet(_sf1, _r, [
                        "Acquisition Company  —  type the name of the acquired company (stamped on all reports)",
                        "Target Tab 1  —  the Employee sheet name in your Acq Census File  (default: WD EE Census Master)",
                        "Target Tab 2  —  the Contingent Worker sheet name  (default: WD Contingent Census Master)",
                        "Source Header Row  —  the row number where column headers appear in your source file  (default: 3)",
                        "Target Header Row  —  the row number where column headers appear in your target file  (default: 2)",
                        "Unique Key Column  —  the column used to match existing records for updates  (default: Position ID)",
                ])
                _r = _tip(
                        _sf1, _r,
                        "Use 🩺 Health Check before migrating — it verifies both files are accessible, "
                        "sheet names match, and IDs are fetched."
                )

                _r = _section(_sf1, _r, "🚀  Step 4 — Migrate Data")
                _r = _bullet(_sf1, _r, [
                        "Click '🔍 1. VALIDATE FILE' first to check for blank fields, format errors and duplicate keys",
                        "Click '👁️ PREVIEW' to see the first 10 rows of your source data",
                        "Click '🗂️ MAP COLS' to verify source ↔ target column alignment before running",
                        "Enable '🧪 Simulation Mode' to do a test run without writing any data",
                        "Click '🚀 START MIGRATION' to begin — progress is shown in the Live Audit Log",
                        "Click '⛔ CANCEL MIGRATION' to stop after the current row completes",
                ])
                _r = _warn(
                        _sf1, _r,
                        "Never run START MIGRATION against PRODUCTION without first validating in SANDBOX. "
                        "Always keep a backup copy of your Acq Census File."
                )

                # ══════════════════════════════════════════════════════════
                # TAB 2 — FILE MIGRATION
                # ══════════════════════════════════════════════════════════
                _sf2 = _scrollable(_t2)
                _r   = 0

                _r = _section(_sf2, _r, "📊  How the Migration Engine Works")
                _r = _para(
                        _sf2, _r,
                        "The migration engine reads every row from your Census Bridge File "
                        "and writes it to the matching tab in your Acq Census File using an "
                        "intelligent UPSERT (update-or-insert) approach:"
                )
                _r = _bullet(_sf2, _r, [
                        "UPDATE  —  if the Unique Key value (e.g. Position ID) already exists in the target, that row is updated in place",
                        "INSERT  —  if the key does not exist, a new row is appended below the last data row",
                        "Columns are matched by header name (case-insensitive, whitespace-ignored)",
                        "Only columns present in BOTH files are transferred — extra columns in either file are ignored",
                        "Excel formulas in the target file are automatically translated to the new rows",
                ])

                _r = _section(_sf2, _r, "📋  Validation Checks Explained")
                _r = _bullet(_sf2, _r, [
                        "Missing Columns  —  flags any mandatory columns from census_schema.json that are absent",
                        "Blank Fields  —  flags every mandatory cell that is empty or null",
                        "Format Errors  —  checks dates (YYYY-MM-DD), emails (@), gender (Male/Female), numeric pay fields",
                        "Duplicate Keys  —  warns if the same Position ID appears more than once in the source",
                        "Manager Mismatch  —  checks if Manager names in column AO exist as Full Names elsewhere in the target",
                        "Province/State  —  must be a 2-letter code (e.g. ON, TX)",
                        "Country  —  must be a 3-letter ISO code (e.g. CAN, USA)",
                ])
                _r = _tip(
                        _sf2, _r,
                        "The Validation Report is automatically saved as a colour-coded Excel file "
                        "next to your Census Bridge File and opens automatically after validation completes."
                )

                _r = _section(_sf2, _r, "🔢  Sequence IDs — Job Req & Position")
                _r = _para(
                        _sf2, _r,
                        "The tool can fetch the next ACQ Job Requisition ID and ACQ Position ID "
                        "directly from Workday's Integrations API (Get_Sequence_Generators):"
                )
                _r = _bullet(_sf2, _r, [
                        f"Job Req Sequence  :  {ACQ_SEQUENCE_NAMED_ID}  →  format {ACQ_FORMAT_EXPECTED}",
                        f"Position Sequence :  {ACQ_POSITION_NAMED_ID}  →  format {ACQ_POSITION_FORMAT}",
                        "Click '🔄 Fetch All IDs' to retrieve both in parallel",
                        "IDs are displayed in the left panel and can be referenced during migration",
                        "Requires a live Workday connection (not available in Guest/bypass mode)",
                ])

                _r = _section(_sf2, _r, "💾  Report Files Generated")
                _r = _bullet(_sf2, _r, [
                        "Validation_Report_YYYYMMDD_HHMMSS.xlsx  —  saved after every Validate File run",
                        "Census_Audit_YYYYMMDD_HHMMSS.xlsx  —  saved after every migration run",
                        "All reports are saved in the same folder as your Census Bridge File",
                        "Reports open automatically in Excel after saving",
                        "Use '💾 Save' or '📋 Copy' in the log panel to preserve the audit trail",
                ])

                # ══════════════════════════════════════════════════════════
                # TAB 3 — WORKDAY DATA CREATION
                # ══════════════════════════════════════════════════════════
                _sf3 = _scrollable(_t3)
                _r   = 0

                _r = _section(_sf3, _r, "🏢  Opening the Data Creation Page")
                _r = _para(
                        _sf3, _r,
                        "Click '🏢 Data Creation in Workday' in the left panel to open the dedicated "
                        "Workday creation page. The main window hides and is restored when you click '← Back'."
                )
                _r = _bullet(_sf3, _r, [
                        "Select your Final Census File using the 📂 Browse button at the top",
                        "After selecting a file, counts are displayed: Company | Business Unit | Cost Centers | Locations | Employee | Contingent Worker",
                        "Use the left sidebar to switch between action tabs",
                        "Always run the Validation (purple button) before the Create (blue button)",
                ])

                _r = _section(_sf3, _r, "🏢  Add Update Org  (Tab 1)")
                _r = _bullet(_sf3, _r, [
                        "Reads Company Name, Business Units and Cost Centers from the 'Org Detail Dashboard' tab",
                        "STEP 1 — Company :  checks if the company exists in Workday via Get_Organizations",
                        "          EXISTS  →  checks/sets 'Included in CH_ALL'; no duplicate created",
                        "          MISSING →  creates via Add_Update_Organization, then sets Included in CH_ALL",
                        "STEP 2 — Business Units :  checks each M Code via Get_Organizations; creates if missing",
                        "STEP 3 — Cost Centers :  checks each CC via Get_Cost_Centers; creates via Put_Cost_Center if missing",
                        "All existing records are automatically skipped — no duplicates are created",
                        f"Cost Center Org Subtype ID : {CC_ORG_SUBTYPE_ID}",
                        f"Availability Date           : {CC_AVAILABILITY_DATE}",
                ])
                _r = _tip(
                        _sf3, _r,
                        "Run '🔍 Org Info Validation' first — it shows exactly what WILL happen "
                        "without creating anything. Check the report before clicking Create."
                )

                _r = _section(_sf3, _r, "📍  Location  (Tab 2)")
                _r = _bullet(_sf3, _r, [
                        "Reads locations from the 'New Location Details' tab",
                        "Checks each location via Get_Locations (HR API) — skips if already exists",
                        "Creates new locations via Put_Location_Request (Add_Only mode)",
                        "Captures: Name, Address, City, State, Country, Phone, Email, Website, Time Zone, Currency",
                        "Location Type is set to Office (fixed WID)",
                        "Time Profile default: Standard_Hours_40",
                ])

                _r = _section(_sf3, _r, "📊  Run All Validations Button")
                _r = _para(
                        _sf3, _r,
                        "The '🔍 Run All Validations' button in the Reports section runs ALL "
                        "validation checks (Org Info + Location + coming-soon sections) in sequence "
                        "and generates a single merged colour-coded Excel report:"
                )
                _r = _bullet(_sf3, _r, [
                        "GREEN  (EXISTS)       —  record already in Workday, no action needed",
                        "YELLOW (EXISTS_SKIP)  —  record exists and will be skipped on Live run",
                        "BLUE   (WILL_CREATE)  —  record not found and will be created on Live run",
                        "RED    (ERROR)        —  API check failed — review and retry",
                        "PURPLE (COMING_SOON)  —  feature not yet available",
                        "A totals summary row is appended at the bottom of the report",
                ])

                _r = _section(_sf3, _r, "📋  Final Acquisition Report")
                _r = _para(
                        _sf3, _r,
                        "Run this report AFTER all data has been created in Workday. "
                        "Enter the Acquired From company name and Effective Date, then click OK. "
                        "Parameters are captured in the log for audit purposes."
                )

                # ══════════════════════════════════════════════════════════
                # TAB 4 — TROUBLESHOOTING
                # ══════════════════════════════════════════════════════════
                _sf4 = _scrollable(_t4)
                _r   = 0

                _r = _section(_sf4, _r, "❌  Login / Authentication Issues", "#E74C3C")
                _r = _bullet(_sf4, _r, [
                        "HTTP 401 — Wrong username or password. Check ISU_API_CENSUS credentials in Workday.",
                        "HTTP 403 — Your ISU account lacks permission for the required API (Financial_Management / Human_Resources).",
                        "No host found — VPN is not connected. Connect to your corporate VPN and retry.",
                        "Tenant not found — double-check the tenant name spelling (e.g. harriscomputer, not harris).",
                        "API version error — the tool auto-discovers the version; if it fails, check that WSDL URLs are accessible.",
                ], color="#F1948A")
                _r = _tip(
                        _sf4, _r,
                        "If authentication fails, try clicking 'Continue without Workday' to verify "
                        "that the Excel migration still works — this isolates whether the issue is "
                        "network/VPN or credentials."
                )

                _r = _section(_sf4, _r, "📁  File Selection Issues", "#E74C3C")
                _r = _bullet(_sf4, _r, [
                        "⚠️ Locked  —  the file is open in Excel. Close it completely (including any background Excel processes in Task Manager) and browse again.",
                        "❌ Not found  —  the file path has changed or the file was moved. Browse again to re-select.",
                        "File won't open after browsing  —  make sure the file extension is .xlsx or .xlsm (not .csv or .xls).",
                        "EE / CW count shows — (dash)  —  the file could not be read. Check it opens normally in Excel.",
                        "Duplicate file warning  —  source and target must be DIFFERENT files. Never point both to the same path.",
                ], color="#F1948A")

                _r = _section(_sf4, _r, "🔍  Validation Errors Explained", "#E74C3C")
                _r = _bullet(_sf4, _r, [
                        "MISSING COLUMNS  —  add the missing column headers to your source file (check census_schema.json for the list).",
                        "BLANK FIELDS  —  fill in the empty mandatory cells in your source file at the listed row numbers.",
                        "Format Error: Province  —  use a 2-letter code only (e.g. ON, TX, BC). Do not write 'Ontario'.",
                        "Format Error: Country  —  use a 3-letter ISO code only (e.g. CAN, USA, GBR). Do not write 'Canada'.",
                        "Format Error: Date  —  use YYYY-MM-DD format only (e.g. 2024-01-15). Other formats are rejected.",
                        "Format Error: Email  —  the value must contain @ and a dot (e.g. user@company.com).",
                        "Duplicate Key  —  two rows in your source file share the same Position ID. Remove or correct the duplicate.",
                        "Manager Mismatch  —  the Manager name in column AO does not match any Full Name in the file. Verify spelling.",
                ], color="#F1948A")

                _r = _section(_sf4, _r, "🏢  Workday API / SOAP Issues", "#E74C3C")
                _r = _bullet(_sf4, _r, [
                        "SOAP Fault: Invalid ID value  —  the Organization_Reference_ID was not found. Run Validation to confirm the record needs to be created.",
                        "SOAP Fault: Invalid_Reference_ID for Sequence_Generator  —  verify the Sequence Generator ID exists in Workday: Menu → Maintain Sequence Generators.",
                        "HTTP 500 from Workday  —  a server-side fault. Check the log for the faultstring detail and contact your Workday administrator.",
                        "No response (timeout)  —  VPN dropped or Workday is temporarily unavailable. Retry after 2 minutes.",
                        "Cost Center already exists warning  —  normal behaviour; existing CCs are automatically skipped.",
                        "Location check fails  —  ensure your ISU account has permission for the Human_Resources API (Get_Locations).",
                        "Missing libraries error  —  run:  pip install requests lxml  then restart the application.",
                ], color="#F1948A")
                _r = _tip(
                        _sf4, _r,
                        "The Live Audit Log (right panel) contains the full SOAP response details. "
                        "Click '💾 Save' to save the log to a .txt file and share it with your administrator."
                )

                _r = _section(_sf4, _r, "🚀  Migration Issues", "#E74C3C")
                _r = _bullet(_sf4, _r, [
                        "START MIGRATION button is disabled  —  both files must be selected and valid (.xlsx/.xlsm) before the button enables.",
                        "Target tab not found  —  the sheet name in 'Target Tab 1' does not match any tab in your Acq Census File. Check spelling exactly.",
                        "Records not updating  —  the Unique Key Column setting must match the actual column header in your target file (default: Position ID).",
                        "Formulas not copying  —  the formula reference row must already exist in the target file. Check that row 2 contains the template formulas.",
                        "Migration seems slow  —  large files (500+ rows) may take several minutes. Do not close the application.",
                        "Migration cancelled unexpectedly  —  check that the target file was not re-opened in Excel during the run.",
                        "Audit report not opening  —  Excel may be blocked by antivirus. Open the report manually from the folder shown in the log.",
                ], color="#F1948A")
                _r = _warn(
                        _sf4, _r,
                        "If a migration fails mid-way, the target file may be partially written. "
                        "Always keep a backup copy before running. Use '⛔ CANCEL MIGRATION' to stop safely."
                )

                _r = _section(_sf4, _r, "🩺  Using Health Check for Diagnostics")
                _r = _para(
                        _sf4, _r,
                        "Click '🩺 Health Check' on the main page for an instant 6-point diagnosis:"
                )
                _r = _bullet(_sf4, _r, [
                        "✅ = item is confirmed working",
                        "⚠️ = item needs attention but migration can still run",
                        "❌ = item must be fixed before migrating",
                        "Checks: Census Bridge File accessible | Acq Census File accessible | Sheet names valid | No duplicate paths | Job Req ID fetched | Position ID fetched",
                ])

                _r = _section(_sf4, _r, "📞  Getting Further Help")
                _r = _bullet(_sf4, _r, [
                        "Save the Live Audit Log using '💾 Save' and share it with your HRBP team",
                        "Check app_debug.log in the same folder as the .py file for detailed error traces",
                        "For Workday API permission issues, contact your Workday tenant administrator",
                        f"Application version: {APP_VERSION}",
                ])

                # ── Close button ──────────────────────────────────────────
                ctk.CTkButton(
                        help_win,
                        text="✅  Close Help",
                        font=ctk.CTkFont(size=13, weight="bold"),
                        fg_color="#1A5276",
                        hover_color="#154360",
                        height=40,
                        corner_radius=8,
                        command=help_win.destroy
                ).grid(row=2, column=0, padx=20, pady=(0, 15), sticky="ew")

                help_win.bind("<Escape>", lambda e: help_win.destroy())
                help_win.protocol("WM_DELETE_WINDOW", help_win.destroy)

    # ==========================================================
    # COLUMN MAPPING PREVIEW
    # ==========================================================
    def show_column_mapping(self):
        src_file = self.source_var.get().strip()
        tgt_file = self.target_var.get().strip()
        if not src_file or not os.path.exists(src_file):
            messagebox.showerror(
                "Error", "Select a valid Source file first."
            )
            return
        if not tgt_file or not os.path.exists(tgt_file):
            messagebox.showerror(
                "Error", "Select a valid Target file first."
            )
            return
        try:
            sh = int(self.source_row_entry.get()) - 1
            th = int(self.target_row_entry.get()) - 1
            t1 = self.sheet1_entry.get().strip()

            src_df   = pd.read_excel(src_file, sheet_name=0,
                                     header=sh, nrows=0)
            tgt_df   = pd.read_excel(tgt_file, sheet_name=t1,
                                     header=th, nrows=0)
            src_map  = {standardize_header(c): c
                        for c in src_df.columns}
            tgt_map  = {standardize_header(c): c
                        for c in tgt_df.columns}
            common   = set(src_map) & set(tgt_map)
            src_only = set(src_map) - common
            tgt_only = set(tgt_map) - common

            win = ctk.CTkToplevel(self.root)
            win.title("Column Mapping Preview")
            win.geometry("920x580")
            win.attributes("-topmost", True)
            win.grid_columnconfigure(0, weight=1)
            win.grid_rowconfigure(2, weight=1)

            ctk.CTkLabel(
                win, text="🗂️ Column Mapping Preview",
                font=ctk.CTkFont(size=16, weight="bold")
            ).grid(row=0, column=0, padx=20,
                   pady=(15, 5), sticky="w")

            ctk.CTkLabel(
                win, font=ctk.CTkFont(size=12, weight="bold"),
                text=(
                    f"✅ Mapped: {len(common)}     "
                    f"⚠️ Source Only: {len(src_only)}     "
                    f"ℹ️ Target Only: {len(tgt_only)}"
                )
            ).grid(row=1, column=0, padx=20,
                   pady=(0, 8), sticky="w")

            tbl = ctk.CTkFrame(win, corner_radius=8)
            tbl.grid(row=2, column=0, padx=20,
                     pady=8, sticky="nsew")
            tbl.grid_columnconfigure(0, weight=1)
            tbl.grid_rowconfigure(0, weight=1)

            sty = ttk.Style()
            sty.theme_use("clam")
            sty.configure("Map.Treeview",
                          background="#2a2a2a",
                          fieldbackground="#2a2a2a",
                          foreground="#d4d4d4", rowheight=24)
            sty.configure("Map.Treeview.Heading",
                          background="#34495E",
                          foreground="white",
                          font=("Segoe UI", 10, "bold"))

            tree = ttk.Treeview(
                tbl,
                columns=("source", "target", "status"),
                show="headings", style="Map.Treeview"
            )
            vsb = ttk.Scrollbar(tbl, orient="vertical",
                                command=tree.yview)
            tree.configure(yscrollcommand=vsb.set)

            for col, w_px, anchor in [
                ("source", 300, "w"),
                ("target", 300, "w"),
                ("status", 140, "center")
            ]:
                tree.heading(col, text=col.capitalize())
                tree.column(col, width=w_px, anchor=anchor)

            tree.tag_configure("mapped",
                               background="#1a3a1a",
                               foreground="#50fa7b")
            tree.tag_configure("src_only",
                               background="#3a2a1a",
                               foreground="#ffb86c")
            tree.tag_configure("tgt_only",
                               background="#1a1a3a",
                               foreground="#8be9fd")

            for c in sorted(common):
                tree.insert("", "end",
                            values=(src_map[c], tgt_map[c],
                                    "✅ Will Map"),
                            tags=("mapped",))
            for c in sorted(src_only):
                tree.insert("", "end",
                            values=(src_map[c],
                                    "— Not in Target —",
                                    "⚠️ Won't Transfer"),
                            tags=("src_only",))
            for c in sorted(tgt_only):
                tree.insert("", "end",
                            values=("— Not in Source —",
                                    tgt_map[c],
                                    "ℹ️ Target Only"),
                            tags=("tgt_only",))

            tree.grid(row=0, column=0, sticky="nsew")
            vsb.grid(row=0,  column=1, sticky="ns")

            ctk.CTkButton(
                win, text="Close",
                command=win.destroy, width=120
            ).grid(row=3, column=0, pady=15)

        except Exception as exc:
            logging.exception("Column mapping preview failed.")
            messagebox.showerror(
                "Error", f"Could not build mapping:\n{exc}"
            )

    # ==========================================================
    # DATA PREVIEW
    # ==========================================================
    def preview_source_data(self):
        src = self.source_var.get().strip()
        if not src or not os.path.exists(src):
            messagebox.showerror(
                "Error", "Select a valid Source file first."
            )
            return
        try:
            hdr = int(self.source_row_entry.get()) - 1
            df  = pd.read_excel(
                src, sheet_name=0, header=hdr,
                nrows=10, dtype=str
            )
            win = ctk.CTkToplevel(self.root)
            win.title("Source Data Preview — First 10 Rows")
            win.geometry("980x460")
            win.attributes("-topmost", True)

            ctk.CTkLabel(
                win,
                text="📊 Source Data Preview — First 10 Rows",
                font=ctk.CTkFont(size=16, weight="bold")
            ).pack(pady=10)

            frm = ttk.Frame(win)
            frm.pack(fill="both", expand=True, padx=15, pady=8)

            sty = ttk.Style()
            sty.theme_use("clam")
            sty.configure("Treeview",
                          background="#2a2a2a",
                          fieldbackground="#2a2a2a",
                          foreground="#d4d4d4")

            tree = ttk.Treeview(
                frm, columns=list(df.columns), show='headings'
            )
            vsb = ttk.Scrollbar(frm, orient="vertical",
                                command=tree.yview)
            hsb = ttk.Scrollbar(frm, orient="horizontal",
                                command=tree.xview)
            tree.configure(yscrollcommand=vsb.set,
                           xscrollcommand=hsb.set)

            for col in df.columns:
                tree.heading(col, text=col)
                tree.column(col, width=130, anchor="center")
            for _, row in df.iterrows():
                tree.insert("", "end",
                            values=list(row.fillna('')))

            tree.grid(row=0, column=0, sticky='nsew')
            vsb.grid(row=0,  column=1, sticky='ns')
            hsb.grid(row=1,  column=0, sticky='ew')
            frm.grid_columnconfigure(0, weight=1)
            frm.grid_rowconfigure(0, weight=1)

        except Exception as e:
            logging.exception("Preview failed.")
            messagebox.showerror(
                "Error", f"Could not load preview:\n{e}"
            )

    # ==========================================================
    # VALIDATION POPUP
    # ==========================================================
    def display_validation_popup(self, report_lines,
                                  title_text="Validation Report"):
        try:
            win = ctk.CTkToplevel(self.root)
            win.title(title_text)
            win.geometry("820x620")
            win.lift()
            win.attributes("-topmost", True)
            win.focus_force()
            win.grid_columnconfigure(0, weight=1)
            win.grid_rowconfigure(1, weight=1)

            ctk.CTkLabel(
                win, text=f"📋 {title_text}",
                font=ctk.CTkFont(size=18, weight="bold")
            ).grid(row=0, column=0, padx=20,
                   pady=(15, 10), sticky="w")

            frm = ctk.CTkFrame(win, corner_radius=10)
            frm.grid(row=1, column=0, padx=20,
                     pady=10, sticky="nsew")
            frm.grid_columnconfigure(0, weight=1)
            frm.grid_rowconfigure(0, weight=1)

            rep_text = tk.Text(
                frm, bg="#1e1e1e", fg="#d4d4d4",
                font=("Consolas", 10), relief="flat",
                padx=10, pady=10
            )
            rep_text.grid(row=0, column=0, sticky="nsew",
                          padx=5, pady=5)

            sb = ctk.CTkScrollbar(frm, command=rep_text.yview)
            sb.grid(row=0, column=1, sticky="ns")
            rep_text.configure(yscrollcommand=sb.set)

            rep_text.tag_config('error',   foreground='#ff5555',
                                font=("Consolas", 10, "bold"))
            rep_text.tag_config('warning', foreground='#ffb86c',
                                font=("Consolas", 10, "bold"))
            rep_text.tag_config('success', foreground='#50fa7b',
                                font=("Consolas", 10, "bold"))
            rep_text.tag_config('stage',   foreground='#8be9fd',
                                font=("Consolas", 10, "bold"))

            for msg, tag in report_lines:
                rep_text.insert(tk.END, msg + "\n", tag)
            rep_text.config(state='disabled')

            ctk.CTkButton(
                win, text="Close Report",
                command=win.destroy, width=120
            ).grid(row=2, column=0, pady=15)

        except Exception as popup_err:
            logging.error(f"Popup creation failed: {popup_err}")

    # ==========================================================
    # VALIDATION — cell-level helper
    # ==========================================================
    def _validate_cell_value(self, c_clean, val_str, orig_col,
                              row_num, sheet_name,
                              errors, excel_rows):
        def _flag(msg):
            errors.append((row_num, orig_col, msg))
            excel_rows.append(
                (sheet_name, "Data Format Error",
                 row_num, orig_col, msg)
            )

        if (any(k in c_clean for k in
                ("province", "state", "territory", "region"))
                and len(val_str) > 2):
            _flag(
                f"'{val_str}' too long — use 2-letter code e.g. 'TX'."
            )
        if "country" in c_clean and len(val_str) > 3:
            _flag(
                f"'{val_str}' too long — use 3-letter code e.g. 'CAN'."
            )

        text_only = [
            "employee status", "employee type",
            "worker sub-type", "pay rate type",
            "time type", "name", "currency", "frequency"
        ]
        if (any(i in c_clean for i in text_only) and
                any(ch.isdigit() for ch in val_str)):
            _flag(
                f"'{val_str}' contains numbers; field must be text only."
            )

        numeric = ["rate of pay", "amount", "salary", "pay rate"]
        if (any(i in c_clean for i in numeric) and
                "type" not in c_clean and
                any(ch.isalpha() for ch in val_str)):
            _flag(
                f"'{val_str}' contains letters; field must be numeric."
            )

        if ("email" in c_clean and
                ("@" not in val_str or "." not in val_str)):
            _flag(f"'{val_str}' is not a valid email address.")

        if (c_clean == "gender" and
                val_str.lower() not in ("male", "female")):
            _flag(
                f"'{val_str}' invalid — only 'Male' or 'Female' accepted."
            )

        if (c_clean == "worker type" and
                val_str.lower() not in ("ee", "cw")):
            _flag(f"'{val_str}' invalid — enter 'EE' or 'CW'.")

        if ("scheduled weekly hours" in c_clean and
                not re.match(r'^\d+(\.\d{1,2})?$', val_str)):
            _flag(f"'{val_str}' invalid — e.g. 40 or 37.50.")

        if "date" in c_clean:
            parsed = parse_date(val_str)
            if parsed:
                if "birth date" in c_clean:
                    today = datetime.date.today()
                    age   = today.year - parsed.year - (
                        (today.month, today.day) <
                        (parsed.month, parsed.day)
                    )
                    if age > 100:
                        _flag(
                            f"Birth date gives age {age} — please verify."
                        )
            else:
                _flag(
                    f"'{val_str}' unrecognized date — use YYYY-MM-DD."
                )

    # ==========================================================
    # VALIDATION — main orchestrator
    # ==========================================================
    def run_validation(self):
        source_file = self.source_var.get().strip()
        if not source_file or not os.path.exists(source_file):
            messagebox.showerror(
                "Error",
                "Please select a valid Census Bridge File first."
            )
            return

        raw_expected_cols_t1 = self.load_schema()
        raw_expected_cols_t2 = [
            "Legal First Name", "Legal Last Name",
            "Job Title", 
            "Manager", "Work Location", "Work Email",
            "Company (Entity)", "BU", "Cost Center"
        ]

        report_lines  = []
        excel_rows    = []
        rpt_full_path = ""

        self.val_btn.configure(state="disabled")
        self.set_status("🔍 Running validation…")

        try:
            self.log(
                "▶ STAGE 0: Pre-Flight Validation Engine Started…"
            )
            report_lines.append(
                ("▶ SOURCE FILE PRE-FLIGHT VALIDATION", "stage")
            )
            report_lines.append(
                (f"File: {os.path.basename(source_file)}\n"
                 + "=" * 65, "stage")
            )

            hdr    = int(self.source_row_entry.get()) - 1
            xl_src = pd.ExcelFile(source_file)
            avail  = xl_src.sheet_names
            sheets = []

            if avail:
                sheets.append((0, avail[0], raw_expected_cols_t1))
                if len(avail) > 1:
                    t2 = (self.sheet2_entry.get().strip()
                          or "WD Contingent Census Master")
                    sheets.append(
                        (1, t2 if t2 in avail else avail[1],
                         raw_expected_cols_t2)
                    )

            for s_idx, s_name, raw_cols in sheets:
                self.log(f"🔄 Validating Tab: '{s_name}'…")
                report_lines.append(
                    (f"\n📋 TAB: {s_name}", "stage")
                )
                report_lines.append(("=" * 65, "stage"))

                try:
                    df = pd.read_excel(
                        source_file, sheet_name=s_idx,
                        header=hdr, dtype=str
                    )
                except Exception as err:
                    self.log(f"  ❌ Cannot read '{s_name}': {err}")
                    report_lines.append(
                        (f"❌ Cannot read tab: {err}", "error")
                    )
                    continue

                exp_clean = [standardize_header(c) for c in raw_cols]
                hdr_clean = [standardize_header(c) for c in df.columns]
                hdr_map   = {standardize_header(c): c
                             for c in df.columns}

                missing = [
                    raw_cols[exp_clean.index(c)]
                    for c in exp_clean if c not in hdr_clean
                ]

                if missing:
                    report_lines.append(
                        (f"⚠ MISSING COLUMNS [{s_name}] "
                         f"({len(missing)}):", "warning")
                    )
                    report_lines.append(
                        (f"  ↳ {', '.join(missing)}\n", "warning")
                    )
                    for col in missing:
                        excel_rows.append(
                            (s_name, "Structural Warning",
                             "N/A", col, "Mandatory column missing.")
                        )
                else:
                    report_lines.append(
                        (f"✅ All required columns present "
                         f"[{s_name}].", "success")
                    )
                    excel_rows.append(
                        (s_name, "Success", "N/A",
                         "All Headers", "All columns present.")
                    )

                present    = [c for c in exp_clean if c in hdr_clean]
                blanks     = []
                fmt_errors = []
                new_tags   = []

                uk_clean = standardize_header(
                    self.unique_key_entry.get().strip() or "Position ID"
                )
                if uk_clean in hdr_clean:
                    k_col  = hdr_map[uk_clean]
                    k_vals = (
                        df[k_col].dropna()
                        .apply(lambda v: str(v).strip())
                        .str.lower()
                    )
                    k_vals = k_vals[~k_vals.isin(NULL_VALUES)]
                    dups   = k_vals[k_vals.duplicated()].unique()
                    if len(dups):
                        report_lines.append(
                            (f"⚠ DUPLICATE KEY WARNING [{s_name}]: "
                             f"{len(dups)} dup(s):", "warning")
                        )
                        for d in dups[:10]:
                            report_lines.append(
                                (f"  ↳ Duplicate Key: '{d}'", "warning")
                            )
                            excel_rows.append(
                                (s_name, "Duplicate Key Warning",
                                 "Multiple", k_col,
                                 f"Duplicate key: '{d}'")
                            )

                for i, row in df.iterrows():
                    r_num  = i + hdr + 2
                    r_vals = [
                        str(row[hdr_map[c]]).strip()
                        for c in present
                        if not pd.isna(row[hdr_map[c]])
                    ]
                    if all(v.lower() in NULL_VALUES for v in r_vals):
                        continue
                    for c in present:
                        orig = hdr_map[c]
                        val  = row[orig]
                        vs   = (str(val).strip()
                                if not pd.isna(val) else "")
                        if (pd.isna(val) or vs == "" or
                                vs.lower() in NULL_VALUES):
                            blanks.append((r_num, orig))
                            excel_rows.append(
                                (s_name, "Critical Blank Error",
                                 r_num, orig,
                                 f"Mandatory field '{orig}' is blank.")
                            )
                        else:
                            if "new" in vs.lower():
                                new_tags.append((r_num, orig, vs))
                                excel_rows.append(
                                    (s_name, "New Record Data",
                                     r_num, orig,
                                     f"Tagged as new: '{vs}'")
                                )
                            self._validate_cell_value(
                                c, vs, orig, r_num, s_name,
                                fmt_errors, excel_rows
                            )

                if blanks:
                    self.log(
                        f"  ❌ [{s_name}]: {len(blanks)} blank field(s)."
                    )
                    report_lines.append(
                        (f"❌ BLANK FIELDS [{s_name}] "
                         f"({len(blanks)}):", "error")
                    )
                    for rn, col in blanks:
                        report_lines.append(
                            (f"   • [Row {rn}] '{col}' is blank.", "error")
                        )

                if fmt_errors:
                    self.log(
                        f"  ❌ [{s_name}]: "
                        f"{len(fmt_errors)} format error(s)."
                    )
                    report_lines.append(
                        (f"❌ FORMAT ERRORS [{s_name}] "
                         f"({len(fmt_errors)}):", "error")
                    )
                    for rn, col, reason in fmt_errors:
                        report_lines.append(
                            (f"   • [Row {rn}] '{col}': {reason}", "error")
                        )

                if new_tags:
                    report_lines.append(
                        (f"✅ NEW ENTRIES TAGGED [{s_name}] "
                         f"({len(new_tags)}):", "success")
                    )
                    for rn, col, v in new_tags:
                        report_lines.append(
                            (f"   • [Row {rn}] '{col}': '{v}'", "success")
                        )

                if not blanks and not fmt_errors and not missing:
                    report_lines.append(
                        (f"✅ ALL CHECKS PASSED [{s_name}]", "success")
                    )

                # ── Full_name vs Manager mismatch check (Target File) ──────
            try:
                _tgt_file_path = self.target_var.get().strip()
                if _tgt_file_path and os.path.exists(_tgt_file_path):
                    self.log(
                        "🔄 Checking Full_name vs Manager "
                        "in Target File…"
                    )
                    report_lines.append(("", "stage"))
                    report_lines.append((
                        "▶ FULL_NAME vs MANAGER MISMATCH CHECK "
                        "(Target File)", "stage"
                    ))
                    report_lines.append(("=" * 65, "stage"))

                    _tgt_hdr = int(self.target_row_entry.get()) - 1
                    _t1_name = self.sheet1_entry.get().strip()

                    _tdf = pd.read_excel(
                        _tgt_file_path,
                        sheet_name=_t1_name,
                        header=_tgt_hdr,
                        dtype=str
                    )
                    _tdf_cols_clean = {
                        standardize_header(c): c
                        for c in _tdf.columns
                    }

                    # ── Find Full_name column ──────────────────────────
                    _fn_col = None
                    for _nm in (
                        "full name", "full_name", "fullname"
                    ):
                        if _nm in _tdf_cols_clean:
                            _fn_col = _tdf_cols_clean[_nm]
                            break
                    if _fn_col is None and len(_tdf.columns) >= 6:
                        _fn_col = _tdf.columns[5]  # Column F fallback

                    # ── Find Manager column ────────────────────────────
                    _mgr_col = None
                    if "manager" in _tdf_cols_clean:
                        _mgr_col = _tdf_cols_clean["manager"]
                    if (
                        _mgr_col is None
                        and len(_tdf.columns) >= 41
                    ):
                        _mgr_col = _tdf.columns[40]  # Column AO fallback

                    if _fn_col and _mgr_col:

                        # Build set of all full names in the file
                        _all_names = set()
                        for _fv in _tdf[_fn_col].dropna():
                            _s = str(_fv).strip().lower()
                            if _s and _s not in NULL_VALUES:
                                _all_names.add(_s)

                        _mismatch_count = 0

                        for _ri, _row in _tdf.iterrows():
                            _xrow = _ri + _tgt_hdr + 2

                            _fn_val = (
                                str(_row[_fn_col]).strip()
                                if not pd.isna(_row[_fn_col])
                                else ""
                            )
                            _mgr_val = (
                                str(_row[_mgr_col]).strip()
                                if not pd.isna(_row[_mgr_col])
                                else ""
                            )

                            if (not _fn_val
                                    or _fn_val.lower() in NULL_VALUES):
                                continue
                            if (not _mgr_val
                                    or _mgr_val.lower() in NULL_VALUES):
                                continue

                            _mgr_lower = _mgr_val.lower()

                            # ── Exact match found ──────────────────────
                            if _mgr_lower in _all_names:
                                if _mgr_lower == _fn_val.lower():
                                    _msg = (
                                        f"Manager '{_mgr_val}' is "
                                        f"the same as employee's own "
                                        f"Full_name (self-reference)."
                                    )
                                    report_lines.append((
                                        f"   ⚠ [Row {_xrow}]  "
                                        f"Full_name: '{_fn_val}'  "
                                        f"|  Manager: '{_mgr_val}'"
                                        f"\n     ↳ {_msg}",
                                        "warning"
                                    ))
                                    excel_rows.append((
                                        _t1_name,
                                        "Name Mismatch Warning",
                                        _xrow,
                                        f"{_fn_col} vs {_mgr_col}",
                                        _msg
                                    ))
                                    _mismatch_count += 1
                                continue

                            # ── Not exact — check partial/abbreviated ──
                            _mgr_parts = _mgr_val.split()
                            if len(_mgr_parts) < 2:
                                continue

                            _possible_match = None
                            for _full_nm in _all_names:
                                _fp = _full_nm.split()
                                if len(_fp) < 2:
                                    continue
                                # Last names match?
                                if (
                                    _fp[-1]
                                    == _mgr_parts[-1].lower()
                                ):
                                    _mf = _mgr_parts[0].lower()
                                    _ff = _fp[0].lower()
                                    if (
                                        _mf != _ff
                                        and (
                                            _ff.startswith(_mf)
                                            or _mf.startswith(_ff)
                                        )
                                    ):
                                        _possible_match = (
                                            _full_nm.title()
                                        )
                                        break

                            if _possible_match:
                                _msg = (
                                    f"Manager '{_mgr_val}' may be "
                                    f"abbreviated — possible match:"
                                    f" '{_possible_match}'."
                                )
                                report_lines.append((
                                    f"   ⚠ [Row {_xrow}]  "
                                    f"Full_name: '{_fn_val}'  "
                                    f"|  Manager: '{_mgr_val}'"
                                    f"\n     ↳ {_msg}",
                                    "warning"
                                ))
                                excel_rows.append((
                                    _t1_name,
                                    "Name Mismatch Warning",
                                    _xrow,
                                    f"{_fn_col} vs {_mgr_col}",
                                    _msg
                                ))
                                _mismatch_count += 1

                            else:
                                _msg = (
                                    f"Manager '{_mgr_val}' not "
                                    f"found as any Full_name "
                                    f"in this file."
                                )
                                report_lines.append((
                                    f"   ⚠ [Row {_xrow}]  "
                                    f"Full_name: '{_fn_val}'  "
                                    f"|  Manager: '{_mgr_val}'"
                                    f"\n     ↳ {_msg}",
                                    "warning"
                                ))
                                excel_rows.append((
                                    _t1_name,
                                    "Name Mismatch Warning",
                                    _xrow,
                                    f"{_fn_col} vs {_mgr_col}",
                                    _msg
                                ))
                                _mismatch_count += 1

                        if _mismatch_count == 0:
                            report_lines.append((
                                "✅ No Full_name vs Manager "
                                "mismatches found.", "success"
                            ))
                            excel_rows.append((
                                _t1_name, "Success", "N/A",
                                f"{_fn_col} / {_mgr_col}",
                                "No Full_name vs Manager mismatches."
                            ))
                        else:
                            report_lines.append((
                                f"⚠ {_mismatch_count} mismatch(es)"
                                f" found — review rows above.",
                                "warning"
                            ))

                        self.log(
                            f"    ✓ Name mismatch check — "
                            f"{_mismatch_count} issue(s) found."
                        )

                    else:
                        report_lines.append((
                            "⚠ 'Full_name' or 'Manager' column "
                            "not found in target file.", "warning"
                        ))
                        self.log(
                            "    ⚠ Full_name or Manager column "
                            "not found in target file."
                        )

            except Exception as _nm_err:
                report_lines.append((
                    f"⚠ Name mismatch check failed: {_nm_err}",
                    "warning"
                ))
                self.log(
                    f"    ⚠ Name mismatch check error: {_nm_err}"
                )
            # ── End mismatch check ───────────────────────────────────────
            
            xl_src.close()

            try:
                pfx  = re.sub(r'[\\/*?:"<>|]', "",
                              self.project_entry.get().strip())
                pfx  = f"{pfx}_" if pfx else ""
                ts   = datetime.datetime.now().strftime('%Y%m%d_%H%M%S')
                save_dir      = _get_report_dir(source_file)
                rpt_full_path = os.path.join(
                    save_dir, f"{pfx}Validation_Report_{ts}.xlsx"
                )
                self._export_validation_excel(rpt_full_path, excel_rows)
                report_lines.append(("", "stage"))
                report_lines.append(("─" * 65, "stage"))
                report_lines.append(
                    ("💾  REPORT SAVED SUCCESSFULLY", "success")
                )
                report_lines.append((f"📂  {save_dir}", "stage"))
                report_lines.append(
                    (f"📄  {os.path.basename(rpt_full_path)}", "stage")
                )
                self.log(f"✅ Validation report → {rpt_full_path}")
                self.root.after(
                    1500,
                    lambda p=rpt_full_path: self.auto_open_file(p)
                )
            except Exception as fe:
                report_lines.append(
                    (f"⚠ Report export failed: {fe}", "warning")
                )

        except Exception as exc:
            logging.exception("Validation engine error.")
            report_lines.append(
                (f"\n❌ CRITICAL ERROR:\n   {exc}", "error")
            )
            messagebox.showerror("Validation Error", str(exc))

        finally:
            self.val_btn.configure(state="normal")
            self.set_status("✅ Validation complete.")

        if report_lines:
            self.display_validation_popup(report_lines)

        if rpt_full_path and os.path.exists(rpt_full_path):
            messagebox.showinfo(
                "📊 Validation Report Saved",
                f"Saved to:\n{rpt_full_path}\n\n"
                f"It will open automatically in Excel."
            )

    # ==========================================================
    # VALIDATION REPORT EXCEL EXPORT
    # ==========================================================
    def _export_validation_excel(self, report_path: str,
                                  excel_rows: list):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Validation Log"

        ws.merge_cells("A1:E1")
        tc       = ws["A1"]
        tc.value = (
            f"Census Bridge Validation Report — "
            f"{datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
        )
        tc.font = Font(name="Segoe UI", size=13,
                       bold=True, color="FFFFFF")
        tc.fill = PatternFill(start_color="1F4E78",
                              end_color="1F4E78",
                              fill_type="solid")
        tc.alignment = Alignment(horizontal="center",
                                 vertical="center")
        ws.row_dimensions[1].height = 40

        ws.append([])
        ws.append([
            "Tab Name", "Log Type", "Excel Row",
            "Column Name", "Message Description"
        ])
        for cn in range(1, 6):
            c = ws.cell(row=3, column=cn)
            c.fill = PatternFill(start_color="34495E",
                                 end_color="34495E",
                                 fill_type="solid")
            c.font = Font(name="Segoe UI", size=11,
                          bold=True, color="FFFFFF")
            c.alignment = Alignment(horizontal="center",
                                    vertical="center")
        ws.row_dimensions[3].height = 22
        ws.auto_filter.ref = "A3:E3"
        ws.freeze_panes    = "A4"

        fills = {
            "Critical Blank Error":
                PatternFill(start_color="FADBD8", end_color="FADBD8",
                            fill_type="solid"),
            "New Record Data":
                PatternFill(start_color="D4EFDF", end_color="D4EFDF",
                            fill_type="solid"),
            "Structural Warning":
                PatternFill(start_color="FCF3CF", end_color="FCF3CF",
                            fill_type="solid"),
            "Data Format Error":
                PatternFill(start_color="FADBD8", end_color="FADBD8",
                            fill_type="solid"),
             "Duplicate Key Warning":
                PatternFill(start_color="FDE8D8", end_color="FDE8D8",
                            fill_type="solid"),
            "Name Mismatch Warning":
                PatternFill(start_color="D6EAF8", end_color="D6EAF8",
                            fill_type="solid"),
            "Success":
                PatternFill(start_color="E8F8F5", end_color="E8F8F5",
                            fill_type="solid"),
        }
        fonts = {
            "Critical Blank Error":
                Font(name="Segoe UI", size=10, color="78281F"),
            "New Record Data":
                Font(name="Segoe UI", size=10, color="145A32"),
            "Structural Warning":
                Font(name="Segoe UI", size=10, color="7E5109"),
            "Data Format Error":
                Font(name="Segoe UI", size=10, color="78281F"),
            "Duplicate Key Warning":
                Font(name="Segoe UI", size=10, color="784212"),
            "Name Mismatch Warning":
                Font(name="Segoe UI", size=10, color="1A5276"),
            "Success":
                Font(name="Segoe UI", size=10, color="0E6251"),
        }

        for ri, row_data in enumerate(excel_rows, start=4):
            ws.append(list(row_data))
            lt = row_data[1]
            for cn in range(1, 6):
                cell = ws.cell(row=ri, column=cn)
                if lt in fills:
                    cell.fill = fills[lt]
                    cell.font = fonts[lt]
                cell.alignment = Alignment(
                    vertical="center",
                    horizontal="left" if cn == 5 else "center"
                )

        totals_row  = ws.max_row + 1
        type_counts = {}
        for row_data in excel_rows:
            lt = row_data[1]
            type_counts[lt] = type_counts.get(lt, 0) + 1

        ws.merge_cells(f"A{totals_row}:B{totals_row}")
        ws.merge_cells(f"C{totals_row}:E{totals_row}")

        lbl       = ws[f"A{totals_row}"]
        lbl.value = f"TOTAL RECORDS: {len(excel_rows)}"
        lbl.font  = Font(name="Segoe UI", size=10,
                         bold=True, color="FFFFFF")
        lbl.fill  = PatternFill(start_color="1F4E78",
                                end_color="1F4E78",
                                fill_type="solid")
        lbl.alignment = Alignment(horizontal="center",
                                  vertical="center")

        val       = ws[f"C{totals_row}"]
        val.value = "  |  ".join(
            f"{k}: {v}" for k, v in sorted(type_counts.items())
        )
        val.font  = Font(name="Segoe UI", size=10,
                         bold=True, color="FFFFFF")
        val.fill  = PatternFill(start_color="1F4E78",
                                end_color="1F4E78",
                                fill_type="solid")
        val.alignment = Alignment(horizontal="left",
                                  vertical="center")
        ws.row_dimensions[totals_row].height = 22

        for col in ws.columns:
            max_len = max(
                (len(str(c.value or ''))
                 for c in col if c.row != 1), default=10
            )
            ws.column_dimensions[
                get_column_letter(col[0].column)
            ].width = max(max_len + 4, 15)

        wb.save(report_path)
        wb.close()

    # ==========================================================
    # START MIGRATION
    # ==========================================================
    def start_processing(self):
        self._cancel_requested = False
        self.set_buttons_running(True)
        self.progress.set(0.0)
        self.progress_label.configure(text="Starting…")
        self.clear_log()
        self.set_status("🚀 Migration in progress…")
        threading.Thread(
            target=self.process_data, daemon=True
        ).start()

    def _write_date_value(self, val):
        if pd.isna(val):
            return None
        parsed = parse_date(str(val).strip())
        return (parsed.strftime("%Y-%m-%d")
                if parsed else str(val).strip())
    
    def _copy_org_detail_sections(
        self,
        source_file: str,
        wb,
    ) -> list:
        """
        Dynamically copies ALL sections from the source
        'Org Detail Dashboard' tab into the target workbook.

        Sections handled:
            Company  |  Business Unit  |  Cost Center  |
            Acquired From  |  Countries  |  Date labels

        Row numbers in source and target do NOT need to match —
        each section is located by its label text.
        Columns are matched by header name (case-insensitive).
        If a column exists in source but NOT in target, the
        header is added to the target automatically.
        """
        _ORG_SHEET       = "Org Detail Dashboard"
        _section_results = []

        if _ORG_SHEET not in wb.sheetnames:
            self.log(
                "    ℹ Org Detail Dashboard tab not found "
                "in target — skipping section copy."
            )
            return _section_results

        # ── Read source tab as raw strings ───────────────────
        try:
            _src_df = pd.read_excel(
                source_file,
                sheet_name=_ORG_SHEET,
                header=None,
                dtype=str,
                engine="openpyxl",
            ).fillna("")
        except Exception as _read_err:
            self.log(
                f"    ⚠ Could not read source "
                f"Org Detail Dashboard: {_read_err}"
            )
            return

        _ws_tgt = wb[_ORG_SHEET]

        # ── Build flat list-of-lists from source ─────────────
        _src_rows = [
            [
                str(_src_df.iloc[_r, _c]).strip()
                for _c in range(len(_src_df.columns))
            ]
            for _r in range(len(_src_df))
        ]

        # ── Section definitions ───────────────────────────────
        _TABULAR_SECTIONS = [
            "Company",
            "Business Unit",
            "Cost Center",
            "Acquired From",
            "Countries",
        ]

        _DATE_LABELS = [
            "Harris Hire Date /Close Date (YYYY-MM-DD)",
            "Benefit Date",
            "Payroll Processing Date",
        ]

        # ── Helper: find a label cell in target sheet ─────────
        def _tgt_find_label(_label: str):
            """
            Scan every cell in target sheet.
            Return (row, col) if label found, else None.
            """
            for _r in range(1, _ws_tgt.max_row + 2):
                for _c in range(1, _ws_tgt.max_column + 2):
                    _v = str(
                        _ws_tgt.cell(
                            row=_r, column=_c
                        ).value or ""
                    ).strip()
                    if _v == _label:
                        return (_r, _c)
            return None

        # ══════════════════════════════════════════════════════
        # PART 1 — Tabular sections
        # ══════════════════════════════════════════════════════
        for _sec_label in _TABULAR_SECTIONS:

            # ── Find section label row in source ──────────────
            _src_sec_row = None
            for _ri, _row in enumerate(_src_rows):
                if _row[0] == _sec_label:
                    _src_sec_row = _ri
                    break

            if _src_sec_row is None:
                self.log(
                    f"    ℹ '{_sec_label}' section not in "
                    f"source — skipped."
                )
                continue

            # ── Find header row in source ─────────────────────
            # Header row = first row below section label
            # where first cell equals 'Name' (case-insensitive)
            _src_hdr_row = None
            for _i in range(
                _src_sec_row + 1,
                min(_src_sec_row + 8, len(_src_rows))
            ):
                if _src_rows[_i][0].lower() == "name":
                    _src_hdr_row = _i
                    break

            if _src_hdr_row is None:
                self.log(
                    f"    ⚠ No header row found in source for "
                    f"'{_sec_label}' — skipped."
                )
                continue

            _src_headers = _src_rows[_src_hdr_row]

            # ── Clean Excel placeholder column names ──────────────
            _cleaned_headers = []
            for _h in _src_headers:
                if _h == "Column1":
                    _cleaned_headers.append("M Code")
                elif _h in ("Column2", "Column3", "Column4"):
                    _cleaned_headers.append("")
                else:
                    _cleaned_headers.append(_h)
            _src_headers = _cleaned_headers

            # ── Collect data rows from source ─────────────────
            _other_secs = set(_TABULAR_SECTIONS) - {_sec_label}
            _src_data   = []
            for _i in range(_src_hdr_row + 1, len(_src_rows)):
                _first = _src_rows[_i][0]
                if not _first:
                    break
                if _first in _other_secs:
                    break
                _src_data.append(_src_rows[_i])

            # ── Deduplicate Cost Center rows by Name (col 0) ─────
            if _sec_label == "Cost Center":
                _seen_cc_names = set()
                _deduped_data  = []
                for _row in _src_data:
                    _cc_key = _row[0].strip().lower()
                    if _cc_key and _cc_key not in _seen_cc_names:
                        _seen_cc_names.add(_cc_key)
                        _deduped_data.append(_row)
                _src_data = _deduped_data

            if not _src_data:
                self.log(
                    f"    ℹ No data rows found in source for "
                    f"'{_sec_label}'."
                )
                continue

            # ── Find section label in target ──────────────────
            _tgt_pos = _tgt_find_label(_sec_label)
            if _tgt_pos is None:
                self.log(
                    f"    ⚠ '{_sec_label}' section not found in "
                    f"target — skipped."
                )
                continue

            _tgt_sec_row, _tgt_sec_col = _tgt_pos

            # ── Find header row in target ─────────────────────
            _tgt_hdr_row = None
            for _r in range(
                _tgt_sec_row + 1,
                min(_tgt_sec_row + 8, _ws_tgt.max_row + 2)
            ):
                _v = str(
                    _ws_tgt.cell(
                        row=_r, column=_tgt_sec_col
                    ).value or ""
                ).strip().lower()
                if _v == "name":
                    _tgt_hdr_row = _r
                    break

            if _tgt_hdr_row is None:
                self.log(
                    f"    ⚠ No header row in target for "
                    f"'{_sec_label}' — skipped."
                )
                continue

            # ── Read target headers (col_number → header text) ─
            _tgt_headers = {}
            for _c in range(1, _ws_tgt.max_column + 1):
                _h = str(
                    _ws_tgt.cell(
                        row=_tgt_hdr_row, column=_c
                    ).value or ""
                ).strip()
                if _h:
                    _tgt_headers[_c] = _h

            # ── Build column map (target_col → source_col_idx) ─
            _col_map = {}
            _tgt_hdr_lower = {
                _c: _h.lower()
                for _c, _h in _tgt_headers.items()
            }
            _src_hdr_lower = [
                _h.lower() for _h in _src_headers
            ]

            for _tc, _th in _tgt_hdr_lower.items():
                if _th in _src_hdr_lower:
                    _col_map[_tc] = _src_hdr_lower.index(_th)

            # ── Add source columns missing from target ─────────
            _mapped_src_cols = set(_col_map.values())
            _next_free_col   = (
                max(_tgt_headers.keys()) + 1
                if _tgt_headers else _tgt_sec_col
            )
            _extra_map = {}

            for _si, _sh in enumerate(_src_headers):
                if not _sh:
                    continue
                if _si in _mapped_src_cols:
                    continue
                # Write new header into target
                _ws_tgt.cell(
                    row=_tgt_hdr_row,
                    column=_next_free_col,
                    value=_sh
                )
                _extra_map[_next_free_col] = _si
                _next_free_col += 1

            _full_map = {**_col_map, **_extra_map}

            # ── Write data rows to target ─────────────────────
            for _di, _data_row in enumerate(_src_data):
                _write_row = _tgt_hdr_row + 1 + _di
                for _tc, _sc in _full_map.items():
                    if _sc >= len(_data_row):
                        continue
                    _val = _data_row[_sc]
                    if not _val or _val.lower() in NULL_VALUES:
                        continue
                    # Parse date columns
                    _th_lower = _tgt_headers.get(
                        _tc, _src_headers[_sc] if _sc < len(
                            _src_headers
                        ) else ""
                    ).lower()
                    if "date" in _th_lower:
                        _parsed = self._write_date_value(_val)
                        _ws_tgt.cell(
                            row=_write_row,
                            column=_tc,
                            value=_parsed if _parsed else _val
                        )
                    else:
                        _ws_tgt.cell(
                            row=_write_row,
                            column=_tc,
                            value=_val
                        )

            self.log(
                f"    ✓ Org Detail Dashboard — "
                f"'{_sec_label}' copied: "
                f"{len(_src_data)} row(s)."
            )
            _section_results.append({
                "Source Tab": "Org Detail Dashboard",
                "Source Row": f"{len(_src_data)} rows",
                "Status":     "SUCCESS",
                "Context":    f"Org Section: {_sec_label}",
                "Details":    f"Copied {len(_src_data)} row(s) to target.",
            })

        # ══════════════════════════════════════════════════════
        # PART 2 — Date / single-value labels
        # ══════════════════════════════════════════════════════
        for _lbl in _DATE_LABELS:

            # ── Find label + value in source ──────────────────
            _src_val = None
            for _ri, _row in enumerate(_src_rows):
                for _ci, _cell in enumerate(_row):
                    if _cell == _lbl:
                        if _ri + 1 < len(_src_rows):
                            _v = _src_rows[_ri + 1][_ci]
                            if _v and _v.lower() not in NULL_VALUES:
                                _src_val = _v
                        break
                if _src_val is not None:
                    break

            if _src_val is None:
                self.log(
                    f"    ℹ Org Detail Dashboard — "
                    f"No value for '{_lbl}'; skipping."
                )
                continue

            # ── Find label in target and write below it ───────
            _tgt_pos = _tgt_find_label(_lbl)
            if _tgt_pos is not None:
                _parsed = self._write_date_value(_src_val)
                _ws_tgt.cell(
                    row=_tgt_pos[0] + 1,
                    column=_tgt_pos[1],
                    value=_parsed if _parsed else _src_val
                )
                self.log(
                    f"    ✓ Org Detail Dashboard — "
                    f"'{_lbl}' copied: {_src_val}"
                )
                _section_results.append({
                    "Source Tab": "Org Detail Dashboard",
                    "Source Row": "1",
                    "Status":     "SUCCESS",
                    "Context":    f"Date Label: {_lbl}",
                    "Details":    f"Value copied: {_src_val}",
                })
            else:
                self.log(
                    f"    ℹ Org Detail Dashboard — "
                    f"'{_lbl}' not in target; skipping."
                )

        return _section_results    
    
    def _copy_location_details_tab(self, source_file: str, wb) -> list:
        """
        Copies data from the 'New Location Details' tab in the source file
        to the matching tab in the target workbook (already open as wb).
        Columns are matched by header name (case-insensitive).
        Data is written starting at the first empty row below the header.
        """
        _SHEET_NAME = "New Location Details"
        _results    = []

        # ── Guard: does target workbook have this tab? ────────────────
        if _SHEET_NAME not in wb.sheetnames:
            self.log(
                f"    ℹ '{_SHEET_NAME}' tab not found in target — skipping."
            )
            return _results

        # ── Guard: does source file have this tab? ────────────────────
        try:
            _xl_check = pd.ExcelFile(source_file)
            _src_sheets = _xl_check.sheet_names
            _xl_check.close()
            if _SHEET_NAME not in _src_sheets:
                self.log(
                    f"    ℹ '{_SHEET_NAME}' tab not found in source — skipping."
                )
                return _results
        except Exception as _chk_err:
            self.log(
                f"    ⚠ Could not check source sheets for "
                f"'{_SHEET_NAME}': {_chk_err}"
            )
            return _results

        # ── Read source tab as raw data (no header yet) ───────────────
        try:
            _src_raw = pd.read_excel(
                source_file,
                sheet_name=_SHEET_NAME,
                header=None,
                dtype=str,
                engine="openpyxl",
            ).fillna("")
        except Exception as _read_err:
            self.log(
                f"    ⚠ Could not read source '{_SHEET_NAME}': {_read_err}"
            )
            return _results

        # ── Find header row in source ─────────────────────────────────
        # Looks for the row that contains 'Name' or 'Location Name'
        _src_hdr_idx = None
        for _r in range(len(_src_raw)):
            _row_vals = [
                str(_src_raw.iloc[_r, _c]).strip().lower()
                for _c in range(len(_src_raw.columns))
            ]
            if any(
                _v in ("name", "location name", "location")
                for _v in _row_vals
            ):
                _src_hdr_idx = _r
                break

        if _src_hdr_idx is None:
            self.log(
                f"    ⚠ No header row found in source '{_SHEET_NAME}'. "
                f"Expected a row containing 'Name' or 'Location Name'."
            )
            return _results

        # ── Re-read source using the detected header row ──────────────
        try:
            _src_df = pd.read_excel(
                source_file,
                sheet_name=_SHEET_NAME,
                header=_src_hdr_idx,
                dtype=str,
                engine="openpyxl",
            ).fillna("")
        except Exception as _df_err:
            self.log(
                f"    ⚠ Could not re-read source '{_SHEET_NAME}': {_df_err}"
            )
            return _results

        # ── Remove completely blank rows ──────────────────────────────
        _src_df = _src_df[
            _src_df.apply(
                lambda _row: any(str(_v).strip() for _v in _row),
                axis=1
            )
        ].reset_index(drop=True)

        if _src_df.empty:
            self.log(f"    ℹ No data rows found in source '{_SHEET_NAME}'.")
            return _results

        # ── Work with target sheet (already open in wb) ───────────────
        _ws_tgt = wb[_SHEET_NAME]

        # ── Find header row in target ─────────────────────────────────
        _tgt_hdr_row = None
        for _r in range(1, min(_ws_tgt.max_row + 3, 25)):
            for _c in range(1, min(_ws_tgt.max_column + 2, 30)):
                _cell_val = str(
                    _ws_tgt.cell(row=_r, column=_c).value or ""
                ).strip().lower()
                if _cell_val in ("name", "location name", "location"):
                    _tgt_hdr_row = _r
                    break
            if _tgt_hdr_row:
                break

        if _tgt_hdr_row is None:
            self.log(
                f"    ⚠ No header row found in target '{_SHEET_NAME}'. "
                f"Cannot write data."
            )
            return _results

        # ── Read all target column headers ────────────────────────────
        # Format: { column_number: "Header Text" }
        _tgt_headers = {}
        for _c in range(1, _ws_tgt.max_column + 1):
            _h = str(
                _ws_tgt.cell(row=_tgt_hdr_row, column=_c).value or ""
            ).strip()
            if _h:
                _tgt_headers[_c] = _h

        # ── Build column map ──────────────────────────────────────────
        # Maps: target_column_number → source_column_name
        # Matching is case-insensitive
        _src_cols_lower = {
            str(_col).strip().lower(): str(_col).strip()
            for _col in _src_df.columns
            if str(_col).strip()
        }
        _col_map = {}
        for _tc, _th in _tgt_headers.items():
            _th_lower = _th.strip().lower()
            if _th_lower in _src_cols_lower:
                _col_map[_tc] = _src_cols_lower[_th_lower]

        if not _col_map:
            self.log(
                f"    ⚠ No matching columns between source and target "
                f"'{_SHEET_NAME}' — skipping."
            )
            return _results

        self.log(
            f"    ✓ '{_SHEET_NAME}' — "
            f"{len(_col_map)} column(s) matched: "
            f"{', '.join(_tgt_headers[_c] for _c in sorted(_col_map))}"
        )

        # ── Find the first empty data row in target ───────────────────
        # Scans downward from below the header until an empty row
        _write_start = _tgt_hdr_row + 1
        while _write_start <= _ws_tgt.max_row:
            _row_has_data = False
            for _tc in _col_map:
                _cv = _ws_tgt.cell(row=_write_start, column=_tc).value
                if _cv is not None and str(_cv).strip():
                    _row_has_data = True
                    break
            if not _row_has_data:
                break
            _write_start += 1

        # ── Write each source data row into target ────────────────────
        _rows_written = 0
        for _di in range(len(_src_df)):
            _data_row  = _src_df.iloc[_di]
            _write_row = _write_start + _di
            _any_cell_written = False

            for _tc, _src_col in _col_map.items():
                _val = str(_data_row.get(_src_col, "")).strip()
                # Skip blank / null values
                if not _val or _val.lower() in NULL_VALUES:
                    continue
                # Handle date columns — convert to YYYY-MM-DD
                _th_lower = _tgt_headers.get(_tc, "").lower()
                if "date" in _th_lower:
                    _parsed_date = self._write_date_value(_val)
                    _ws_tgt.cell(
                        row=_write_row,
                        column=_tc,
                        value=_parsed_date if _parsed_date else _val
                    )
                else:
                    _ws_tgt.cell(
                        row=_write_row,
                        column=_tc,
                        value=_val
                    )
                _any_cell_written = True

            if _any_cell_written:
                _rows_written += 1

        self.log(
            f"    ✓ '{_SHEET_NAME}' — {_rows_written} row(s) copied to target."
        )

        _results.append({
            "Source Tab": _SHEET_NAME,
            "Source Row": f"{_rows_written} rows",
            "Status":     "SUCCESS",
            "Context":    f"Tab Copy: {_SHEET_NAME}",
            "Details":    (
                f"Copied {_rows_written} row(s) from source "
                f"'{_SHEET_NAME}' into target."
            ),
        })
        return _results
        
    # ==========================================================
    # CORE MIGRATION ENGINE
    # ==========================================================
    def process_data(self):
        try:
            self.save_settings()

            is_simulation    = self.sim_switch_var.get() == 1            
            current_env      = self.auth_data.get(
                "environment", "SANDBOX"
            )
            upsert_key_clean = standardize_header(
                self.unique_key_entry.get().strip() or "Position ID"
            )
            exec_ctx = (
                f"{current_env} - Simulation"
                if is_simulation
                else f"{current_env} - Live Data Update"
            )

            source_file  = self.source_entry.get().strip()
            target_file  = self.target_entry.get().strip()
            project_name = re.sub(
                r'[\\/*?:"<>|]', "",
                self.project_entry.get().strip()
            )
            report_data = []

            def _set_stage(stage_text: str, pct: float = None):
                """Update the progress label with stage name."""
                self.root.after(
                    0,
                    lambda: self.progress_label.configure(
                        text=stage_text
                    )
                )
                if pct is not None:
                    self.root.after(
                        0, self.progress.set, pct
                    )

            _set_stage(
                f"Stage 1 of 4 — Verifying environment…", 0.05
            )
            self.log(
                f"▶ STAGE 1: Environment Verification ({current_env})…"
            )

            try:
                with open(target_file, 'a'):
                    pass
            except Exception:
                self.log("❌ ERROR: Target file is locked.")
                self.root.after(
                    0, self.show_error,
                    "Target file locked — close it and retry."
                )
                return 
            _set_stage(
                "Stage 2 of 4 — Reading source sheet…", 0.15
            )

            source_hdr = int(self.source_row_entry.get()) - 1
            target_hdr = int(self.target_row_entry.get()) - 1

            wb = openpyxl.load_workbook(target_file)
            wb.calculation.fullCalcOnLoad = True
            xl = pd.ExcelFile(target_file)

            tabs_to_process = []
            tab1 = self.sheet1_entry.get().strip()
            tab2 = self.sheet2_entry.get().strip()
            if tab1:
                tabs_to_process.append(
                    {"source_idx": 0, "target_name": tab1}
                )
            if tab2:
                tabs_to_process.append(
                    {"source_idx": 1, "target_name": tab2}
                )

            total_appended = 0
            total_updated  = 0
            global_max_row = target_hdr + 1
            valid_sheets   = []
            total_rows     = 0

            for t in tabs_to_process:
                try:
                    sdf = pd.read_excel(
                        source_file,
                        sheet_name=t["source_idx"],
                        header=source_hdr, dtype=str
                    )
                    total_rows += len(sdf)
                    valid_sheets.append((t, sdf))
                except Exception as sheet_read_err:
                    self.log(
                        f"  ⚠ Could not read source sheet "
                        f"#{t['source_idx']}: {sheet_read_err}"
                    )
                    continue

            processed_count = 0

            for t, source_df in valid_sheets:
                if self._cancel_requested:
                    self.log("⚠ Migration cancelled by user.")
                    break

                s_idx        = t["source_idx"]
                target_sheet = t["target_name"]

                _set_stage(
                    f"Stage 3 of 4 — Writing to "
                    f"'{target_sheet}'…",
                    0.35
                )
                self.log(
                    f"\n🔄 PROCESSING: Tab #{s_idx+1} → '{target_sheet}'"
                )

                if target_sheet not in xl.sheet_names:
                    self.log(
                        f"  ❌ Tab '{target_sheet}' not found. Skipping."
                    )
                    processed_count += len(source_df)
                    continue

                ws        = wb[target_sheet]
                target_df = pd.read_excel(
                    target_file, sheet_name=target_sheet,
                    header=target_hdr, dtype=str
                )

                if source_df.empty:
                    self.log("  ⚠ Source tab is empty. Skipping.")
                    continue

                src_map     = {standardize_header(c): c
                               for c in source_df.columns}
                tgt_map     = {standardize_header(c): c
                               for c in target_df.columns}
                common      = set(src_map) & set(tgt_map)
                rename_dict = {src_map[k]: tgt_map[k] for k in common}

                mapped_df = (
                    source_df[list(rename_dict.keys())]
                    .rename(columns=rename_dict)
                    .copy()
                )
                for col in mapped_df.columns:
                    mapped_df[col] = mapped_df[col].apply(
                        clean_cell_value
                    )
                mapped_df.dropna(how='all', inplace=True)

                excel_hdr_row = target_hdr + 1
                col_idx_map   = {
                    standardize_header(
                        ws.cell(row=excel_hdr_row, column=c).value
                    ): c
                    for c in range(1, ws.max_column + 1)
                    if ws.cell(row=excel_hdr_row, column=c).value
                }

                key_tgt_col         = tgt_map.get(upsert_key_clean)
                key_col_idx         = col_idx_map.get(upsert_key_clean)
                target_key_registry = {}

                if key_col_idx:
                    for r in range(
                            excel_hdr_row + 1, ws.max_row + 1
                    ):
                        kv = str(
                            ws.cell(row=r, column=key_col_idx).value or ''
                        ).strip()
                        if kv and kv.lower() not in NULL_VALUES:
                            target_key_registry[
                                standardize_header(kv)
                            ] = r

                mapped_tgt_cols = list(rename_dict.values())
                start_row       = excel_hdr_row + 1

                if mapped_tgt_cols:
                    while True:
                        is_empty = True
                        for cn in mapped_tgt_cols:
                            if cn in col_idx_map:
                                v = ws.cell(
                                    row=start_row,
                                    column=col_idx_map[cn]
                                ).value
                                if v is not None and not (
                                    isinstance(v, str) and
                                    (v.strip() == "" or
                                     v.strip().startswith("="))
                                ):
                                    is_empty = False
                                    break
                        if is_empty:
                            break
                        start_row += 1

                ref_row = (
                    start_row - 1
                    if start_row > excel_hdr_row + 1
                    else start_row
                )

                formulas = {
                    c: {
                        'origin':  ws.cell(
                            row=ref_row, column=c
                        ).coordinate,
                        'formula': ws.cell(
                            row=ref_row, column=c
                        ).value
                    }
                    for c in range(1, ws.max_column + 1)
                    if isinstance(
                        ws.cell(row=ref_row, column=c).value, str
                    ) and ws.cell(
                        row=ref_row, column=c
                    ).value.startswith('=')
                }

                row_offset = 0

                for idx, row in mapped_df.iterrows():
                    if self._cancel_requested:
                        break

                    processed_count += 1
                    if total_rows > 0:
                        pct = processed_count / total_rows
                        self.root.after(0, self.progress.set, pct)
                        self.root.after(
                            0,
                            self.progress_label.configure,
                            {"text": (
                                f"Processing row "
                                f"{processed_count} of {total_rows}"
                                f" ({int(pct * 100)}%)"
                            )}
                        )

                    row_key       = str(
                        row.get(key_tgt_col or '', '')
                    ).strip()
                    row_key_clean = standardize_header(row_key)

                    if (key_col_idx and
                            row_key_clean in target_key_registry):
                        mut_row = target_key_registry[row_key_clean]
                        if not is_simulation:
                            for col_name, val in row.to_dict().items():
                                ci = col_idx_map.get(
                                    standardize_header(col_name)
                                )
                                if ci:
                                    write_val = (
                                        self._write_date_value(val)
                                        if "date" in
                                        standardize_header(col_name)
                                        and not pd.isna(val)
                                        else
                                        (None if pd.isna(val) else val)
                                    )
                                    ws.cell(row=mut_row, column=ci,
                                            value=write_val)
                        total_updated += 1
                        report_data.append({
                            "Source Tab": (
                                f"Tab #{s_idx+1} ({target_sheet})"
                            ),
                            "Source Row": idx + source_hdr + 2,
                            "Status":     "UPDATED",
                            "Context":    exec_ctx,
                            "Details":    f"Updated at row {mut_row}."
                        })
                    else:
                        cur_row = start_row + row_offset
                        if not is_simulation:
                            for col_name, val in row.to_dict().items():
                                ci = col_idx_map.get(
                                    standardize_header(col_name)
                                )
                                if ci:
                                    write_val = (
                                        self._write_date_value(val)
                                        if "date" in
                                        standardize_header(col_name)
                                        and not pd.isna(val)
                                        else
                                        (None if pd.isna(val) else val)
                                    )
                                    ws.cell(row=cur_row, column=ci,
                                            value=write_val)
                            for ci, fd in formulas.items():
                                tc = ws.cell(row=cur_row, column=ci)
                                if cur_row != ref_row:
                                    try:
                                        tc.value = Translator(
                                            fd['formula'],
                                            origin=fd['origin']
                                        ).translate_formula(
                                            tc.coordinate
                                        )
                                    except Exception:
                                        tc.value = fd['formula']

                        report_data.append({
                            "Source Tab": (
                                f"Tab #{s_idx+1} ({target_sheet})"
                            ),
                            "Source Row": idx + source_hdr + 2,
                            "Status":     (
                                "SIMULATED" if is_simulation
                                else "SUCCESS"
                            ),
                            "Context":    exec_ctx,
                            "Details":    (
                                f"Staged for row {cur_row}."
                                if is_simulation
                                else f"Written to row {cur_row}."
                            )
                        })
                        row_offset     += 1
                        total_appended += 1

                current_tab_max = (
                    start_row + row_offset - 1
                    if row_offset > 0
                    else start_row - 1
                )
                global_max_row = max(global_max_row, current_tab_max)

                self.log(
                    f"  ✅ '{target_sheet}' complete — "
                    f"Appended: {row_offset}, "
                    f"Updated: {len(source_df) - row_offset}"
                )

            # Formula tabs
            other_raw = self.other_tabs_entry.get().strip()
            if other_raw and not self._cancel_requested:
                self.log(
                    "\n▶ STAGE 3.5: Syncing formulas across aux tabs…"
                )
                for o_tab in [
                    t.strip()
                    for t in other_raw.split(',')
                    if t.strip()
                ]:
                    if o_tab not in xl.sheet_names:
                        continue
                    ws_o  = wb[o_tab]
                    ref_r = target_hdr + 1
                    o_forms = {
                        c: {
                            'origin':  ws_o.cell(
                                row=ref_r, column=c
                            ).coordinate,
                            'formula': ws_o.cell(
                                row=ref_r, column=c
                            ).value
                        }
                        for c in range(1, ws_o.max_column + 1)
                        if isinstance(
                            ws_o.cell(row=ref_r, column=c).value, str
                        ) and ws_o.cell(
                            row=ref_r, column=c
                        ).value.startswith('=')
                    }
                    top_row = max(global_max_row, ref_r)
                    if (o_forms and top_row > ref_r
                            and not is_simulation):
                        for cur_r in range(ref_r + 1, top_row + 1):
                            for ci, fd in o_forms.items():
                                tc = ws_o.cell(row=cur_r, column=ci)
                                try:
                                    tc.value = Translator(
                                        fd['formula'],
                                        origin=fd['origin']
                                    ).translate_formula(tc.coordinate)
                                except Exception:
                                    tc.value = fd['formula']
                    self.log(
                        f"    ✓ Formulas synced in '{o_tab}' "
                        f"to row {top_row}."
                    )

            # ── Copy ALL Org Detail Dashboard sections ────────────────────
            if not is_simulation:
                try:
                    self.log(
                        "\n▶ STAGE 3.6: Copying Org Detail Dashboard sections…"
                    )
                    _org_section_results = self._copy_org_detail_sections(
                        source_file, wb
                    )
                    if _org_section_results:
                        report_data.extend(_org_section_results)
                        self.log(
                            f"    ✓ {len(_org_section_results)} "
                            f"Org Dashboard section(s) added to audit report."
                        )
                except Exception as _org_sec_err:
                    self.log(
                        f"⚠ Org Detail Dashboard section copy "
                        f"failed: {_org_sec_err}"
                    )
                    report_data.append({
                        "Source Tab": "Org Detail Dashboard",
                        "Source Row": "N/A",
                        "Status":     "FAILED",
                        "Context":    "Section Copy Error",
                        "Details":    str(_org_sec_err),
                    })
            # ── End Org Detail Dashboard copy ─────────────────────────────
            # ── Copy New Location Details tab ────────────────────────────────────
            if not is_simulation:
                try:
                    self.log(
                        "\n▶ STAGE 3.7: Copying 'New Location Details' tab…"
                    )
                    _loc_tab_results = self._copy_location_details_tab(
                        source_file, wb
                    )
                    if _loc_tab_results:
                        report_data.extend(_loc_tab_results)
                        self.log(
                            f"    ✓ 'New Location Details' tab copy added "
                            f"to audit report."
                        )
                except Exception as _loc_tab_err:
                    self.log(
                        f"⚠ 'New Location Details' tab copy failed: "
                        f"{_loc_tab_err}"
                    )
                    report_data.append({
                        "Source Tab": "New Location Details",
                        "Source Row": "N/A",
                        "Status":     "FAILED",
                        "Context":    "Location Tab Copy Error",
                        "Details":    str(_loc_tab_err),
                    })
            # ── End New Location Details copy ─────────────────────────────────────
            
            xl.close()
            if not is_simulation:
                wb.save(target_file)
                wb.close()           
          
            _set_stage(
                "Stage 4 of 4 — Saving audit report…", 0.90
            )
            self.log("\n▶ STAGE 4: Exporting Audit Report…")
            prefix_str = f"{project_name}_" if project_name else ""
            report_msg = ""

            if report_data:
                try:
                    ts        = datetime.datetime.now().strftime(
                        '%Y%m%d_%H%M%S'
                    )
                    audit_dir  = _get_report_dir(target_file)
                    audit_path = os.path.join(
                        audit_dir,
                        f"{prefix_str}Census_Audit_{ts}.xlsx"
                    )
                    self._export_audit_excel(
                        audit_path, report_data, exec_ctx
                    )
                    self.log(
                        f"    ✓ Audit saved: "
                        f"{os.path.basename(audit_path)}"
                    )
                    report_msg = f"\n\n📋 Audit Report:\n{audit_path}"
                    self.root.after(
                        200,
                        lambda p=audit_path: self.auto_open_file(p)
                    )
                except Exception as re_err:
                    logging.error(f"Audit export failed: {re_err}")
 
            self.log(
                "\n======================================\n"
                "🎉  MIGRATION COMPLETE  🎉\n"
                "======================================"
            )
            self.root.after(
                0, self.finish_processing,
                total_appended, total_updated,
                report_msg, current_env
            )

        except Exception as exc:
            logging.exception("Migration engine error.")
            self.log(f"❌ CRITICAL ERROR: {exc}")
            self.root.after(0, self.show_error, exc)

    # ==========================================================
    # AUDIT EXCEL EXPORT
    # ==========================================================
    def _export_audit_excel(self, path: str,
                             data: list, context: str):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Migration Audit"

        ws.merge_cells("A1:E1")
        tc       = ws["A1"]
        tc.value = (
            f"Census Migration Audit — {context} — "
            f"{datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
        )
        tc.font = Font(name="Segoe UI", size=13,
                       bold=True, color="FFFFFF")
        tc.fill = PatternFill(start_color="1A5276",
                              end_color="1A5276",
                              fill_type="solid")
        tc.alignment = Alignment(horizontal="center",
                                 vertical="center")
        ws.row_dimensions[1].height = 40

        ws.append([])
        headers = [
            "Source Tab", "Source Row", "Status",
            "Execution Context", "Details"
        ]
        ws.append(headers)
        for cn, _ in enumerate(headers, start=1):
            c = ws.cell(row=3, column=cn)
            c.fill = PatternFill(start_color="2E4053",
                                 end_color="2E4053",
                                 fill_type="solid")
            c.font = Font(name="Segoe UI", size=11,
                          bold=True, color="FFFFFF")
            c.alignment = Alignment(horizontal="center",
                                    vertical="center")
        ws.row_dimensions[3].height = 22
        ws.auto_filter.ref = "A3:E3"
        ws.freeze_panes    = "A4"

        status_fills = {
            "SUCCESS":
                PatternFill(start_color="D4EFDF",
                            end_color="D4EFDF", fill_type="solid"),
            "UPDATED":
                PatternFill(start_color="D6EAF8",
                            end_color="D6EAF8", fill_type="solid"),
            "SIMULATED":
                PatternFill(start_color="F8F9FA",
                            end_color="F8F9FA", fill_type="solid"),
        }
        status_fonts = {
            "SUCCESS":
                Font(name="Segoe UI", size=10, color="145A32"),
            "UPDATED":
                Font(name="Segoe UI", size=10, color="1A5276"),
            "SIMULATED":
                Font(name="Segoe UI", size=10, color="566573"),
        }

        for ri, rec in enumerate(data, start=4):
            row_vals = [
                rec.get("Source Tab", ""),
                rec.get("Source Row", ""),
                rec.get("Status",     ""),
                rec.get("Context",    ""),
                rec.get("Details",    "")
            ]
            ws.append(row_vals)
            st = rec.get("Status", "")
            for cn in range(1, 6):
                cell = ws.cell(row=ri, column=cn)
                if st in status_fills:
                    cell.fill = status_fills[st]
                    cell.font = status_fonts[st]
                cell.alignment = Alignment(
                    vertical="center",
                    horizontal="left" if cn == 5 else "center"
                )

        success_n   = sum(1 for d in data
                         if d.get("Status") == "SUCCESS")
        updated_n   = sum(1 for d in data
                         if d.get("Status") == "UPDATED")
        simulated_n = sum(1 for d in data
                         if d.get("Status") == "SIMULATED")

        summary_row = ws.max_row + 1
        ws.append([
            "TOTALS", f"Total: {len(data)}",
            f"✅ New: {success_n + simulated_n}  "
            f"🔄 Updated: {updated_n}",
            "", ""
        ])
        for cn in range(1, 6):
            c = ws.cell(row=summary_row, column=cn)
            c.fill = PatternFill(start_color="1F4E78",
                                 end_color="1F4E78",
                                 fill_type="solid")
            c.font = Font(name="Segoe UI", size=11,
                          bold=True, color="FFFFFF")
            c.alignment = Alignment(horizontal="center",
                                    vertical="center")
        ws.row_dimensions[summary_row].height = 22

        for col in ws.columns:
            max_len = max(
                (len(str(c.value or ''))
                 for c in col if c.row != 1), default=10
            )
            ws.column_dimensions[
                get_column_letter(col[0].column)
            ].width = max(max_len + 4, 18)

        wb.save(path)
        wb.close()

    # ==========================================================
    # ★ [E7] CSV REPORT HELPER
    # ==========================================================
    def _save_cc_report(self, execution_results: list,
                        source_file: str) -> None:
        """Save execution_results list to a timestamped CSV."""
        if not execution_results:
            return
        try:
            ts         = datetime.datetime.now().strftime(
                "%Y%m%d_%H%M%S"
            )
            report_dir = _get_report_dir(source_file)
            rpt_path   = os.path.join(
                report_dir,
                f"OrgDetail_Execution_Report_{ts}.csv"
            )
            pd.DataFrame(execution_results).to_csv(rpt_path, index=False)
            self.log(
                f"✅ Execution report saved: "
                f"{os.path.basename(rpt_path)}"
            )
            self.root.after(
                200, lambda p=rpt_path: self.auto_open_file(p)
            )
        except Exception as csv_err:
            logging.error(f"Report save failed: {csv_err}")
            self.log(f"⚠ Could not save report: {csv_err}")

      # ==========================================================
    # ★ [E5] CREATE ORG DETAIL DASHBOARD — ENTRY POINT
    # ==========================================================    
    # ==========================================================
    # WORKDAY DATA CREATION PAGE  (opens on button click)
    # ==========================================================
    def _open_workday_creation_page(self):
        """
        Opens a dedicated sub-page (Toplevel) for Workday data
        creation tasks.
        • Hides the main window completely when this page opens.
        • Restores the main window when Back is clicked.
        • New window matches the exact size of the main window.
        Contains:
            • Final Census File picker  (Browse + Clear button)
            • Org Info Validation       / Create Org Information
            • Location Validation       / Location Creation
            • Hire Employee Validation  / Hire Employee
            • Contractor Validation     / Create Contractor
            • Assign Roles Validation   / Assign Roles
        """

        tenant = self.auth_data.get("tenant",      "Workday")
        env    = self.auth_data.get("environment", "SANDBOX")

        # ── Step 1: Read main window exact size & position ────
        self.root.update_idletasks()
        main_geometry = self.root.geometry()

        # ── Step 2: Hide the main window completely ───────────
        self.root.withdraw()

        # ── Step 3: Create the new Toplevel window ────────────
        page = ctk.CTkToplevel(self.root)
        self._org_creation_results      = []
        self._location_creation_results = []
        page.title(f"Data Creation in Workday  —  {tenant}")
        page.geometry(main_geometry)
        page.resizable(True, True)
        page.focus_force()

        # Layout — col 0 = tabs, col 1 = log (side by side)
        page.grid_columnconfigure(0, weight=3)
        page.grid_columnconfigure(1, weight=2)
        page.grid_rowconfigure(4, weight=2)
        page.grid_rowconfigure(5, weight=0)
        page.grid_rowconfigure(6, weight=0)

        # ── Environment banner ────────────────────────────────
        # ── Back function defined early for banner use ────────

        def _go_back():
            """Destroy sub-page and restore main window."""
            self._wd_page_log_text = None
            page.destroy()
            self.root.deiconify()
            self.root.focus_force()

        # ── Environment banner ────────────────────────────────
        _banner_color = "#922B21" if env == "PRODUCTION" else "#117A65"
        _banner_text  = (
            f"🔴  PRODUCTION  —  {tenant}"
            if env == "PRODUCTION"
            else f"🟢  SANDBOX  —  {tenant}"
        )

        _banner = ctk.CTkFrame(
            page,
            corner_radius=0,
            fg_color=_banner_color,
            height=55
        )

        _banner.grid(row=0, column=0, columnspan=2, sticky="ew")
        _banner.grid_propagate(False)
        _banner.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(
            _banner,
            text=_banner_text,
            font=ctk.CTkFont(size=14, weight="bold"),
            text_color="#FFFFFF"
        ).grid(row=0, column=0, pady=15)

       
       # ── Title row: Back button + Page title ───────────────

        _title_row = ctk.CTkFrame(page, fg_color="transparent")
        _title_row.grid(
            row=1, column=0, columnspan=2,
            padx=20, pady=(18, 2),
            sticky="ew"
        )

        _title_row.grid_columnconfigure(0, weight=0)   # ← Back button
        _title_row.grid_columnconfigure(1, weight=1)   # ← Title (centre)
        _title_row.grid_columnconfigure(2, weight=0)   # ← Right spacer
        
        ctk.CTkButton(
            _title_row,
            text="← Back",
            width=130,
            height=42,
            fg_color="#566573",
            hover_color="#34495E",
            font=ctk.CTkFont(size=13, weight="bold"),
            command=_go_back
        ).grid(
            row=0, column=0,
            padx=(0, 18),
            sticky="w"
        )

        ctk.CTkLabel(
            _title_row,
            text="🏢  Workday Data Creation",
            font=ctk.CTkFont(size=20, weight="bold"),
            anchor="center"
        ).grid(row=0, column=1, sticky="ew")
      
        # ── Final Census File picker ──────────────────────────
        _file_card = ctk.CTkFrame(page, corner_radius=10)
        _file_card.grid(
            row=3, column=0, columnspan=2,
            padx=30, pady=(0, 10),
            sticky="ew"
        )
        _file_card.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(
            _file_card,
            text="📄  Final Census File:",
            font=ctk.CTkFont(size=13, weight="bold"),
            anchor="w"
        ).grid(
            row=0, column=0,
            padx=(15, 8), pady=16,
            sticky="w"
        )

        # StringVar to hold the chosen file path
        self.final_census_var = tk.StringVar()

        _final_entry = ctk.CTkEntry(
            _file_card,
            textvariable=self.final_census_var,
            placeholder_text="Select Final Census file… (.xlsx / .xlsm)",
            height=36
        )
        _final_entry.grid(
            row=0, column=1,
            padx=(0, 8), pady=16,
            sticky="ew"
        )
        ToolTip(
            _final_entry,
            "Browse to the completed / updated Final Census file.\n"
            "This file will be referenced when creating data\n"
            "in Workday."
        )
        
        # ── Count display variable (single text badge) ────────
        _counts_text_var = tk.StringVar(
            value=(
                "🏢 Company: —  |  🏗️ Business Unit: —  |  💰 Cost Centers: —  |  "
                "🔄 ACQ From: — —  |  📍 Locations: —  |  "
                "👤 Employee: —  |  🔧 Contingent Worker: —"
            )
        )

        def _refresh_census_counts(file_path: str):
            """Background thread: reads all counts and updates single text badge."""
            def _bg():
                _vals = {
                    "company":  "—",
                    "bu":       "—",
                    "cc":       "—",
                    "acq_from": "—",
                    "location": "—",                    
                    "ee":       "—",
                    "cw":       "—",
                }

                def _update_label():
                    txt = (
                        f"🏢 Company: {_vals['company']}  |  "
                        f"🏗️ Business Unit: {_vals['bu']}  |  "
                        f"💰 Cost Centers: {_vals['cc']}  |  "
                        f"🔄 ACQ From: {_vals['acq_from']}  |  "
                        f"📍 Locations: {_vals['location']}  |  "                        
                        f"👤 Employee: {_vals['ee']}  |  "
                        f"🔧 Contingent Worker: {_vals['cw']}"
                    )
                    page.after(0, lambda t=txt: _counts_text_var.set(t))

                # ── Company ───────────────────────────────────
                try:
                    company_extract_from_excel(file_path)
                    _vals["company"] = "1"
                except Exception:
                    _vals["company"] = "0"
                _update_label()

                # ── Business Units ────────────────────────────
                try:
                    _bus = bu_extract_from_excel(file_path)
                    _vals["bu"] = str(len(_bus))
                except Exception:
                    pass
                _update_label()

                # ── Cost Centers ──────────────────────────────
                try:
                    _ccs = cc_extract_from_file(file_path)
                    _vals["cc"] = str(len(_ccs))
                except Exception:
                    pass
                _update_label()
                
                 # ── Acquired From ──────────────────────────────
                try:
                    acquired_from_extract_from_excel(file_path)
                    _vals["acq_from"] = "1"
                except Exception:
                    _vals["acq_from"] = "0"
                _update_label()

                # ── Locations ─────────────────────────────────
                try:
                    _locs = location_extract_from_excel(file_path)
                    _vals["location"] = str(len(_locs))
                except Exception:
                    pass
                _update_label()

                # ── EE + CW row counts ─────────────────────────
                try:
                    _xl  = pd.ExcelFile(file_path)
                    _shs = _xl.sheet_names
                    _ee  = 0
                    _cw  = 0
                    if _shs:
                        _ee = len(
                            pd.read_excel(
                                file_path,
                                sheet_name=_shs[0],
                                header=2,
                                dtype=str
                            ).dropna(how="all")
                        )
                    if len(_shs) > 1:
                        _cw = len(
                            pd.read_excel(
                                file_path,
                                sheet_name=_shs[1],
                                header=2,
                                dtype=str
                            ).dropna(how="all")
                        )
                    _xl.close()
                    _vals["ee"] = str(_ee)
                    _vals["cw"] = str(_cw)
                except Exception:
                    pass
                _update_label()

            threading.Thread(target=_bg, daemon=True).start()
            
        # ── Browse inner function ─────────────────────────────
        def _browse_final_census():
            """Open a file dialog and store the chosen path."""
            curr = (
                os.path.dirname(self.final_census_var.get())
                if self.final_census_var.get()
                else ""
            )
            fn = filedialog.askopenfilename(
                initialdir=curr,
                title="Select Final Census File",
                filetypes=[
                    ("Excel Files", "*.xlsx *.xlsm"),
                    ("All Files",   "*.*")
                ]
            )
            if fn:
                self.final_census_var.set(fn)
                _refresh_census_counts(fn)

        # ── Clear inner function ──────────────────────────────
        def _clear_final_census():
            """Remove the selected file path from the entry."""
            self.final_census_var.set("")
            _counts_text_var.set(
                "🏢 Company: —  |  🏗️ Business Unit: —  |  💰 Cost Centers: —  |  "
                "🔄 ACQ From: —  |  📍 Locations: —  |  "
                "👤 Employee: —  |  🔧 Contingent Worker: —"
            )

        # ── Browse button ─────────────────────────────────────
        ctk.CTkButton(
            _file_card,
            text="📂  Browse",
            width=100,
            height=36,
            fg_color="#2980B9",
            hover_color="#1F618D",
            font=ctk.CTkFont(size=13, weight="bold"),
            command=_browse_final_census
        ).grid(
            row=0, column=2,
            padx=(0, 6), pady=16
        )

        # ── Clear button (NEW) ────────────────────────────────
        ctk.CTkButton(
            _file_card,
            text="✖  Clear",
            width=80,
            height=36,
            fg_color="#7F8C8D",
            hover_color="#5D6D7E",
            font=ctk.CTkFont(size=13, weight="bold"),
            command=_clear_final_census
        ).grid(
            row=0, column=3,
            padx=(0, 15), pady=16
        )
        
        # ── Counts badge — single text row below file entry ───
        ctk.CTkLabel(
            _file_card,
            textvariable=_counts_text_var,
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color="#E74C3C",
            anchor="w"
        ).grid(
            row=1, column=1, columnspan=3,
            padx=(0, 15), pady=(0, 12),
            sticky="w"
        )
        
        # ── Inner action functions for tabs ──────────────────
        def _location_validation():
            self.start_location_simulation()          # ← ADD this body line

        def _location_creation():
            self.start_location_import()       
        

        # ── Single combined content frame (tabs LEFT + log RIGHT) ─
        _content_frame = ctk.CTkFrame(page, corner_radius=12)
        _content_frame.grid(
            row=4, column=0, columnspan=2,
            padx=30, pady=(0, 10),
            sticky="nsew"
        )
        _content_frame.grid_columnconfigure(0, weight=0)
        _content_frame.grid_columnconfigure(1, weight=3)
        _content_frame.grid_columnconfigure(2, weight=2)
        _content_frame.grid_rowconfigure(0, weight=1)

        # ── Vertical navigation sidebar ───────────────────────
        _nav_frame = ctk.CTkFrame(
            _content_frame,
            corner_radius=10,
            width=210
        )
        _nav_frame.grid(
            row=0, column=0,
            padx=(10, 5), pady=10,
            sticky="nsew"
        )
        _nav_frame.grid_propagate(False)
        _nav_frame.grid_columnconfigure(0, weight=1)

        # ── Content panel host ────────────────────────────────
        _panel_host = ctk.CTkFrame(
            _content_frame,
            corner_radius=10,
            fg_color="transparent"
        )
        _panel_host.grid(
            row=0, column=1,
            padx=5, pady=10,
            sticky="nsew"
        )
        _panel_host.grid_columnconfigure(0, weight=1)
        _panel_host.grid_rowconfigure(0, weight=1)

        # ── Tab name list ─────────────────────────────────────
        _tab_names = [
            "🏢 Add Update Org",
            "📍 Location",
        ]

        # ── Create one CTkFrame panel per tab (all hidden) ───
        _panels = {}
        for _tn in _tab_names:
            _pf = ctk.CTkFrame(
                _panel_host, corner_radius=10
            )
            _pf.grid(row=0, column=0, sticky="nsew")
            _pf.grid_columnconfigure(0, weight=1)
            _pf.grid_remove()
            _panels[_tn] = _pf

        # ── Nav buttons dict + switch function ────────────────
        _nav_btns  = {}
        _tab_badges = {tn: "" for tn in _tab_names}

        def _set_tab_badge(tab_name: str, badge: str):
            _tab_badges[tab_name] = badge
            _refresh_nav_labels()

        def _refresh_nav_labels():
            for _bn, _bb in _nav_btns.items():
                _badge = _tab_badges.get(_bn, "")
                _bb.configure(text=f"{_bn}  {_badge}".strip())

        def _switch_tab(name: str):
            for _pn, _pf in _panels.items():
                if _pn == name:
                    _pf.grid()
                else:
                    _pf.grid_remove()
            for _bn, _bb in _nav_btns.items():
                _bb.configure(
                    fg_color=(
                        "#7D3C98" if _bn == name else "#2C3E50"
                    ),
                    hover_color=(
                        "#6C3483" if _bn == name else "#34495E"
                    )
                )

        # ── Sidebar header ────────────────────────────────────
        ctk.CTkLabel(
            _nav_frame,
            text="⚙️  Actions",
            font=ctk.CTkFont(size=13, weight="bold"),
            anchor="w"
        ).grid(
            row=0, column=0,
            padx=15, pady=(15, 8),
            sticky="w"
        )
        ctk.CTkFrame(
            _nav_frame, height=1, fg_color="#404040"
        ).grid(
            row=1, column=0,
            padx=10, pady=(0, 8),
            sticky="ew"
        )

        # ── One nav button per tab ────────────────────────────
        for _i, _tn in enumerate(_tab_names):
            _b = ctk.CTkButton(
                _nav_frame,
                text=_tn,
                font=ctk.CTkFont(size=13, weight="bold"),
                fg_color="#2C3E50",
                hover_color="#34495E",
                height=44,
                corner_radius=8,
                anchor="w",
                command=lambda t=_tn: _switch_tab(t)
            )
            _b.grid(
                row=_i + 2, column=0,
                padx=10, pady=(0, 6),
                sticky="ew"
            )
            _nav_btns[_tn] = _b        

        # ── Divider line ───────────────────────────────────────
        ctk.CTkFrame(
            _nav_frame, height=1, fg_color="#404040"
        ).grid(
            row=9, column=0,
            padx=10, pady=(8, 4),
            sticky="ew"
        )



        # ── Step 2 single button ───────────────────────────────
        _step2_btn = ctk.CTkButton(
            _nav_frame,
            text="🚀  Step 2  —  Create Worker Data",
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color="#1A5276",
            hover_color="#154360",
            text_color="#F2F4F4",
            height=44,
            corner_radius=8,
            anchor="w",
            command=self.open_step_2_acquisition_load     # ← FIXED
        )

        _step2_btn.grid(
            row=10,
            column=0,
            padx=10,
            pady=(0, 4),
            sticky="ew"
        )
        
        
        # ── Show Org Info tab by default ──────────────────────
        _switch_tab("🏢 Add Update Org")

        # ══════════════════════════════════════════════════════
        # TAB 1 — Org Info
        # ══════════════════════════════════════════════════════
        _tab1 = _panels["🏢 Add Update Org"]
        _tab1.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(
            _tab1,
            text="🏢  Add Update Org (Company + Cost Centers + BU + Acquired From)",
            font=ctk.CTkFont(size=13, weight="bold"),
            anchor="w"
        ).grid(
            row=0, column=0,
            padx=15, pady=(10, 4),
            sticky="w"
        )

        self.cc_sim_btn = ctk.CTkButton(
            _tab1,
            text="🔍  Org Info Validation",
            font=ctk.CTkFont(size=14, weight="bold"),
            fg_color="#7D3C98",
            hover_color="#6C3483",
            height=30,
            corner_radius=8,
            command=self.start_cost_center_simulation
        )
        self.cc_sim_btn.grid(
            row=1, column=0,
            padx=15, pady=(4, 6),
            sticky="ew"
        )
        ToolTip(
            self.cc_sim_btn,
            "CHECK Workday — read-only.\n"
            "Reports what WILL happen without creating anything."
        )

        self.cc_btn = ctk.CTkButton(
            _tab1,
            text="🏢  Create Org Information",
            font=ctk.CTkFont(size=14, weight="bold"),
            fg_color="#2980B9",
            hover_color="#1F618D",
            height=30,
            corner_radius=8,
            command=self.start_cost_center_import
        )
        self.cc_btn.grid(
            row=2, column=0,
            padx=15, pady=(0, 10),
            sticky="ew"
        )
        ToolTip(
            self.cc_btn,
            "LIVE MODE — Creates Company + Cost Centers in Workday.\n"
            "Run Validation first to check for issues."
        )

        # ══════════════════════════════════════════════════════
        # TAB 2 — Location
        # ══════════════════════════════════════════════════════
        _tab2 = _panels["📍 Location"]
        _tab2.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            _tab2,
            text="📍  Location",
            font=ctk.CTkFont(size=13, weight="bold"),
            anchor="w"
        ).grid(
            row=0, column=0,
            padx=15, pady=(10, 4),
            sticky="w"
        )

        self.loc_sim_btn = ctk.CTkButton(
            _tab2,
            text="🔍  Location Validation",
            font=ctk.CTkFont(size=14, weight="bold"),
            fg_color="#7D3C98",
            hover_color="#6C3483",
            height=30,
            corner_radius=8,
            command=_location_validation
        )
        self.loc_sim_btn.grid(
            row=1, column=0,
            padx=15, pady=(4, 6),
            sticky="ew"
        )
        ToolTip(
            self.loc_sim_btn,
            "CHECK Workday — read-only.\n"
            "Reports which Locations will be created or skipped."
        )

        self.loc_btn = ctk.CTkButton(
            _tab2,
            text="📍  Create Location",
            font=ctk.CTkFont(size=14, weight="bold"),
            fg_color="#2980B9",
            hover_color="#1F618D",
            height=30,
            corner_radius=8,
            command=_location_creation
        )
        self.loc_btn.grid(
            row=2, column=0,
            padx=15, pady=(0, 10),
            sticky="ew"
        )
        ToolTip(
            self.loc_btn,
            "LIVE MODE — Creates Work Locations in Workday.\n"
            "Run Validation first to check for issues."
        )
        
       
        # ── Live Log Frame ────────────────────────────────────
        _log_outer = ctk.CTkFrame(_content_frame, corner_radius=10)
        _log_outer.grid(
            row=0, column=2,
            padx=(5, 10), pady=10,
            sticky="nsew"
        )
        _log_outer.grid_columnconfigure(0, weight=1)
        _log_outer.grid_rowconfigure(1, weight=1)

        _log_hdr = ctk.CTkFrame(_log_outer, fg_color="transparent")
        _log_hdr.grid(
            row=0, column=0,
            padx=15, pady=(10, 4),
            sticky="ew"
        )
        _log_hdr.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            _log_hdr,
            text="📜 Live Operation Log:",
            font=ctk.CTkFont(size=13, weight="bold")
        ).grid(row=0, column=0, sticky="w")

        def _clear_page_log():
            if (hasattr(self, '_wd_page_log_text')
                    and self._wd_page_log_text is not None):
                try:
                    self._wd_page_log_text.config(state='normal')
                    self._wd_page_log_text.delete(1.0, tk.END)
                    self._wd_page_log_text.config(state='disabled')
                except Exception:
                    pass

        def _save_page_log():
            if (hasattr(self, '_wd_page_log_text')
                    and self._wd_page_log_text is not None):
                try:
                    content = self._wd_page_log_text.get(
                        1.0, tk.END
                    ).strip()
                    if not content:
                        messagebox.showinfo(
                            "Save Log", "Log is empty — nothing to save."
                        )
                        return
                    _save_path = filedialog.asksaveasfilename(
                        defaultextension=".txt",
                        filetypes=[("Text Files", "*.txt")],
                        initialfile=(
                            f"WD_OperationLog_"
                            f"{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}"
                            f".txt"
                        )
                    )
                    if _save_path:
                        with open(_save_path, "w", encoding="utf-8") as _fh:
                            _fh.write(content)
                        messagebox.showinfo(
                            "Log Saved", f"✅ Log saved to:\n{_save_path}"
                        )
                except Exception as _save_err:
                    messagebox.showerror("Save Failed", str(_save_err))

        def _copy_page_log():
            if (hasattr(self, '_wd_page_log_text')
                    and self._wd_page_log_text is not None):
                try:
                    content = self._wd_page_log_text.get(
                        1.0, tk.END
                    ).strip()
                    if content:
                        page.clipboard_clear()
                        page.clipboard_append(content)
                        messagebox.showinfo(
                            "Copied", "✅ Log copied to clipboard!"
                        )
                    else:
                        messagebox.showinfo(
                            "Empty", "Log is empty — nothing to copy."
                        )
                except Exception:
                    pass

        ctk.CTkButton(
            _log_hdr, text="🗑️ Clear", width=65, height=24,
            fg_color="#7F8C8D", hover_color="#5D6D7E",
            command=_clear_page_log
        ).grid(row=0, column=1, padx=(5, 2))

        ctk.CTkButton(
            _log_hdr, text="💾 Save", width=65, height=24,
            fg_color="#27AE60", hover_color="#1E8449",
            command=_save_page_log
        ).grid(row=0, column=2, padx=(2, 2))

        ctk.CTkButton(
            _log_hdr, text="📋 Copy", width=65, height=24,
            fg_color="#2471A3", hover_color="#1A5276",
            command=_copy_page_log
        ).grid(row=0, column=3, padx=(2, 0))

        self._wd_page_log_text = tk.Text(
            _log_outer,
            bg="#1e1e1e", fg="#d4d4d4",
            font=("Consolas", 10),
            relief="flat", padx=10, pady=10,
            state='disabled', height=10
        )
        self._wd_page_log_text.grid(
            row=1, column=0,
            padx=15, pady=(0, 15),
            sticky="nsew"
        )
        _log_sb = ctk.CTkScrollbar(
            _log_outer, command=self._wd_page_log_text.yview
        )
        _log_sb.grid(row=1, column=1, sticky="ns", pady=(0, 15))
        self._wd_page_log_text.configure(yscrollcommand=_log_sb.set)

        self._wd_page_log_text.tag_config(
            'error', foreground='#ff5555',
            font=("Consolas", 10, "bold")
        )
        self._wd_page_log_text.tag_config(
            'warning', foreground='#ffb86c',
            font=("Consolas", 10, "bold")
        )
        self._wd_page_log_text.tag_config('success', foreground='#50fa7b')
        self._wd_page_log_text.tag_config(
            'stage', foreground='#8be9fd',
            font=("Consolas", 10, "bold")
        )
        self._wd_page_log_text.tag_config(
            'sim', foreground='#bd93f9',
            font=("Consolas", 10, "bold")
        )
        self._wd_page_log_text.tag_config(
            'workday', foreground='#f1c40f',
            font=("Consolas", 10, "bold")
        )

        self.log(
            "📜 Live Operation Log ready — "
            "click any Validation or Create button above."
        )

        # ── Validation Reports Frame (Row 5) ─────────────────
        _report_frame = ctk.CTkFrame(page, corner_radius=12)
        _report_frame.grid(
            row=5, column=0, columnspan=2,
            padx=30, pady=(0, 6),
            sticky="ew"
        )
        _report_frame.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            _report_frame,
            text="📊  Validation & Reports",
            font=ctk.CTkFont(size=13, weight="bold"),
            anchor="w"
        ).grid(row=0, column=0, padx=15, pady=(12, 6), sticky="w")

        def _export_all_reports():
            """
            Builds a formatted multi-tab Excel report from actual
            creation results (Org + Location).
            Only populated after 🏢 Create Org or 📍 Create Location runs.
            Validation-only runs are NOT included.
            """
            org_results = getattr(self, '_org_creation_results', [])
            loc_results = getattr(self, '_location_creation_results', [])

            if not org_results and not loc_results:
                messagebox.showinfo(
                    "No Creation Data Yet",
                    "No creation results found.\n\n"
                    "This report only captures LIVE creation runs:\n"
                    "  • 🏢  Create Org Information\n"
                    "  • 📍  Create Location\n\n"
                    "Validation-only runs are NOT included.\n\n"
                    "Run a creation first, then click Export."
                )
                return

            _ts = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            _src = (
                self.final_census_var.get().strip()
                if hasattr(self, "final_census_var") else ""
            )
            _report_dir = (
                _get_report_dir(_src)
                if _src and os.path.exists(_src)
                else os.path.expanduser("~")
            )
            _save_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx",
                filetypes=[("Excel Files", "*.xlsx")],
                initialfile=f"Creation_Report_Merged_{_ts}.xlsx",
                initialdir=_report_dir,
                title="Save Merged Creation Report As…"
            )
            if not _save_path:
                return

            try:
                # ── Shared style constants ─────────────────────────────
                _HDR_FILL  = PatternFill(
                    start_color="1F4E78", end_color="1F4E78",
                    fill_type="solid"
                )
                _HDR_FONT  = Font(
                    name="Segoe UI", size=11,
                    bold=True, color="FFFFFF"
                )
                _HDR_ALIGN = Alignment(
                    horizontal="center", vertical="center"
                )

                _STATUS_FILL = {
                    "SUCCESS":     PatternFill(start_color="D4EFDF", end_color="D4EFDF", fill_type="solid"),
                    "CREATED":     PatternFill(start_color="D4EFDF", end_color="D4EFDF", fill_type="solid"),
                    "EXISTS":      PatternFill(start_color="EBF5FB", end_color="EBF5FB", fill_type="solid"),
                    "SKIPPED":     PatternFill(start_color="FEF9E7", end_color="FEF9E7", fill_type="solid"),
                    "EXISTS_SKIP": PatternFill(start_color="FEF9E7", end_color="FEF9E7", fill_type="solid"),
                    "FAILED":      PatternFill(start_color="FADBD8", end_color="FADBD8", fill_type="solid"),
                    "ERROR":       PatternFill(start_color="FADBD8", end_color="FADBD8", fill_type="solid"),
                }
                _STATUS_FONT = {
                    "SUCCESS":     Font(name="Segoe UI", size=10, color="145A32"),
                    "CREATED":     Font(name="Segoe UI", size=10, color="145A32"),
                    "EXISTS":      Font(name="Segoe UI", size=10, color="1A5276"),
                    "SKIPPED":     Font(name="Segoe UI", size=10, color="7E5109"),
                    "EXISTS_SKIP": Font(name="Segoe UI", size=10, color="7E5109"),
                    "FAILED":      Font(name="Segoe UI", size=10, color="78281F"),
                    "ERROR":       Font(name="Segoe UI", size=10, color="78281F"),
                }
                _DEFAULT_FONT = Font(name="Segoe UI", size=10)
                _DEFAULT_FILL = PatternFill(fill_type=None)

                _TOTAL_FILL = PatternFill(
                    start_color="1F4E78", end_color="1F4E78",
                    fill_type="solid"
                )
                _TOTAL_FONT = Font(
                    name="Segoe UI", size=11,
                    bold=True, color="FFFFFF"
                )

                def _apply_title(ws, text, ncols, bg="17202A"):
                    ws.merge_cells(f"A1:{get_column_letter(ncols)}1")
                    c = ws["A1"]
                    c.value = text
                    c.font  = Font(
                        name="Segoe UI", size=13,
                        bold=True, color="FFFFFF"
                    )
                    c.fill  = PatternFill(
                        start_color=bg, end_color=bg,
                        fill_type="solid"
                    )
                    c.alignment = Alignment(
                        horizontal="center", vertical="center"
                    )
                    ws.row_dimensions[1].height = 40

                def _apply_legend(ws, row, ncols):
                    items = [
                        ("✅ GREEN  = Created / Success",  "D4EFDF", "145A32"),
                        ("🟡 YELLOW = Skipped (Already Exists)", "FEF9E7", "7E5109"),
                        ("🔵 BLUE   = Exists (Company)",   "EBF5FB", "1A5276"),
                        ("🔴 RED    = Failed / Error",     "FADBD8", "78281F"),
                    ]
                    for ci, (lbl, bg, fg) in enumerate(items, start=1):
                        if ci > ncols:
                            break
                        cell = ws.cell(row=row, column=ci)
                        cell.value = lbl
                        cell.font  = Font(
                            name="Segoe UI", size=10,
                            bold=True, color=fg
                        )
                        cell.fill  = PatternFill(
                            start_color=bg, end_color=bg,
                            fill_type="solid"
                        )
                        cell.alignment = Alignment(
                            horizontal="center", vertical="center"
                        )
                    ws.row_dimensions[row].height = 22

                def _apply_group_header(ws, row, label, ncols, bg="2C3E50"):
                    ws.merge_cells(
                        f"A{row}:{get_column_letter(ncols)}{row}"
                    )
                    c = ws.cell(row=row, column=1)
                    c.value = label
                    c.font  = Font(
                        name="Segoe UI", size=11,
                        bold=True, color="FFFFFF"
                    )
                    c.fill  = PatternFill(
                        start_color=bg, end_color=bg,
                        fill_type="solid"
                    )
                    c.alignment = Alignment(
                        horizontal="left", vertical="center"
                    )
                    ws.row_dimensions[row].height = 24

                def _apply_totals_row(ws, row, text, ncols):
                    ws.merge_cells(
                        f"A{row}:{get_column_letter(ncols)}{row}"
                    )
                    c = ws.cell(row=row, column=1)
                    c.value     = text
                    c.font      = _TOTAL_FONT
                    c.fill      = _TOTAL_FILL
                    c.alignment = Alignment(
                        horizontal="center", vertical="center"
                    )
                    ws.row_dimensions[row].height = 26

                def _style_data_row(ws, row, status, ncols):
                    _f = _STATUS_FILL.get(status, _DEFAULT_FILL)
                    _t = _STATUS_FONT.get(status, _DEFAULT_FONT)
                    for c in range(1, ncols + 1):
                        cell = ws.cell(row=row, column=c)
                        if _f.fill_type:
                            cell.fill = _f
                        cell.font      = _t
                        cell.alignment = Alignment(
                            vertical="center",
                            horizontal=(
                                "center" if c <= 2 else "left"
                            )
                        )
                    ws.row_dimensions[row].height = 20

                wb = openpyxl.Workbook()

                # ══════════════════════════════════════════════════
                # TAB 1 — SUMMARY
                # ══════════════════════════════════════════════════
                ws_sum = wb.active
                ws_sum.title = "Summary"

                _apply_title(
                    ws_sum,
                    f"Workday Creation Report  —  "
                    f"{datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
                    6
                )

                ws_sum.append([])   # blank row 2

                # Legend row 3
                _apply_legend(ws_sum, 3, 6)

                ws_sum.append([])   # blank row 4

                # Headers row 5
                _sum_headers = [
                    "Section", "Record Type",
                    "Total", "✅ Success", "⏭ Skipped", "❌ Failed"
                ]
                ws_sum.append(_sum_headers)
                for ci in range(1, 7):
                    c = ws_sum.cell(row=5, column=ci)
                    c.fill      = _HDR_FILL
                    c.font      = _HDR_FONT
                    c.alignment = _HDR_ALIGN
                ws_sum.row_dimensions[5].height = 24
                ws_sum.auto_filter.ref = "A5:F5"
                ws_sum.freeze_panes    = "A6"

                _data_start_sum = 6

                # Org summary rows
                if org_results:
                    _type_map = {}
                    for _r in org_results:
                        _tp = _r.get("Type", "OTHER")
                        if _tp not in _type_map:
                            _type_map[_tp] = {
                                "total": 0,
                                "success": 0,
                                "skipped": 0,
                                "failed":  0
                            }
                        _type_map[_tp]["total"] += 1
                        _st = _r.get("Status", "")
                        if _st in ("SUCCESS", "CREATED", "EXISTS"):
                            _type_map[_tp]["success"] += 1
                        elif _st in ("SKIPPED",):
                            _type_map[_tp]["skipped"] += 1
                        elif _st in ("FAILED", "ERROR"):
                            _type_map[_tp]["failed"] += 1

                    _type_labels = {
                        "COMPANY":       "🏢  Company",
                        "BUSINESS_UNIT": "🏗️  Business Unit",
                        "COST_CENTER":   "💰  Cost Center",
                        "ACQUIRED_FROM": "🔄  Acquired From",
                    }
                    for _tp, _cts in _type_map.items():
                        ws_sum.append([
                            "🏢 Org Creation",
                            _type_labels.get(_tp, _tp),
                            _cts["total"],
                            _cts["success"],
                            _cts["skipped"],
                            _cts["failed"],
                        ])
                        _row = ws_sum.max_row
                        if _cts["success"] > 0:
                            ws_sum.cell(row=_row, column=4).fill = PatternFill(
                                start_color="D4EFDF", end_color="D4EFDF",
                                fill_type="solid"
                            )
                            ws_sum.cell(row=_row, column=4).font = Font(
                                name="Segoe UI", size=10,
                                color="145A32", bold=True
                            )
                        if _cts["failed"] > 0:
                            ws_sum.cell(row=_row, column=6).fill = PatternFill(
                                start_color="FADBD8", end_color="FADBD8",
                                fill_type="solid"
                            )
                            ws_sum.cell(row=_row, column=6).font = Font(
                                name="Segoe UI", size=10,
                                color="78281F", bold=True
                            )

                # Location summary row
                if loc_results:
                    _ls  = sum(
                        1 for r in loc_results
                        if r.get("Status") in ("SUCCESS", "CREATED")
                    )
                    _lsk = sum(
                        1 for r in loc_results
                        if r.get("Status") == "SKIPPED"
                    )
                    _lf  = sum(
                        1 for r in loc_results
                        if r.get("Status") in ("FAILED", "ERROR")
                    )
                    ws_sum.append([
                        "📍 Location Creation",
                        "📍  Location",
                        len(loc_results),
                        _ls, _lsk, _lf
                    ])
                    _row = ws_sum.max_row
                    if _ls > 0:
                        ws_sum.cell(row=_row, column=4).fill = PatternFill(
                            start_color="D4EFDF", end_color="D4EFDF",
                            fill_type="solid"
                        )
                        ws_sum.cell(row=_row, column=4).font = Font(
                            name="Segoe UI", size=10,
                            color="145A32", bold=True
                        )
                    if _lf > 0:
                        ws_sum.cell(row=_row, column=6).fill = PatternFill(
                            start_color="FADBD8", end_color="FADBD8",
                            fill_type="solid"
                        )
                        ws_sum.cell(row=_row, column=6).font = Font(
                            name="Segoe UI", size=10,
                            color="78281F", bold=True
                        )

                # Grand totals row
                _grand_total = len(org_results) + len(loc_results)
                _grand_s  = sum(
                    1 for r in org_results + loc_results
                    if r.get("Status") in ("SUCCESS", "CREATED", "EXISTS")
                )
                _grand_sk = sum(
                    1 for r in org_results + loc_results
                    if r.get("Status") == "SKIPPED"
                )
                _grand_f  = sum(
                    1 for r in org_results + loc_results
                    if r.get("Status") in ("FAILED", "ERROR")
                )
                _tot_row = ws_sum.max_row + 1
                ws_sum.append([
                    "GRAND TOTAL", "ALL",
                    _grand_total, _grand_s, _grand_sk, _grand_f
                ])
                for ci in range(1, 7):
                    c = ws_sum.cell(row=_tot_row, column=ci)
                    c.fill      = _TOTAL_FILL
                    c.font      = _TOTAL_FONT
                    c.alignment = Alignment(
                        horizontal="center", vertical="center"
                    )
                ws_sum.row_dimensions[_tot_row].height = 26

                for _col in ws_sum.columns:
                    _ml = max(
                        (len(str(_c.value or ""))
                         for _c in _col if _c.row > 1),
                        default=10
                    )
                    ws_sum.column_dimensions[
                        get_column_letter(_col[0].column)
                    ].width = min(max(_ml + 4, 14), 45)

                # ══════════════════════════════════════════════════
                # TAB 2 — ORG CREATION DETAIL
                # ══════════════════════════════════════════════════
                if org_results:
                    ws_org = wb.create_sheet("Org Creation")

                    _org_hdrs = [
                        "Type", "Name", "Reference ID", "WID",
                        "Status", "Action", "Error",
                        "Included In", "Incl. Status", "Note"
                    ]
                    _nc_org = len(_org_hdrs)

                    _apply_title(
                        ws_org,
                        "🏢  Org Creation  —  "
                        "Company + Business Units + Cost Centers + Acquired From",
                        _nc_org,
                        bg="1A5276"
                    )

                    ws_org.append([])          # row 2 blank
                    _apply_legend(ws_org, 3, _nc_org)
                    ws_org.append([])          # row 4 blank

                    # Headers row 5
                    ws_org.append(_org_hdrs)
                    for ci in range(1, _nc_org + 1):
                        c = ws_org.cell(row=5, column=ci)
                        c.fill      = _HDR_FILL
                        c.font      = _HDR_FONT
                        c.alignment = _HDR_ALIGN
                    ws_org.row_dimensions[5].height = 24
                    ws_org.auto_filter.ref = (
                        f"A5:{get_column_letter(_nc_org)}5"
                    )
                    ws_org.freeze_panes = "A6"

                    _cur_type   = None
                    _drow_org   = 6

                    _TYPE_BG = {
                        "COMPANY":       "154360",
                        "BUSINESS_UNIT": "1E8449",
                        "COST_CENTER":   "7D3C98",
                        "ACQUIRED_FROM": "B7950B",
                    }
                    _TYPE_LABEL = {
                        "COMPANY":       "🏢  COMPANY",
                        "BUSINESS_UNIT": "🏗️  BUSINESS UNITS",
                        "COST_CENTER":   "💰  COST CENTERS",
                        "ACQUIRED_FROM": "🔄  ACQUIRED FROM",
                    }

                    for rec in org_results:
                        _rtype  = rec.get("Type", "OTHER")
                        _status = rec.get("Status", "")

                        # Group separator row
                        if _rtype != _cur_type:
                            _cur_type = _rtype
                            _apply_group_header(
                                ws_org, _drow_org,
                                _TYPE_LABEL.get(_rtype, _rtype),
                                _nc_org,
                                bg=_TYPE_BG.get(_rtype, "2C3E50")
                            )
                            _drow_org += 1

                        ws_org.append([
                            _rtype,
                            rec.get("Name",               ""),
                            rec.get("Reference_ID",       ""),
                            rec.get("WID",                ""),
                            _status,
                            rec.get("Action",             ""),
                            rec.get("Error",              ""),
                            rec.get("Included_In",        ""),
                            rec.get("Included_In_Status", ""),
                            rec.get("Note",               ""),
                        ])
                        _style_data_row(
                            ws_org, _drow_org, _status, _nc_org
                        )
                        _drow_org += 1

                    # Blank spacer
                    ws_org.append([""] * _nc_org)
                    _drow_org += 1

                    # Totals row
                    _os = sum(
                        1 for r in org_results
                        if r.get("Status") in (
                            "SUCCESS", "CREATED", "EXISTS"
                        )
                    )
                    _osk = sum(
                        1 for r in org_results
                        if r.get("Status") == "SKIPPED"
                    )
                    _of = sum(
                        1 for r in org_results
                        if r.get("Status") in ("FAILED", "ERROR")
                    )
                    _apply_totals_row(
                        ws_org, _drow_org,
                        f"TOTAL: {len(org_results)} records   |   "
                        f"✅ Success/Exists: {_os}   |   "
                        f"⏭ Skipped: {_osk}   |   "
                        f"❌ Failed: {_of}",
                        _nc_org
                    )

                    # Fixed column widths
                    for _ci, _w in enumerate(
                        [18, 36, 28, 36, 14, 22, 42, 20, 16, 30],
                        start=1
                    ):
                        ws_org.column_dimensions[
                            get_column_letter(_ci)
                        ].width = _w

                # ══════════════════════════════════════════════════
                # TAB 3 — LOCATION CREATION DETAIL
                # ══════════════════════════════════════════════════
                if loc_results:
                    ws_loc = wb.create_sheet("Location Creation")

                    _loc_hdrs = [
                        "Type", "Location Name", "WID",
                        "Status", "Action", "Error", "Note"
                    ]
                    _nc_loc = len(_loc_hdrs)

                    _apply_title(
                        ws_loc,
                        "📍  Location Creation Results",
                        _nc_loc,
                        bg="1A5276"
                    )

                    ws_loc.append([])           # row 2 blank
                    _apply_legend(ws_loc, 3, _nc_loc)
                    ws_loc.append([])           # row 4 blank

                    # Group header
                    _apply_group_header(
                        ws_loc, 5,
                        "📍  LOCATIONS  (Human_Resources API)",
                        _nc_loc, bg="2980B9"
                    )

                    # Column headers row 6
                    ws_loc.append(_loc_hdrs)
                    for ci in range(1, _nc_loc + 1):
                        c = ws_loc.cell(row=6, column=ci)
                        c.fill      = _HDR_FILL
                        c.font      = _HDR_FONT
                        c.alignment = _HDR_ALIGN
                    ws_loc.row_dimensions[6].height = 24
                    ws_loc.auto_filter.ref = (
                        f"A6:{get_column_letter(_nc_loc)}6"
                    )
                    ws_loc.freeze_panes = "A7"

                    _drow_loc = 7
                    for rec in loc_results:
                        _status = rec.get("Status", "")
                        ws_loc.append([
                            rec.get("Type",   "LOCATION"),
                            rec.get("Name",   ""),
                            rec.get("WID",    ""),
                            _status,
                            rec.get("Action", ""),
                            rec.get("Error",  ""),
                            rec.get("Note",   ""),
                        ])
                        _style_data_row(
                            ws_loc, _drow_loc, _status, _nc_loc
                        )
                        _drow_loc += 1

                    # Blank spacer
                    ws_loc.append([""] * _nc_loc)
                    _drow_loc += 1

                    # Totals row
                    _ls  = sum(
                        1 for r in loc_results
                        if r.get("Status") in ("SUCCESS", "CREATED")
                    )
                    _lsk = sum(
                        1 for r in loc_results
                        if r.get("Status") == "SKIPPED"
                    )
                    _lf  = sum(
                        1 for r in loc_results
                        if r.get("Status") in ("FAILED", "ERROR")
                    )
                    _apply_totals_row(
                        ws_loc, _drow_loc,
                        f"TOTAL: {len(loc_results)} locations   |   "
                        f"✅ Created: {_ls}   |   "
                        f"⏭ Skipped: {_lsk}   |   "
                        f"❌ Failed: {_lf}",
                        _nc_loc
                    )

                    for _ci, _w in enumerate(
                        [14, 42, 36, 14, 22, 46, 32],
                        start=1
                    ):
                        ws_loc.column_dimensions[
                            get_column_letter(_ci)
                        ].width = _w

                # ── Save & open ────────────────────────────────────
                wb.save(_save_path)
                wb.close()

                self.log(
                    f"\n✅ Merged Creation Report saved:\n"
                    f"   {_save_path}\n"
                    f"   Tabs: Summary"
                    + (" | Org Creation" if org_results else "")
                    + (" | Location Creation" if loc_results else "")
                )

                messagebox.showinfo(
                    "✅  Merged Report Saved",
                    f"Creation Report exported!\n\n"
                    f"📂  {os.path.basename(_save_path)}\n\n"
                    f"Tabs in this report:\n"
                    f"  📊  Summary\n"
                    + (f"  🏢  Org Creation  ({len(org_results)} records)\n"
                       if org_results else "")
                    + (f"  📍  Location Creation  ({len(loc_results)} records)\n"
                       if loc_results else "")
                    + f"\nOpening file now…"
                )

                try:
                    if platform.system() == "Windows":
                        os.startfile(_save_path)
                    elif platform.system() == "Darwin":
                        subprocess.Popen(["open", _save_path])
                    else:
                        subprocess.Popen(["xdg-open", _save_path])
                except Exception:
                    pass

            except Exception as _ex:
                self.log(f"❌ Merged report export failed: {_ex}")
                messagebox.showerror(
                    "Export Failed",
                    f"Could not create report:\n\n{_ex}"
                )
        
        ctk.CTkButton(
            _report_frame,
            text="📤  Export All Reports — Merged Excel",
            font=ctk.CTkFont(size=13, weight="bold"),
            fg_color="#117A65", hover_color="#0E6655",
            height=38, corner_radius=8,
            command=_export_all_reports
        ).grid(row=1, column=0, padx=15, pady=(0, 15), sticky="ew")

        # ── Final Acquisition Report Frame (Row 6) ────────────
        _final_report_frame = ctk.CTkFrame(
            page, corner_radius=12,
            fg_color="#1C1C2E",
            border_width=1, border_color="#8E44AD"
        )
        _final_report_frame.grid(
            row=6, column=0, columnspan=2,
            padx=30, pady=(0, 12), sticky="ew"
        )
        _final_report_frame.grid_columnconfigure(0, weight=1)

        _final_hdr_row = ctk.CTkFrame(
            _final_report_frame, fg_color="transparent"
        )
        _final_hdr_row.grid(
            row=0, column=0, padx=15, pady=(12, 4), sticky="ew"
        )
        _final_hdr_row.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            _final_hdr_row,
            text="📋  Final Acquisition Report",
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color="#C39BD3", anchor="w"
        ).grid(row=0, column=0, sticky="w")

        ctk.CTkLabel(
            _final_hdr_row,
            text=(
                "Run this report AFTER all data has been created "
                "in Workday to review the full acquisition."
            ),
            font=ctk.CTkFont(size=10),
            text_color="#888888", anchor="w", wraplength=700
        ).grid(row=1, column=0, pady=(2, 0), sticky="w")

        def _run_acquisition_report():
            """
            Opens a parameter dialog, calls the Workday RaaS endpoint
            for NEW_Acquisition_-_Review_by_Acquired_Company, streams
            the response as an Excel/CSV file, and offers a Download dialog.

            RaaS URL format:
              https://{host}/ccx/service/customreport2/{tenant}/{username}/{report_name}
              ?format=xlsx&{prompt1}={val1}&{prompt2}={val2}

            Auth: HTTP Basic  →  username@tenant : password
            """
            if self.auth_data.get("bypassed"):
                messagebox.showerror(
                    "Not Connected",
                    "Please log in with valid Workday credentials\n"
                    "to run the Acquisition Report."
                )
                return

            if not WORKDAY_LIBS_AVAILABLE:
                messagebox.showerror(
                    "Missing Libraries",
                    "Install required libraries:\n\n"
                    "    pip install requests lxml\n\n"
                    "Then restart the application."
                )
                return

            # ── Build the dialog ───────────────────────────────────
            _rpt_win = ctk.CTkToplevel(page)
            _rpt_win.title(
                "NEW Acquisition – Review by Acquired Company"
            )
            _rpt_win.geometry("620x560")
            _rpt_win.resizable(False, True)
            _rpt_win.attributes("-topmost", True)
            _rpt_win.grab_set()
            _rpt_win.grid_columnconfigure(1, weight=1)

            # ── Environment banner ─────────────────────────────────
            _env         = self.auth_data.get("environment", "SANDBOX")
            _bnr_color   = "#922B21" if _env == "PRODUCTION" else "#1A5276"
            _bnr_text    = (
                f"🔴  PRODUCTION  —  "
                f"{self.auth_data.get('tenant', '')}"
                if _env == "PRODUCTION"
                else f"🟢  SANDBOX  —  "
                     f"{self.auth_data.get('tenant', '')}"
            )
            _bnr = ctk.CTkFrame(
                _rpt_win, corner_radius=0,
                fg_color=_bnr_color, height=50
            )
            _bnr.grid(
                row=0, column=0, columnspan=2, sticky="ew"
            )
            _bnr.grid_propagate(False)
            _bnr.grid_columnconfigure(0, weight=1)
            ctk.CTkLabel(
                _bnr, text=_bnr_text,
                font=ctk.CTkFont(size=12, weight="bold"),
                text_color="#FFFFFF"
            ).grid(row=0, column=0, pady=14)

            # ── Title ──────────────────────────────────────────────
            ctk.CTkLabel(
                _rpt_win,
                text="📊  NEW Acquisition — Review by Acquired Company",
                font=ctk.CTkFont(size=14, weight="bold"),
                anchor="w"
            ).grid(
                row=1, column=0, columnspan=2,
                padx=20, pady=(16, 2), sticky="w"
            )
            ctk.CTkLabel(
                _rpt_win,
                text=(
                    "Enter parameters below then click  ▶ Run Report.\n"
                    "The Excel file will be downloaded automatically."
                ),
                font=ctk.CTkFont(size=11),
                text_color="gray",
                anchor="w", justify="left"
            ).grid(
                row=2, column=0, columnspan=2,
                padx=20, pady=(0, 8), sticky="w"
            )
            ctk.CTkFrame(
                _rpt_win, height=1, fg_color="#404040"
            ).grid(
                row=3, column=0, columnspan=2,
                sticky="ew", pady=(0, 12)
            )

            # ── Parameter rows ─────────────────────────────────────
            def _lbl(text, row):
                ctk.CTkLabel(
                    _rpt_win, text=text,
                    font=ctk.CTkFont(size=12), anchor="w"
                ).grid(
                    row=row, column=0,
                    padx=(20, 12), pady=(0, 10), sticky="w"
                )

            # ── Acquired From ──────────────────────────────────────
            _lbl("Acquired From  *", 4)
            _acq_from_var = tk.StringVar()
            # Pre-fill from census file if available
            try:
                _src = (
                    self.final_census_var.get().strip()
                    if hasattr(self, "final_census_var") else ""
                )
                if _src and os.path.exists(_src):
                    _af = acquired_from_extract_from_excel(_src)
                    _acq_from_var.set(_af.get("reference_id", ""))
            except Exception:
                pass

            ctk.CTkEntry(
                _rpt_win,
                textvariable=_acq_from_var,
                placeholder_text=(
                    "Organization_Reference_ID  "
                    "(e.g. CLEARDATA_NETWORKS_INC)"
                ),
                height=36
            ).grid(
                row=4, column=1,
                padx=(0, 20), pady=(0, 10), sticky="ew"
            )

            # ── Effective Date ─────────────────────────────────────
            _lbl("Effective as of Date  *", 5)
            _today = datetime.datetime.now().strftime("%Y-%m-%d")
            _eff_date_var = tk.StringVar(value=_today)
            ctk.CTkEntry(
                _rpt_win,
                textvariable=_eff_date_var,
                placeholder_text="YYYY-MM-DD",
                height=36
            ).grid(
                row=5, column=1,
                padx=(0, 20), pady=(0, 10), sticky="w"
            )

            # ── Output format ──────────────────────────────────────
            _lbl("Output Format", 6)
            _fmt_var   = tk.StringVar(value="xlsx")
            _fmt_frame = ctk.CTkFrame(
                _rpt_win, fg_color="transparent"
            )
            _fmt_frame.grid(
                row=6, column=1,
                padx=(0, 20), pady=(0, 10), sticky="w"
            )
            for _fv, _fl in [
                ("xlsx", "Excel  (.xlsx)"),
                ("csv",  "CSV  (.csv)"),
            ]:
                ctk.CTkRadioButton(
                    _fmt_frame, text=_fl,
                    variable=_fmt_var, value=_fv,
                    font=ctk.CTkFont(size=11)
                ).pack(side="left", padx=(0, 18))

            # ── Advanced: override param names ─────────────────────
            _adv_visible = tk.BooleanVar(value=False)
            _adv_card    = ctk.CTkFrame(
                _rpt_win, corner_radius=8,
                fg_color="#1A1A2E"
            )

            _param1_var = tk.StringVar(
                value=ACQ_REPORT_PARAM_ACQUIRED_FROM
            )
            _param2_var = tk.StringVar(
                value=ACQ_REPORT_PARAM_EFFECTIVE_DATE
            )

            def _toggle_advanced():
                if _adv_visible.get():
                    _adv_card.grid_remove()
                    _adv_visible.set(False)
                    _adv_btn.configure(
                        text="⚙️  Advanced (override prompt names)"
                    )
                else:
                    _adv_card.grid(
                        row=8, column=0, columnspan=2,
                        padx=20, pady=(0, 8), sticky="ew"
                    )
                    _adv_visible.set(True)
                    _adv_btn.configure(
                        text="⚙️  Hide Advanced"
                    )

            _adv_btn = ctk.CTkButton(
                _rpt_win,
                text="⚙️  Advanced (override prompt names)",
                font=ctk.CTkFont(size=10),
                fg_color="transparent",
                hover_color="#2C3E50",
                border_width=1, border_color="#444444",
                height=28, width=260,
                command=_toggle_advanced
            )
            _adv_btn.grid(
                row=7, column=0, columnspan=2,
                padx=20, pady=(0, 4), sticky="w"
            )

           # ── Pre-read auth data for dialog scope ───────────────────────
            _username = self.auth_data.get("username", "")   # ← ADD THIS LINE

            # Advanced card content
            _adv_card.grid_columnconfigure(1, weight=1)
            ctk.CTkLabel(
                _adv_card,
                text=(
                    "💡  Verify exact names via Workday:\n"
                    "    Report → Actions → Web Service → View URLs\n"
                    "    Fill in prompts → copy URL → read query-string keys."
                ),
                font=ctk.CTkFont(size=10),
                text_color="#F0B27A",
                justify="left", anchor="w"
            ).grid(
                row=0, column=0, columnspan=2,
                padx=12, pady=(10, 6), sticky="w"
            )

            # ── Add owner username var ─────────────────────────────────────
            _owner_var = tk.StringVar(value=_username)   # ✅ Now defined above

            for _pr, _pt, _pv, _row in [
                (
                    "Report Owner Username:",
                    f"e.g. {_username}  (username in RaaS URL)",
                    _owner_var, 1
                ),
                (
                    "Acquired From param name:",
                    "e.g. Acquired_From",
                    _param1_var, 2
                ),
                (
                    "Effective Date param name:",
                    "e.g. Effective_as_of_Date",
                    _param2_var, 3
                ),
            ]:
                ctk.CTkLabel(
                    _adv_card, text=_pr,
                    font=ctk.CTkFont(size=11), anchor="w"
                ).grid(
                    row=_row, column=0,
                    padx=(12, 8), pady=(0, 8), sticky="w"
                )
                ctk.CTkEntry(
                    _adv_card, textvariable=_pv,
                    placeholder_text=_pt, height=32
                ).grid(
                    row=_row, column=1,
                    padx=(0, 12), pady=(0, 8), sticky="ew"
                )

            # ── Progress / status ──────────────────────────────────
            _status_var = tk.StringVar(value="")
            _status_lbl = ctk.CTkLabel(
                _rpt_win,
                textvariable=_status_var,
                font=ctk.CTkFont(size=11),
                text_color="#F0B27A",
                anchor="w", wraplength=560
            )
            _status_lbl.grid(
                row=9, column=0, columnspan=2,
                padx=20, pady=(4, 0), sticky="w"
            )
            _prog = ctk.CTkProgressBar(
                _rpt_win, mode="indeterminate", height=8,
                corner_radius=4
            )
            # Hidden until running

            ctk.CTkFrame(
                _rpt_win, height=1, fg_color="#404040"
            ).grid(
                row=11, column=0, columnspan=2,
                sticky="ew", pady=(8, 8)
            )
        # ── Test Credentials button ────────────────────────────
            def _test_credentials():      # ← 12 spaces — CORRECT
                """Quick Basic Auth test against Workday RaaS."""
                import base64
                _tu  = self.auth_data.get("username", "")
                _tt  = self.auth_data.get("tenant",   "")
                _tp  = self.auth_data.get("password", "")
                _th  = self.auth_data.get("live_host","")
                _au  = f"{_tu}@{_tt}"
                _enc = base64.b64encode(
                    f"{_au}:{_tp}".encode("utf-8")
                ).decode("utf-8")
                _test_url = (
                    f"https://{_th}/ccx/service/customreport2"
                    f"/{_tt}/{_owner_var.get().strip() or _tu}"
                    f"/{ACQ_REPORT_NAME}?format=csv"
                )
                _status_var.set("🔎  Testing Basic Auth credentials…")

                def _bg_test():
                    try:
                        _r  = requests.get(
                            _test_url,
                            headers={"Authorization": f"Basic {_enc}"},
                            timeout=20,
                            stream=False,
                        )
                        _ct = _r.headers.get("Content-Type","").lower()
                        if _r.status_code == 200 and "html" not in _ct:
                            _msg = (
                                f"✅  ISU Basic Auth WORKS!\n\n"
                                f"  HTTP Status  : {_r.status_code}\n"
                                f"  Content-Type : {_ct}\n"
                                f"  Size         : {len(_r.content):,} bytes\n\n"
                                f"  Auth user: {_au}\n\n"
                                f"If report returns 0 records,\n"
                                f"the Acquired_From value may be wrong."
                            )
                            _rpt_win.after(
                                0, lambda: _status_var.set("✅  Auth OK")
                            )
                            _rpt_win.after(
                                0,
                                lambda: messagebox.showinfo(
                                    "✅  Credential Test Passed",
                                    _msg, parent=_rpt_win
                                )
                            )
                        elif _r.status_code == 401:
                            _msg = (
                                f"❌  Basic Auth FAILED (HTTP 401)\n\n"
                                f"  Auth user : {_au}\n"
                                f"  Password  : "
                                f"{'SET' if _tp else 'EMPTY'}\n\n"
                                f"The ISU account needs RaaS security setup.\n"
                                f"See the 4-step guide in the error dialog."
                            )
                            _rpt_win.after(
                                0, lambda: _status_var.set("❌  Auth failed")
                            )
                            _rpt_win.after(
                                0,
                                lambda: messagebox.showerror(
                                    "❌  Credential Test Failed",
                                    _msg, parent=_rpt_win
                                )
                            )
                        elif "html" in _ct:
                            _rpt_win.after(
                                0,
                                lambda: messagebox.showwarning(
                                    "⚠️  Login Page Returned",
                                    f"Workday returned an HTML login page.\n"
                                    f"HTTP {_r.status_code}\n\n"
                                    f"Basic Auth not accepted.\n"
                                    f"Check 'Do Not Allow UI Sessions'.",
                                    parent=_rpt_win
                                )
                            )
                        else:
                            _rpt_win.after(
                                0,
                                lambda: messagebox.showinfo(
                                    f"HTTP {_r.status_code}",
                                    f"Status  : {_r.status_code}\n"
                                    f"Content : {_ct}\n"
                                    f"Preview : {_r.text[:200]}",
                                    parent=_rpt_win
                                )
                            )
                    except Exception as _te:
                        _rpt_win.after(
                            0,
                            lambda: messagebox.showerror(
                                "Test Error", str(_te), parent=_rpt_win
                            )
                        )

                threading.Thread(target=_bg_test, daemon=True).start()

            ctk.CTkButton(
                _rpt_win,
                text="🔑  Test ISU Credentials Only",
                font=ctk.CTkFont(size=10),
                fg_color="#2C3E50",
                hover_color="#1A252F",
                height=26,
                corner_radius=6,
                command=_test_credentials
            ).grid(
                row=10, column=0, columnspan=2,
                padx=20, pady=(4, 0), sticky="w"
            )

            # ── Button row ─────────────────────────────────────────
            _btn_row = ctk.CTkFrame(
                _rpt_win, fg_color="transparent"
            )
            
            # ── Button row ─────────────────────────────────────────
            _btn_row = ctk.CTkFrame(
                _rpt_win, fg_color="transparent"
            )
            _btn_row.grid(
                row=12, column=0, columnspan=2,
                padx=20, pady=(0, 18), sticky="e"
            )

            _run_btn_ref = [None]

            def _on_cancel():
                _rpt_win.destroy()

            def _on_run():
                # ── Gather values ──────────────────────────────────
                _acq  = _acq_from_var.get().strip()
                _date = _eff_date_var.get().strip()
                _fmt  = _fmt_var.get()
                _p1   = _param1_var.get().strip()
                _p2   = _param2_var.get().strip()
                _owner = _owner_var.get().strip() or _username

                # ── Validate ───────────────────────────────────────
                if not _acq:
                    messagebox.showerror(
                        "Missing Parameter",
                        "Please enter the 'Acquired From' value.\n\n"
                        "This should be the Organization Reference ID\n"
                        "as it appears in Workday\n"
                        "(e.g. CLEARDATA_NETWORKS_INC).",
                        parent=_rpt_win
                    )
                    return
                if not _date:
                    messagebox.showerror(
                        "Missing Parameter",
                        "Please enter the Effective as of Date\n"
                        "in YYYY-MM-DD format.",
                        parent=_rpt_win
                    )
                    return
                # Basic date format check
                if not re.match(r"^\d{4}-\d{2}-\d{2}$", _date):
                    messagebox.showerror(
                        "Invalid Date",
                        f"'{_date}' is not a valid date.\n"
                        "Please use YYYY-MM-DD format\n"
                        "(e.g. 2024-12-31).",
                        parent=_rpt_win
                    )
                    return

                # ── Lock UI ────────────────────────────────────────
                if _run_btn_ref[0]:
                    _run_btn_ref[0].configure(
                        state="disabled",
                        text="⏳  Running…",
                        fg_color="gray"
                    )
                _status_var.set(
                    "🔎  Connecting to Workday RaaS…"
                )
                _prog.grid(
                    row=10, column=0, columnspan=2,
                    padx=20, pady=(4, 0), sticky="ew"
                )
                _prog.start()

                # ── Log the call ───────────────────────────────────
                _live_host = self.auth_data.get("live_host",  "")
                _tenant    = self.auth_data.get("tenant",     "")
                _username  = self.auth_data.get("username",   "")
                _password  = self.auth_data.get("password",   "")

                _report_url = (
                    f"https://{_live_host}"
                    f"/ccx/service/customreport2/"
                    f"{_tenant}/{_owner}/{ACQ_REPORT_NAME}"
)
                _params = {
                    "format": _fmt,
                    _p1:      _acq,
                    _p2:      _date,
                }

                self.log(
                    f"\n{'═' * 56}\n"
                    f"📊  ACQUISITION REPORT — STARTED\n"
                    f"{'═' * 56}\n"
                    f"  Report    : {ACQ_REPORT_NAME}\n"
                    f"  Namespace : {ACQ_REPORT_NAMESPACE}\n"
                    f"  URL       : {_report_url}\n"
                    f"  Param 1   : {_p1} = {_acq}\n"
                    f"  Param 2   : {_p2} = {_date}\n"
                    f"  Format    : {_fmt}\n"
                    f"  User      : {_username}@{_tenant}\n"
                    f"{'═' * 56}"
                )

                # ── Background worker ──────────────────────────────
                def _bg_run():
                    import base64

                    # ── Build credentials ──────────────────────────────────
                    # RaaS Basic Auth: username@tenant : password
                    # This is SEPARATE from SOAP WS-Security.
                    # The ISU account MUST have:
                    #   Domain: "Custom Reports" → Get
                    #   Report shared with ISU Security Group
                    _auth_user = f"{_username}@{_tenant}"
                    _auth_str  = f"{_auth_user}:{_password}"
                    _encoded   = base64.b64encode(
                        _auth_str.encode("utf-8")
                    ).decode("utf-8")

                    _headers = {
                        "Authorization": f"Basic {_encoded}",
                        "Accept": (
                            "application/vnd.openxmlformats-"
                            "officedocument.spreadsheetml.sheet"
                            if _fmt == "xlsx"
                            else "text/csv"
                        ),
                    }

                    self.log(
                        f"    🔑  Auth User : {_auth_user}\n"
                        f"    🔑  Auth Type : HTTP Basic (Base64)\n"
                        f"    🔑  Password  : {'*' * min(len(_password), 8)} "
                        f"({'SET' if _password else '⚠️ EMPTY — CHECK auth_data!'})"
                    )

                    def _set_status(msg):
                        _rpt_win.after(
                            0,
                            lambda m=msg: _status_var.set(m)
                        )

                    def _stop_progress():
                        _rpt_win.after(0, _prog.stop)
                        _rpt_win.after(0, _prog.grid_remove)

                    def _unlock_run_btn():
                        if _run_btn_ref[0]:
                            _rpt_win.after(
                                0,
                                lambda: _run_btn_ref[0].configure(
                                    state="normal",
                                    text="▶  Run Report",
                                    fg_color="#7D3C98"
                                )
                            )

                    def _show_api_error(title, msg):
                        self.log(f"    ❌ {title}: {msg}")
                        _stop_progress()
                        _set_status(f"❌  {title}")
                        _unlock_run_btn()
                        _rpt_win.after(
                            0,
                            lambda t=title, m=msg:
                            messagebox.showerror(
                                t, m, parent=_rpt_win
                            )
                        )

                    try:
                        _set_status(
                            "🌐  Sending request to Workday RaaS…"
                        )
                        self.log(
                            f"    🌐  GET {_report_url}\n"
                            f"        Params: {_params}"
                        )

                        _resp = requests.get(
                            _report_url,
                            params=_params,
                            headers=_headers,
                            timeout=300,
                            stream=True,
                        )

                        self.log(
                            f"    HTTP Status : {_resp.status_code}"
                        )
                        _set_status(
                            f"📥  HTTP {_resp.status_code} received…"
                        )

                        # ── Auth failures ──────────────────────────
                        if _resp.status_code == 401:
                            _show_api_error(
                                "Authentication Failed (HTTP 401)",
                                f"Workday rejected the RaaS credentials.\n\n"
                                f"Auth used:\n"
                                f"  User     : {_auth_user}\n"
                                f"  Password : {'SET ✅' if _password else '⚠️ EMPTY!'}\n\n"
                                f"IMPORTANT: RaaS uses SEPARATE security\n"
                                f"from SOAP API.  THREE steps required:\n\n"
                                f"  ① In Workday → Security Group for ISU\n"
                                f"    → Domain Policies → Add:\n"
                                f"      'Custom Reports' → Get\n\n"
                                f"  ② Report → Actions → Share\n"
                                f"    → Add ISU Security Group → View\n\n"
                                f"  ③ Report → Actions → Web Service\n"
                                f"    → Enable as Web Service\n\n"
                                f"  ④ Workday → Activate Pending\n"
                                f"    Security Policy Changes\n\n"
                                f"Note: SOAP auth ✅ does NOT mean\n"
                                f"RaaS auth ✅ — they need separate grants."
                            )
                            return

                        if _resp.status_code == 403:
                            _show_api_error(
                                "Access Denied (HTTP 403)",
                                "The ISU account does not have permission\n"
                                "to run this report.\n\n"
                                "In Workday:\n"
                                "  Report → Edit → Advanced Tab\n"
                                "  → Share → add your ISU Security Group"
                            )
                            return

                        if _resp.status_code == 404:
                            _show_api_error(
                                "Report Not Found (HTTP 404)",
                                f"Could not find:\n{ACQ_REPORT_NAME}\n\n"
                                "Check:\n"
                                "  • Report name spelling (case-sensitive)\n"
                                "  • Report is enabled as Web Service\n"
                                "  • You are on the correct environment"
                            )
                            return

                        if _resp.status_code == 400:
                            _preview = _resp.text[:400].strip()
                            _show_api_error(
                                "Bad Request (HTTP 400) — Parameter Error",
                                f"Workday returned HTTP 400.\n\n"
                                f"Most likely cause: prompt parameter\n"
                                f"names are incorrect.\n\n"
                                f"Current names used:\n"
                                f"  Param 1 : {_p1}\n"
                                f"  Param 2 : {_p2}\n\n"
                                f"To find the correct names:\n"
                                f"  Workday → Report → Actions →\n"
                                f"  Web Service → View URLs\n"
                                f"  → fill prompts → copy URL\n\n"
                                f"Response:\n{_preview}"
                            )
                            return

                        if _resp.status_code != 200:
                           _preview = _resp.text[:400].strip()
                           _show_api_error(
                               f"Unexpected HTTP {_resp.status_code}",
                               f"Workday returned an unexpected status.\n\n"
                               f"URL called:\n  {_resp.url}\n\n"
                               f"Response:\n{_preview}\n\n"
                               f"If you see '400 : Invalid URL path':\n"
                               f"  The report owner username in the URL\n"
                               f"  may not match the report's actual owner.\n"
                               f"  Use the Advanced panel to override it."
                           )
                           return

                        # ── Check content type ─────────────────────
                        # NOTE: Do NOT access _resp.text on a stream=True
                        # 200 response — it consumes the buffer.
                        # Check Content-Type header ONLY.
                        _ct = _resp.headers.get(
                            "Content-Type", ""
                        ).lower()
                        _is_html = "html" in _ct or "text/html" in _ct

                        # Peek at first bytes safely without consuming stream
                        if not _is_html:
                            _peek = b""
                            for _chunk in _resp.iter_content(chunk_size=64):
                                _peek = _chunk
                                break
                            if _peek.strip().lower().startswith(b"<!doc"):
                                _is_html = True
                            # Re-chain peek back into stream
                            import itertools
                            _resp._content_consumed = False
                            _resp.raw._fp = itertools.chain(
                                [_peek], _resp.raw
                            ) if not _is_html else _resp.raw

                        if _is_html:
                            _show_api_error(
                                "Login Page Returned Instead of Data",
                                "Workday returned an HTML login page.\n\n"
                                "This usually means Basic Auth was not\n"
                                "accepted. Check:\n"
                                "  • ISU account is not expired\n"
                                "  • 'Do Not Allow UI Sessions' is checked\n"
                                "    for this ISU in Workday\n"
                                "  • Report is Web Service enabled"
                            )
                            return

                        # ── Stream to file ─────────────────────────
                        _set_status("💾  Downloading file…")
                        _ts = datetime.datetime.now().strftime(
                            "%Y%m%d_%H%M%S"
                        )
                        _src_file = (
                            self.final_census_var.get().strip()
                            if hasattr(self, "final_census_var")
                            else ""
                        )
                        _save_dir = (
                            _get_report_dir(_src_file)
                            if _src_file and os.path.exists(_src_file)
                            else os.path.expanduser("~")
                        )
                        _acq_label = re.sub(
                            r"[^\w]", "_", _acq
                        )[:30]
                        _save_name = (
                            f"ACQ_Report_{_acq_label}_{_ts}.{_fmt}"
                        )
                        _save_path = os.path.join(
                            _save_dir, _save_name
                        )

                        _bytes_recv = 0
                        with open(_save_path, "wb") as _fh:
                            for _chunk in _resp.iter_content(
                                chunk_size=65536
                            ):
                                if _chunk:
                                    _fh.write(_chunk)
                                    _bytes_recv += len(_chunk)
                                    _set_status(
                                        f"💾  Downloading…  "
                                        f"{_bytes_recv // 1024:,} KB received"
                                    )

                        _file_kb = os.path.getsize(_save_path) // 1024
                        self.log(
                            f"    ✅ Report saved:\n"
                            f"       {_save_path}\n"
                            f"       Size: {_file_kb:,} KB"
                        )

                        # ── Validate the file is not empty HTML ────
                        if _fmt == "xlsx" and _file_kb < 5:
                            _show_api_error(
                                "File Too Small",
                                f"Downloaded file is only {_file_kb} KB.\n"
                                "It may be empty or an error response.\n\n"
                                f"Path: {_save_path}\n\n"
                                "Check the report parameters and re-run."
                            )
                            return

                        # ── Success ────────────────────────────────
                        _stop_progress()
                        _set_status(
                            f"✅  Downloaded: {_save_name}  "
                            f"({_file_kb:,} KB)"
                        )
                        _unlock_run_btn()
                        _rpt_win.after(
                            0,
                            lambda p=_save_path,
                                   n=_save_name,
                                   kb=_file_kb:
                            _show_download_dialog(p, n, kb)
                        )

                    except requests.exceptions.Timeout:
                        _show_api_error(
                            "Request Timed Out",
                            "Workday did not respond within 5 minutes.\n\n"
                            "The report may be returning too many rows.\n"
                            "Try narrowing the Effective Date or checking\n"
                            "if Workday is under maintenance."
                        )
                    except requests.exceptions.ConnectionError as _ce:
                        _show_api_error(
                            "Connection Error",
                            f"Could not reach Workday.\n\n"
                            f"Check VPN connectivity.\n\n{_ce}"
                        )
                    except Exception as _exc:
                        _show_api_error(
                            "Unexpected Error",
                            f"{type(_exc).__name__}: {_exc}"
                        )

                def _show_download_dialog(
                    save_path: str,
                    save_name: str,
                    file_kb:   int
                ):
                    """Show a polished 'Report Ready' download card."""
                    _dl = ctk.CTkToplevel(_rpt_win)
                    _dl.title("✅  Report Ready")
                    _dl.geometry("500x300")
                    _dl.resizable(False, False)
                    _dl.attributes("-topmost", True)
                    _dl.grab_set()
                    _dl.grid_columnconfigure(0, weight=1)

                    # Success banner
                    _sb = ctk.CTkFrame(
                        _dl, corner_radius=0,
                        fg_color="#1E8449", height=56
                    )
                    _sb.grid(row=0, column=0, sticky="ew")
                    _sb.grid_propagate(False)
                    _sb.grid_columnconfigure(0, weight=1)
                    ctk.CTkLabel(
                        _sb,
                        text="✅  Acquisition Report Downloaded!",
                        font=ctk.CTkFont(size=14, weight="bold"),
                        text_color="#FFFFFF"
                    ).grid(row=0, column=0, pady=14)

                    # File info card
                    _fc = ctk.CTkFrame(
                        _dl, corner_radius=8
                    )
                    _fc.grid(
                        row=1, column=0,
                        padx=20, pady=(16, 8),
                        sticky="ew"
                    )
                    _fc.grid_columnconfigure(1, weight=1)

                    for _ri, (_ltext, _vtext) in enumerate([
                        ("📄  File",   save_name),
                        ("📂  Folder", os.path.dirname(save_path)),
                        ("📦  Size",   f"{file_kb:,} KB"),
                    ]):
                        ctk.CTkLabel(
                            _fc, text=_ltext,
                            font=ctk.CTkFont(
                                size=11, weight="bold"
                            ),
                            anchor="w"
                        ).grid(
                            row=_ri, column=0,
                            padx=(14, 8),
                            pady=(6 if _ri == 0 else 2, 2),
                            sticky="w"
                        )
                        ctk.CTkLabel(
                            _fc, text=_vtext,
                            font=ctk.CTkFont(size=11),
                            text_color="#AED6F1",
                            anchor="w",
                            wraplength=300
                        ).grid(
                            row=_ri, column=1,
                            padx=(0, 14),
                            pady=(6 if _ri == 0 else 2,
                                  2 if _ri < 2 else 10),
                            sticky="w"
                        )

                    # Action buttons
                    _ab = ctk.CTkFrame(_dl, fg_color="transparent")
                    _ab.grid(
                        row=2, column=0,
                        padx=20, pady=(0, 8),
                        sticky="ew"
                    )
                    _ab.grid_columnconfigure(0, weight=1)
                    _ab.grid_columnconfigure(1, weight=1)
                    _ab.grid_columnconfigure(2, weight=1)

                    ctk.CTkButton(
                        _ab,
                        text="📂  Open File",
                        font=ctk.CTkFont(size=12, weight="bold"),
                        fg_color="#27AE60",
                        hover_color="#1E8449",
                        height=40, corner_radius=8,
                        command=lambda: [
                            self.auto_open_file(save_path),
                            _dl.destroy()
                        ]
                    ).grid(
                        row=0, column=0,
                        padx=(0, 4), sticky="ew"
                    )

                    def _open_folder():
                        try:
                            _fd = os.path.dirname(save_path)
                            if platform.system() == "Windows":
                                subprocess.Popen(
                                    ["explorer", _fd]
                                )
                            elif platform.system() == "Darwin":
                                subprocess.Popen(["open", _fd])
                            else:
                                subprocess.Popen(
                                    ["xdg-open", _fd]
                                )
                        except Exception:
                            pass

                    ctk.CTkButton(
                        _ab,
                        text="📁  Open Folder",
                        font=ctk.CTkFont(size=12, weight="bold"),
                        fg_color="#2471A3",
                        hover_color="#1A5276",
                        height=40, corner_radius=8,
                        command=lambda: [_open_folder(), _dl.destroy()]
                    ).grid(
                        row=0, column=1,
                        padx=4, sticky="ew"
                    )

                    ctk.CTkButton(
                        _ab,
                        text="✅  Done",
                        font=ctk.CTkFont(size=12, weight="bold"),
                        fg_color="#566573",
                        hover_color="#34495E",
                        height=40, corner_radius=8,
                        command=lambda: [_dl.destroy(), _rpt_win.destroy()]
                    ).grid(
                        row=0, column=2,
                        padx=(4, 0), sticky="ew"
                    )

                    _dl.bind("<Escape>", lambda e: _dl.destroy())
                    _dl.protocol(
                        "WM_DELETE_WINDOW", _dl.destroy
                    )
                    self.log(
                        f"✅  Acquisition Report ready for download.\n"
                        f"{'═' * 56}"
                    )

                # Launch background thread
                threading.Thread(
                    target=_bg_run, daemon=True
                ).start()

            # ── Buttons ────────────────────────────────────────────
            ctk.CTkButton(
                _btn_row,
                text="Cancel",
                width=100, height=38,
                fg_color="#5D6D7E",
                hover_color="#34495E",
                font=ctk.CTkFont(size=12),
                command=_on_cancel
            ).grid(row=0, column=0, padx=(0, 10))

            _run_btn = ctk.CTkButton(
                _btn_row,
                text="▶  Run Report",
                width=160, height=38,
                fg_color="#7D3C98",
                hover_color="#6C3483",
                font=ctk.CTkFont(size=13, weight="bold"),
                command=_on_run
            )
            _run_btn.grid(row=0, column=1)
            _run_btn_ref[0] = _run_btn

            _rpt_win.bind("<Return>",  lambda e: _on_run())
            _rpt_win.bind("<Escape>",  lambda e: _on_cancel())
            
            _rpt_win.protocol("WM_DELETE_WINDOW", _on_cancel)
            # ↑ this is the last line of def _run_acquisition_report()

        # ── Run Acquisition Report Button ─────────────────────────────
        ctk.CTkButton(
            _final_report_frame,
            text="▶  Run Acquisition Report",
            font=ctk.CTkFont(size=13, weight="bold"),
            fg_color="#7D3C98",
            hover_color="#6C3483",
            height=42,
            corner_radius=8,
            command=_run_acquisition_report
        ).grid(
            row=1, column=0,
            padx=15, pady=(4, 15),
            sticky="ew"
        )
    
    # ==========================================================
    # LOCATION VALIDATION — ENTRY POINT
    # ==========================================================
    def start_location_simulation(self):
        """
        Button handler for Location Validation.
        Reads 'New Location Details' tab and checks Workday
        WITHOUT creating anything.
        """
        if not WORKDAY_LIBS_AVAILABLE:
            messagebox.showerror(
                "Missing Libraries",
                "Install the required libraries first:\n\n"
                "    pip install requests lxml\n\n"
                "Then restart the application."
            )
            return

        if self.auth_data.get("bypassed"):
            messagebox.showerror(
                "Not Connected",
                "Please log in with valid Workday credentials\n"
                "to use Location Validation."
            )
            return

        source_file = (
            self.final_census_var.get().strip()
            if hasattr(self, "final_census_var") else ""
        )
        if not source_file or not os.path.exists(source_file):
            messagebox.showerror(
                "No Final Census File Selected",
                "Please select a Final Census File first.\n\n"
                "Use the 📂 Browse button on the Data Creation page\n"
                "to pick a file containing a 'New Location Details' tab."
            )
            return

        try:
            locations = location_extract_from_excel(source_file)
            loc_count = len(locations)
        except Exception as exc:
            messagebox.showerror(
                "Location Read Error",
                f"Could not read locations from file:\n\n{exc}"
            )
            return

        env    = self.auth_data.get("environment", "SANDBOX")
        tenant = self.auth_data.get("tenant", "")

        info_msg = (
            f"🧪  LOCATION VALIDATION MODE\n"
            f"{'─' * 52}\n\n"
            f"Environment    : {env}\n"
            f"Tenant         : {tenant}\n"
            f"Locations found: {loc_count}\n\n"
            f"This will CHECK Workday for each location\n"
            f"but will NOT create or modify anything.\n\n"
            f"{'─' * 52}\n"
            f"Run validation?"
        )

        if not messagebox.askyesno(
            "Run Location Validation", info_msg, icon="question"
        ):
            self.log("ℹ️ Location validation cancelled by user.")
            return

        if hasattr(self, "loc_sim_btn"):
            self.loc_sim_btn.configure(
                state="disabled",
                text="⏳  Validating…",
                fg_color="gray"
            )
        if hasattr(self, "loc_btn"):
            self.loc_btn.configure(state="disabled")

        self.set_status("🧪 Location validation running…")
        self.log(
            f"\n{'═' * 56}\n"
            f"🧪  LOCATION VALIDATION STARTED\n"
            f"{'═' * 56}"
        )

        threading.Thread(
            target=self._run_location_simulation,
            args=(source_file, locations),
            daemon=True
        ).start()
        
    # ==========================================================
    # LOCATION VALIDATION — BACKGROUND WORKER
    # ==========================================================
    def _run_location_simulation(
        self,
        source_file: str,
        locations: list,
    ) -> None:
        """
        Runs on a daemon thread.
        Only calls GET_Locations — nothing is created.
        """
        sim_results:  list = []
        report_lines: list = []

        tenant      = self.auth_data.get("tenant",      "")
        username    = self.auth_data.get("username",    "")
        password    = self.auth_data.get("password",    "")
        fm_endpoint = self.auth_data.get("fm_endpoint", "")
        api_version = self.auth_data.get("api_version", "v44.1")
        hr_endpoint = company_get_hr_endpoint(fm_endpoint)

        # ── report header ─────────────────────────────────────
        report_lines.append(("🧪  LOCATION VALIDATION REPORT", "stage"))
        report_lines.append(("═" * 56, "stage"))
        report_lines.append((
            f"Environment : "
            f"{self.auth_data.get('environment', 'N/A')}",
            "stage"
        ))
        report_lines.append((
            f"Tenant      : "
            f"{self.auth_data.get('tenant', '')}",
            "stage"
        ))
        report_lines.append((
            f"Locations   : {len(locations)} found in file",
            "stage"
        ))
        report_lines.append(("", "stage"))

        report_lines.append((
            "▶ LOCATION CHECKS  (Human_Resources API)",
            "stage"
        ))
        report_lines.append(("─" * 56, "stage"))
        self.log(
            f"\n🧪 LOCATION CHECKS  ({len(locations)} total)\n"
            f"    HR Endpoint : {hr_endpoint}"
        )

        loc_will_create  = 0
        loc_will_skip    = 0
        loc_check_errors = 0
        data_warnings    = []

        for idx, row_dict in enumerate(locations, start=1):
            row      = pd.Series(row_dict)
            loc_name = location_get_val(
                row, ["Name", "Location Name", "Location"]
            )
            addr1    = location_get_val(row, ["Address Line 1", "Address 1"])
            city     = location_get_val(row, ["City", "Municipality"])

            self.log(
                f"    [{idx}/{len(locations)}] "
                f"Location: '{loc_name}'"
            )

            # ── data validation ────────────────────────────────
            field_errs = []
            if not loc_name:
                field_errs.append("Name is blank")
            if not addr1:
                field_errs.append("Address Line 1 is blank")
            if not city:
                field_errs.append("City is blank")
            if field_errs:
                data_warnings.extend(
                    [(loc_name or "(unnamed)", e) for e in field_errs]
                )

            sim_loc_status  = "UNKNOWN"
            loc_check_error = ""
            loc_wid         = None

            try:
                chk = location_check_exists(
                    hr_endpoint, api_version,
                    username, password, tenant,
                    loc_name, log_fn=self.log,
                )
                if chk["found"]:
                    loc_wid        = chk["wid"]
                    sim_loc_status = "EXISTS_SKIP"
                    loc_will_skip += 1
                    report_lines.append((
                        f"  ⏭ [{idx}] '{loc_name}' — EXISTS → "
                        f"will be SKIPPED  WID={loc_wid}",
                        "warning"
                    ))
                    self.log("      ⏭ EXISTS — will skip on Live run.")
                else:
                    sim_loc_status  = "WILL_CREATE"
                    loc_will_create += 1
                    report_lines.append((
                        f"  ✅ [{idx}] '{loc_name}' — NOT FOUND → "
                        f"will be CREATED",
                        "success"
                    ))
                    self.log("      ✅ NOT FOUND — will create on Live run.")

            except Exception as exc:
                sim_loc_status   = "CHECK_ERROR"
                loc_check_error  = str(exc)
                loc_check_errors += 1
                report_lines.append((
                    f"  ❌ [{idx}] '{loc_name}' — CHECK ERROR: {exc}",
                    "error"
                ))
                self.log(f"      ❌ Check error: {exc}")

            if field_errs:
                report_lines.append((
                    f"     ⚠️  Data: {'; '.join(field_errs)}",
                    "warning"
                ))

            sim_results.append({
                "Type":         "LOCATION",
                "Name":         loc_name,
                "Sim_Status":   sim_loc_status,
                "WID":          loc_wid or "",
                "Error":        loc_check_error,
                "Note":         (
                    f"Data warnings: {'; '.join(field_errs)}"
                    if field_errs else "OK"
                ),
            })
            time.sleep(0.2)

        # ── summary ───────────────────────────────────────────
        all_clear = (
            loc_check_errors == 0 and not data_warnings
        )
        report_lines.append(("", "stage"))
        report_lines.append(("═" * 56, "stage"))
        report_lines.append(("🧪  LOCATION VALIDATION SUMMARY", "stage"))
        report_lines.append(("═" * 56, "stage"))
        report_lines.append((
            f"  Will Create  : {loc_will_create}", "success"
        ))
        report_lines.append((
            f"  Will Skip    : {loc_will_skip}", "warning"
        ))
        report_lines.append((
            f"  Check Errors : {loc_check_errors}",
            "error" if loc_check_errors > 0 else "success"
        ))
        report_lines.append((
            f"  Data Warnings: {len(data_warnings)}",
            "warning" if data_warnings else "success"
        ))
        if data_warnings:
            report_lines.append(("", "stage"))
            report_lines.append((
                f"  ⚠️  DATA WARNINGS ({len(data_warnings)}):",
                "warning"
            ))
            for wloc, wmsg in data_warnings:
                report_lines.append((
                    f"     • '{wloc}': {wmsg}", "warning"
                ))
        report_lines.append(("", "stage"))
        if all_clear:
            report_lines.append((
                "  ✅ No issues found — safe to run Live creation!",
                "success"
            ))
        else:
            report_lines.append((
                "  ⚠️  Fix errors/warnings before running Live creation.",
                "warning"
            ))

        summary_log = (
            f"\n{'═' * 56}\n"
            f"🧪  LOCATION VALIDATION COMPLETE\n"
            f"{'═' * 56}\n"
            f"  Will Create  : {loc_will_create}\n"
            f"  Will Skip    : {loc_will_skip}\n"
            f"  Check Errors : {loc_check_errors}\n"
            f"  Data Warnings: {len(data_warnings)}\n"
            f"{'═' * 56}"
        )
        self.log(summary_log)

        self.root.after(
            0,
            lambda: self.display_validation_popup(
                report_lines,
                title_text="🧪 Location Validation Report"
            )
        )

        self.root.after(
            0,
            lambda: self.loc_sim_btn.configure(
                state="normal",
                text="🔍  Location Validation",
                fg_color="#7D3C98"
            ) if hasattr(self, "loc_sim_btn") else None
        )
        self.root.after(
            0,
            lambda: self.loc_btn.configure(
                state="normal",
                text="📍  Location Creation",
                fg_color="#2980B9"
            ) if hasattr(self, "loc_btn") else None
        )
        self.root.after(
            0, lambda: self.set_status(
                "🧪 Location validation complete — check report."
            )
        )

        _wc = loc_will_create
        _ws = loc_will_skip
        _we = loc_check_errors
        _dw = len(data_warnings)
        _ok = all_clear

        self.root.after(
            0,
            lambda: messagebox.showinfo(
                "Location Validation Complete",
                f"{'✅' if _ok else '⚠️'}  Validation finished!\n\n"
                f"Location Summary\n"
                f"  ✅ Will Create  : {_wc}\n"
                f"  ⏭ Will Skip    : {_ws}\n"
                f"  ❌ Check Errors : {_we}\n"
                f"  ⚠️ Data Warnings: {_dw}\n\n"
                + (
                    "✅ No issues — safe to run Live creation!\n"
                    if _ok else
                    "⚠️ Please fix errors before running Live creation.\n"
                )
                + "\nSimulation CSV saved next to your source file."
            )
        )
   
    # ==========================================================
    # LOCATION CREATION — ENTRY POINT
    # ==========================================================
    def start_location_import(self):
        """
        Button handler for '📍 Location Creation'.
        Reads 'New Location Details' tab and creates locations in Workday,
        skipping any that already exist.
        """
        if not WORKDAY_LIBS_AVAILABLE:
            messagebox.showerror(
                "Missing Libraries",
                "Install the required libraries first:\n\n"
                "    pip install requests lxml\n\n"
                "Then restart the application."
            )
            return

        if self.auth_data.get("bypassed"):
            messagebox.showerror(
                "Not Connected",
                "Please log in with valid Workday credentials\n"
                "to use Location Creation."
            )
            return

        source_file = (
            self.final_census_var.get().strip()
            if hasattr(self, "final_census_var") else ""
        )
        if not source_file or not os.path.exists(source_file):
            messagebox.showerror(
                "No Final Census File Selected",
                "Please select a Final Census File first.\n\n"
                "Use the 📂 Browse button on the Data Creation page\n"
                "to pick a file containing a 'New Location Details' tab."
            )
            return

        # Pre-read locations for confirmation dialog
        try:
            locations = location_extract_from_excel(source_file)
            loc_count = len(locations)
        except Exception as exc:
            messagebox.showerror(
                "Location Read Error",
                f"Could not read locations from file:\n\n{exc}"
            )
            return

        env    = self.auth_data.get("environment", "SANDBOX")
        tenant = self.auth_data.get("tenant", "")

        # ── confirmation popup ─────────────────────────────────
        confirmed = {"value": False}

        def _do_confirm():
            confirmed["value"] = True
            popup.destroy()

        def _do_cancel():
            confirmed["value"] = False
            popup.destroy()

        popup = ctk.CTkToplevel(self.root)
        popup.title("⚠️  Confirm Location Creation")
        popup.geometry("500x440")
        popup.resizable(False, False)
        popup.attributes("-topmost", True)
        popup.grab_set()
        popup.grid_columnconfigure(0, weight=1)

        env_color = "#922B21" if env == "PRODUCTION" else "#1A5276"
        env_text  = (
            f"🔴  PRODUCTION ENVIRONMENT  —  {tenant}"
            if env == "PRODUCTION"
            else f"🟢  SANDBOX ENVIRONMENT  —  {tenant}"
        )
        env_banner = ctk.CTkFrame(
            popup, corner_radius=0,
            fg_color=env_color, height=52
        )
        env_banner.grid(row=0, column=0, sticky="ew")
        env_banner.grid_propagate(False)
        env_banner.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(
            env_banner,
            text=env_text,
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color="#FFFFFF"
        ).grid(row=0, column=0, pady=14)

        ctk.CTkLabel(
            popup,
            text="⚠️  This action will create Locations in Workday",
            font=ctk.CTkFont(size=14, weight="bold"),
            text_color="#E67E22"
        ).grid(row=1, column=0, padx=20, pady=(18, 4))

        ctk.CTkLabel(
            popup,
            text="Please review before continuing.",
            font=ctk.CTkFont(size=11),
        ).grid(row=2, column=0, padx=20, pady=(0, 10))

        card = ctk.CTkFrame(popup, corner_radius=10)
        card.grid(row=3, column=0, padx=20, pady=(0, 10), sticky="ew")
        card.grid_columnconfigure(0, weight=1)

        details = (
            f"  LOCATIONS  (Human_Resources API)\n"
            f"  {'─' * 40}\n"
            f"  Locations found : {loc_count}\n"
            f"  Location Type   : Office  (WID)\n"
            f"  Existing locs   : automatically skipped\n\n"
            f"  A CSV execution report will be saved\n"
            f"  next to the Census Bridge File."
        )
        ctk.CTkLabel(
            card,
            text=details,
            font=ctk.CTkFont(size=11, family="Consolas"),
            justify="left",
            anchor="w"
        ).grid(row=0, column=0, padx=16, pady=14, sticky="w")

        if env == "PRODUCTION":
            warn_frame = ctk.CTkFrame(
                popup, corner_radius=8, fg_color="#7B241C"
            )
            warn_frame.grid(
                row=4, column=0, padx=20, pady=(0, 10), sticky="ew"
            )
            ctk.CTkLabel(
                warn_frame,
                text=(
                    "🔴  WARNING: You are about to write to PRODUCTION.\n"
                    "     This cannot be undone automatically."
                ),
                font=ctk.CTkFont(size=11, weight="bold"),
                text_color="#FFFFFF",
                justify="left"
            ).pack(padx=14, pady=10)

        btn_row = ctk.CTkFrame(popup, fg_color="transparent")
        btn_row.grid(row=5, column=0, padx=20, pady=(4, 20), sticky="ew")
        btn_row.grid_columnconfigure(0, weight=1)
        btn_row.grid_columnconfigure(1, weight=1)

        ctk.CTkButton(
            btn_row,
            text="❌  Cancel",
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color="#C0392B", hover_color="#922B21",
            height=42, corner_radius=8,
            command=_do_cancel
        ).grid(row=0, column=0, padx=(0, 6), sticky="ew")

        ctk.CTkButton(
            btn_row,
            text=(
                "✅  Yes — Create in PRODUCTION"
                if env == "PRODUCTION"
                else "✅  Yes — Create in Sandbox"
            ),
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color=env_color,
            hover_color="#7B241C" if env == "PRODUCTION" else "#154360",
            height=42, corner_radius=8,
            command=_do_confirm
        ).grid(row=0, column=1, padx=(6, 0), sticky="ew")

        popup.bind("<Escape>", lambda e: _do_cancel())
        popup.protocol("WM_DELETE_WINDOW", _do_cancel)
        self.root.wait_window(popup)

        if not confirmed["value"]:
            self.log("ℹ️ Location creation cancelled by user.")
            return

        # ── lock button and launch background thread ───────────
        if hasattr(self, "loc_btn"):
            self.loc_btn.configure(
                state="disabled",
                text="⏳  Creating…",
                fg_color="gray"
            )
        if hasattr(self, "loc_sim_btn"):
            self.loc_sim_btn.configure(state="disabled")

        self.set_status("📍 Location creation running…")
        self.log(
            f"\n{'═' * 56}\n"
            f"📍  LOCATION CREATION STARTED\n"
            f"{'═' * 56}"
        )

        threading.Thread(
            target=self._run_location_import,
            args=(source_file, locations),
            daemon=True
        ).start()

    # ==========================================================
    # LOCATION CREATION — BACKGROUND WORKER
    # ==========================================================
    def _run_location_import(
        self,
        source_file: str,
        locations: list,
    ) -> None:
        """
        Runs on a daemon thread.
        Checks each location → skips if exists → creates if missing.
        """
        execution_results: list = []

        tenant      = self.auth_data.get("tenant",      "")
        username    = self.auth_data.get("username",    "")
        password    = self.auth_data.get("password",    "")
        fm_endpoint = self.auth_data.get("fm_endpoint", "")
        api_version = self.auth_data.get("api_version", "v44.1")
        hr_endpoint = company_get_hr_endpoint(fm_endpoint)

        self.log(
            f"\n▶ LOCATION CREATION  ({api_version})\n"
            f"    HR Endpoint : {hr_endpoint}\n"
            f"    Total found : {len(locations)}"
        )

        loc_success = 0
        loc_skipped = 0
        loc_failed  = 0

        for idx, row_dict in enumerate(locations, start=1):
            row      = pd.Series(row_dict)
            loc_name = location_get_val(
                row, ["Name", "Location Name", "Location"]
            )
            if not loc_name:
                continue

            self.log(
                f"    [{idx}/{len(locations)}] Location: '{loc_name}'"
            )

            # ── check existence ────────────────────────────────
            chk = {"found": False, "wid": None}
            try:
                chk = location_check_exists(
                    hr_endpoint, api_version,
                    username, password, tenant,
                    loc_name, log_fn=self.log,
                )
            except Exception as chk_exc:
                self.log(
                    f"    ⚠ Existence check failed for '{loc_name}': "
                    f"{chk_exc} — attempting create anyway."
                )

            if chk["found"]:
                self.log(
                    f"    ⏭ SKIPPING '{loc_name}' — already exists  "
                    f"WID={chk['wid']}"
                )
                loc_skipped += 1
                execution_results.append({
                    "Type":   "LOCATION",
                    "Name":   loc_name,
                    "WID":    chk["wid"] or "",
                    "Status": "SKIPPED",
                    "Action": "ALREADY_EXISTS",
                    "Error":  "",
                })
                continue

            # ── create ─────────────────────────────────────────
            try:
                res = location_create(
                    hr_endpoint, api_version,
                    username, password, tenant,
                    row_dict, log_fn=self.log,
                )
                if res["success"]:
                    self.log(
                        f"    ✅ CREATED '{loc_name}'  "
                        f"WID={res['wid']}"
                    )
                    loc_success += 1
                    execution_results.append({
                        "Type":   "LOCATION",
                        "Name":   loc_name,
                        "WID":    res["wid"] or "",
                        "Status": "SUCCESS",
                        "Action": "CREATED",
                        "Error":  "",
                    })
                else:
                    self.log(
                        f"    ❌ FAILED '{loc_name}': {res['error']}"
                    )
                    loc_failed += 1
                    execution_results.append({
                        "Type":   "LOCATION",
                        "Name":   loc_name,
                        "WID":    "",
                        "Status": "FAILED",
                        "Action": "CREATE_FAILED",
                        "Error":  res["error"],
                    })
            except Exception as loc_exc:
                self.log(
                    f"    ❌ Exception for '{loc_name}': {loc_exc}"
                )
                loc_failed += 1
                execution_results.append({
                    "Type":   "LOCATION",
                    "Name":   loc_name,
                    "WID":    "",
                    "Status": "FAILED",
                    "Action": "EXCEPTION",
                    "Error":  str(loc_exc),
                })

            time.sleep(0.4)

        # ── summary ───────────────────────────────────────────
        summary = (
            f"\n{'═' * 56}\n"
            f"📍  LOCATION CREATION COMPLETE\n"
            f"{'═' * 56}\n"
            f"  Created : {loc_success}\n"
            f"  Skipped : {loc_skipped}\n"
            f"  Failed  : {loc_failed}\n"
            f"{'═' * 56}"
        )
        self.log(summary)
        self._location_creation_results = list(execution_results)
        

        self.root.after(
            0,
            lambda: self.loc_btn.configure(
                state="normal",
                text="📍  Location Creation",
                fg_color="#2980B9"
            ) if hasattr(self, "loc_btn") else None
        )
        self.root.after(
            0,
            lambda: self.loc_sim_btn.configure(
                state="normal",
                text="🔍  Location Validation",
                fg_color="#7D3C98"
            ) if hasattr(self, "loc_sim_btn") else None
        )
        self.root.after(
            0,
            lambda: self.set_status(
                "✅ Location creation complete."
            )
        )

        _s = loc_success
        _k = loc_skipped
        _f = loc_failed

        self.root.after(
            0,
            lambda: messagebox.showinfo(
                "Location Creation Complete",
                f"Location creation finished!\n\n"
                f"Locations\n"
                f"  ✅ Created  : {_s}\n"
                f"  ⏭ Skipped  : {_k}\n"
                f"  ❌ Failed   : {_f}\n\n"
                f"CSV report saved next to your Census Bridge File."
            )
        )
        
    def start_cost_center_import(self):
        """
        Button handler for '🏢 Create Org Detail Dashboard Info'.
        STEP 1 → Company   (Human_Resources API)
        STEP 2 → Cost Centers (Financial_Management API)
        """

        # 1. Dependency guard
        if not WORKDAY_LIBS_AVAILABLE:
            messagebox.showerror(
                "Missing Libraries",
                "Install the required libraries first:\n\n"
                "    pip install requests lxml\n\n"
                "Then restart the application."
            )
            return

        # 2. Bypassed / guest guard
        if self.auth_data.get("bypassed"):
            messagebox.showerror(
                "Not Connected",
                "You are running in Excel-only (Guest) mode.\n\n"
                "Please log in with valid Workday credentials\n"
                "to use the Org Detail Dashboard import."
            )
            return

        # 3. Final Census File guard  ← reads from Data Creation page picker
        source_file = (
            self.final_census_var.get().strip()
            if hasattr(self, "final_census_var")
            else ""
        )
        if not source_file or not os.path.exists(source_file):
            messagebox.showerror(
                "No Final Census File Selected",
                "Please select a Final Census File first.\n\n"
                "On the Data Creation page, use the\n"
                "📂 Browse button next to\n"
                "'Final Census File' to pick your file.\n\n"
                "The file must contain an\n"
                "'Org Detail Dashboard' tab."
            )
            return

        # 4. Pre-read company name for confirmation dialog
        try:
            company_name = company_extract_from_excel(source_file)
            org_ref_id   = company_generate_reference_id(company_name)
        except Exception as exc:
            messagebox.showerror(
                "Company Read Error",
                f"Could not read Company Name from file:\n\n{exc}"
            )
            return

        # 5. Pre-read cost centers for confirmation dialog
        try:
            cost_centers = cc_extract_from_file(source_file)
            cc_count     = len(cost_centers)
        except Exception:
            cost_centers = []
            cc_count     = 0
        # 5b. Pre-read business units for confirmation dialog
        try:
            business_units = bu_extract_from_excel(source_file)
            bu_count       = len(business_units)
        except Exception:
            business_units = []
            bu_count       = 0
        env    = self.auth_data.get("environment", "SANDBOX")
        tenant = self.auth_data.get("tenant", "")

        # 6. Interactive confirmation popup
        confirmed = {"value": False}

        def _do_confirm():
            confirmed["value"] = True
            popup.destroy()

        def _do_cancel():
            confirmed["value"] = False
            popup.destroy()

        popup = ctk.CTkToplevel(self.root)
        popup.title("⚠️  Confirm Workday Import")
        popup.geometry("520x560")
        popup.resizable(False, False)
        popup.attributes("-topmost", True)
        popup.grab_set()
        popup.grid_columnconfigure(0, weight=1)

        # ── Environment banner ─────────────────────────────────
        env_banner_color = "#922B21" if env == "PRODUCTION" else "#1A5276"
        env_banner_text  = (
            f"🔴  PRODUCTION ENVIRONMENT  —  {tenant}"
            if env == "PRODUCTION"
            else f"🟢  SANDBOX ENVIRONMENT  —  {tenant}"
        )
        env_banner = ctk.CTkFrame(
            popup, corner_radius=0,
            fg_color=env_banner_color, height=52
        )
        env_banner.grid(row=0, column=0, sticky="ew")
        env_banner.grid_propagate(False)
        env_banner.grid_columnconfigure(0, weight=1)
        ctk.CTkLabel(
            env_banner,
            text=env_banner_text,
            font=ctk.CTkFont(size=13, weight="bold"),
            text_color="#FFFFFF"
        ).grid(row=0, column=0, pady=14)

        # ── Warning icon + title ───────────────────────────────
        ctk.CTkLabel(
            popup,
            text="⚠️  This action will create data in Workday",
            font=ctk.CTkFont(size=14, weight="bold"),
            text_color="#E67E22"
        ).grid(row=1, column=0, padx=20, pady=(18, 4))

        ctk.CTkLabel(
            popup,
            text="Please review the details below before continuing.",
            font=ctk.CTkFont(size=11),
        ).grid(row=2, column=0, padx=20, pady=(0, 10))

        # ── Details card ───────────────────────────────────────
        card = ctk.CTkFrame(popup, corner_radius=10)
        card.grid(row=3, column=0, padx=20, pady=(0, 10), sticky="ew")
        card.grid_columnconfigure(0, weight=1)

        details = (
            f"  STEP 1 — COMPANY  (Human_Resources API)\n"
            f"  {'─' * 42}\n"
            f"  Company Name   :  {company_name}\n"
            f"  Reference ID   :  {org_ref_id}\n"
            f"  Availability   :  {COMPANY_AVAILABILITY_DATE}\n"
            f"  Included In    :  {INCLUDED_IN_REFERENCE_ID}\n\n"
            f"  STEP 2 — BUSINESS UNITS  (Human_Resources API)\n"
            f"  {'─' * 42}\n"
            f"  Business Units :  {bu_count} found in file\n"
            f"  Org Type       :  {BU_ORG_TYPE_NAME}\n"
            f"  Existing BUs   :  automatically skipped\n\n"
            f"  STEP 3 — COST CENTERS  (Financial_Management API)\n"
            f"  {'─' * 42}\n"
            f"  Cost Centers   :  {cc_count} found in file\n"
            f"  Org Subtype ID :  {CC_ORG_SUBTYPE_ID}\n"
            f"  Availability   :  {CC_AVAILABILITY_DATE}\n"
            f"  Existing CCs   :  automatically skipped\n\n"
            f"  A CSV execution report will be saved\n"
            f"  next to the Census Bridge File."
        )
        ctk.CTkLabel(
            card,
            text=details,
            font=ctk.CTkFont(size=11, family="Consolas"),
            justify="left",
            anchor="w"
        ).grid(row=0, column=0, padx=16, pady=14, sticky="w")

        # ── Production extra warning ───────────────────────────
        if env == "PRODUCTION":
            warn_frame = ctk.CTkFrame(
                popup, corner_radius=8, fg_color="#7B241C"
            )
            warn_frame.grid(
                row=4, column=0, padx=20,
                pady=(0, 10), sticky="ew"
            )
            ctk.CTkLabel(
                warn_frame,
                text="🔴  WARNING: You are about to write to PRODUCTION.\n"
                     "     This cannot be undone automatically.",
                font=ctk.CTkFont(size=11, weight="bold"),
                text_color="#FFFFFF",
                justify="left"
            ).pack(padx=14, pady=10)

        # ── Buttons ────────────────────────────────────────────
        btn_row = ctk.CTkFrame(popup, fg_color="transparent")
        btn_row.grid(row=5, column=0, padx=20, pady=(4, 20), sticky="ew")
        btn_row.grid_columnconfigure(0, weight=1)
        btn_row.grid_columnconfigure(1, weight=1)

        ctk.CTkButton(
            btn_row,
            text="❌  Cancel — Do NOT import",
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color="#C0392B", hover_color="#922B21",
            height=42, corner_radius=8,
            command=_do_cancel
        ).grid(row=0, column=0, padx=(0, 6), sticky="ew")

        confirm_btn_color = "#922B21" if env == "PRODUCTION" else "#1A5276"
        confirm_btn_hover = "#7B241C" if env == "PRODUCTION" else "#154360"
        confirm_btn_text  = (
            "✅  Yes — Import to PRODUCTION"
            if env == "PRODUCTION"
            else "✅  Yes — Import to Sandbox"
        )
        ctk.CTkButton(
            btn_row,
            text=confirm_btn_text,
            font=ctk.CTkFont(size=12, weight="bold"),
            fg_color=confirm_btn_color,
            hover_color=confirm_btn_hover,
            height=42, corner_radius=8,
            command=_do_confirm
        ).grid(row=0, column=1, padx=(6, 0), sticky="ew")

        popup.bind("<Escape>", lambda e: _do_cancel())
        popup.protocol("WM_DELETE_WINDOW", _do_cancel)
        self.root.wait_window(popup)

        if not confirmed["value"]:
            self.log("ℹ️ Org Detail Dashboard import cancelled by user.")
            return

        # 7. Lock button and launch background thread
        self.cc_btn.configure(
            state="disabled",
            text="⏳  Importing…",
            fg_color="gray"
        )
        self.set_status("🏢 Org Detail Dashboard import running…")
        self.log(
            f"\n{'═' * 56}\n"
            f"🏢  ORG DETAIL DASHBOARD IMPORT STARTED\n"
            f"{'═' * 56}"
        )

        threading.Thread(
            target=self._run_cc_import,
            args=(source_file, company_name, org_ref_id,
                  cost_centers, business_units),
            daemon=True
        ).start()

    # ==========================================================
    # ★ [E4] ORG DETAIL DASHBOARD — BACKGROUND WORKER
    # ==========================================================
    def _run_cc_import(self, source_file, company_name,
                       org_ref_id, cost_centers,
                       business_units=None) -> None:

        execution_results = []

        tenant      = self.auth_data.get("tenant",      "")
        username    = self.auth_data.get("username",    "")
        password    = self.auth_data.get("password",    "")
        fm_endpoint = self.auth_data.get("fm_endpoint", "")
        api_version = self.auth_data.get("api_version", "v44.1")
        hr_endpoint = company_get_hr_endpoint(fm_endpoint)

        # ── Helper defined OUTSIDE try: ────────────────────────────────
        def _get_wid_after_create(ref_id: str, label: str):

            try:
                time.sleep(1.5)

                # ── Attempt 1: Organization_Reference_ID ────────────────────
                _g_soap = company_build_get_soap(
                    api_version, ref_id, username, password, tenant,
                    id_type="Organization_Reference_ID"
                )
                _g_resp = cc_send_soap_request(
                    hr_endpoint, _g_soap, "Get_Organizations",
                    max_retries=3, log_fn=self.log
                )

                if _g_resp and _g_resp.status_code == 200:
                    self.log(
                        f"    🔬 Raw GET for {label} "
                        f"(first 600 chars):\n"
                        f"    {_g_resp.text[:600]}"
                    )
                    _parsed = company_parse_get_response(
                        _g_resp.text, log_fn=self.log
                    )
                    if _parsed["found"] and _parsed["wid"]:
                        self.log(f"    🔍 WID via Org_Ref_ID GET: {_parsed['wid']}")
                        return _parsed["wid"]

                # ── Attempt 2: Company_Reference_ID ─────────────────────────
                self.log(
                    f"    🔄 Trying Company_Reference_ID for {label}…"
                )
                _g_soap2 = company_build_get_soap(
                    api_version, ref_id, username, password, tenant,
                    id_type="Company_Reference_ID"
                )
                _g_resp2 = cc_send_soap_request(
                    hr_endpoint, _g_soap2, "Get_Organizations",
                    max_retries=2, log_fn=self.log
                )
                if _g_resp2 and _g_resp2.status_code == 200:
                    self.log(
                        f"    🔬 Company_Ref_ID GET raw:\n"
                        f"    {_g_resp2.text[:600]}"
                    )
                    _parsed2 = company_parse_get_response(
                        _g_resp2.text, log_fn=self.log
                    )
                    if _parsed2["found"] and _parsed2["wid"]:
                        self.log(
                            f"    🔍 WID via Company_Ref_ID GET: {_parsed2['wid']}"
                        )
                        return _parsed2["wid"]

                # ── Attempt 3: Name-based search ─────────────────────────────
                self.log(
                    f"    🔄 Trying name-based GET for '{company_name}'…"
                )
                _g_soap3 = company_build_get_soap_by_name(
                    api_version, company_name, username, password, tenant
                )
                _g_resp3 = cc_send_soap_request(
                    hr_endpoint, _g_soap3, "Get_Organizations",
                    max_retries=2, log_fn=self.log
                )
                if _g_resp3 and _g_resp3.status_code == 200:
                    self.log(
                        f"    🔬 Name-search GET raw:\n"
                        f"    {_g_resp3.text[:600]}"
                    )
                    _parsed3 = company_parse_get_response(
                        _g_resp3.text, log_fn=self.log
                    )
                    if _parsed3["found"] and _parsed3["wid"]:
                        self.log(
                            f"    ✅ WID from name-search: {_parsed3['wid']}"
                        )
                        return _parsed3["wid"]

                self.log(
                    f"    ⚠ All 3 GET attempts returned no WID for {label}"
                )

            except Exception as _ge:
                self.log(f"    ⚠ Follow-up GET failed for {label}: {_ge}")

            return None

        # ══════════════════════════════════════════════════════════════════
        # STEP A — COMPANY  (Human_Resources API)
        # ══════════════════════════════════════════════════════════════════
        self.log(
            f"\n▶ STEP 1 — COMPANY  ({api_version})\n"
            f"    Company Name : {company_name}\n"
            f"    Reference ID : {org_ref_id}\n"
            f"    HR Endpoint  : {hr_endpoint}"
        )

        # ── STEP A variable initialisers (must be before try:) ────────
        company_wid        = None
        company_status     = "PENDING"
        company_action     = ""
        company_error      = ""
        included_in_status = "PENDING"
        included_in_action = ""
        included_in_error  = ""

        try:
            # ── A1: Get_Organizations — 3 fallback attempts ───────────────
            self.log("    🔎 Attempt 1 — Organization_Reference_ID…")
            get_soap = company_build_get_soap(
                api_version, org_ref_id, username, password, tenant,
                id_type="Organization_Reference_ID"
            )
            get_resp = cc_send_soap_request(
                hr_endpoint, get_soap, "Get_Organizations",
                max_retries=3, log_fn=self.log
            )
            get_parsed = company_parse_get_response(
                get_resp.text if get_resp else "", log_fn=self.log
            )

            if not get_parsed["found"]:
                self.log("    🔎 Attempt 2 — Company_Reference_ID…")
                get_soap2 = company_build_get_soap(
                    api_version, org_ref_id, username, password, tenant,
                    id_type="Company_Reference_ID"
                )
                get_resp2 = cc_send_soap_request(
                    hr_endpoint, get_soap2, "Get_Organizations",
                    max_retries=2, log_fn=self.log
                )
                get_parsed = company_parse_get_response(
                    get_resp2.text if get_resp2 else "", log_fn=self.log
                )

            if not get_parsed["found"]:
                self.log(
                    f"    🔎 Attempt 3 — paginated name search: '{company_name}'…"
                )
                _total_pages  = 1
                _current_page = 1
                while _current_page <= _total_pages:
                    self.log(
                        f"    🔎 Attempt 3 — Page {_current_page} "
                        f"of {_total_pages}…"
                    )
                    get_soap3 = company_build_get_soap_by_name(
                        api_version, company_name, username,
                        password, tenant, page=_current_page,
                    )
                    get_resp3 = cc_send_soap_request(
                        hr_endpoint, get_soap3, "Get_Organizations",
                        max_retries=2, log_fn=self.log,
                    )
                    if get_resp3 is None:
                        self.log(
                            "    ❌ Attempt 3 — No response "
                            "(request failed or timed out)."
                        )
                        break
                    self.log(
                        f"    🔬 Page {_current_page} — "
                        f"HTTP Status: {get_resp3.status_code}"
                    )
                    if get_resp3.status_code != 200:
                        self.log(
                            f"    ❌ Page {_current_page} — "
                            f"HTTP {get_resp3.status_code} — stopping."
                        )
                        break
                    if _current_page == 1 and WORKDAY_LIBS_AVAILABLE:
                        try:
                            _root_pg = etree.fromstring(
                                get_resp3.text.encode("utf-8")
                            )
                            _ns_pg = {"bsvc": "urn:com.workday/bsvc"}
                            _tp_el = _root_pg.find(
                                ".//bsvc:Total_Pages", _ns_pg
                            )
                            if _tp_el is not None and _tp_el.text:
                                _total_pages = int(_tp_el.text)
                                self.log(
                                    f"    ℹ️  Total_Pages = "
                                    f"{_total_pages} (999 orgs per page)"
                                )
                        except Exception:
                            pass
                    get_parsed = company_parse_get_by_name_response(
                        get_resp3.text, company_name, log_fn=self.log,
                    )
                    if get_parsed["found"]:
                        self.log(f"    ✅ Found on page {_current_page}!")
                        break
                    self.log(
                        f"    ℹ️  Not found on page {_current_page} — continuing…"
                    )
                    _current_page += 1

            # ── EXISTS vs CREATE decision ──────────────────────────────────
            if get_parsed["found"]:
                company_wid    = get_parsed["wid"]
                company_status = "EXISTS"
                company_action = "SKIPPED_CREATION"
                self.log(
                    f"    ✅ Company EXISTS — skipping creation.\n"
                    f"       WID      : {company_wid}\n"
                    f"       Org Name : {get_parsed.get('org_name', '')}"
                )
                if not get_parsed.get("included_in_ch_all"):
                    self.log(
                        f"    🔄 'Included in' {INCLUDED_IN_REFERENCE_ID} "
                        f"not set — updating now…"
                    )
                    inc_soap = company_build_upsert_soap(
                        api_version, company_name, org_ref_id,
                        username, password, tenant,
                        include_in_ref_id=INCLUDED_IN_REFERENCE_ID
                    )
                    inc_resp = cc_send_soap_request(
                        hr_endpoint, inc_soap, "Add_Update_Organization",
                        max_retries=3, log_fn=self.log
                    )
                    if inc_resp is None:
                        included_in_status = "FAILED"
                        included_in_error  = "No response from SOAP call."
                        self.log("    ❌ 'Included in' set failed (no response).")
                    else:
                        inc_parsed = company_parse_upsert_response(
                            inc_resp.text, log_fn=self.log
                        )
                        if inc_parsed["success"]:
                            included_in_status = "SUCCESS"
                            included_in_action = "INCLUDED_IN_ASSIGNED"
                            self.log(
                                f"    ✅ 'Included in' set to "
                                f"'{INCLUDED_IN_REFERENCE_ID}'."
                            )
                        else:
                            included_in_status = "FAILED"
                            included_in_error  = inc_parsed["error"]
                            self.log(
                                f"    ⚠ 'Included in' update failed: "
                                f"{inc_parsed['error']}"
                            )
                else:
                    included_in_status = "EXISTS"
                    included_in_action = "ALREADY_SET"
                    self.log(
                        f"    ✅ Already included in "
                        f"'{INCLUDED_IN_REFERENCE_ID}' — no action needed."
                    )

            else:
                self.log("    ℹ️  Company not found — creating…")
                create_soap = company_build_upsert_soap(
                    api_version, company_name, org_ref_id,
                    username, password, tenant,
                    include_in_ref_id=None
                )
                create_resp = cc_send_soap_request(
                    hr_endpoint, create_soap,
                    "Add_Update_Organization",
                    max_retries=3, log_fn=self.log
                )
                if create_resp is None:
                    raise RuntimeError(
                        "Add_Update_Organization (create) failed — no response."
                    )
                create_parsed = company_parse_upsert_response(
                    create_resp.text, log_fn=self.log
                )
                if not create_parsed["success"]:
                    raise RuntimeError(
                        f"Add_Update_Organization fault: "
                        f"{create_parsed['error']}"
                    )
                self.log("    🔍 Verifying WID via Get_Organizations…")
                company_wid = _get_wid_after_create(
                    org_ref_id, f"Company '{company_name}'"
                )
                company_status = "CREATED"
                company_action = "CREATED_NEW"
                self.log(f"    ✅ Company CREATED  WID={company_wid}")
                self.log(
                    f"    🔄 Setting 'Included in' → "
                    f"'{INCLUDED_IN_REFERENCE_ID}'…"
                )
                inc_soap = company_build_upsert_soap(
                    api_version, company_name, org_ref_id,
                    username, password, tenant,
                    include_in_ref_id=INCLUDED_IN_REFERENCE_ID
                )
                inc_resp = cc_send_soap_request(
                    hr_endpoint, inc_soap, "Add_Update_Organization",
                    max_retries=3, log_fn=self.log
                )
                if inc_resp is None:
                    included_in_status = "FAILED"
                    included_in_error  = "No response from SOAP call."
                    self.log("    ❌ 'Included in' set failed (no response).")
                else:
                    inc_parsed = company_parse_upsert_response(
                        inc_resp.text, log_fn=self.log
                    )
                    if inc_parsed["success"]:
                        included_in_status = "SUCCESS"
                        included_in_action = "INCLUDED_IN_ASSIGNED"
                        self.log(
                            f"    ✅ 'Included in' set to "
                            f"'{INCLUDED_IN_REFERENCE_ID}'."
                        )
                    else:
                        included_in_status = "FAILED"
                        included_in_error  = inc_parsed["error"]
                        self.log(
                            f"    ⚠ 'Included in' update failed: "
                            f"{inc_parsed['error']}"
                        )

        except Exception as company_exc:
            company_status = "FAILED"
            company_error  = str(company_exc)
            self.log(f"    ❌ Company STEP failed: {company_exc}")

        except Exception as company_exc:
            company_status = "FAILED"
            company_error  = str(company_exc)
            self.log(f"    ❌ Company STEP failed: {company_exc}")

        # ★ [E6] Append company row to execution report
        execution_results.append({
            "Type":              "COMPANY",
            "Name":              company_name,
            "Reference_ID":      org_ref_id,
            "WID":               company_wid or "",
            "Status":            company_status,
            "Action":            company_action,
            "Error":             company_error,
            "Included_In":       INCLUDED_IN_REFERENCE_ID,
            "Included_In_Status": included_in_status,
            "Included_In_Action": included_in_action,
            "Included_In_Error":  included_in_error,
        })
        
        # ══════════════════════════════════════════════════════════════════
        # STEP B — BUSINESS UNITS  (Human_Resources API)
        # ══════════════════════════════════════════════════════════════════
        if business_units is None:
            business_units = []

        self.log(
            f"\n▶ STEP 2 — BUSINESS UNITS  ({api_version})\n"
            f"    HR Endpoint  : {hr_endpoint}\n"
            f"    Total found  : {len(business_units)}"
        )

        bu_success = 0
        bu_skipped = 0
        bu_failed  = 0

        for idx, bu in enumerate(business_units, start=1):
            bu_name = bu.get("Name",   "")
            m_code  = bu.get("M Code", bu_name)
            # ── Superior Name Code = M Code of the parent BU ──────
            # "Superior Name Code" is the Reference_ID needed by
            # Workday SOAP.  Fall back to "Superior Name" only
            # if the Code column is absent (older file formats).
            superior_m_code = bu.get(
                "Superior Name Code",
                bu.get("Superior Name", "")
            )
            self.log(
                f"    [{idx}/{len(business_units)}] "
                f"BU: '{bu_name}'  "
                f"M Code: '{m_code}'  "
                f"Superior M Code: '{superior_m_code}'"
            )


            # ── B1: Check if BU already exists ───────────────────────────
            bu_get_parsed = {"found": False, "wid": None}
            try:
                get_soap = bu_build_get_soap(
                    api_version, m_code, username, password, tenant
                )
                get_resp = cc_send_soap_request(
                    hr_endpoint, get_soap, "Get_Organizations",
                    max_retries=2, log_fn=self.log
                )
                bu_get_parsed = bu_parse_get_response(
                    get_resp.text if get_resp else "",
                    log_fn=self.log
                )
            except Exception as chk_exc:
                self.log(
                    f"    ⚠ BU existence check failed for '{m_code}': "
                    f"{chk_exc} — attempting create anyway."
                )

            if bu_get_parsed["found"]:
                self.log(
                    f"    ⏭ SKIPPING '{bu_name}' — already exists  "
                    f"WID={bu_get_parsed['wid']}"
                )
                bu_skipped += 1
                execution_results.append({
                    "Type":               "BUSINESS_UNIT",
                    "Name":               bu_name,
                    "Reference_ID":       m_code,
                    "WID":                bu_get_parsed["wid"] or "",
                    "Status":             "SKIPPED",
                    "Action":             "ALREADY_EXISTS",
                    "Error":              "",
                    "Included_In":        "",
                    "Included_In_Status": "",
                    "Included_In_Action": "",
                    "Included_In_Error":  "",
                })
                continue

            # ── B2: Create BU ─────────────────────────────────────────────
            try:
                create_soap = bu_build_create_soap(
                    api_version, bu_name, m_code, superior_m_code,
                    username, password, tenant
                )
                create_resp = cc_send_soap_request(
                    hr_endpoint, create_soap, "Add_Update_Organization",
                    max_retries=3, log_fn=self.log
                )
                if create_resp is None:
                    raise RuntimeError("No response from SOAP call.")

                bu_created = bu_parse_create_response(
                    create_resp.text, log_fn=self.log
                )
                if bu_created["success"]:
                    bu_wid = bu_created["wid"]
                    if not bu_wid:
                        bu_wid = _get_wid_after_create(m_code, f"BU '{bu_name}'")
                    self.log(f"    ✅ CREATED BU '{bu_name}'  WID={bu_wid}")
                    bu_success += 1
                    execution_results.append({
                        "Type":               "BUSINESS_UNIT",
                        "Name":               bu_name,
                        "Reference_ID":       m_code,
                        "WID":                bu_created["wid"] or "",
                        "Status":             "SUCCESS",
                        "Action":             "CREATED",
                        "Error":              "",
                        "Included_In":        "",
                        "Included_In_Status": "",
                        "Included_In_Action": "",
                        "Included_In_Error":  "",
                    })
                else:
                    self.log(
                        f"    ❌ FAILED BU '{bu_name}': "
                        f"{bu_created['error']}"
                    )
                    bu_failed += 1
                    execution_results.append({
                        "Type":               "BUSINESS_UNIT",
                        "Name":               bu_name,
                        "Reference_ID":       m_code,
                        "WID":                "",
                        "Status":             "FAILED",
                        "Action":             "CREATE_FAILED",
                        "Error":              bu_created["error"],
                        "Included_In":        "",
                        "Included_In_Status": "",
                        "Included_In_Action": "",
                        "Included_In_Error":  "",
                    })
            except Exception as bu_exc:
                self.log(
                    f"    ❌ Exception for BU '{bu_name}': {bu_exc}"
                )
                bu_failed += 1
                execution_results.append({
                    "Type":               "BUSINESS_UNIT",
                    "Name":               bu_name,
                    "Reference_ID":       m_code,
                    "WID":                "",
                    "Status":             "FAILED",
                    "Action":             "EXCEPTION",
                    "Error":              str(bu_exc),
                    "Included_In":        "",
                    "Included_In_Status": "",
                    "Included_In_Action": "",
                    "Included_In_Error":  "",
                })

            time.sleep(0.4)

        # ══════════════════════════════════════════════════════════════════
        # STEP C — COST CENTERS  (Financial_Management API)
        # ══════════════════════════════════════════════════════════════════
        self.log(
            f"\n▶ STEP 3 — COST CENTERS  ({api_version})\n"
            f"    FM Endpoint  : {fm_endpoint}\n"
            f"    Total found  : {len(cost_centers)}"
        )

        cfg          = load_wd_config()
        env_key      = self.auth_data.get("environment", "SANDBOX")
        env_cfg      = cfg.get(env_key, {})
        avail_date   = env_cfg.get(
            "availability_date", CC_AVAILABILITY_DATE
        )
        is_active    = env_cfg.get("is_active",      CC_IS_ACTIVE)
        org_sub_id   = env_cfg.get(
            "org_subtype_id", CC_ORG_SUBTYPE_ID
        )

        cc_success = 0
        cc_skipped = 0
        cc_failed  = 0

        for idx, cc in enumerate(cost_centers, start=1):
            cc_name      = cc.get("COST_CENTER_NAME",      "")
            cc_code      = cc.get("COST_CENTER_CODE",      cc_name)
            cc_id        = cc.get("COST_CENTER_ID",        cc_name)
            cc_hierarchy = cc.get("COST_CENTER_HIERARCHY", "")
            hier_ref_id  = cc.get("HIERARCHY_REF_ID",      org_ref_id)

            self.log(
                f"    [{idx}/{len(cost_centers)}] "
                f"CC: '{cc_name}'  |  ID: '{cc_id}'  |  "
                f"CC Hierarchy: '{cc_hierarchy}'  |  "
                f"Hierarchy Ref ID: '{hier_ref_id}'"
            )

            # ── B1: Check if CC already exists ───────────────────────────
            try:
                exists = cc_check_exists(
                    api_version, fm_endpoint,
                    cc_id, username, password, tenant,
                    log_fn=self.log
                )
            except Exception as chk_exc:
                self.log(
                    f"    ⚠ Existence check failed for '{cc_id}': "
                    f"{chk_exc} — attempting upsert anyway."
                )
                exists = {"found": False, "wid": None}

            if exists["found"]:
                _cc_ex_wid = exists["wid"] or ""
                self.log(
                    f"    ⏭ SKIPPING '{cc_name}' — already exists."
                    + (f"  WID={_cc_ex_wid}" if _cc_ex_wid else "")
                )
                cc_skipped += 1
                execution_results.append({
                    "Type":         "COST_CENTER",
                    "Name":         cc_name,
                    "Reference_ID": cc_id,
                    "WID":          _cc_ex_wid,
                    "Status":       "SKIPPED",
                    "Action":       "ALREADY_EXISTS",
                    "Error":        "",
                    "Included_In":              "",
                    "Included_In_Status":       "",
                    "Included_In_Action":       "",
                    "Included_In_Error":        "",
                })
                continue

            # ── B2: Put_Cost_Center ───────────────────────────────────────
            try:
                soap_body = cc_build_soap_envelope(
                    api_version,
                    cc_id,
                    cc_name,
                    cc_code,
                    org_sub_id,
                    hier_ref_id,
                    avail_date,
                    is_active,
                    username,
                    password,
                    tenant,
                )
                response = cc_send_soap_request(
                    fm_endpoint,
                    soap_body,
                    "Put_Cost_Center",
                    max_retries=3,
                    log_fn=self.log,
                )

                if response is None:
                    raise RuntimeError(
                        "SOAP request returned None (no response)."
                    )

                if response.status_code == 200 and (
                    "Put_Cost_Center_Response" in response.text or
                    "Cost_Center_Reference"    in response.text
                ):
                    wid = cc_parse_success(
                        response.text, cc_name, log_fn=self.log
                    )
                    self.log(
                        f"    ✅ CREATED '{cc_name}'  WID={wid}"
                    )
                    cc_success += 1
                    execution_results.append({
                        "Type":         "COST_CENTER",
                        "Name":         cc_name,
                        "Reference_ID": cc_id,
                        "WID":          wid,
                        "Status":       "SUCCESS",
                        "Action":       "CREATED",
                        "Error":        "",
                        "Included_In":              "",
                        "Included_In_Status":       "",
                        "Included_In_Action":       "",
                        "Included_In_Error":        "",
                    })

                else:
                    err_msg = cc_parse_error(
                        response.text, cc_id, log_fn=self.log
                    )
                    self.log(
                        f"    ❌ FAILED '{cc_name}': {err_msg}"
                    )
                    cc_failed += 1
                    execution_results.append({
                        "Type":         "COST_CENTER",
                        "Name":         cc_name,
                        "Reference_ID": cc_id,
                        "WID":          "",
                        "Status":       "FAILED",
                        "Action":       "PUT_FAILED",
                        "Error":        err_msg,
                        "Included_In":              "",
                        "Included_In_Status":       "",
                        "Included_In_Action":       "",
                        "Included_In_Error":        "",
                    })

            except Exception as cc_exc:
                self.log(
                    f"    ❌ Exception for '{cc_name}': {cc_exc}"
                )
                cc_failed += 1
                execution_results.append({
                    "Type":         "COST_CENTER",
                    "Name":         cc_name,
                    "Reference_ID": cc_id,
                    "WID":          "",
                    "Status":       "FAILED",
                    "Action":       "EXCEPTION",
                    "Error":        str(cc_exc),
                    "Included_In":              "",
                    "Included_In_Status":       "",
                    "Included_In_Action":       "",
                    "Included_In_Error":        "",
                })

            time.sleep(0.4)   # polite throttle between CC calls

        # ══════════════════════════════════════════════════════════════════
        # STEP D — ACQUIRED FROM ORG  (Human_Resources API)
        # ══════════════════════════════════════════════════════════════════
        self.log(
            f"\n▶ STEP 4 — ACQUIRED FROM ORG  ({api_version})\n"
            f"    HR Endpoint  : {hr_endpoint}"
        )

        acq_org_name = ""
        acq_ref_id   = ""
        acq_wid      = None
        acq_status   = "PENDING"
        acq_action   = ""
        acq_error    = ""

        try:
            acq_data     = acquired_from_extract_from_excel(source_file)
            acq_org_name = acq_data["org_name"]
            acq_ref_id   = acq_data["reference_id"]

            self.log(
                f"    Org Name     : {acq_org_name}\n"
                f"    Reference ID : {acq_ref_id}"
            )

            # ── Check if Acquired From org already exists ──────────────
            get_soap = company_build_get_soap(
                api_version, acq_ref_id, username, password, tenant
            )
            get_resp = cc_send_soap_request(
                hr_endpoint, get_soap, "Get_Organizations",
                max_retries=2, log_fn=self.log
            )
            acq_get_parsed = bu_parse_get_response(
                get_resp.text if get_resp else "",
                log_fn=self.log
            )

            if acq_get_parsed["found"]:
                acq_wid    = acq_get_parsed["wid"]
                acq_status = "EXISTS"
                acq_action = "SKIPPED_CREATION"
                self.log(
                    f"    ✅ Acquired From org EXISTS — skipping.\n"
                    f"       WID      : {acq_wid}"
                )
            else:
                # ── Create Acquired From org ───────────────────────────
                self.log(
                    "    ℹ️  Acquired From org not found — creating…"
                )
                create_soap = acquired_from_build_create_soap(
                    api_version, acq_org_name, acq_ref_id,
                    username, password, tenant
                )
                create_resp = cc_send_soap_request(
                    hr_endpoint, create_soap,
                    "Organization_Add_Update",
                    max_retries=3, log_fn=self.log
                )
                if create_resp is None:
                    raise RuntimeError(
                        "Organization_Add_Update (Acquired From) "
                        "failed — no response."
                    )
                acq_parsed = acquired_from_parse_create_response(
                    create_resp.text, log_fn=self.log
                )
                if acq_parsed["success"]:
                    acq_wid    = acq_parsed["wid"]
                    if not acq_wid:
                        acq_wid = _get_wid_after_create(
                            acq_ref_id,
                            f"Acquired From '{acq_org_name}'"
                        )
                    acq_status = "CREATED"          # ← FIX: was never set
                    acq_action = "CREATED_NEW"       # ← FIX: was never set
                    self.log(
                        f"    ✅ Acquired From org CREATED  WID={acq_wid}"
                    )
                else:
                    raise RuntimeError(
                        f"Organization_Add_Update fault: "
                        f"{acq_parsed['error']}"
                    )

        except Exception as acq_exc:
            acq_status = "FAILED"
            acq_error  = str(acq_exc)
            self.log(
                f"    ❌ Acquired From STEP failed: {acq_exc}"
            )

        execution_results.append({
            "Type":               "ACQUIRED_FROM",
            "Name":               acq_org_name,
            "Reference_ID":       acq_ref_id,
            "WID":                acq_wid or "",
            "Status":             acq_status,
            "Action":             acq_action,
            "Error":              acq_error,
            "Included_In":        "",
            "Included_In_Status": "",
            "Included_In_Action": "",
            "Included_In_Error":  "",
        })
        
        # ══════════════════════════════════════════════════════════════════
        # STEP D — SUMMARY + CSV REPORT
        # ══════════════════════════════════════════════════════════════════
        summary = (
            f"\n{'═' * 56}\n"
            f"🏢  ORG DETAIL DASHBOARD IMPORT COMPLETE\n"
            f"{'═' * 56}\n"
            f"  Company    : {company_status}"
            + (f"  (WID={company_wid})" if company_wid else "") + "\n"
            f"  Incl-In    : {included_in_status}\n"
            f"  BU Created : {bu_success}\n"
            f"  BU Skipped : {bu_skipped}\n"
            f"  BU Failed  : {bu_failed}\n"
            f"  CC Created : {cc_success}\n"
            f"  CC Skipped : {cc_skipped}\n"
            f"  CC Failed  : {cc_failed}\n"
            f"  Acq From   : {acq_status}"
            + (f"  (WID={acq_wid})" if acq_wid else "") + "\n"
            f"{'═' * 56}"
        )
        self.log(summary)

        # ★ [E7] Save CSV report
        self._org_creation_results = list(execution_results)

        # Unlock button on main thread
        self.root.after(
            0,
            lambda: self.cc_btn.configure(
                state="normal",
                text="🏢  Create Org Information",
                fg_color="#1A5276"
            )
        )
        self.root.after(
            0, lambda: self.set_status("✅ Org Detail Dashboard import complete.")
        )
        

# ==========================================================
    # SIMULATION — ENTRY POINT
    # ==========================================================
    def start_cost_center_simulation(self):
        """
        Simulation button — checks Workday WITHOUT creating anything.
        """
        if not WORKDAY_LIBS_AVAILABLE:
            messagebox.showerror(
                "Missing Libraries",
                "Install the required libraries first:\n\n"
                "    pip install requests lxml\n\n"
                "Then restart the application."
            )
            return

        if self.auth_data.get("bypassed"):
            messagebox.showerror(
                "Not Connected",
                "You are running in Excel-only (Guest) mode.\n\n"
                "Please log in with valid Workday credentials\n"
                "to use simulation mode."
            )
            return

        # Final Census File guard  ← reads from Data Creation page picker
        source_file = (
            self.final_census_var.get().strip()
            if hasattr(self, "final_census_var")
            else ""
        )
        if not source_file or not os.path.exists(source_file):
            messagebox.showerror(
                "No Final Census File Selected",
                "Please select a Final Census File first.\n\n"
                "On the Data Creation page, use the\n"
                "📂 Browse button next to\n"
                "'Final Census File' to pick your file.\n\n"
                "The file must contain an\n"
                "'Org Detail Dashboard' tab."
            )
            return

        try:
            company_name = company_extract_from_excel(source_file)
            org_ref_id   = company_generate_reference_id(company_name)
        except Exception as exc:
            messagebox.showerror(
                "Company Read Error",
                f"Could not read Company Name from file:\n\n{exc}"
            )
            return

        try:
            cost_centers = cc_extract_from_file(source_file)
            cc_count     = len(cost_centers)
        except Exception:
            cost_centers = []
            cc_count     = 0
        try:
            business_units = bu_extract_from_excel(source_file)
            bu_count       = len(business_units)
        except Exception:
            business_units = []
            bu_count       = 0
            
        env    = self.auth_data.get("environment", "SANDBOX")
        tenant = self.auth_data.get("tenant", "")

        info_msg = (
            f"🧪  SIMULATION / VALIDATION MODE\n"
            f"{'─' * 52}\n\n"
            f"Environment  : {env}\n"
            f"Tenant       : {tenant}\n\n"
            f"Company Name : {company_name}\n"
            f"Reference ID : {org_ref_id}\n"
            f"Business Units : {bu_count} found in file\n"
            f"Cost Centers   : {cc_count} found in file\n\n"
            f"This will CHECK Workday for existing records\n"
            f"but will NOT create or modify anything.\n\n"
            f"{'─' * 52}\n"
            f"Run simulation?"
        )

        if not messagebox.askyesno(
            "Run Simulation / Validation",
            info_msg, icon="question"
        ):
            self.log("ℹ️ Simulation cancelled by user.")
            return

        self.cc_sim_btn.configure(
            state="disabled", text="⏳  Simulating…",
            fg_color="gray"
        )
        self.cc_btn.configure(state="disabled")
        self.set_status("🧪 Simulation mode running…")
        self.log(
            f"\n{'═' * 56}\n"
            f"🧪  ORG DETAIL DASHBOARD SIMULATION STARTED\n"
            f"{'═' * 56}"
        )

        threading.Thread(
            target=self._run_cc_simulation,
            args=(source_file, company_name, org_ref_id,
                  cost_centers, business_units),
            daemon=True
        ).start()

    # ==========================================================
    # SIMULATION — BACKGROUND WORKER
    # ==========================================================
    def _run_cc_simulation(self, source_file, company_name,
                            org_ref_id, cost_centers,
                            business_units=None):
        """
        Runs on a background thread.
        Only calls GET endpoints — nothing is created or modified.
        """
        sim_results:  list = []
        report_lines: list = []

        tenant      = self.auth_data.get("tenant",      "")
        username    = self.auth_data.get("username",    "")
        password    = self.auth_data.get("password",    "")
        fm_endpoint = self.auth_data.get("fm_endpoint", "")
        api_version = self.auth_data.get("api_version", "v44.1")
        hr_endpoint = company_get_hr_endpoint(fm_endpoint)

        # ── Report header ─────────────────────────────────────────────
        report_lines.append(("🧪  SIMULATION / VALIDATION REPORT", "stage"))
        report_lines.append(("═" * 56, "stage"))
        report_lines.append((f"Environment  : {self.auth_data.get('environment','N/A')}", "stage"))
        report_lines.append((f"Tenant       : {self.auth_data.get('tenant', '')}", "stage"))
        report_lines.append((f"Company Name : {company_name}", "stage"))
        report_lines.append((f"Reference ID : {org_ref_id}", "stage"))
        report_lines.append((f"Cost Centers : {len(cost_centers)} found in file", "stage"))
        report_lines.append(("", "stage"))

        # ── STEP 1 — Company check (read-only) ────────────────────────
        report_lines.append(("▶ STEP 1 — COMPANY CHECK  (Human_Resources API)", "stage"))
        report_lines.append(("─" * 56, "stage"))
        self.log(
            f"\n🧪 STEP 1 — COMPANY CHECK\n"
            f"    Reference ID : {org_ref_id}\n"
            f"    HR Endpoint  : {hr_endpoint}"
        )

        company_sim_status = "UNKNOWN"
        company_wid        = None
        company_error      = ""
        get_parsed         = {"found": False, "wid": None,
                              "org_name": "", "included_in_ch_all": False}

        try:
            self.log("    🔎 Attempt 1 — Get_Organizations by Organization_Reference_ID…")
            get_soap = company_build_get_soap(
                api_version, org_ref_id, username, password, tenant,
                id_type="Organization_Reference_ID"
            )
            get_resp = cc_send_soap_request(
                hr_endpoint, get_soap, "Get_Organizations",
                max_retries=2, log_fn=self.log
            )
            if get_resp and get_resp.status_code == 200:
                get_parsed = company_parse_get_response(
                    get_resp.text, log_fn=self.log
                )

            # ── Attempt 2: Company_Reference_ID ───────────────────────
            if not get_parsed["found"]:
                self.log("    🔎 Attempt 2 — Get_Organizations by Company_Reference_ID…")
                get_soap2 = company_build_get_soap(
                    api_version, org_ref_id, username, password, tenant,
                    id_type="Company_Reference_ID"
                )
                get_resp2 = cc_send_soap_request(
                    hr_endpoint, get_soap2, "Get_Organizations",
                    max_retries=2, log_fn=self.log
                )
                if get_resp2 and get_resp2.status_code == 200:
                    get_parsed = company_parse_get_response(
                        get_resp2.text, log_fn=self.log
                    )

# ── Attempt 3: Paginated name search ──────────────────────
            if not get_parsed["found"]:
                self.log(
                    f"    🔎 Attempt 3 — Get_Organizations paginated name "
                    f"search: '{company_name}'…"
                )

                _total_pages  = 1
                _current_page = 1
                while _current_page <= _total_pages:
                    self.log(
                        f"    🔎 Attempt 3 — Page {_current_page} "
                        f"of {_total_pages}…"
                    )
                    get_soap3 = company_build_get_soap_by_name(
                        api_version,
                        company_name,
                        username,
                        password,
                        tenant,
                        page=_current_page,
                    )
                    get_resp3 = cc_send_soap_request(
                        hr_endpoint,
                        get_soap3,
                        "Get_Organizations",
                        max_retries=2,
                        log_fn=self.log,
                    )
                    if get_resp3 is None:
                        self.log(
                            "    ❌ Attempt 3 — No response "
                            "(request failed or timed out)."
                        )
                        break
                    self.log(
                        f"    🔬 Page {_current_page} — "
                        f"HTTP Status: {get_resp3.status_code}"
                    )
                    if get_resp3.status_code != 200:
                        self.log(
                            f"    ❌ Page {_current_page} — "
                            f"HTTP {get_resp3.status_code} — stopping."
                        )
                        break
                    if _current_page == 1 and WORKDAY_LIBS_AVAILABLE:
                        try:
                            _root_pg = etree.fromstring(
                                get_resp3.text.encode("utf-8")
                            )
                            _ns_pg = {"bsvc": "urn:com.workday/bsvc"}
                            _tp_el = _root_pg.find(
                                ".//bsvc:Total_Pages", _ns_pg
                            )
                            if _tp_el is not None and _tp_el.text:
                                _total_pages = int(_tp_el.text)
                                self.log(
                                    f"    ℹ️  Total_Pages = "
                                    f"{_total_pages} "
                                    f"(999 orgs per page)"
                                )
                        except Exception:
                            pass
                    get_parsed = company_parse_get_by_name_response(
                        get_resp3.text,
                        company_name,
                        log_fn=self.log,
                    )
                    if get_parsed["found"]:
                        self.log(
                            f"    ✅ Found on page {_current_page}!"
                        )
                        break
                    self.log(
                        f"    ℹ️  Not found on page {_current_page} "
                        f"— continuing…"
                    )
                    _current_page += 1
                if get_parsed["found"]:
                    self.log(
                        "    ⚠️  Found by NAME — the "
                        "Organization_Reference_ID in Workday "
                        f"differs from generated ID '{org_ref_id}'.\n"
                        "    Live creation will be SKIPPED to "
                        "avoid duplicates."
                    )                       
            if get_parsed["found"]:
                company_wid        = get_parsed["wid"]
                company_sim_status = "EXISTS"
                incl_flag = (
                    "✅ YES" if get_parsed["included_in_ch_all"]
                    else "⚠️ NOT SET"
                )
                report_lines.append((
                    "  ✅ Company EXISTS in Workday — no action needed.",
                    "success"
                ))
                report_lines.append((
                    f"     WID          : {company_wid}", "success"
                ))
                report_lines.append((
                    f"     Org Name     : {get_parsed['org_name']}", "success"
                ))
                report_lines.append((
                    f"     Included In  : {incl_flag} ({INCLUDED_IN_REFERENCE_ID})",
                    "success"
                ))
                if not get_parsed["included_in_ch_all"]:
                    report_lines.append((
                        f"  ⚠️ 'Included in' {INCLUDED_IN_REFERENCE_ID} "
                        f"NOT set — Live run will fix this.", "warning"
                    ))
                self.log(
                    f"    ✅ EXISTS  WID={company_wid}  "
                    f"IncludedIn={get_parsed['included_in_ch_all']}"
                )

            else:                               # ← 12 spaces — CORRECT (matches if)
                company_sim_status = "WILL_CREATE"
                report_lines.append((
                    "  ℹ️ Company NOT FOUND in Workday after 3 lookup attempts.",
                    "warning"
                ))
                report_lines.append((
                    f"     → Live run will CREATE: '{company_name}'", "warning"
                ))
                report_lines.append((
                    f"     → Then set 'Included in' = {INCLUDED_IN_REFERENCE_ID}",
                    "warning"
                ))
                self.log(
                    "    ℹ️ NOT FOUND after all 3 attempts — "
                    "Live run will create it."
                )

        except Exception as exc:                # ← 8 spaces — CORRECT (matches try)
            company_sim_status = "ERROR"
            company_error      = str(exc)
            report_lines.append((f"  ❌ ERROR: {exc}", "error"))
            self.log(f"    ❌ Company check error: {exc}")

        sim_results.append({
            "Type":         "COMPANY",
            "Name":         company_name,
            "Reference_ID": org_ref_id,
            "WID":          company_wid or "",
            "Sim_Status":   company_sim_status,
            "Error":        company_error,
            "Note":         "Simulation — no changes made"
        })
        report_lines.append(("", "stage"))

        # ── STEP 1.5 — Business Unit checks (read-only) ──────────────────
        if business_units is None:
            business_units = []

        report_lines.append((
            "▶ STEP 1.5 — BUSINESS UNIT CHECKS  (Human_Resources API)",
            "stage"
        ))
        report_lines.append(("─" * 56, "stage"))
        self.log(
            f"\n🧪 STEP 1.5 — BUSINESS UNIT CHECKS  "
            f"({len(business_units)} total)"
        )

        bu_will_create  = 0
        bu_will_skip    = 0
        bu_check_errors = 0

        for idx, bu in enumerate(business_units, start=1):
            bu_name = bu.get("Name",   "")
            m_code  = bu.get("M Code", bu_name)
            # ── Superior Name Code = M Code of the parent BU ──────
            # "Superior Name Code" is the Reference_ID needed by
            # Workday SOAP.  Fall back to "Superior Name" only
            # if the Code column is absent (older file formats).
            superior_m_code = bu.get(
                "Superior Name Code",
                bu.get("Superior Name", "")
            )
            self.log(
                f"    [{idx}/{len(business_units)}] "
                f"BU: '{bu_name}'  "
                f"M Code: '{m_code}'  "
                f"Superior M Code: '{superior_m_code}'"
            )

            sim_bu_status  = "UNKNOWN"
            bu_check_error = ""
            bu_wid         = None

            try:
                get_soap = bu_build_get_soap(
                    api_version, m_code, username, password, tenant
                )
                get_resp = cc_send_soap_request(
                    hr_endpoint, get_soap, "Get_Organizations",
                    max_retries=2, log_fn=self.log
                )
                bu_get_parsed = bu_parse_get_response(
                    get_resp.text if get_resp else "",
                    log_fn=self.log
                )
                if bu_get_parsed["found"]:
                    bu_wid        = bu_get_parsed["wid"]
                    sim_bu_status = "EXISTS_SKIP"
                    bu_will_skip += 1
                    report_lines.append((
                        f"  ⏭ [{idx}] '{bu_name}' — EXISTS → will be SKIPPED  "
                        f"WID={bu_wid}",
                        "warning"
                    ))
                    self.log("      ⏭ EXISTS — will skip on Live run.")
                else:
                    sim_bu_status  = "WILL_CREATE"
                    bu_will_create += 1
                    report_lines.append((
                        f"  ✅ [{idx}] '{bu_name}' — NOT FOUND → will be CREATED",
                        "success"
                    ))
                    self.log("      ✅ NOT FOUND — will create on Live run.")

            except Exception as exc:
                sim_bu_status   = "CHECK_ERROR"
                bu_check_error  = str(exc)
                bu_check_errors += 1
                report_lines.append((
                    f"  ❌ [{idx}] '{bu_name}' — CHECK ERROR: {exc}",
                    "error"
                ))
                self.log(f"      ❌ Check error: {exc}")

            sim_results.append({
                "Type":         "BUSINESS_UNIT",
                "Name":         bu_name,
                "Reference_ID": m_code,
                "WID":          bu_wid or "",
                "Sim_Status":   sim_bu_status,
                "Error":        bu_check_error,
                "Note":         "Simulation — no changes made"
            })
            time.sleep(0.2)

        report_lines.append(("", "stage"))
        
        # ── STEP 2 — Cost Center checks (read-only) ───────────────────
        report_lines.append(
            ("▶ STEP 2 — COST CENTER CHECKS  (Financial_Management API)",
             "stage"))
        report_lines.append(("─" * 56, "stage"))
        self.log(f"\n🧪 STEP 2 — COST CENTER CHECKS  ({len(cost_centers)} total)")

        cc_will_create = 0
        cc_will_skip   = 0
        cc_errors      = 0
        data_warnings  = []

        for idx, cc in enumerate(cost_centers, start=1):
            cc_name      = cc.get("COST_CENTER_NAME",      "")
            cc_code      = cc.get("COST_CENTER_CODE",      cc_name)
            cc_id        = cc.get("COST_CENTER_ID",        cc_name)
            cc_hierarchy = cc.get("COST_CENTER_HIERARCHY", "")
            hier_ref_id  = cc.get("HIERARCHY_REF_ID",      org_ref_id)

            self.log(
                f"    [{idx}/{len(cost_centers)}] "
                f"CC: '{cc_name}'  |  ID: '{cc_id}'  |  "
                f"CC Hierarchy: '{cc_hierarchy}'  |  "
                f"Hierarchy Ref ID: '{hier_ref_id}'"
            )

            # Data field validation
            field_errs = []
            if not cc_name.strip():
                field_errs.append("COST_CENTER_NAME is blank")
            if not cc_id.strip():
                field_errs.append("COST_CENTER_ID is blank")
            if not cc_code.strip():
                field_errs.append("COST_CENTER_CODE is blank")
            if not hier_ref_id.strip():
                field_errs.append(
                    "HIERARCHY_REF_ID is blank — will fall back to company ref ID"
                )
            if field_errs:
                data_warnings.extend([(cc_name, e) for e in field_errs])

            sim_cc_status = "UNKNOWN"
            check_error   = ""

            try:
                exists = cc_check_exists(
                    api_version, fm_endpoint,
                    cc_id, username, password, tenant,
                    log_fn=self.log
                )
                if exists["found"]:
                    sim_cc_status = "EXISTS_SKIP"
                    cc_will_skip += 1
                    _cc_wid = exists["wid"] or ""
                    report_lines.append((
                        f"  ⏭ [{idx}] '{cc_name}' — EXISTS → will be SKIPPED"
                        + (f"  WID={_cc_wid}" if _cc_wid else ""),
                        "warning"
                    ))
                    self.log(
                        f"      ⏭ EXISTS — will skip on Live run."
                        + (f"  WID={_cc_wid}" if _cc_wid else "")
                    )
                else:
                    _cc_wid = ""
                    sim_cc_status = "WILL_CREATE"
                    cc_will_create += 1
                    report_lines.append((
                        f"  ✅ [{idx}] '{cc_name}' — NOT FOUND → will be CREATED",
                        "success"
                    ))
                    self.log("      ✅ NOT FOUND — will create on Live run.")

            except Exception as exc:
                sim_cc_status = "CHECK_ERROR"
                check_error   = str(exc)
                cc_errors     += 1
                report_lines.append(
                    (f"  ❌ [{idx}] '{cc_name}' — CHECK ERROR: {exc}", "error"))
                self.log(f"      ❌ Check error: {exc}")

            if field_errs:
                report_lines.append(
                    (f"     ⚠️  Data: {'; '.join(field_errs)}", "warning"))

            sim_results.append({
                "Type":         "COST_CENTER",
                "Name":         cc_name,
                "Reference_ID": cc_id,
                "WID":          _cc_wid if sim_cc_status == "EXISTS_SKIP" else "",
                "Sim_Status":   sim_cc_status,
                "Error":        check_error,
                "Note":         (f"Data warnings: {'; '.join(field_errs)}"
                                 if field_errs else "OK")
            })
            time.sleep(0.2)

        # ── STEP 2.5 — Acquired From check (read-only) ────────────────
        report_lines.append((
            "▶ STEP 2.5 — ACQUIRED FROM CHECK  (Human_Resources API)",
            "stage"
        ))
        report_lines.append(("─" * 56, "stage"))

        acq_sim_status = "UNKNOWN"
        acq_wid        = None
        acq_error      = ""
        acq_org_name   = ""
        acq_ref_id     = ""

        try:
            acq_data     = acquired_from_extract_from_excel(source_file)
            acq_org_name = acq_data["org_name"]
            acq_ref_id   = acq_data["reference_id"]

            self.log(
                f"\n🧪 STEP 2.5 — ACQUIRED FROM CHECK\n"
                f"    Org Name     : {acq_org_name}\n"
                f"    Reference ID : {acq_ref_id}\n"
                f"    HR Endpoint  : {hr_endpoint}"
            )

            get_soap = company_build_get_soap(
                api_version, acq_ref_id, username, password, tenant
            )
            get_resp = cc_send_soap_request(
                hr_endpoint, get_soap, "Get_Organizations",
                max_retries=2, log_fn=self.log
            )
            acq_get_parsed = bu_parse_get_response(
                get_resp.text if get_resp else "",
                log_fn=self.log
            )

            if acq_get_parsed["found"]:
                acq_wid        = acq_get_parsed["wid"]
                acq_sim_status = "EXISTS_SKIP"
                report_lines.append((
                    f"  ⏭ '{acq_org_name}' (Acquired From) — "
                    f"EXISTS → will be SKIPPED  WID={acq_wid}",
                    "warning"
                ))
                self.log("      ⏭ EXISTS — will skip on Live run.")
            else:
                acq_sim_status = "WILL_CREATE"
                report_lines.append((
                    f"  ✅ '{acq_org_name}' (Acquired From) — "
                    f"NOT FOUND → will be CREATED",
                    "success"
                ))
                self.log("      ✅ NOT FOUND — will create on Live run.")

        except Exception as acq_exc:
            acq_sim_status = "CHECK_ERROR"
            acq_error      = str(acq_exc)
            report_lines.append((
                f"  ❌ Acquired From check ERROR: {acq_exc}",
                "error"
            ))
            self.log(f"      ❌ Acquired From check error: {acq_exc}")

        sim_results.append({
            "Type":         "ACQUIRED_FROM",
            "Name":         acq_org_name,
            "Reference_ID": acq_ref_id,
            "WID":          acq_wid or "",
            "Sim_Status":   acq_sim_status,
            "Error":        acq_error,
            "Note":         "Simulation — no changes made",
        })
        report_lines.append(("", "stage"))
        
        # ── STEP 3 — Summary ──────────────────────────────────────────
        all_clear = (
            bu_check_errors  == 0
            and cc_errors    == 0
            and acq_sim_status not in ("CHECK_ERROR", "UNKNOWN")
            and not data_warnings
        )

        report_lines.append(("", "stage"))
        report_lines.append(("═" * 56, "stage"))
        report_lines.append(("🧪  SIMULATION SUMMARY", "stage"))
        report_lines.append(("═" * 56, "stage"))
        report_lines.append((
            f"  Company Status  : {company_sim_status}",
            "success" if company_sim_status in ("EXISTS", "WILL_CREATE") else "error"
        ))
        report_lines.append(
            (f"  BU Will Create  : {bu_will_create}", "success"))
        report_lines.append(
            (f"  BU Will Skip    : {bu_will_skip}", "warning"))
        report_lines.append((
            f"  BU Check Errors : {bu_check_errors}",
            "error" if bu_check_errors > 0 else "success"
        ))
        report_lines.append(
            (f"  CC Will Create  : {cc_will_create}", "success"))
        report_lines.append(
            (f"  CC Will Skip    : {cc_will_skip}", "warning"))
        report_lines.append((
            f"  CC Check Errors : {cc_errors}",
            "error" if cc_errors > 0 else "success"
        ))
        report_lines.append((
            f"  Data Warnings   : {len(data_warnings)}",
            "warning" if data_warnings else "success"
        ))
        report_lines.append((
            f"  Acquired From   : {acq_sim_status}"
            + (f"  (WID={acq_wid})" if acq_wid else ""),
            "success" if acq_sim_status in (
                "EXISTS_SKIP", "WILL_CREATE"
            ) else "error"
        ))

        if data_warnings:
            report_lines.append(("", "stage"))
            report_lines.append(
                (f"  ⚠️  DATA WARNINGS ({len(data_warnings)}):", "warning"))
            for wcc, wmsg in data_warnings:
                report_lines.append(
                    (f"     • '{wcc}': {wmsg}", "warning"))

        report_lines.append(("", "stage"))
        if all_clear:
            report_lines.append(
                ("  ✅ No issues found — safe to run LIVE import!", "success"))
        else:
            report_lines.append(
                ("  ⚠️  Fix the errors/warnings above before running "
                 "the Live import.", "warning"))        

        # WITH:
        summary_log = (
            f"\n{'═' * 56}\n"
            f"🧪  SIMULATION COMPLETE\n"
            f"{'═' * 56}\n"
            f"  Company         : {company_sim_status}\n"
            f"  BU Will Create  : {bu_will_create}\n"
            f"  BU Will Skip    : {bu_will_skip}\n"
            f"  BU Check Errors : {bu_check_errors}\n"
            f"  CC Will Create  : {cc_will_create}\n"
            f"  CC Will Skip    : {cc_will_skip}\n"
            f"  CC Check Errors : {cc_errors}\n"
            f"  Acquired From   : {acq_sim_status}\n"
            f"  Data Warnings   : {len(data_warnings)}\n"
            f"{'═' * 56}"
        )
        self.log(summary_log)

        # Unlock both buttons
        self.root.after(
            0,
            lambda: self.cc_sim_btn.configure(
                state="normal", text="🔍  Org Info Validation", fg_color="#7D3C98"
            )
        )
        self.root.after(
            0,
            lambda: self.cc_btn.configure(
                state="normal",
                text="🏢  Create Org Detail Dashboard Info",
                fg_color="#1A5276"
            )
        )
        self.root.after(
            0,
            lambda: self.set_status(
                "🧪 Simulation complete — check report for details."
            )
        )

        # Final messagebox
        status_icon    = "✅" if all_clear else "⚠️"
        _bu_create     = bu_will_create
        _bu_skip       = bu_will_skip
        _bu_errors     = bu_check_errors
        _cc_create     = cc_will_create
        _cc_skip       = cc_will_skip
        _cc_errors     = cc_errors
        _data_warnings = len(data_warnings)
        _company_sim   = company_sim_status
        _acq_status    = acq_sim_status          # ← NEW
        _acq_name      = acq_org_name            # ← NEW
        _all_clear     = all_clear

        self.root.after(
            0,
            lambda: messagebox.showinfo(
                "Simulation Complete",
                f"{status_icon}  Simulation finished!\n\n"
                f"Company      : {_company_sim}\n\n"
                f"Business Units\n"
                f"  ✅ Will Create  : {_bu_create}\n"
                f"  ⏭ Will Skip    : {_bu_skip}\n"
                f"  ❌ Check Errors : {_bu_errors}\n\n"
                f"Cost Centers\n"
                f"  ✅ Will Create  : {_cc_create}\n"
                f"  ⏭ Will Skip    : {_cc_skip}\n"
                f"  ❌ Check Errors : {_cc_errors}\n"
                f"  ⚠️ Data Warnings: {_data_warnings}\n\n"
                f"Acquired From\n"
                f"  Org Name       : {_acq_name}\n"
                f"  Status         : {_acq_status}\n\n"
                + (
                    "✅ No issues — safe to run Live import!\n"
                    if _all_clear else
                    "⚠️ Please fix errors before running Live import.\n"
                )
                + "\nSimulation CSV saved next to your source file."
            )
        )


# ============================================================
# ENTRY POINT
# ============================================================
if __name__ == "__main__":
    root = ctk.CTk()
    root.title(f"{APP_TITLE}  —  Login")
    root.geometry("520x660")
    root.resizable(False, False)
    root.grid_columnconfigure(0, weight=1)
    root.grid_rowconfigure(0, weight=1)
    WorkdayLoginWindow(root)
    root.mainloop()