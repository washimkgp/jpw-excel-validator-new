#!/usr/bin/env python3
"""
JPW Excel Validator
-------------------
Validates a 5‑sheet weekly Excel file from JPW (Jio Partner World) against SOP rules and
produces an output Excel with:
  • Original sheets
  • Cell-level highlights (errors = red, warnings = yellow)
  • An "Error Summary" sheet with row/column, rule, severity and a human-readable message
  • A "README" sheet with a quick reference of checks

USAGE
-----
python jpw_excel_validator.py --input input.xlsx --output output_validated.xlsx [--config config.yml]

If you don't provide --config, sensible defaults and common-column synonyms are used.
You can generate a starter config by copying sample_config.yml and editing as needed.

REQUIREMENTS
------------
pip install pandas openpyxl pyyaml
(Works with Python 3.9+)

SOP RULES IMPLEMENTED
---------------------
1) Avoid Duplicacy (Mobile Number or User ID per entity)
2) Enforce proper Partner-Lead mapping (every Lead in mapping exists in Lead list; Partner exists too)
3) Enforce proper Partner-Merchant mapping (every Merchant in mapping exists in Merchant list; Partner exists too)
4) Validate data formats (no "NA", "N/A", lone "#", placeholder "@", etc. in non-email fields)
5) No spaces in key parameters (Phone/Mobile, User ID, Job Role Code)
6) Restrict to defined Action values (Addition, Deletion, Updation, or blank)
7) Mandatory data for critical fields (Name, User ID, Job Role Code, Phone/Mobile, IDs in mapping; Email & Action may be blank)
8) No swapping or misplacement (POA Type looks textual; POA Number looks like an ID; basic Aadhaar/PAN pattern checks)

NOTES ON DUPLICATES
-------------------
Duplicates are flagged as ERROR unless *every* duplicate row for that key has a valid, non-blank Action among
{Addition, Deletion, Updation}. In that "documented change" case, duplicates are flagged as WARNING.

OUTPUT HIGHLIGHTING
-------------------
• Red fill = ERROR
• Yellow fill = WARNING
A JPW_VALIDATION_STATUS column is appended indicating OK/ISSUES per row.

Author: ChatGPT
"""

import argparse
import sys
import re
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple, Any, Set
import pandas as pd
from pandas import ExcelWriter
import openpyxl
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter
import yaml

# -------------------- Config & Defaults --------------------

DEFAULT_CONFIG = {
    "sheets": {
        "merchant": {
            "name": "Merchant Details",
            "id_cols": ["Merchant ID"],
            "key_cols": ["User ID", "Mobile Number", "Phone Number"],
            "required": ["Name", "User ID", "Job Role Code", "Mobile Number"],
            "email_col": "Email",
            "poa_type": "POA Type",
            "poa_number": "POA Number",
            "action_col": "Action",
        },
        "partner": {
            "name": "Partner Details",
            "id_cols": ["Partner ID"],
            "key_cols": ["User ID", "Mobile Number", "Phone Number"],
            "required": ["Name", "User ID", "Job Role Code", "Mobile Number"],
            "email_col": "Email",
            "poa_type": "POA Type",
            "poa_number": "POA Number",
            "action_col": "Action",
        },
        "lead": {
            "name": "Lead Details",
            "id_cols": ["Lead ID"],
            "key_cols": ["User ID", "Mobile Number", "Phone Number"],
            "required": ["Name", "User ID", "Job Role Code", "Mobile Number"],
            "email_col": "Email",
            "poa_type": "POA Type",
            "poa_number": "POA Number",
            "action_col": "Action",
        },
        "merchant_partner_map": {
            "name": "Merchant -Partner Mapping Details",
            "merchant_id": "Merchant ID",
            "partner_id": "Partner ID",
            "required": ["Merchant ID", "Partner ID"],
            "action_col": "Action",
        },
        "lead_partner_map": {
            "name": "Lead-Partner Mapping Details",
            "lead_id": "Lead ID",
            "partner_id": "Partner ID",
            "required": ["Lead ID", "Partner ID"],
            "action_col": "Action",
        },
    },
    "action_allowed": ["Addition", "Deletion", "Updation"],
    "invalid_tokens": ["NA", "N/A", "#"],
    # Known POA types used for a light swap check (add more as you need)
    "known_poa_types": [
        "Aadhaar", "Aadhar", "PAN", "Passport", "Voter ID", "VoterID", "Driving License",
        "Driving Licence", "DL", "Ration Card", "Electricity Bill", "Bank Statement",
        "Telephone Bill", "Gas Bill", "Water Bill", "Rent Agreement", "Letter from Bank",
        "Letter from Employer", "Government ID", "GSTIN", "Shop License"
    ],
    # Column synonyms; case-insensitive, spaces ignored when matching
    "synonyms": {
        "User ID": ["user id", "userid", "user_id", "user-id"],
        "Name": ["name", "full name", "fullname"],
        "Job Role Code": ["job role code", "jobrolecode", "jrc"],
        "Mobile Number": ["mobile number", "mobile", "phone number", "phone", "contact number"],
        "Phone Number": ["phone number", "phone"],
        "Email": ["email", "email id", "emailid", "e-mail", "mail"],
        "Action": ["action", "act"],
        "Partner ID": ["partner id", "partnerid", "partner_id"],
        "Lead ID": ["lead id", "leadid", "lead_id"],
        "Merchant ID": ["merchant id", "merchantid", "merchant_id"],
        "POA Type": ["poa type", "poatype", "proof of address type", "poa"],
        "POA Number": ["poa number", "poanumber", "poa no", "poa no.", "poa#"],
    },
}

# -------------------- Utility helpers --------------------

def norm_header(s: str) -> str:
    if s is None:
        return ""
    return re.sub(r"[^a-z0-9]+", "", str(s).strip().lower())

def find_col(df: pd.DataFrame, target: str, config: dict) -> Optional[str]:
    """Find a column in df that matches target or one of its synonyms."""
    syns = [target] + config.get("synonyms", {}).get(target, [])
    syn_norm = [norm_header(x) for x in syns]
    candidates = {norm_header(c): c for c in df.columns}
    for key in syn_norm:
        if key in candidates:
            return candidates[key]
    return None

def get_cols(df: pd.DataFrame, targets: List[str], config: dict) -> Dict[str, Optional[str]]:
    return {t: find_col(df, t, config) for t in targets}

def coerce_str(x: Any) -> str:
    if pd.isna(x):
        return ""
    return str(x)

def is_blank(x: Any) -> bool:
    return coerce_str(x).strip() == ""

def has_whitespace(x: Any) -> bool:
    return bool(re.search(r"\s", coerce_str(x)))

def contains_invalid_token(x: Any, tokens: List[str]) -> Optional[str]:
    s = coerce_str(x).strip()
    if s == "":
        return None
    for t in tokens:
        if s.lower() == t.lower():
            return t
    # Lone '#' anywhere
    if "#" in s and s.strip() == "#":
        return "#"
    return None

def looks_like_email(s: str) -> bool:
    if not s or "@" not in s:
        return False
    # simple email regex
    return bool(re.match(r"^[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}$", s.strip()))

def looks_numeric(s: str) -> bool:
    return bool(re.fullmatch(r"\d+", coerce_str(s).strip()))

def looks_alpha(s: str) -> bool:
    return bool(re.fullmatch(r"[A-Za-z ]+", coerce_str(s).strip()))

def is_pan(s: str) -> bool:
    return bool(re.fullmatch(r"[A-Z]{5}\d{4}[A-Z]", coerce_str(s).strip()))

def is_aadhaar(s: str) -> bool:
    return bool(re.fullmatch(r"\d{12}", coerce_str(s).strip()))

# -------------------- Error Structure --------------------

@dataclass
class ErrorItem:
    sheet: str
    rownum: int  # 1-based Excel row number
    column: str
    severity: str  # "ERROR" or "WARNING"
    rule: str
    message: str
    value: Any

# -------------------- Validator --------------------

class JPWValidator:
    def __init__(self, config: dict):
        self.config = config
        self.errors: List[ErrorItem] = []

    def add_error(self, sheet: str, row_idx0: int, column: str, severity: str, rule: str, message: str, value: Any):
        self.errors.append(ErrorItem(sheet=sheet, rownum=row_idx0 + 2, column=column, severity=severity, rule=rule, message=message, value=value))

    def validate_entity_sheet(self, df: pd.DataFrame, sheet_key: str):
        sconf = self.config["sheets"][sheet_key]
        sheet_name = sconf["name"]
        cols = get_cols(df, ["User ID", "Mobile Number", "Phone Number", "Job Role Code", "Email", "Action", "Name", "POA Type", "POA Number"], self.config)
        uid_col = cols["User ID"]
        mob_col = cols["Mobile Number"] or cols["Phone Number"]
        jrc_col = cols["Job Role Code"]
        email_col = cols["Email"]
        action_col = cols["Action"]
        name_col = cols["Name"]
        poa_type_col = cols["POA Type"]
        poa_num_col = cols["POA Number"]

        # 7) Mandatory data for critical fields (except Email & Action)
        required = sconf.get("required", [])
        for req in required:
            c = cols.get(req)
            if c is None:
                continue
            for i, v in df[c].items():
                if is_blank(v):
                    self.add_error(sheet_name, i, c, "ERROR", "Mandatory fields", f"{req} must not be blank.", v)

        # 5) No spaces in key parameters
        for key_cand in [mob_col, uid_col, jrc_col]:
            if key_cand is None:
                continue
            for i, v in df[key_cand].items():
                if has_whitespace(v):
                    self.add_error(sheet_name, i, key_cand, "ERROR", "No spaces in key parameters", f"{key_cand} contains whitespace.", v)

        # 6) Restrict Action values
        if action_col:
            allowed = set(self.config.get("action_allowed", []))
            for i, v in df[action_col].items():
                s = coerce_str(v).strip()
                if s == "":
                    continue
                if s not in allowed:
                    self.add_error(sheet_name, i, action_col, "ERROR", "Restricted values", f"Action '{s}' is not allowed. Allowed: {sorted(list(allowed))}", v)

        # 4) Validate data formats (no NA/N/A/# as placeholder). For non-email fields we also flag lone '@' placeholders.
        tokens = self.config.get("invalid_tokens", [])
        for c in df.columns:
            if email_col and c == email_col:
                # Email is validated separately
                continue
            for i, v in df[c].items():
                tok = contains_invalid_token(v, tokens)
                if tok:
                    self.add_error(sheet_name, i, c, "ERROR", "Invalid data formats", f"Contains placeholder token '{tok}'.", v)
                # A common placeholder is a single "@"
                if coerce_str(v).strip() == "@":
                    self.add_error(sheet_name, i, c, "ERROR", "Invalid data formats", "Contains placeholder '@'.", v)

        # Email validation (if present & not blank)
        if email_col:
            for i, v in df[email_col].items():
                s = coerce_str(v).strip()
                if s and not looks_like_email(s):
                    self.add_error(sheet_name, i, email_col, "WARNING", "Email format", "Email looks invalid.", v)

        # 1) Avoid Duplicacy (Mobile or User ID)
        def mark_duplicates(colname: Optional[str], coltitle: str):
            if not colname or colname not in df:
                return
            series = df[colname].astype(str).str.strip()
            dup_mask = series.duplicated(keep=False) & series.ne("")
            if not dup_mask.any():
                return
            grp = df[dup_mask].groupby(series[dup_mask], dropna=False).indices
            for key, idx_list in grp.items():
                # Documented change if EVERY row has a valid, non-blank Action
                documented = False
                if action_col:
                    documented = all(coerce_str(df.loc[i, action_col]).strip() in set(self.config.get("action_allowed", [])) for i in idx_list)
                severity = "WARNING" if documented else "ERROR"
                for i in idx_list:
                    self.add_error(sheet_name, i, colname, severity, "Avoid Duplicacy",
                                   f"Duplicate {coltitle} '{key}'{' with documented Action' if documented else ''}.", df.loc[i, colname])

        mark_duplicates(uid_col, "User ID")
        mark_duplicates(mob_col, "Mobile/Mobile Phone")

        # 8) No swapping or misplacement (POA Type vs POA Number) + basic pattern checks
        known_types = set([k.lower() for k in self.config.get("known_poa_types", [])])
        if poa_type_col and poa_type_col in df.columns:
            for i, v in df[poa_type_col].items():
                s = coerce_str(v).strip()
                if not s:
                    continue
                if looks_numeric(s):
                    self.add_error(sheet_name, i, poa_type_col, "WARNING", "POA swap/misplacement",
                                   "POA Type looks numeric; check if POA Type and Number are swapped.", v)
                # If type is provided and is not in known list but fully alphabetic, it's okay (orgs may use custom)
                # Only warn if it looks like a number or an ID pattern.
        if poa_num_col and poa_num_col in df.columns:
            for i, v in df[poa_num_col].items():
                s = coerce_str(v).strip()
                if not s:
                    continue
                # If number looks like a type keyword, warn
                if s.lower() in known_types or looks_alpha(s):
                    self.add_error(sheet_name, i, poa_num_col, "WARNING", "POA swap/misplacement",
                                   "POA Number looks like a document type; check if fields are swapped.", v)

                # Type-specific pattern hints if both present
                if poa_type_col and poa_type_col in df.columns:
                    t = coerce_str(df.loc[i, poa_type_col]).strip().lower()
                    if t in ("aadhaar", "aadhar") and not is_aadhaar(s):
                        self.add_error(sheet_name, i, poa_num_col, "WARNING", "POA format",
                                       "Aadhaar should be 12 digits (no spaces).", v)
                    if t == "pan" and not is_pan(s):
                        self.add_error(sheet_name, i, poa_num_col, "WARNING", "POA format",
                                       "PAN should match pattern AAAAA9999A.", v)

    def validate_mapping_sheet(self, df: pd.DataFrame, sheet_key: str, base_ids: Dict[str, Set[str]]):
        sconf = self.config["sheets"][sheet_key]
        sheet_name = sconf["name"]
        cols = get_cols(df, ["Partner ID", "Lead ID", "Merchant ID", "Action"], self.config)
        pid = cols["Partner ID"]
        lid = cols["Lead ID"]
        mid = cols["Merchant ID"]
        action_col = cols["Action"]

        # Required fields
        for req in sconf.get("required", []):
            c = cols.get(req)
            if c is None:
                continue
            for i, v in df[c].items():
                if is_blank(v):
                    self.add_error(sheet_name, i, c, "ERROR", "Mandatory fields", f"{req} must not be blank.", v)

        # 6) Action allowed
        if action_col:
            allowed = set(self.config.get("action_allowed", []))
            for i, v in df[action_col].items():
                s = coerce_str(v).strip()
                if s == "":
                    continue
                if s not in allowed:
                    self.add_error(sheet_name, i, action_col, "ERROR", "Restricted values", f"Action '{s}' is not allowed. Allowed: {sorted(list(allowed))}", v)

        # 2) & 3) Mapping integrity
        if pid and pid in df.columns:
            valid_pids = base_ids.get("partner", set())
            for i, v in df[pid].items():
                s = coerce_str(v).strip()
                if s and s not in valid_pids:
                    self.add_error(sheet_name, i, pid, "ERROR", "Mapping integrity", f"Partner ID '{s}' not found in Partner Details.", v)

        if lid and lid in df.columns and sheet_key == "lead_partner_map":
            valid_lids = base_ids.get("lead", set())
            for i, v in df[lid].items():
                s = coerce_str(v).strip()
                if s and s not in valid_lids:
                    self.add_error(sheet_name, i, lid, "ERROR", "Mapping integrity", f"Lead ID '{s}' not found in Lead Details.", v)

        if mid and mid in df.columns and sheet_key == "merchant_partner_map":
            valid_mids = base_ids.get("merchant", set())
            for i, v in df[mid].items():
                s = coerce_str(v).strip()
                if s and s not in valid_mids:
                    self.add_error(sheet_name, i, mid, "ERROR", "Mapping integrity", f"Merchant ID '{s}' not found in Merchant Details.", v)

        # 4) Validate data formats for generic placeholders
        tokens = self.config.get("invalid_tokens", [])
        for c in df.columns:
            for i, v in df[c].items():
                tok = contains_invalid_token(v, tokens)
                if tok:
                    self.add_error(sheet_name, i, c, "ERROR", "Invalid data formats", f"Contains placeholder token '{tok}'.", v)
                if coerce_str(v).strip() == "@":
                    self.add_error(sheet_name, i, c, "ERROR", "Invalid data formats", "Contains placeholder '@'.", v)

    # -------------------- Run --------------------

    def run(self, infile: str, outfile: str):
        xl = pd.ExcelFile(infile)
        # Load sheets using configured names (with fallback by loose matching)
        def read_by_name(expected: str) -> Tuple[str, pd.DataFrame]:
            # First try exact match
            if expected in xl.sheet_names:
                return expected, xl.parse(expected)
            # Else try case-insensitive & whitespace-insensitive match
            nh_expected = norm_header(expected)
            for s in xl.sheet_names:
                if norm_header(s) == nh_expected:
                    return s, xl.parse(s)
            raise ValueError(f"Could not find required sheet named '{expected}' (or close variant). Found: {xl.sheet_names}")

        sconf = self.config["sheets"]
        # Read entity sheets
        m_sheet_name, merchant_df = read_by_name(sconf["merchant"]["name"])
        p_sheet_name, partner_df = read_by_name(sconf["partner"]["name"])
        l_sheet_name, lead_df = read_by_name(sconf["lead"]["name"])
        mp_sheet_name, mp_map_df = read_by_name(sconf["merchant_partner_map"]["name"])
        lp_sheet_name, lp_map_df = read_by_name(sconf["lead_partner_map"]["name"])

        # Validate entities
        self.validate_entity_sheet(merchant_df, "merchant")
        self.validate_entity_sheet(partner_df, "partner")
        self.validate_entity_sheet(lead_df, "lead")

        # Collect base IDs for mapping integrity
        base_ids = {
            "partner": set(),
            "lead": set(),
            "merchant": set(),
        }
        # Helper to harvest IDs from a df given configured id_cols (with synonym resolution)
        def harvest_ids(df: pd.DataFrame, id_targets: List[str]) -> Set[str]:
            ids = set()
            for t in id_targets:
                c = find_col(df, t, self.config)
                if c and c in df.columns:
                    for v in df[c].astype(str).str.strip():
                        if v:
                            ids.add(v)
            return ids

        base_ids["partner"]  = harvest_ids(partner_df, sconf["partner"]["id_cols"])
        base_ids["lead"]     = harvest_ids(lead_df, sconf["lead"]["id_cols"])
        base_ids["merchant"] = harvest_ids(merchant_df, sconf["merchant"]["id_cols"])

        # Validate mapping sheets
        self.validate_mapping_sheet(lp_map_df, "lead_partner_map", base_ids)
        self.validate_mapping_sheet(mp_map_df, "merchant_partner_map", base_ids)

        # Write output with highlights + summary
        self.write_output(outfile, {
            m_sheet_name: merchant_df,
            p_sheet_name: partner_df,
            l_sheet_name: lead_df,
            lp_sheet_name: lp_map_df,
            mp_sheet_name: mp_map_df
        })

    # -------------------- Output writer --------------------

    def write_output(self, outfile: str, sheets: Dict[str, pd.DataFrame]):
        error_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")  # red-ish
        warn_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")   # yellow

        # Build a per-sheet, per-row, per-col error map
        errmap: Dict[Tuple[str, int, str], List[ErrorItem]] = {}
        for e in self.errors:
            key = (e.sheet, e.rownum, e.column)
            errmap.setdefault(key, []).append(e)

        # Create writer
        with pd.ExcelWriter(outfile, engine="openpyxl") as writer:
            # Write each original sheet, append status column
            for sheet_name, df in sheets.items():
                df_out = df.copy()
                # Add status column
                # Row has issues if any error targets this sheet and rownum
                status = []
                # We'll map pandas rows (0-based) to Excel rows (start at 2)
                for i in range(len(df_out)):
                    excel_row = i + 2
                    has_issue = any(k[0] == sheet_name and k[1] == excel_row for k in errmap.keys())
                    status.append("ISSUES" if has_issue else "OK")
                df_out["JPW_VALIDATION_STATUS"] = status
                df_out.to_excel(writer, sheet_name=sheet_name, index=False)

            # Error summary sheet
            if self.errors:
                errdf = pd.DataFrame([{
                    "Sheet": e.sheet,
                    "Row": e.rownum,
                    "Column": e.column,
                    "Severity": e.severity,
                    "Rule": e.rule,
                    "Message": e.message,
                    "Value": e.value
                } for e in self.errors]).sort_values(["Sheet", "Row", "Severity", "Column"])
            else:
                errdf = pd.DataFrame([{"Sheet": "-", "Row": "-", "Column": "-", "Severity": "OK", "Rule": "-", "Message": "No issues found.", "Value": ""}])
            errdf.to_excel(writer, sheet_name="Error Summary", index=False)

            # README sheet
            readme_text = [
                ["JPW Excel Validator - README"],
                [""],
                ["Fill colors: Red = ERROR, Yellow = WARNING."],
                ["JPW_VALIDATION_STATUS indicates if any field in the row has issues."],
                [""],
                ["SOP Checks:"],
                ["1. Avoid Duplicacy: Duplicate Mobile/User ID per entity. Allowed only when all duplicates have a valid Action (Addition/Deletion/Updation)."],
                ["2. Partner-Lead mapping integrity: Lead and Partner must exist."],
                ["3. Partner-Merchant mapping integrity: Merchant and Partner must exist."],
                ["4. Data formats: Disallow placeholders like 'NA', 'N/A', '#', '@' (in non-email fields)."],
                ["5. No spaces in key fields: Mobile/Phone, User ID, Job Role Code."],
                ["6. Action values restricted to: Addition, Deletion, Updation, or blank."],
                ["7. Mandatory fields: Name, User ID, Job Role Code, Mobile/Phone. IDs must not be blank in mapping. Email & Action may be blank."],
                ["8. POA fields: Type should be textual; Number should look like an ID. Basic Aadhaar(12 digits) and PAN(AAAAA9999A) checks applied when type is set."],
            ]
            readme_df = pd.DataFrame(readme_text, columns=["Notes"])
            readme_df.to_excel(writer, sheet_name="README", index=False)

            writer.book.save(outfile)

        # Now apply cell-level highlights using openpyxl
        wb = openpyxl.load_workbook(outfile)
        # Build a quick col-index cache per sheet
        for sheet_name, df in sheets.items():
            if sheet_name not in wb.sheetnames:
                continue
            ws = wb[sheet_name]
            # Map column name to Excel column index
            header_map = {}
            for j, cell in enumerate(ws[1], start=1):
                header_map[cell.value] = j

            # Apply highlights
            for (sname, rownum, colname), issues in errmap.items():
                if sname != sheet_name:
                    continue
                col_idx = header_map.get(colname)
                if not col_idx:
                    # Try relaxed match on header (if synonyms)
                    # Fallback: find the first header with same normalized name
                    target_norm = norm_header(colname)
                    for h, j in header_map.items():
                        if norm_header(str(h)) == target_norm:
                            col_idx = j
                            break
                if not col_idx:
                    continue  # skip if can't find
                cell = ws.cell(row=rownum, column=col_idx)
                # Highest severity wins
                severity = "ERROR" if any(e.severity == "ERROR" for e in issues) else "WARNING"
                cell.fill = error_fill if severity == "ERROR" else warn_fill

        wb.save(outfile)
        wb.close()

# -------------------- CLI --------------------

def main():
    parser = argparse.ArgumentParser(description="JPW Excel Validator")
    parser.add_argument("--input", "-i", required=True, help="Path to input Excel file")
    parser.add_argument("--output", "-o", required=True, help="Path to output Excel file")
    parser.add_argument("--config", "-c", required=False, help="Path to YAML config to override defaults")
    args = parser.parse_args()

    # Load config (defaults + override if provided)
    config = DEFAULT_CONFIG.copy()
    if args.config:
        with open(args.config, "r", encoding="utf-8") as f:
            user_conf = yaml.safe_load(f) or {}
        # Shallow merge (for simplicity)
        for k, v in user_conf.items():
            if isinstance(v, dict) and k in config and isinstance(config[k], dict):
                config[k].update(v)
            else:
                config[k] = v

    validator = JPWValidator(config=config)

    try:
        validator.run(args.input, args.output)
    except Exception as e:
        print(f"[FATAL] {e}", file=sys.stderr)
        sys.exit(2)

    # Print a short run summary to stdout
    err_count = sum(1 for e in validator.errors if e.severity == "ERROR")
    warn_count = sum(1 for e in validator.errors if e.severity == "WARNING")
    print(f"Validation complete. Errors: {err_count}, Warnings: {warn_count}")
    if err_count + warn_count == 0:
        print("No issues found.")
    else:
        print("See 'Error Summary' sheet and highlighted cells in the output Excel.")

if __name__ == "__main__":
    main()
