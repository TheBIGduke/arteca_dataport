import csv
import re
import warnings
from pathlib import Path
import pandas as pd

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

BASE_DIR = Path(__file__).resolve().parent
INPUT_DIR = BASE_DIR / "input"
OUTPUT_FILE = BASE_DIR / "output" / "customers_import.csv"
SUPPORTED_EXTENSIONS = {".xlsx", ".xls", ".csv"}

TARGET_COLUMNS = [
    "Name", "First Name", "Last Name", "Business Name",
    "Address", "City", "State", "Zip", "Language",
    "Phone1", "Phone2", "Phone3", "Phone4",
    "Driver's License Number", "DOB", "SSN", "Gender",
    "Marital Status", "Driver License State", "Date Licensed",
    "Email address 1", "Email address 2",
]

US_STATES = {
    "ALABAMA": "AL", "ALASKA": "AK", "ARIZONA": "AZ", "ARKANSAS": "AR",
    "CALIFORNIA": "CA", "COLORADO": "CO", "CONNECTICUT": "CT", "DELAWARE": "DE",
    "FLORIDA": "FL", "GEORGIA": "GA", "HAWAII": "HI", "IDAHO": "ID",
    "ILLINOIS": "IL", "INDIANA": "IN", "IOWA": "IA", "KANSAS": "KS",
    "KENTUCKY": "KY", "LOUISIANA": "LA", "MAINE": "ME", "MARYLAND": "MD",
    "MASSACHUSETTS": "MA", "MICHIGAN": "MI", "MINNESOTA": "MN", "MISSISSIPPI": "MS",
    "MISSOURI": "MO", "MONTANA": "MT", "NEBRASKA": "NE", "NEVADA": "NV",
    "NEW HAMPSHIRE": "NH", "NEW JERSEY": "NJ", "NEW MEXICO": "NM", "NEW YORK": "NY",
    "NORTH CAROLINA": "NC", "NORTH DAKOTA": "ND", "OHIO": "OH", "OKLAHOMA": "OK",
    "OREGON": "OR", "PENNSYLVANIA": "PA", "RHODE ISLAND": "RI", "SOUTH CAROLINA": "SC",
    "SOUTH DAKOTA": "SD", "TENNESSEE": "TN", "TEXAS": "TX", "UTAH": "UT",
    "VERMONT": "VT", "VIRGINIA": "VA", "WASHINGTON": "WA", "WEST VIRGINIA": "WV",
    "WISCONSIN": "WI", "WYOMING": "WY", "DISTRICT OF COLUMBIA": "DC",
}

STATE_PATTERN = "|".join(
    sorted(list(US_STATES.keys()) + list(US_STATES.values()), key=len, reverse=True)
)

STREET_END_RE = re.compile(
    r"(?:.*\b(?:ST|AVE|RD|DR|LN|BLVD|CT|CIR|WAY|PL|PKWY|HWY|TRL|LOOP|TRLR|"
    r"APT|UNIT|STE|SUITE|LOT|BLDG|FL|RM|BSMT)\b(?:\s+#?[A-Za-z0-9-]+)?|"
    r".*\s+#[A-Za-z0-9-]+|.*\b\d+[A-Za-z]?\b)\s+",
    re.IGNORECASE,
)

STREET_SUFFIX_ONLY_RE = re.compile(
    r"(?:.*\b(?:ST|AVE|RD|DR|LN|BLVD|CT|CIR|WAY|PL|PKWY|HWY|TRL|LOOP|TRLR|"
    r"APT|UNIT|STE|SUITE|LOT|BLDG|FL|RM|BSMT)\b|"
    r".*\b(?:APT|UNIT|STE|SUITE|LOT|BLDG|FL|RM|BSMT)\s+#?[A-Za-z0-9-]+|"
    r".*\s+#[A-Za-z0-9-]+)$",
    re.IGNORECASE,
)


def _clean_cell(val: object) -> str:
    """Safely converts a cell or duplicate-column Series into a trimmed string."""
    if isinstance(val, pd.Series):
        return " ".join(part for part in (_clean_cell(v) for v in val) if part)
    if val is None or bool(pd.isna(val)):
        return ""
    text = str(val).strip()
    return "" if text.lower() == "nan" else text


def _read_csv_raw(path: Path) -> pd.DataFrame:
    """Reads a CSV into a headerless DataFrame, tolerating ragged banner rows and encodings."""
    for encoding in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            with path.open("r", encoding=encoding, newline="") as fh:
                rows = list(csv.reader(fh))
            return pd.DataFrame(rows, dtype=object) if rows else pd.DataFrame()
        except UnicodeDecodeError:
            continue
    raise ValueError(f"Unable to decode CSV file with supported encodings: {path}")


def load_customers_file(path: Path) -> pd.DataFrame:
    """Loads an Excel or CSV file in Customers.xlsx format and locates the header row."""
    if path.suffix.lower() in {".xlsx", ".xls"}:
        raw = pd.read_excel(path, header=None, dtype=str)
    else:
        raw = _read_csv_raw(path)

    if raw.empty:
        return pd.DataFrame()

    header_idx = 0
    for idx in range(min(15, len(raw))):
        vals = {str(v).strip().lower() for v in raw.iloc[idx].dropna()}
        if "client" in vals and ("phone numbers" in vals or "billing address" in vals):
            header_idx = idx
            break

    df = raw.iloc[header_idx + 1:].copy()
    df.columns = [
        str(c).strip() if pd.notna(c) else f"Unnamed_{i}"
        for i, c in enumerate(raw.iloc[header_idx])
    ]
    return df.dropna(how="all").reset_index(drop=True)


def _strip_prefix_artifacts(text: str) -> str:
    """Remove leading prefix artifacts like 'd', '/', '//', 'de', etc. from names."""
    # Remove leading single lowercase letter followed by uppercase (e.g., "dARGUETA" -> "ARGUETA")
    # Only matches lowercase to avoid matching first letter of normal names like "GLENDA"
    text = re.sub(r"^[a-z](?=[A-Z])", "", text)
    # Remove leading single letter followed by space (e.g., "d ARGUETA" -> "ARGUETA")
    text = re.sub(r"^[a-zA-Z]\s+", "", text)
    # Remove leading punctuation prefixes: /, //, _, -
    text = re.sub(r"^[/\\_\-]+\s*", "", text)
    # Remove leading 'de' followed by space (e.g., "de BENITEZ" -> "BENITEZ")
    text = re.sub(r"^de\s+", "", text, flags=re.IGNORECASE)
    return text


def _strip_embedded_status_tags(text: str) -> str:
    """Remove status tags embedded anywhere in the name (not just at start)."""
    # Remove 'cancelled', 'canceled', 'cancleed', 'cancelacion', etc. anywhere
    # Match as whole words OR attached to other words (embedded)
    text = re.sub(r"cancel(?:led|ed|l|acion)?", "", text, flags=re.IGNORECASE)
    # Remove 'expired', 'inactive', 'do not use' anywhere
    text = re.sub(r"expired|inactive|do\s+not\s+use", "", text, flags=re.IGNORECASE)
    # Clean up extra whitespace left behind
    text = re.sub(r"\s+", " ", text).strip(" -_")
    return text


def clean_and_split_name(raw_name: object, fallback_full: object = "") -> tuple[str, str, str]:
    """Cleans status/policy tags and parses into (Name, First Name, Last Name)."""
    text = _clean_cell(raw_name)
    if not text:
        text = _clean_cell(fallback_full)
    if not text:
        return "", "", ""

    if re.fullmatch(r"[\W_]+", text):
        return "", "", ""
    if re.match(r"^(?:Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday),", text, re.IGNORECASE):
        return "", "", ""

    text = re.sub(r"^(?:[!*\s]+(?:SEE|READ)\s+NOTES?[!*\s]*)+", "", text, flags=re.IGNORECASE)
    text = re.sub(
        r"^(?:[\s-]*(?:cancel(?:led|ed|l|acion)?|expired|inactive|do\s+not\s+use)[\s-]*)+",
        "",
        text,
        flags=re.IGNORECASE,
    )
    # Also strip embedded status tags anywhere in the string
    text = _strip_embedded_status_tags(text)
    text = re.sub(r"^\d+[\s-]*", "", text)
    text = text.strip(" -*")

    if "-" in text:
        text = text.split("-", 1)[0].strip()

    text = re.sub(r"\s+", " ", text).strip(" ,")
    if not text:
        return "", "", ""

    if "," in text:
        last_name, first_name = [p.strip() for p in text.split(",", 1)]
        # Strip prefix artifacts from last name
        last_name = _strip_prefix_artifacts(last_name)
        return f"{first_name} {last_name}".strip(), first_name, last_name

    tokens = text.split()
    if len(tokens) == 1:
        token = _strip_prefix_artifacts(tokens[0])
        return token, token, ""
    # Last name is first token, first name is the rest
    last_name = _strip_prefix_artifacts(tokens[0])
    first_name = " ".join(tokens[1:])
    return f"{first_name} {last_name}".strip(), first_name, last_name


def _generate_fuzzy_key(name: str) -> str:
    """
    Generate a normalized key for fuzzy matching of customer names.
    Handles: middle initials, extra spaces, common spelling variations, token order,
    and prefix artifacts on LAST NAME only (e.g., "dARGUETA", "DBENITEZ", "/ARGUETA").
    Assumes name format is "First [Middle] Last".
    """
    if not name:
        return ""

    key = name.upper().strip()

    # Normalize common spelling variations
    key = key.replace("INEZ", "INES")  # INEZ -> INES
    key = key.replace("PH", "F")       # PH -> F (e.g., STEPHEN -> STEFEN)

    # Split into tokens
    tokens = key.split()
    if not tokens:
        return ""

    # Strip prefix artifacts ONLY from the LAST token (last name)
    # The name format is "First [Middle] Last", so last token is the surname
    last_token = tokens[-1]
    # Remove leading punctuation: /, //, _, -
    last_token = re.sub(r"^[/\\_\-]+", "", last_token)
    # Remove leading "DE" or "DE" (e.g., "DEBENITEZ" -> "BENITEZ")
    last_token = re.sub(r"^DE", "", last_token)
    # Remove leading single lowercase letter followed by uppercase (e.g., "dARGUETA" -> "ARGUETA")
    # Note: key is already uppercase, so this would be a single letter artifact that survived
    # Remove leading single uppercase 'D' followed by uppercase (specific artifact: "DBENITEZ" -> "BENITEZ")
    last_token = re.sub(r"^D(?=[A-Z])", "", last_token)
    tokens[-1] = last_token

    # Remove single-letter tokens (middle initials like "J", "G", "A")
    tokens = [t for t in tokens if len(t) > 1]

    # Sort tokens alphabetically to handle "J G BENITEZ" vs "BENITEZ J G"
    tokens.sort()

    # Join and normalize whitespace
    key = " ".join(tokens)
    key = re.sub(r"\s+", " ", key).strip()

    return key


def _fuzzy_group_names(names: list[str], threshold: float = 0.9) -> dict[str, list[str]]:
    """
    Group names by fuzzy key, then further merge very similar names within each group.
    Returns mapping from canonical name to list of variant names.
    """
    # First pass: group by fuzzy key
    key_to_names = {}
    for name in names:
        key = _generate_fuzzy_key(name)
        if key not in key_to_names:
            key_to_names[key] = []
        key_to_names[key].append(name)

    # Second pass: within each fuzzy-key group, merge near-duplicates
    # using token-based similarity (Jaccard on tokens)
    final_groups = {}

    for key, variants in key_to_names.items():
        if len(variants) == 1:
            final_groups[variants[0]] = variants
            continue

        # For multiple variants, use the shortest/most common as canonical
        # and group by token overlap
        canonical = min(variants, key=lambda x: (len(x), -variants.count(x)))
        final_groups[canonical] = variants

    return final_groups


def parse_address(raw_addr: object) -> tuple[str, str, str, str]:
    """Splits a single-line US address into (Address, City, State, Zip)."""
    text = _clean_cell(raw_addr)
    if not text:
        return "", "", "", ""

    text = re.sub(r"\s+", " ", text.replace("\n", " ")).strip()
    text = re.sub(r"(\d)([A-Z][a-z])", r"\1 \2", text)

    zip_code = ""
    zip_m = re.search(r"\b(\d{5}(?:-\d{4})?)-?\s*$", text)
    if zip_m:
        zip_code = zip_m.group(1)
        text = text[:zip_m.start()].strip(" ,")

    state = ""
    state_m = re.search(rf"(?:[,\s]+|^)({STATE_PATTERN})\s*$", text, re.IGNORECASE)
    if state_m:
        raw_state = state_m.group(1).upper()
        state = US_STATES.get(raw_state, raw_state)
        text = text[:state_m.start()].strip(" ,")

    street, city = text, ""
    if state or zip_code:
        if "," in text:
            street, city = [p.strip() for p in text.rsplit(",", 1)]
        elif STREET_SUFFIX_ONLY_RE.match(text):
            street, city = text, ""
        else:
            m = STREET_END_RE.match(text)
            if m and m.end() < len(text):
                street = text[:m.end()].strip()
                city = text[m.end():].strip()
            else:
                parts = text.rsplit(" ", 1)
                if len(parts) == 2:
                    street, city = parts[0].strip(), parts[1].strip()

    return street, city, state, zip_code


def extract_phones(val: object) -> list[str]:
    text = _clean_cell(val)
    if not text:
        return []
    seen = []
    for m in re.finditer(r"(?:\+?1[\s.-]?)?\(?\d{3}\)?[\s.-]*\d{3}[\s.-]*\d{4}", text):
        digits = re.sub(r"\D", "", m.group(0))
        if len(digits) == 11 and digits.startswith("1"):
            digits = digits[1:]
        if len(digits) == 10 and digits not in seen:
            seen.append(digits)
    return seen[:4]


def extract_emails(val: object) -> list[str]:
    text = _clean_cell(val)
    if not text:
        return []
    seen = []
    for m in re.finditer(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", text):
        email = m.group(0).strip()
        if email.lower() not in {e.lower() for e in seen}:
            seen.append(email)
    return seen[:2]


def parse_file_to_rows(path: Path) -> list[dict]:
    df = load_customers_file(path)
    if df.empty:
        return []

    col_map = {str(c).strip().lower(): c for c in df.columns}

    def get_col(row: pd.Series, col_name: str) -> str:
        actual = col_map.get(col_name.lower())
        return _clean_cell(row[actual]) if actual is not None else ""

    rows = []
    for _, r in df.iterrows():
        name, first, last = clean_and_split_name(
            get_col(r, "Client"),
            get_col(r, "Full Name"),
        )
        if not name:
            continue

        bill_addr = get_col(r, "Billing Address")
        ship_addr = get_col(r, "Shipping Address")
        address, city, state, zip_code = parse_address(bill_addr or ship_addr)

        phones = extract_phones(get_col(r, "Phone Numbers"))
        emails = extract_emails(get_col(r, "Email"))

        rows.append({
            "Name": name,
            "First Name": first,
            "Last Name": last,
            "Business Name": "",
            "Address": address,
            "City": city,
            "State": state,
            "Zip": zip_code,
            "Language": "",
            "Phone1": phones[0] if len(phones) > 0 else "",
            "Phone2": phones[1] if len(phones) > 1 else "",
            "Phone3": phones[2] if len(phones) > 2 else "",
            "Phone4": phones[3] if len(phones) > 3 else "",
            "Driver's License Number": "",
            "DOB": "",
            "SSN": "",
            "Gender": "",
            "Marital Status": "",
            "Driver License State": "",
            "Date Licensed": "",
            "Email address 1": emails[0] if len(emails) > 0 else "",
            "Email address 2": emails[1] if len(emails) > 1 else "",
        })
    return rows


def deduplicate_customers(df: pd.DataFrame) -> pd.DataFrame:
    """Merges duplicate customers by fuzzy-matched Name, keeping unique phones/emails and best address."""
    if df.empty:
        return pd.DataFrame(columns=TARGET_COLUMNS)

    df = df.copy()
    # Generate fuzzy key for each name
    df["_fuzzy_key"] = df["Name"].apply(_generate_fuzzy_key)
    addr_cols = ["Address", "City", "State", "Zip"]

    # First pass: group by fuzzy key
    fuzzy_groups = {}
    for _, row in df.iterrows():
        key = row["_fuzzy_key"]
        if key not in fuzzy_groups:
            fuzzy_groups[key] = []
        fuzzy_groups[key].append(row.to_dict())

    merged_rows = []
    for key, group_records in fuzzy_groups.items():
        if len(group_records) == 1:
            # Single record, just drop the helper column and clean NaN
            rec = group_records[0]
            rec.pop("_fuzzy_key", None)
            # Convert any NaN to empty string
            for k, v in rec.items():
                if pd.isna(v):
                    rec[k] = ""
            merged_rows.append(rec)
            continue

        # Multiple records with same fuzzy key - check for near-duplicates
        # Group by actual name (exact) first, then merge across similar names
        name_to_records = {}
        for rec in group_records:
            name = rec["Name"]
            if name not in name_to_records:
                name_to_records[name] = []
            name_to_records[name].append(rec)

        # If only one unique name in this fuzzy group, merge them
        if len(name_to_records) == 1:
            name = list(name_to_records.keys())[0]
            records = name_to_records[name]
            # Pick base as the most complete record
            def completeness(r):
                addr_score = sum(1 for c in addr_cols if r.get(c))
                phone_score = sum(1 for c in ["Phone1", "Phone2", "Phone3", "Phone4"] if r.get(c))
                email_score = sum(1 for c in ["Email address 1", "Email address 2"] if r.get(c))
                return addr_score + phone_score + email_score
            records_sorted = sorted(records, key=completeness, reverse=True)
            base = records_sorted[0].copy()
        else:
            # Multiple similar names - merge all into one using the most common/complete as base
            # Pick base as the record with most complete info
            all_records = []
            for recs in name_to_records.values():
                all_records.extend(recs)

            # Sort by completeness (address + phones + emails)
            def completeness(r):
                addr_score = sum(1 for c in addr_cols if r.get(c))
                phone_score = sum(1 for c in ["Phone1", "Phone2", "Phone3", "Phone4"] if r.get(c))
                email_score = sum(1 for c in ["Email address 1", "Email address 2"] if r.get(c))
                return addr_score + phone_score + email_score

            all_records.sort(key=completeness, reverse=True)
            base = all_records[0].copy()
            records = all_records

        # Merge phones across all records in this fuzzy group
        phones = []
        for rec in records:
            for col in ["Phone1", "Phone2", "Phone3", "Phone4"]:
                val = rec.get(col, "")
                if val and val not in phones:
                    phones.append(val)

        # Merge emails across all records
        emails = []
        seen_emails_lower = set()
        for rec in records:
            for col in ["Email address 1", "Email address 2"]:
                val = rec.get(col, "")
                if val and val.lower() not in seen_emails_lower:
                    seen_emails_lower.add(val.lower())
                    emails.append(val)

        # Pick best address
        best_addr_row = max(
            records,
            key=lambda r: (sum(1 for c in addr_cols if r.get(c)), len(str(r.get("Address") or ""))),
        )
        for c in addr_cols:
            base[c] = best_addr_row.get(c, "")

        # Assign merged phones/emails
        for i in range(4):
            base[f"Phone{i+1}"] = phones[i] if i < len(phones) else ""
        for i in range(2):
            base[f"Email address {i+1}"] = emails[i] if i < len(emails) else ""

        # Remove helper column
        base.pop("_fuzzy_key", None)
        # Convert any remaining NaN to empty string
        for k, v in base.items():
            if pd.isna(v):
                base[k] = ""
        merged_rows.append(base)

    # Final pass: ensure all NaN are empty strings in the DataFrame
    result_df = pd.DataFrame(merged_rows, columns=TARGET_COLUMNS)
    result_df = result_df.fillna("")
    return result_df


def main() -> None:
    INPUT_DIR.mkdir(parents=True, exist_ok=True)
    OUTPUT_FILE.parent.mkdir(parents=True, exist_ok=True)

    files = sorted(
        f for f in INPUT_DIR.iterdir()
        if f.is_file()
        and f.suffix.lower() in SUPPORTED_EXTENSIONS
        and not f.name.startswith("~$")  # Skip Excel temp lock files
    )

    if not files:
        print(f"No files found in '{INPUT_DIR}/'. Drop your files there and run again.")
        return

    all_rows = []
    for f in files:
        try:
            file_rows = parse_file_to_rows(f)
            print(f"  [OK] {f.name}: {len(file_rows):,} rows")
            all_rows.extend(file_rows)
        except Exception as e:
            print(f"  [ERROR] {f.name}: {e}")

    if not all_rows:
        print("No valid customer rows extracted.")
        return

    out_df = pd.DataFrame(all_rows, columns=TARGET_COLUMNS)
    raw_count = len(out_df)
    out_df = deduplicate_customers(out_df)
    out_df.to_csv(OUTPUT_FILE, index=False)

    print(f"\nDone! Processed {len(files)} file(s): {raw_count:,} total rows -> {len(out_df):,} unique customers")
    print(f"Saved to: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()