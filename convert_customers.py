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
    text = re.sub(r"^\d+[\s-]*", "", text)
    text = text.strip(" -*")

    if "-" in text:
        text = text.split("-", 1)[0].strip()

    text = re.sub(r"\s+", " ", text).strip(" ,")
    if not text:
        return "", "", ""

    if "," in text:
        last_name, first_name = [p.strip() for p in text.split(",", 1)]
        return f"{first_name} {last_name}".strip(), first_name, last_name

    tokens = text.split()
    if len(tokens) == 1:
        return tokens[0], tokens[0], ""
    last_name = tokens[0]
    first_name = " ".join(tokens[1:])
    return f"{first_name} {last_name}".strip(), first_name, last_name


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
    """Merges duplicate customers by normalized Name, keeping unique phones/emails and best address."""
    if df.empty:
        return pd.DataFrame(columns=TARGET_COLUMNS)

    df = df.copy()
    df["_key"] = df["Name"].str.upper().str.replace(r"\s+", " ", regex=True).str.strip()
    addr_cols = ["Address", "City", "State", "Zip"]

    merged_rows = []
    for _, group in df.groupby("_key", sort=False):
        if len(group) == 1:
            merged_rows.append(group.iloc[0].drop("_key").to_dict())
            continue

        base = group.iloc[0].drop("_key").to_dict()

        phones = []
        for col in ["Phone1", "Phone2", "Phone3", "Phone4"]:
            for val in group[col]:
                if val and val not in phones:
                    phones.append(val)

        emails = []
        seen_emails_lower = set()
        for col in ["Email address 1", "Email address 2"]:
            for val in group[col]:
                if val and val.lower() not in seen_emails_lower:
                    seen_emails_lower.add(val.lower())
                    emails.append(val)

        best_addr_row = max(
            group.to_dict("records"),
            key=lambda r: (sum(1 for c in addr_cols if r[c]), len(str(r["Address"] or ""))),
        )
        for c in addr_cols:
            base[c] = best_addr_row[c]

        for i in range(4):
            base[f"Phone{i+1}"] = phones[i] if i < len(phones) else ""
        for i in range(2):
            base[f"Email address {i+1}"] = emails[i] if i < len(emails) else ""

        merged_rows.append(base)

    return pd.DataFrame(merged_rows, columns=TARGET_COLUMNS)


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