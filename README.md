# Arteca DataPort
#### Author: Kaléin Tamaríz

[![Python](https://img.shields.io/badge/Python-v3.9+-3776AB.svg?style=plastic&logo=python&logoColor=white)](https://www.python.org/)
[![Pandas](https://img.shields.io/badge/Pandas-2.0+-150458.svg?style=plastic&logo=pandas&logoColor=white)](https://pandas.pydata.org/)
[![OpenPyXL](https://img.shields.io/badge/OpenPyXL-3.1+-217346.svg?style=plastic&logo=python&logoColor=white)](https://openpyxl.readthedocs.io/)
[![uv](https://img.shields.io/badge/uv-Package%20Manager-DE5FE9.svg?style=plastic&logo=astral&logoColor=white)](https://docs.astral.sh/uv/)

## Abstract

A resilient Python data porting and normalization utility (`convert_customers.py`) for converting customer spreadsheets (`.xlsx`, `.xls`, and `.csv`) into a standardized, import-ready CSV file (`output/customers_import.csv`). It is designed to ingest inconsistent customer exports, clean noisy status tags from client names, parse single-line US addresses, extract contact details, and deduplicate records into a unified 22-column schema.

**_This repo was tested on Ubuntu 24.04.5 LTS._**

----

## Features

- ***Multi-Format Input*** – Reads `.xlsx`, `.xls`, and `.csv` files from `input/` (skipping temporary Excel lock files prefixed with `~$`), with automatic CSV encoding fallback (`utf-8-sig`, `cp1252`, `latin-1`).
- ***Smart Header Detection*** – Scans up to the first 15 rows to automatically locate the header row containing `Client` and `Phone Numbers` or `Billing Address` columns, tolerating ragged banner rows.
- ***Name Cleaning & Splitting*** – Strips status and policy tags (e.g., `SEE NOTES`, `CANCELLED`, `EXPIRED`, `INACTIVE`, `DO NOT USE`, leading digits/symbols) and splits names into `Name`, `First Name`, and `Last Name` (with fallback to `Full Name`).
- ***US Address Parsing*** – Splits single-line `Billing Address` (or `Shipping Address` fallback) strings into structured `Address`, `City`, `State` (normalized to 2-letter US postal codes), and `Zip` fields.
- ***Contact Extraction*** – Extracts up to 4 unique 10-digit US phone numbers (`Phone1`–`Phone4`) and up to 2 unique email addresses (`Email address 1`–`Email address 2`) per record.
- ***Customer Deduplication*** – Merges duplicate rows by normalized uppercase `Name`, combining unique phone numbers and email addresses while keeping the most complete address.
- ***Automated Installation*** – `installer.sh` script to create a `.venv` virtual environment via `uv`, install dependencies from `requirements.txt`, and prepare the `input/` and `output/` folders.

----

## Flowchart

```mermaid
graph LR
   subgraph Input
      Files["Spreadsheets (.xlsx / .xls / .csv)"]
   end

   subgraph Arteca DataPort
      Loader["load_customers_file (Header & Encoding Detection)"]
      Parser["parse_file_to_rows (Names, Addresses, Phones, Emails)"]
      Dedup["deduplicate_customers (Merge by Normalized Name)"]
   end

   subgraph Output
      CSV["output/customers_import.csv (22-Column Schema)"]
   end

   Files --> Loader
   Loader --> Parser
   Parser --> Dedup
   Dedup --> CSV
```

---
## Table of Contents

- [Requirements](#requirements)
   - [Software](#software)
- [Installation](#installation)
- [Project Structure](#project-structure)
- [Usage or Quick start](#usage-or-quick-start)

---
## Requirements

### Software
- Ubuntu 24.04 or similar Linux distribution.
- Python 3.9+
- `uv` package and virtual environment manager:
  ```bash
  curl -LsSf https://astral.sh/uv/install.sh | sh
  ```
- Python dependencies listed in `requirements.txt` (installed automatically by `installer.sh`): `pandas>=2.0.0`, `openpyxl>=3.1.0`, `xlrd>=2.0.1`.

---
## Installation

**Clone the repository**

```bash
git clone git@github.com:TheBIGduke/arteca_dataport.git
cd arteca_dataport
```

**Run the Automated Installer**

The included `installer.sh` script verifies that `uv` is available, creates or reuses a virtual environment at `.venv`, installs dependencies from `requirements.txt`, and creates the `input/` and `output/` directories.

```bash
bash installer.sh
```

> [!IMPORTANT]
> The `input/` and `output/` directories (along with `.venv/`) are ignored by Git via `.gitignore` so local customer data is not accidentally committed.

**Verify the installation:**
Activate the virtual environment to ensure it was created properly:
```bash
source .venv/bin/activate
uv pip list
```

---
## Project Structure

```bash
arteca_dataport
├── convert_customers.py     # Main customer parsing, cleaning, and deduplication script
├── input                    # Directory for source customer files (.xlsx, .xls, .csv)
├── installer.sh             # Automated setup script using uv
├── output                   # Directory where customers_import.csv is written
├── README.md                # Project documentation
└── requirements.txt         # Python dependencies
```

---
## Usage or Quick start

1. Place one or more customer export files (`.xlsx`, `.xls`, or `.csv`) into the `input/` directory.

2. **Run the converter (without activating the environment):**
   ```bash
   .venv/bin/python convert_customers.py
   ```

   **Or activate your virtual environment first:**
   ```bash
   source .venv/bin/activate
   python3 convert_customers.py
   ```

3. Retrieve the converted and deduplicated file at:
   ```text
   output/customers_import.csv
   ```

> [!TIP]
> The generated CSV always conforms to the 22-column target schema (`Name`, `First Name`, `Last Name`, `Business Name`, `Address`, `City`, `State`, `Zip`, `Language`, `Phone1`–`Phone4`, `Driver's License Number`, `DOB`, `SSN`, `Gender`, `Marital Status`, `Driver License State`, `Date Licensed`, `Email address 1`, `Email address 2`). Fields without source data are left blank to preserve import compatibility.

---
