import pandas as pd
import requests
import urllib.parse
import os
import re

# ---------------- CONFIG ---------------- #

INPUT_FILE = "export.xlsx"
OUTPUT_FILE = "export.xlsx"       # overwrite same file
GRANT_COLUMN = " Grant Codes"      # note leading space

BASE_URL = "https://researchdata.edu.au/api/v2.0/registry/activities"
API_KEY = "f2329b98cda6"


# ---------------- VALIDATION ---------------- #

def is_valid_grant_code(code: str) -> bool:
    """
    Validate ARC / NHMRC / MRFF-style grant codes.
    """
    if not code:
        return False
    code = code.strip()

    if re.match(r"^[A-Z]{2,3}\d{7,9}$", code):  # ARC
        return True
    if re.match(r"^\d{6,}$", code):             # NHMRC / MRFF
        return True

    return False


def parse_grant_codes(cell):
    if pd.isna(cell):
        return []
    return [g.strip() for g in str(cell).split(";") if g.strip()]


# ---------------- API ---------------- #

def fetch_grant_funding(grant_id: str):
    """
    Fetch funding scheme and amount using Registry Activities API.
    """
    query = f"grants&identifier={urllib.parse.quote(grant_id)}"
    url = f"{BASE_URL}?{query}"

    headers = {"Accept": "application/json"}
    if API_KEY:
        headers["X-API-Key"] = API_KEY

    r = requests.get(url, headers=headers, timeout=30)
    r.raise_for_status()

    data = r.json().get("data", {})
    if data.get("numFound", 0) == 0:
        return None, None

    # Registry records may be stored under varying keys
    for v in data.values():
        if isinstance(v, list) and v:
            rec = v[0]
            return rec.get("fundingScheme"), rec.get("fundingAmount")

    return None, None


# ---------------- MAIN ---------------- #

def main():
    df = pd.read_excel(INPUT_FILE)

    print("Columns detected:", df.columns.tolist())

    if GRANT_COLUMN not in df.columns:
        raise ValueError(f"Column '{GRANT_COLUMN}' not found")

    schemes_out = []
    amounts_out = []
    totals_out = []

    for cell in dfgrant_ids = parse_grant_codes(cell)

        schemes = []
        amounts = []
        total = 0.0

        for gid in grant_ids:
            if not is_valid_grant_code(gid):
                schemes.append("INVALID")
                amounts.append("INVALID")
                continue

            try:
                scheme, amount = fetch_grant_funding(gid)
            except Exception as e:
                print(f"Error fetching {gid}: {e}")
                scheme, amount = None, None

            schemes.append(scheme if scheme else "NA")

            if isinstance(amount, (int, float)):
                amounts.append(str(int(amount)))
                total += float(amount)
            else:
                amounts.append("NA")

        schemes_out.append(";".join(schemes) if schemes else None)
        amounts_out.append(";".join(amounts) if amounts else None)
        totals_out.append(total if grant_ids else None)

    df["Funding Schemes"] = schemes_out
    df["Funding Amounts"] = amounts_out
    df["Total Funded Amount"] = totals_out

    df.to_excel(OUTPUT_FILE, index=False)
    print("✅ Excel file updated successfully (with validation).")


if __name__ == "__main__":
    main()
