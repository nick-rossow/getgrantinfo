import pandas as pd
import requests
import urllib.parse
import os
import re

# ---------------- CONFIG ---------------- #

INPUT_FILE = "export.xlsx"
OUTPUT_FILE = "export.xlsx"
GRANT_COLUMN = " Grant Codes"   # keep leading space exactly

BASE_URL = "https://researchdata.edu.au/api/v2.0/registry/activities"
API_KEY = os.getenv("RDA_API_KEY")  # optional


# ---------------- VALIDATION ---------------- #

def is_valid_grant_code(code: str) -> bool:
    if not code:
        return False
    code = code.strip()

    if re.fullmatch(r"[A-Z]{2,3}\d{7,9}", code):  # ARC
        return True
    if re.fullmatch(r"\d{6,}", code):             # NHMRC / MRFF
        return True

    return False


def parse_grant_codes(cell):
    if pd.isna(cell):
        return []
    return [g.strip() for g in str(cell).split(";") if g.strip()]


# ---------------- API ---------------- #

def fetch_grant_data(grant_id: str):
    """
    Fetch funding + participant ORCID data for a grant.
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
        return None, None, []

    for value in data.values():
        if isinstance(value, list) and value:
            record = value[0]

            scheme = record.get("fundingScheme")
            amount = record.get("fundingAmount")

            # -------- ORCID extraction -------- #
            orcids = []
            for p in record.get("participant", []):
                name = p.get("name")
                for ident in p.get("identifier", []):
                    if "orcid.org" in ident.lower():
                        orcid = ident.split("/")[-1]
                        orcids.append(f"{name}:{orcid}")

            return scheme, amount, orcids

    return None, None, []


# ---------------- MAIN ---------------- #

def main():
    df = pd.read_excel(INPUT_FILE)

    if GRANT_COLUMN not in df.columns:
        raise ValueError(f"Column '{GRANT_COLUMN}' not found")

    schemes_col = []
    amounts_col = []
    totals_col = []
    orcids_col = []

    for cell in df[GRANT_COLUMN]:
        grant_ids = parse_grant_codes(cell)

        schemes = []
        amounts = []
        all_orcids = []
        total = 0.0

        for gid in grant_ids:
            if not is_valid_grant_code(gid):
                schemes.append("INVALID")
                amounts.append("INVALID")
                continue

            try:
                scheme, amount, orcids = fetch_grant_data(gid)
            except Exception as e:
                print(f"Error fetching {gid}: {e}")
                scheme, amount, orcids = None, None, []

            schemes.append(scheme if scheme else "NA")

            if isinstance(amount, (int, float)):
                amounts.append(str(int(amount)))
                total += float(amount)
            else:
                amounts.append("NA")

            all_orcids.extend(orcids)

        schemes_col.append(";".join(schemes) if schemes else None)
        amounts_col.append(";".join(amounts) if amounts else None)
        totals_col.append(total if total > 0 else None)
        orcids_col.append(";".join(sorted(set(all_orcids))) if all_orcids else None)

    df["Funding Schemes"] = schemes_col
    df["Funding Amounts"] = amounts_col
    df["Total Funded Amount"] = totals_col
    df["Researcher ORCIDs"] = orcids_col

    df.to_excel(OUTPUT_FILE, index=False)
    print("✅ Excel file updated successfully (with ORCID lookup).")


if __name__ == "__main__":
    main()