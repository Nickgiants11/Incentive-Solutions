"""Build the beauty-brands prospecting CSV from selected contacts.

Reads output/beauty_selected.json — a list of row dicts — and writes
output/Beauty_DTC_Prospects.csv with a stable column order.
"""
import csv, json, os

SRC = "output/beauty_selected.json"
OUT = "output/Beauty_DTC_Prospects.csv"

COLUMNS = [
    "Brand",
    "Website",
    "Category",
    "HQ",
    "Employees",
    "Est. Revenue",
    "Funding",
    "Contact Name",
    "Title",
    "Role Bucket",
    "Email",
    "LinkedIn",
    "Contact Location",
]

def main():
    rows = json.load(open(SRC))
    with open(OUT, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=COLUMNS)
        w.writeheader()
        for r in rows:
            w.writerow({c: r.get(c, "") for c in COLUMNS})
    brands = len({r["Brand"] for r in rows})
    with_email = sum(1 for r in rows if r.get("Email"))
    print(f"Wrote {len(rows)} rows across {brands} brands -> {OUT}")
    print(f"Rows with email: {with_email}/{len(rows)}")

if __name__ == "__main__":
    main()
