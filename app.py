import argparse
import csv
import os
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side

INPUT_DIR = "input"
OUTPUT_DIR = "output"

# ------------------------------------------------------------
# 0. Directories
# ------------------------------------------------------------

def ensure_dirs():
    os.makedirs(INPUT_DIR, exist_ok=True)
    os.makedirs(OUTPUT_DIR, exist_ok=True)

# ------------------------------------------------------------
# 1. Read Coinbase Gain/Loss CSV
# ------------------------------------------------------------

def extract_1099_da_csv(csv_path):
    transactions = []
    header = None

    with open(csv_path, newline="", encoding="utf-8") as f:
        for line in f:
            if line.startswith("Transaction Type"):
                header = [h.strip() for h in line.split(",")]
                break

        if not header:
            raise ValueError("Could not find Coinbase CSV header row.")

        reader = csv.DictReader(f, fieldnames=header)

        for row in reader:
            asset = row.get("Asset name", "").strip()
            acquired = row.get("Date Acquired", "").strip()
            sold = row.get("Date of Disposition", "").strip()
            proceeds = row.get("Proceeds (USD)", "").strip()
            basis = row.get("Cost basis (USD)", "").strip()
            gain = row.get("Gains (Losses) (USD)", "").strip()
            holding_days = row.get("Holding period (Days)", "").strip()

            if not asset or not sold:
                continue

            def to_float(x):
                try:
                    return float(x)
                except:
                    return 0.0

            def to_int(x):
                try:
                    return int(x)
                except:
                    return None

            transactions.append({
                "asset": asset,
                "date_acquired": acquired if acquired else "VARIOUS",
                "date_sold": sold,
                "proceeds": to_float(proceeds),
                "cost_basis": to_float(basis),
                "gain_loss": to_float(gain),
                "holding_days": to_int(holding_days),
                "date_sold_obj": sold,
            })

    return transactions

# ------------------------------------------------------------
# 2. Classify short-term vs long-term
# ------------------------------------------------------------

def classify_transactions(transactions):
    for t in transactions:
        days = t["holding_days"]
        t["term"] = "short" if (days is None or days <= 365) else "long"
    return transactions

# ------------------------------------------------------------
# 3. Excel Formatting Helpers
# ------------------------------------------------------------

thin = Side(border_style="thin", color="000000")
border = Border(top=thin, bottom=thin, left=thin, right=thin)

def header_style(cell):
    cell.font = Font(bold=True)
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = border

def cell_style(cell):
    cell.alignment = Alignment(vertical="center")
    cell.border = border

# ------------------------------------------------------------
# 4. Build Excel Form 8949
# ------------------------------------------------------------

def build_excel_8949(output_xlsx, short_terms, long_terms):
    wb = Workbook()

    # -----------------------------
    # Sheet 1 — Short-Term
    # -----------------------------
    ws1 = wb.active
    ws1.title = "Short-Term"

    ws1["A1"] = "Form 8949 — Short-Term Capital Gains and Losses"
    ws1["A1"].font = Font(size=16, bold=True)
    ws1.merge_cells("A1:H1")

    headers = [
        "Description of property",
        "Date acquired",
        "Date sold",
        "Proceeds",
        "Cost basis",
        "Code",
        "Adjustment",
        "Gain (loss)"
    ]

    ws1.append(headers)
    for col in range(1, 9):
        header_style(ws1.cell(row=2, column=col))

    for t in short_terms:
        ws1.append([
            t["asset"],
            t["date_acquired"],
            t["date_sold"],
            t["proceeds"],
            t["cost_basis"],
            "",
            "",
            t["gain_loss"],
        ])

    for row in ws1.iter_rows(min_row=3):
        for cell in row:
            cell_style(cell)

    # -----------------------------
    # Sheet 2 — Long-Term
    # -----------------------------
    ws2 = wb.create_sheet("Long-Term")

    ws2["A1"] = "Form 8949 — Long-Term Capital Gains and Losses"
    ws2["A1"].font = Font(size=16, bold=True)
    ws2.merge_cells("A1:H1")

    ws2.append(headers)
    for col in range(1, 8+1):
        header_style(ws2.cell(row=2, column=col))

    for t in long_terms:
        ws2.append([
            t["asset"],
            t["date_acquired"],
            t["date_sold"],
            t["proceeds"],
            t["cost_basis"],
            "",
            "",
            t["gain_loss"],
        ])

    for row in ws2.iter_rows(min_row=3):
        for cell in row:
            cell_style(cell)

    wb.save(output_xlsx)
    print(f"Created Excel Form 8949: {output_xlsx}")


# ------------------------------------------------------------
# 5. CLI
# ------------------------------------------------------------

def main():
    ensure_dirs()

    parser = argparse.ArgumentParser(
        description="Generate Excel-based Form 8949 from a Coinbase gain/loss CSV."
    )
    parser.add_argument("--csv", dest="csv_path", default=os.path.join(INPUT_DIR, "gains.csv"))
    parser.add_argument("--out-xlsx", dest="output_xlsx", default=os.path.join(OUTPUT_DIR, "form_8949.xlsx"))
    parser.add_argument("--out-pdf", dest="output_pdf", default=os.path.join(OUTPUT_DIR, "form_8949.pdf"))
    args = parser.parse_args()

    print("Reading CSV...")
    transactions = extract_1099_da_csv(args.csv_path)
    print(f"Loaded {len(transactions)} transactions.")

    print("Classifying...")
    transactions = classify_transactions(transactions)

    short_terms = [t for t in transactions if t["term"] == "short"]
    long_terms = [t for t in transactions if t["term"] == "long"]

    print("Building Excel Form 8949...")
    build_excel_8949(args.output_xlsx, short_terms, long_terms)

    print("Done.")

if __name__ == "__main__":
    main()
