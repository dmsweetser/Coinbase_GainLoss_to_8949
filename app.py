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
    ws = wb.active
    ws.title = "Form 8949"

    # ------------------------------------------------------------
    # Column widths (tuned to IRS proportions)
    # ------------------------------------------------------------
    widths = {
        "A": 36,  # Description
        "B": 14,  # Date acquired
        "C": 14,  # Date sold
        "D": 14,  # Proceeds
        "E": 14,  # Cost basis
        "F": 10,  # Code
        "G": 14,  # Adjustment
        "H": 14,  # Gain/Loss
    }
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    # ------------------------------------------------------------
    # IRS Header
    # ------------------------------------------------------------
    ws.merge_cells("A1:H1")
    ws["A1"] = "Form 8949"
    ws["A1"].font = Font(size=20, bold=True)
    ws["A1"].alignment = Alignment(horizontal="center")

    ws.merge_cells("A2:H2")
    ws["A2"] = "Sales and Other Dispositions of Capital Assets"
    ws["A2"].font = Font(size=14)
    ws["A2"].alignment = Alignment(horizontal="center")

    ws.merge_cells("A3:H3")
    ws["A3"] = "Department of the Treasury — Internal Revenue Service"
    ws["A3"].alignment = Alignment(horizontal="center")

    row = 5

    # ------------------------------------------------------------
    # Checkbox block builder
    # ------------------------------------------------------------
    def write_checkboxes(title, boxes, start_row):
        r = start_row
        ws.merge_cells(f"A{r}:H{r}")
        ws[f"A{r}"] = title
        ws[f"A{r}"].font = Font(size=14, bold=True)
        r += 2

        for label in boxes:
            ws.merge_cells(f"A{r}:H{r}")
            ws[f"A{r}"] = f"[ ] {label}"
            ws[f"A{r}"].alignment = Alignment(vertical="center")
            r += 1

        return r + 1

    # ------------------------------------------------------------
    # Table header builder
    # ------------------------------------------------------------
    def write_table_header(start_row):
        r = start_row

        headers = [
            "1 (a) Description of property",
            "1 (b) Date acquired",
            "1 (c) Date sold",
            "1 (d) Proceeds",
            "1 (e) Cost or other basis",
            "1 (f) Code(s)",
            "1 (g) Adjustment",
            "1 (h) Gain or (loss)",
        ]

        ws.append(headers)
        for col in range(1, 9):
            header_style(ws.cell(row=r, column=col))
            ws.row_dimensions[r].height = 28

        return r + 1

    # ------------------------------------------------------------
    # Table rows builder
    # ------------------------------------------------------------
    def write_table_rows(rows, start_row):
        r = start_row
        for t in rows:
            ws.append([
                t["asset"],
                t["date_acquired"],
                t["date_sold"],
                t["proceeds"],
                t["cost_basis"],
                "",
                "",
                t["gain_loss"],
            ])
            for col in range(1, 9):
                cell_style(ws.cell(row=r, column=col))
            ws.row_dimensions[r].height = 18
            r += 1
        return r

    # ------------------------------------------------------------
    # Totals row
    # ------------------------------------------------------------
    def write_totals(rows, start_row):
        r = start_row
        ws.append([
            "TOTALS",
            "",
            "",
            sum(t["proceeds"] for t in rows),
            sum(t["cost_basis"] for t in rows),
            "",
            "",
            sum(t["gain_loss"] for t in rows),
        ])
        for col in range(1, 9):
            c = ws.cell(row=r, column=col)
            cell_style(c)
            c.font = Font(bold=True)
        ws.row_dimensions[r].height = 20
        return r + 2

    # ------------------------------------------------------------
    # Short-term section
    # ------------------------------------------------------------
    row = write_checkboxes(
        "Part I — Short-Term Capital Gains and Losses",
        [
            "(A) Short-term transactions reported on Form 1099-B (basis reported)",
            "(B) Short-term transactions reported on Form 1099-B (basis NOT reported)",
            "(C) Short-term transactions NOT reported on Form 1099-B/1099-DA",
            "(G) Short-term transactions reported on Form 1099-DA (basis reported)",
            "(H) Short-term transactions reported on Form 1099-DA (basis NOT reported)",
            "(I) Short-term digital asset transactions not reported on 1099-B/1099-DA",
        ],
        row
    )

    row = write_table_header(row)
    row = write_table_rows(short_terms, row)
    row = write_totals(short_terms, row)

    # ------------------------------------------------------------
    # Long-term section
    # ------------------------------------------------------------
    row = write_checkboxes(
        "Part II — Long-Term Capital Gains and Losses",
        [
            "(D) Long-term transactions reported on Form 1099-B (basis reported)",
            "(E) Long-term transactions reported on Form 1099-B (basis NOT reported)",
            "(F) Long-term transactions NOT reported on Form 1099-B/1099-DA",
            "(J) Long-term transactions reported on Form 1099-DA (basis reported)",
            "(K) Long-term transactions reported on Form 1099-DA (basis NOT reported)",
            "(L) Long-term digital asset transactions not reported on 1099-B/1099-DA",
        ],
        row
    )

    row = write_table_header(row)
    row = write_table_rows(long_terms, row)
    row = write_totals(long_terms, row)

    # ------------------------------------------------------------
    # IRS Footer
    # ------------------------------------------------------------
    ws.merge_cells(f"A{row}:H{row}")
    ws[f"A{row}"] = "Form 8949 (2025)"
    ws[f"A{row}"].alignment = Alignment(horizontal="center")
    ws[f"A{row}"].font = Font(size=10, italic=True)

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
