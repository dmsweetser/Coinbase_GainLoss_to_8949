import argparse
import csv
import os

from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import letter
from reportlab.lib.colors import black

from pdfrw import PdfReader, PdfWriter, PdfDict, PdfObject

import subprocess
import glob

INPUT_DIR = "input"
OUTPUT_DIR = "output"
PAGE_WIDTH, PAGE_HEIGHT = letter
TEMPLATE_PATH = os.path.join(OUTPUT_DIR, "f8949_template_fillable.pdf")

# ------------------------------------------------------------
# 0. Directories
# ------------------------------------------------------------

def ensure_dirs():
    os.makedirs(INPUT_DIR, exist_ok=True)
    os.makedirs(OUTPUT_DIR, exist_ok=True)

# ------------------------------------------------------------
# 1. Build fillable Form 8949 template (if missing)
# ------------------------------------------------------------

def draw_header(c, title, year="2025"):
    c.setFont("Helvetica-Bold", 14)
    c.drawString(40, PAGE_HEIGHT - 50, f"Form 8949 ({year})")

    c.setFont("Helvetica", 10)
    c.drawString(40, PAGE_HEIGHT - 70, title)
    c.drawString(40, PAGE_HEIGHT - 85, "Department of the Treasury — Internal Revenue Service")
    c.drawString(40, PAGE_HEIGHT - 100, "Sales and Other Dispositions of Capital Assets")

def draw_checkboxes_short_term(c):
    c.setFont("Helvetica", 9)
    y = PAGE_HEIGHT - 140

    boxes = [
        ("ST_Box_A", "(A) Short-term transactions reported on Form 1099-B (basis reported)"),
        ("ST_Box_B", "(B) Short-term transactions reported on Form 1099-B (basis NOT reported)"),
        ("ST_Box_C", "(C) Short-term transactions NOT reported on Form 1099-B/1099-DA"),
        ("ST_Box_G", "(G) Short-term transactions reported on Form 1099-DA (basis reported)"),
        ("ST_Box_H", "(H) Short-term transactions reported on Form 1099-DA (basis NOT reported)"),
        ("ST_Box_I", "(I) Short-term digital asset transactions not reported on 1099-B/1099-DA"),
    ]

    for name, label in boxes:
        c.acroForm.checkbox(
            name=name,
            x=40, y=y,
            size=10,
            buttonStyle="check",
            borderWidth=1,
            borderColor=black,
            fillColor=None,
            textColor=black,
        )
        c.drawString(60, y + 1, label)
        y -= 16

def draw_checkboxes_long_term(c):
    c.setFont("Helvetica", 9)
    y = PAGE_HEIGHT - 140

    boxes = [
        ("LT_Box_D", "(D) Long-term transactions reported on Form 1099-B (basis reported)"),
        ("LT_Box_E", "(E) Long-term transactions reported on Form 1099-B (basis NOT reported)"),
        ("LT_Box_F", "(F) Long-term transactions NOT reported on Form 1099-B/1099-DA"),
        ("LT_Box_J", "(J) Long-term transactions reported on Form 1099-DA (basis reported)"),
        ("LT_Box_K", "(K) Long-term transactions reported on Form 1099-DA (basis NOT reported)"),
        ("LT_Box_L", "(L) Long-term digital asset transactions not reported on 1099-B/1099-DA"),
    ]

    for name, label in boxes:
        c.acroForm.checkbox(
            name=name,
            x=40, y=y,
            size=10,
            buttonStyle="check",
            borderWidth=1,
            borderColor=black,
            fillColor=None,
            textColor=black,
        )
        c.drawString(60, y + 1, label)
        y -= 16

def draw_table_and_fields(c, prefix, start_y):
    c.setFont("Helvetica-Bold", 8)

    headers = [
        ("Description of property", 40),
        ("Date acquired", 200),
        ("Date sold", 260),
        ("Proceeds", 320),
        ("Cost basis", 380),
        ("Code", 440),
        ("Adjustment", 480),
        ("Gain (loss)", 540),
    ]

    y = start_y
    for text, x in headers:
        c.drawString(x, y, text)

    row_h = 18
    y -= 8

    for i in range(1, 15):
        row_y = y - (i * row_h)
        c.line(40, row_y, PAGE_WIDTH - 40, row_y)

        c.acroForm.textfield(name=f"{prefix}_Desc_{i}", x=40,  y=row_y + 2, width=150, height=14, fontSize=7)
        c.acroForm.textfield(name=f"{prefix}_Acq_{i}",  x=200, y=row_y + 2, width=55,  height=14, fontSize=7)
        c.acroForm.textfield(name=f"{prefix}_Sold_{i}", x=260, y=row_y + 2, width=55,  height=14, fontSize=7)
        c.acroForm.textfield(name=f"{prefix}_Proceeds_{i}", x=320, y=row_y + 2, width=55, height=14, fontSize=7)
        c.acroForm.textfield(name=f"{prefix}_Basis_{i}",    x=380, y=row_y + 2, width=55, height=14, fontSize=7)
        c.acroForm.textfield(name=f"{prefix}_Code_{i}",     x=440, y=row_y + 2, width=35, height=14, fontSize=7)
        c.acroForm.textfield(name=f"{prefix}_Adj_{i}",      x=480, y=row_y + 2, width=55, height=14, fontSize=7)
        c.acroForm.textfield(name=f"{prefix}_Gain_{i}",     x=540, y=row_y + 2, width=55, height=14, fontSize=7)

def build_fillable_8949_template(path=TEMPLATE_PATH):
    c = canvas.Canvas(path, pagesize=letter)

    # Page 1 — Short-term
    draw_header(c, "Part I — Short-Term Capital Gains and Losses")
    draw_checkboxes_short_term(c)
    draw_table_and_fields(c, "ST", PAGE_HEIGHT - 230)
    c.showPage()

    # Page 2 — Long-term
    draw_header(c, "Part II — Long-Term Capital Gains and Losses")
    draw_checkboxes_long_term(c)
    draw_table_and_fields(c, "LT", PAGE_HEIGHT - 230)
    c.showPage()

    c.save()
    print(f"Created fillable Form 8949 template: {path}")

def ensure_template(path=TEMPLATE_PATH):
    if not os.path.exists(path):
        build_fillable_8949_template(path)
    return path

# ------------------------------------------------------------
# 2. Read Coinbase Gain/Loss CSV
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
                except Exception:
                    return 0.0

            def to_int(x):
                try:
                    return int(x)
                except Exception:
                    return None

            transactions.append({
                "asset": asset,
                "date_acquired": acquired if acquired else "VARIOUS",
                "date_sold": sold,
                "proceeds": to_float(proceeds),
                "cost_basis": to_float(basis),
                "gain_loss": to_float(gain),
                "holding_days": to_int(holding_days),
                "date_sold_obj": sold,  # Keep original date for sorting
            })

    return transactions

# ------------------------------------------------------------
# 3. Classify short-term vs long-term
# ------------------------------------------------------------

def classify_transactions(transactions):
    for t in transactions:
        days = t["holding_days"]
        t["term"] = "short" if (days is None or days <= 365) else "long"
    return transactions

# ------------------------------------------------------------
# 4. Fill a full template (ST or LT) and keep both pages
# ------------------------------------------------------------

def fill_full_template(template_path, output_path, rows, prefix):
    """
    Fills either ST_* or LT_* fields in the full 2-page template,
    preserves AcroForm, and sets NeedAppearances so values render.
    """
    pdf = PdfReader(template_path)

    # Map field names
    fields = {f.T[1:-1]: f for f in pdf.Root.AcroForm.Fields if f.T}

    for idx, t in enumerate(rows, start=1):
        mapping = {
            f"{prefix}_Desc_{idx}": t["asset"],
            f"{prefix}_Acq_{idx}": t["date_acquired"],
            f"{prefix}_Sold_{idx}": t["date_sold"],
            f"{prefix}_Proceeds_{idx}": f"{t['proceeds']:.2f}",
            f"{prefix}_Basis_{idx}": f"{t['cost_basis']:.2f}",
            f"{prefix}_Code_{idx}": "",
            f"{prefix}_Adj_{idx}": "",
            f"{prefix}_Gain_{idx}": f"{t['gain_loss']:.2f}",
        }
        for field_name, value in mapping.items():
            if field_name in fields:
                fields[field_name].V = str(value)

    # Ensure appearances are regenerated by viewers
    if not hasattr(pdf.Root, "AcroForm") or pdf.Root.AcroForm is None:
        pdf.Root.AcroForm = PdfDict()
    pdf.Root.AcroForm.update(PdfDict(NeedAppearances=PdfObject("true")))

    writer = PdfWriter()
    writer.trailer = pdf
    writer.write(output_path)

# ------------------------------------------------------------
# 5. Generate multi-page 8949 (ST pages, then LT pages)
# ------------------------------------------------------------

def generate_multi_page_8949(template_path, output_pdf_path, transactions):
    # Sort all transactions by date sold (oldest to newest)
    transactions.sort(key=lambda x: x["date_sold_obj"])

    # Separate short-term and long-term, maintaining order
    short_terms = [t for t in transactions if t["term"] == "short"]
    long_terms = [t for t in transactions if t["term"] == "long"]

    max_rows = 14

    # Short-term pages first (oldest to newest)
    st_page_num = 0
    while short_terms:
        chunk = short_terms[:max_rows]
        short_terms = short_terms[max_rows:]

        if len(chunk) > 0:  # Only create page if there are transactions
            st_page_num += 1
            out = os.path.join(OUTPUT_DIR, f"partial_st_page_{st_page_num}.pdf")
            fill_full_template(template_path, out, chunk, "ST")

    # Long-term pages next (oldest to newest)
    lt_page_num = 0
    while long_terms:
        chunk = long_terms[:max_rows]
        long_terms = long_terms[max_rows:]

        if len(chunk) > 0:  # Only create page if there are transactions
            lt_page_num += 1
            out = os.path.join(OUTPUT_DIR, f"partial_lt_page_{lt_page_num}.pdf")
            fill_full_template(template_path, out, chunk, "LT")

    input_pattern = "output/partial_*.pdf"
    output_dir = "output"
    output_file = os.path.join(output_dir, "filled_8949.pdf")

    pdf_files = sorted(glob.glob(input_pattern))

    if not pdf_files:
        print("No files found.")
    else:
        command = ["pdfunite"] + pdf_files + [output_file]

        try:
            # Run merge
            subprocess.run(command, check=True)
            print(f"Successfully merged {len(pdf_files)} files into {output_file}")

            # Delete originals
            for f in pdf_files:
                os.remove(f)
            print("Original 'partial_' files have been deleted.")

        except subprocess.CalledProcessError as e:
            print(f"Merge failed; original files preserved. Error: {e}")
        except OSError as e:
            print(f"Merge succeeded, but error deleting files: {e}")

    print(f"Created multi-page Form 8949: {output_pdf_path}")

# ------------------------------------------------------------
# 6. Write CSV
# ------------------------------------------------------------

def write_8949_csv(output_csv, transactions):
    columns = [
        "Description", "Date Acquired", "Date Sold",
        "Proceeds", "Cost Basis", "Adjustment Code",
        "Adjustment Amount", "Gain/Loss", "Term"
    ]

    with open(output_csv, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=columns)
        writer.writeheader()

        for t in transactions:
            writer.writerow({
                "Description": t["asset"],
                "Date Acquired": t["date_acquired"],
                "Date Sold": t["date_sold"],
                "Proceeds": f"{t['proceeds']:.2f}",
                "Cost Basis": f"{t['cost_basis']:.2f}",
                "Adjustment Code": "",
                "Adjustment Amount": "",
                "Gain/Loss": f"{t['gain_loss']:.2f}",
                "Term": t["term"],
            })

    print(f"Wrote CSV: {output_csv}")

# ------------------------------------------------------------
# 7. CLI
# ------------------------------------------------------------

def main():
    ensure_dirs()

    parser = argparse.ArgumentParser(
        description="Generate multi-page Form 8949 from a Coinbase gain/loss CSV."
    )
    parser.add_argument("--csv", dest="csv_path", default=os.path.join(INPUT_DIR, "gains.csv"),
                        help="Path to Coinbase gain/loss CSV (default: input/gains.csv)")
    parser.add_argument("--out", dest="output_pdf", default=os.path.join(OUTPUT_DIR, "filled_8949.pdf"),
                        help="Output multi-page PDF path (default: output/filled_8949.pdf)")
    parser.add_argument("--out-csv", dest="output_csv", default=os.path.join(OUTPUT_DIR, "8949_output.csv"),
                        help="Output CSV path (default: output/8949_output.csv)")
    args = parser.parse_args()

    template_path = ensure_template(TEMPLATE_PATH)

    print("Reading CSV...")
    transactions = extract_1099_da_csv(args.csv_path)
    print(f"Loaded {len(transactions)} transactions.")

    print("Classifying...")
    transactions = classify_transactions(transactions)

    print("Writing 8949 CSV...")
    write_8949_csv(args.output_csv, transactions)

    print("Generating multi-page 8949 PDF...")
    generate_multi_page_8949(template_path, args.output_pdf, transactions)

if __name__ == "__main__":
    main()