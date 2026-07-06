import os
import re
import pdfplumber
import pandas as pd
import tabula

# ---------------- CONFIGURATION ---------------- #

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

INPUT_DIR = os.path.join(BASE_DIR, "Input_PDFs")
OUTPUT_DIR = os.path.join(BASE_DIR, "Output")

os.makedirs(OUTPUT_DIR, exist_ok=True)

OUTPUT_FILE = os.path.join(OUTPUT_DIR, "Combined_PDF_Data.xlsx")

# ------------------------------------------------ #


def extract_text(pdf_path):
    """Extract complete text from PDF"""
    text = ""

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            page_text = page.extract_text()
            if page_text:
                text += page_text + "\n"

    return text


def find_value(pattern, text):
    """Return first regex match"""
    match = re.search(pattern, text, re.IGNORECASE)

    if match:
        return match.group(1).strip()

    return ""


def extract_invoice_details(text):

    details = {}

    # Invoice Number
    details["Invoice No"] = find_value(
        r"Invoice\s*No\.?\s*([A-Za-z0-9\/\-]+)",
        text,
    )

    # Invoice Date
    details["Date"] = find_value(
        r"DATE[-:]?\s*([0-9\/\-]+)",
        text,
    )

    # Party Name
    party = ""

    if "Invoice" in text:
        after_invoice = text.split("Invoice")[1]

        lines = after_invoice.split("\n")

        if len(lines) >= 2:
            party = lines[1].strip()

    details["Party Name"] = party

    return details
def extract_table_data(pdf_path):
    """Extract AWB table using Tabula"""

    try:
        tables = tabula.read_pdf(
            pdf_path,
            pages="all",
            stream=True,
            multiple_tables=True
        )

        if not tables:
            return []

        df = pd.concat(tables, ignore_index=True)

        # Remove empty rows
        df = df.dropna(how="all")

        records = []

        for _, row in df.iterrows():

            row = row.fillna("")

            values = [str(x).strip() for x in row.tolist()]

            # Find AWB Number
            awb = ""
            for item in values:
                if re.match(r"\d{3}-\d{8}", item):
                    awb = item
                    break

            if awb == "":
                continue

            record = {
                "AWB No": awb,
                "HSN No": "",
                "Sector": "",
                "PKG": "",
                "Weight": "",
                "Amount": ""
            }

            for item in values:

                # HSN
                if re.fullmatch(r"\d{4}", item):
                    record["HSN No"] = item

                # Sector
                elif re.fullmatch(r"[A-Z]{3}-[A-Z]{3}", item):
                    record["Sector"] = item

                # Package
                elif item.isdigit():

                    num = int(item)

                    if num <= 50:
                        if record["PKG"] == "":
                            record["PKG"] = item
                        elif record["Weight"] == "":
                            record["Weight"] = item

                # Amount
                elif re.fullmatch(r"\d+\.\d{2}", item):
                    if float(item) > 1000:
                        record["Amount"] = item

            records.append(record)

        return records

    except Exception as e:
        print(e)
        return []
        # -------------------- MAIN PROGRAM -------------------- #

all_rows = []

for filename in os.listdir(INPUT_DIR):

    if not filename.lower().endswith(".pdf"):
        continue

    pdf_path = os.path.join(INPUT_DIR, filename)

    print(f"Processing : {filename}")

    # Extract complete text
    text = extract_text(pdf_path)

    # Extract invoice details
    details = extract_invoice_details(text)

    # Extract Sub Total
    subtotal = find_value(
        r"DELIVERY CHARGES\s*([0-9]+\.[0-9]{2})",
        text,
    )

    # CGST
    cgst = find_value(
        r"ADD\s*:\s*9\s*%\s*CGST.*?([0-9]+\.[0-9]{2})",
        text,
    )

    # SGST
    sgst = find_value(
        r"ADD\s*:\s*9\s*%\s*SGST.*?([0-9]+\.[0-9]{2})",
        text,
    )

    # Grand Total (last amount in invoice)
    amounts = re.findall(r"\d+\.\d{2}", text)
    total = amounts[-1] if amounts else ""

    # Extract AWB Table
    table_rows = extract_table_data(pdf_path)

    for row in table_rows:

        row["Invoice No"] = details["Invoice No"]
        row["Date"] = details["Date"]
        row["Party Name"] = details["Party Name"]

        row["Sub Total"] = subtotal
        row["CGST"] = cgst
        row["SGST"] = sgst
        row["Total"] = total

        row["Source File"] = filename

        all_rows.append(row)

# Export Excel
if all_rows:

    final_df = pd.DataFrame(all_rows)

    final_df = final_df[
        [
            "Invoice No",
            "Date",
            "AWB No",
            "HSN No",
            "Sector",
            "PKG",
            "Weight",
            "Amount",
            "Sub Total",
            "CGST",
            "SGST",
            "Total",
            "Party Name",
            "Source File",
        ]
    ]

    final_df.to_excel(OUTPUT_FILE, index=False)

    print("\n========================================")
    print("SUCCESS")
    print(f"Rows Extracted : {len(final_df)}")
    print(f"Excel Saved : {OUTPUT_FILE}")
    print("========================================")

else:

    print("No data extracted.")