import os
import re
import pdfplumber
import pandas as pd

# ==========================
# CONFIGURATION
# ==========================

BASE_DIR = os.path.dirname(os.path.abspath(__file__))

INPUT_DIR = os.path.join(BASE_DIR, "Input_PDFs")
OUTPUT_DIR = os.path.join(BASE_DIR, "Output")

os.makedirs(OUTPUT_DIR, exist_ok=True)

OUTPUT_FILE = os.path.join(
    OUTPUT_DIR,
    "Combined_PDF_Data.xlsx"
)

# ==========================
# HELPER FUNCTIONS
# ==========================

def get_text(pdf_path):
    """
    Read complete PDF text
    """

    text = ""

    with pdfplumber.open(pdf_path) as pdf:

        for page in pdf.pages:

            page_text = page.extract_text()

            if page_text:
                text += page_text + "\n"

    return text


def find(pattern, text):

    m = re.search(pattern, text, re.IGNORECASE | re.DOTALL)

    if m:
        return m.group(1).strip()

    return ""


# ==========================
# EXTRACT HEADER DETAILS
# ==========================

def extract_header(text):

    data = {}

    # Invoice Number
    data["Invoice No"] = find(
        r"Invoice\s*No\.?\s*([A-Za-z0-9\/-]+)",
        text
    )

    # Date
    data["Date"] = find(
        r"DATE[-:]?\s*([0-9/]+)",
        text
    )

    # Party Name
    party = ""

    lines = text.split("\n")

    for i, line in enumerate(lines):

        if line.strip() == "TO,":

            if i + 1 < len(lines):
                party = lines[i + 1].strip()

            break

    data["Party Name"] = party

    return data

# ==========================
# EXTRACT GST VALUES
# ==========================

def extract_amounts(text):

    values = re.findall(r"\d+\.\d{2}", text)

    delivery = ""
    subtotal = ""
    cgst = ""
    sgst = ""
    total = ""

    if len(values) >= 5:

        delivery = values[-5]
        subtotal = values[-4]
        cgst = values[-3]
        sgst = values[-2]
        total = values[-1]

    return {

        "Delivery": delivery,
        "Sub Total": subtotal,
        "CGST": cgst,
        "SGST": sgst,
        "Total": total

    }
    # ==========================
# EXTRACT AWB TABLE
# ==========================

def extract_awb_details(text):

    rows = []

    lines = text.split("\n")

    for line in lines:

        line = line.strip()

        # Example:
        # 1 02/04/2026 098-03154841 9965 BOM-CCU 3 15 3950.00

        match = re.search(
            r"^\d+\s+"
            r"(\d{2}/\d{2}/\d{4})\s+"
            r"(\d{3}-\d{8})\s+"
            r"(\d{4})\s+"
            r"([A-Z]{3}-[A-Z]{3})\s+"
            r"(\d+)\s+"
            r"(\d+)\s+"
            r"(\d+\.\d{2})",
            line
        )

        if match:

            rows.append({

                "Date": match.group(1),

                "AWB No": match.group(2),

                "HSN No": match.group(3),

                "Sector": match.group(4),

                "PKG": match.group(5),

                "Weight": match.group(6),

                "Amount": match.group(7)

            })

    return rows
    # ==========================
# MAIN PROGRAM
# ==========================

all_records = []

for filename in os.listdir(INPUT_DIR):

    if not filename.lower().endswith(".pdf"):
        continue

    print(f"Processing : {filename}")

    pdf_path = os.path.join(INPUT_DIR, filename)

    # Read PDF text
    text = get_text(pdf_path)

    # Header Details
    header = extract_header(text)

    # GST Details
    amounts = extract_amounts(text)

    # AWB Details
    awb_rows = extract_awb_details(text)

    for row in awb_rows:

        record = {

            "Invoice No": header["Invoice No"],
            "Date": row["Date"],
            "AWB No": row["AWB No"],
            "HSN No": row["HSN No"],
            "Sector": row["Sector"],
            "PKG": row["PKG"],
            "Weight": row["Weight"],
            "Amount": row["Amount"],

            "Delivery Charges": amounts["Delivery"],
            "Sub Total": amounts["Sub Total"],
            "CGST": amounts["CGST"],
            "SGST": amounts["SGST"],
            "Total": amounts["Total"],

            "Party Name": header["Party Name"],


        }

        all_records.append(record)

# ==========================
# EXPORT EXCEL
# ==========================

if len(all_records) == 0:

    print("No records found.")

else:

    df = pd.DataFrame(all_records)

    column_order = [

        "Invoice No",
        "Date",
        "AWB No",
        "HSN No",
        "Sector",
        "PKG",
        "Weight",
        "Amount",
        "Delivery Charges",
        "Sub Total",
        "CGST",
        "SGST",
        "Total",
        "Party Name",

    ]

    df = df[column_order]

    df.to_excel(
        OUTPUT_FILE,
        index=False
    )

    print()
    print("=" * 50)
    print("SUCCESS")
    print("=" * 50)
    print(f"Total Records : {len(df)}")
    print(f"Excel Saved : {OUTPUT_FILE}")
    print("=" * 50)