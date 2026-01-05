import pdfplumber
import pandas as pd
import re
from datetime import datetime
import io

amount_re = re.compile(r"\d[\d,]*\.\d{2}")
date_line_start = re.compile(r"^\d{2}\s+[A-Za-z]{3}\s+\d{4}\s+\d{2}\s+[A-Za-z]{3}\s+\d{4}\s+")

CREDIT_KEYWORDS = [
    "CREDIT", "SALARY", "INWARD", "RECEIVED",
    "REVERSAL", "INTEREST", "REFUND", "TRANSFER IN"
]

DEBIT_KEYWORDS = [
    "DEBIT", "WITHDRAWAL", "CHARGE", "CHARGES",
    "FEE", "OUTGOING", "PAYMENT", "TRANSFER OUT", "CASH"
]

def to_number(s: str) -> float:
    return float(s.replace(",", "").strip())

def to_ddmmyyyy(d: str) -> str:
    return datetime.strptime(d, "%d %b %Y").strftime("%d/%m/%Y")

def enbd_pdf_to_excel_bytes(pdf_path: str) -> io.BytesIO:
    """
    Parse ENBD text-based PDF and return an in-memory Excel file (BytesIO).
    """
    rows = []

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            text = page.extract_text()
            if not text:
                continue

            for line in text.split("\n"):
                line = line.strip()
                if not line or not date_line_start.match(line):
                    continue

                parts = line.split()
                if len(parts) < 10:
                    continue

                tran_date_raw = " ".join(parts[0:3])

                amounts = amount_re.findall(line)
                if len(amounts) < 2:
                    continue

                balance = to_number(amounts[-1])
                debit = ""
                credit = ""

                if len(amounts) >= 3:
                    debit_val = to_number(amounts[-3])
                    credit_val = to_number(amounts[-2])
                    debit = "" if abs(debit_val) < 1e-9 else debit_val
                    credit = "" if abs(credit_val) < 1e-9 else credit_val
                else:
                    amt = to_number(amounts[-2])
                    line_upper = line.upper()
                    if any(k in line_upper for k in CREDIT_KEYWORDS):
                        credit = amt
                    elif any(k in line_upper for k in DEBIT_KEYWORDS):
                        debit = amt
                    else:
                        debit = amt

                # Description: after ref token (index 6) onwards, then remove trailing amount+balance text
                desc_start = " ".join(parts[7:])
                desc = desc_start
                desc = re.sub(r"\s+" + re.escape(amounts[-1]) + r"\s*$", "", desc)  # drop balance
                desc = re.sub(r"\s+" + re.escape(amounts[-2]) + r"\s*$", "", desc)  # drop amount/credit
                if len(amounts) >= 3:
                    desc = re.sub(r"\s+" + re.escape(amounts[-3]) + r"\s*$", "", desc)  # drop debit
                desc = desc.strip()

                rows.append([
                    to_ddmmyyyy(tran_date_raw),
                    desc,
                    debit,
                    credit,
                    balance,
                    "",
                    "",
                    ""
                ])

    df = pd.DataFrame(rows, columns=[
        "Date",
        "Transaction Description",
        "Debit",
        "Credit",
        "Balance",
        "VAT Amount",
        "Ledger / Category",
        "Remarks"
    ])

    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Transactions")
    output.seek(0)
    return output
