from flask import Flask, render_template, request, send_file
import os
import re
import pdfplumber
import pandas as pd

app = Flask(__name__)

UPLOAD_FOLDER = "uploads"
OUTPUT_FOLDER = "outputs"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)


@app.route("/")
def index():
    return render_template("index.html")


def is_header_row(row):
    txt = " ".join([(c or "").strip().upper() for c in row])
    return ("TRAN DATE" in txt and "PARTICULARS" in txt) or ("VALUE DATE" in txt)


def explode_row(row):
    # Split each cell by newlines and align lengths
    cols = []
    max_len = 1

    for cell in row:
        lines = [l.strip() for l in (cell or "").split("\n") if l.strip()]
        if not lines:
            lines = [""]
        cols.append(lines)
        max_len = max(max_len, len(lines))

    # Pad columns to same length
    for i in range(len(cols)):
        if len(cols[i]) < max_len:
            cols[i] = cols[i] + [""] * (max_len - len(cols[i]))

    # Build exploded rows
    out_rows = []
    for i in range(max_len):
        out_rows.append([cols[c][i] for c in range(len(cols))])

    return out_rows


def is_valid_date(val):
    if not isinstance(val, str):
        return False
    val = val.strip()
    # Match: 01 Aug 2024, 02 Jun 2025
    return bool(re.match(r"^\d{2}\s[A-Za-z]{3}\s\d{4}$", val))


@app.route("/convert", methods=["POST"])
def convert():
    file = request.files.get("pdf")
    if not file or file.filename == "":
        return render_template("index.html", error="Please choose a PDF file.")

    pdf_path = os.path.join(UPLOAD_FOLDER, file.filename)
    file.save(pdf_path)

    all_rows = []

    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            tables = page.extract_tables({
                "vertical_strategy": "lines",
                "horizontal_strategy": "lines",
                "intersection_tolerance": 5,
                "snap_tolerance": 3,
                "join_tolerance": 3,
                "edge_min_length": 3
            })

            for table in tables or []:
                for row in table:
                    if not row or not any((c or "").strip() for c in row):
                        continue

                    if is_header_row(row):
                        continue

                    for r in explode_row(row):
                        if any((c or "").strip() for c in r):
                            all_rows.append(r)

    if not all_rows:
        return render_template("index.html", error="No transactions extracted. Please upload a text-selectable ENBD PDF.")

    df = pd.DataFrame(all_rows)

    # ENBD expected: TRAN DATE | VALUE DATE | CHQ/Ref No | PARTICULARS | DEBIT | CREDIT | BALANCE
    if df.shape[1] >= 7:
        df = df.iloc[:, :7]
        df.columns = ["Tran Date", "Value Date", "Ref No", "Transaction Description", "Debit", "Credit", "Balance"]
    else:
        return render_template("index.html", error=f"Unexpected columns detected: {df.shape[1]} (expected 7).")

    # Create final template output
    out = pd.DataFrame()
    out["Date"] = df["Tran Date"]
    out["Transaction Description"] = df["Transaction Description"]
    out["Debit"] = df["Debit"]
    out["Credit"] = df["Credit"]
    out["Balance"] = df["Balance"]
    out["VAT Amount"] = ""
    out["Ledger / Category"] = ""
    out["Remarks"] = ""

    # ✅ Keep only rows where Date is valid
    out = out[out["Date"].apply(is_valid_date)].copy()

    output_path = os.path.join(OUTPUT_FOLDER, "reco_output.xlsx")
    out.to_excel(output_path, index=False)

    return send_file(output_path, as_attachment=True, download_name="reco_output.xlsx")


if __name__ == "__main__":
    import os
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))


