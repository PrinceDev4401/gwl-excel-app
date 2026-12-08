from flask import Flask, render_template, request, send_file
import pandas as pd
import re
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment
import os

app = Flask(__name__)
UPLOAD_FOLDER = "uploads"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

# ===================== PHONE CLEANER =====================
def clean_phone_number(phone):
    if pd.isna(phone):
        return ""
    phone = str(phone).strip()
    if phone.endswith(".0"):
        phone = phone[:-2]
    phone = re.sub(r"[()\s-]", "", phone)
    if phone.startswith("+233"):
        phone = "0" + phone[4:]
    elif phone.startswith("233"):
        phone = "0" + phone[3:]
    if len(phone) == 9 and not phone.startswith("0"):
        phone = "0" + phone
    if not re.fullmatch(r"0\d{9}", phone):
        return ""
    return phone

# ===================== ROUTES =====================
@app.route("/", methods=["GET", "POST"])
def index():
    if request.method == "POST":
        if "file" not in request.files:
            return "No file uploaded", 400
        file = request.files["file"]
        if file.filename == "":
            return "No selected file", 400

        # Save uploaded file
        filepath = os.path.join(UPLOAD_FOLDER, file.filename)
        file.save(filepath)

        # Process Excel
        df = pd.read_excel(filepath, dtype=str)
        df.columns = df.columns.str.strip()

        # Auto-detect total column
        subtotal_column = None
        for col in df.columns:
            if "total" in col.lower():
                subtotal_column = col
                break
        if not subtotal_column:
            return "No total/subtotal column found.", 400

        # Clean data
        df["Total Clean"] = pd.to_numeric(df[subtotal_column], errors="coerce").round()
        df["Full Name"] = (
            df.get("First Name (Billing)", "").astype(str).str.strip() + " "
            + df.get("Last Name (Billing)", "").astype(str).str.strip()
        ).str.title()
        df["Phone Clean"] = df.get("Phone (Billing)", "").apply(clean_phone_number)

        # Automatic repeat logic
        output_rows = []
        for _, row in df.iterrows():
            if pd.isna(row["Total Clean"]):
                continue
            total_value = int(row["Total Clean"])
            repeats = total_value // 38
            if repeats <= 0:
                continue
            for _ in range(repeats):
                output_rows.append([
                    row["Full Name"],
                    row["Phone Clean"],
                    str(row.get("Email (Billing)", "")).strip(),
                    1
                ])

        # Create dataframe
        result_df = pd.DataFrame(output_rows, columns=["Full Name", "Phone", "Email", "Quantity"])

        # Save to Excel
        output_file = os.path.join(UPLOAD_FOLDER, "GLOWLINK_Repeated_Names.xlsx")
        result_df.to_excel(output_file, index=False)

        # Format Excel
        wb = load_workbook(output_file)
        ws = wb.active
        ws.column_dimensions["A"].width = 30
        ws.column_dimensions["B"].width = 18
        ws.column_dimensions["C"].width = 35
        ws.column_dimensions["D"].width = 10

        for cell in ws[1]:
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="left")
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(vertical="center")
        wb.save(output_file)

        return send_file(output_file, as_attachment=True)

    return render_template("index.html")
if __name__ == "__main__":
    app.run(host="0.0.0.0", port=10000)
