        df.columns = df.columns.astype(str).str.strip()

        # Accept common names used by different GLOWLINK sales exports.
        amount_column = find_column(
            df,
            [
                "Total",
                "Subtotal",
                "Grand Total",
                "Total Sales",
                "Amount",
                "Sales Amount",
                "Net Amount",
                "Order Total",
            ],
        )

        if amount_column is None:
            available_columns = ", ".join(df.columns)
            return (
                "No sales amount column found. Expected a heading such as "
                "'Total', 'Subtotal' or 'Amount'. "
                f"Columns found: {available_columns}"
            ), 400

        # Read customer details using either the old or new Excel headings.
        first_names = get_column_data(
            df, ["First Name (Billing)", "First Name", "Billing First Name"]
        )
        last_names = get_column_data(
            df, ["Last Name (Billing)", "Last Name", "Billing Last Name"]
        )
        emails = get_column_data(
            df, ["Email (Billing)", "Email", "Billing Email"]
        )
        phones = get_column_data(
            df, ["Phone (Billing)", "Phone", "Billing Phone"]
        )

        df["Total Clean"] = pd.to_numeric(
            df[amount_column].astype(str).str.replace(",", "", regex=False),
            errors="coerce",
        ).round()

        df["Full Name"] = (
            first_names + " " + last_names
        ).str.strip().str.title()

        df["Phone Clean"] = phones.apply(clean_phone_number)

        # Each GH₵38 represents one repeat entry.
        output_rows = []

        for index, row in df.iterrows():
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
                    emails.loc[index],
                    1,
                ])

        result_df = pd.DataFrame(
            output_rows,
            columns=["Full Name", "Phone", "Email", "Quantity"],
        )

        output_file = os.path.join(
            UPLOAD_FOLDER, "GLOWLINK_Repeated_Names.xlsx"
        )
        result_df.to_excel(output_file, index=False)

        # Format the generated Excel file.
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
