
        # Use a unique filename so simultaneous uploads do not overwrite each other.
        filepath = os.path.join(UPLOAD_FOLDER, f"{uuid.uuid4().hex}_{filename}")
        uploaded_file.save(filepath)

        try:
            df = read_sales_excel(filepath)
        except Exception as error:
            app.logger.exception("Excel file could not be read")
            return f"We could not read this Excel file. Please check that it is a valid workbook. Details: {error}", 400

        if df.empty:
            return "The Excel worksheet contains no sales records.", 400

        amount_column = find_column(
            df,
            ["Amount", "Total", "Subtotal", "Grand Total", "Total Sales",
             "Sales Amount", "Net Amount", "Order Total", "Total Amount"],
        )

        if amount_column is None:
            headings = ", ".join(str(column) for column in df.columns)
            return (
                "We could not identify the sales amount column. "
                f"Headings found in your file: {headings}"
            ), 400

        first_names = get_text_column(
            df, ["First Name (Billing)", "First Name", "Billing First Name"]
        )
        last_names = get_text_column(
            df, ["Last Name (Billing)", "Last Name", "Billing Last Name"]
        )
        emails = get_text_column(
            df, ["Email (Billing)", "Email", "Billing Email"]
        )
        phones = get_text_column(
            df, ["Phone (Billing)", "Phone", "Billing Phone"]
        )

        # Convert sales amounts such as 1,520 or GH₵152 to numbers.
        amount_values = (
            df[amount_column]
            .fillna("")
            .astype(str)
            .str.replace(",", "", regex=False)
            .str.replace(r"[^0-9.\-]", "", regex=True)
        )
        total_clean = pd.to_numeric(amount_values, errors="coerce").round()

        full_names = (first_names + " " + last_names).str.replace(r"\s+", " ", regex=True).str.strip().str.title()
        clean_phones = phones.apply(clean_phone_number)

        # Preserve the existing GLOWLINK rule: every GH₵38 gives one entry.
        output_rows = []
        for index in df.index:
            amount = total_clean.loc[index]
            if pd.isna(amount) or amount <= 0:
                continue

            repeats = int(amount) // 38
            for _ in range(repeats):
                output_rows.append([
                    full_names.loc[index],
                    clean_phones.loc[index],
                    emails.loc[index],
                    1,
                ])

        result_df = pd.DataFrame(
            output_rows,
            columns=["Full Name", "Phone", "Email", "Quantity"],
        )

        output_file = os.path.join(UPLOAD_FOLDER, f"GLOWLINK_Repeated_Names_{uuid.uuid4().hex}.xlsx")
        try:
            result_df.to_excel(output_file, index=False)
            workbook = load_workbook(output_file)
            worksheet = workbook.active

            worksheet.column_dimensions["A"].width = 30
            worksheet.column_dimensions["B"].width = 18
            worksheet.column_dimensions["C"].width = 35
            worksheet.column_dimensions["D"].width = 12

            for cell in worksheet[1]:
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal="left")

            for row in worksheet.iter_rows(min_row=2):
                for cell in row:
                    cell.alignment = Alignment(vertical="center")

            workbook.save(output_file)
        except Exception as error:
            app.logger.exception("Could not create output workbook")
            return f"The sales data was read, but the result file could not be created: {error}", 500

        return send_file(
            output_file,
            as_attachment=True,
            download_name="GLOWLINK_Repeated_Names.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    return render_template("index.html")


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 10000))
    app.run(host="0.0.0.0", port=port)
