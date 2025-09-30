import tempfile, shutil, base64, io
import pandas as pd
from openpyxl import load_workbook

def fill_missing_values_keep_format(input_file, output_file):
    wb = load_workbook(input_file)
    sheetnames = wb.sheetnames
    dataframes = {name: pd.read_excel(input_file, sheet_name=name) for name in sheetnames}
    base_df = dataframes[sheetnames[0]]

    # Build lookup for all columns
    lookup_dicts = {}
    for col in base_df.columns:
        lookup_dicts[col] = {}
        for _, row in base_df.iterrows():
            key_value = str(row[col]).strip() if pd.notna(row[col]) else None
            if key_value:
                lookup_dicts[col][key_value] = row.to_dict()

    # Update all other sheets
    for sheet_index, sheet_name in enumerate(sheetnames[1:], start=1):
        df = dataframes[sheet_name]
        ws = wb.worksheets[sheet_index]
        common_cols = list(set(base_df.columns).intersection(set(df.columns)))
        if not common_cols:
            continue
        headers = [cell.value for cell in ws[1]]
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            row_dict = {headers[i]: row[i].value for i in range(len(headers))}
            matched_row = None
            for col_name in common_cols:
                key_value = str(row_dict.get(col_name)).strip() if row_dict.get(col_name) else None
                if key_value and key_value in lookup_dicts[col_name]:
                    matched_row = lookup_dicts[col_name][key_value]
                    break
            if matched_row:
                for col_name in common_cols:
                    if col_name in headers:
                        col_idx = headers.index(col_name) + 1
                        cell = row[col_idx - 1]
                        if cell.value in (None, "", "nan"):
                            cell.value = matched_row.get(col_name)

    wb.save(output_file)

def handler(event, context):
    try:
        # Decode file
        body = event["body"]
        if event.get("isBase64Encoded"):
            body = base64.b64decode(body)
        else:
            body = body.encode()

        # Save uploaded file temporarily
        with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp_input:
            tmp_input.write(body)
            tmp_input_path = tmp_input.name

        tmp_output_path = tmp_input_path.replace(".xlsx", "_filled.xlsx")
        fill_missing_values_keep_format(tmp_input_path, tmp_output_path)

        # Read processed file as binary
        with open(tmp_output_path, "rb") as f:
            file_bytes = f.read()

        # Return binary Excel file
        return {
            "statusCode": 200,
            "headers": {
                "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                "Content-Disposition": "attachment; filename=processed.xlsx"
            },
            "isBase64Encoded": True,
            "body": base64.b64encode(file_bytes).decode("utf-8")
        }

    except Exception as e:
        return {
            "statusCode": 500,
            "body": f"Error: {str(e)}"
        }
