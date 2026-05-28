# # Collects all the processed data in excel format.

import os
import re
import shutil
import traceback
import pandas as pd
from dotenv import load_dotenv
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# === Validation Function ===
def validate_fields(row):
    validations = {}

    def is_text(value):
        return isinstance(value, str) and value.strip() != ""

    def is_number(value):
        return str(value).isdigit()

    def is_house_number(value):
        return isinstance(value, str) and value.strip() != ""

    def is_valid_age(value):
        try:
            return float(value) >= 15
        except (ValueError, TypeError):
            return False

    def is_valid_voterid(value):
        return bool(re.fullmatch(r'[A-Z]{3}\d{7}', str(value).strip())) if value else False

    name = row.get("Name")
    relative_name = row.get("Relative Name")

    validations["Constituency_v"] = "valid" if is_text(row.get("constituency")) else "invalid"
    validations["ACName_v"] = "valid" if is_text(row.get("AC Name")) else "invalid"
    validations["PartNumber_v"] = "valid" if is_number(row.get("Part Number")) else "invalid"
    validations["PollingStation_v"] = "valid" if is_text(row.get("Polling Station")) else "invalid"
    validations["SerialNumber_v"] = "valid" if is_number(row.get("Serial Number")) else "invalid"
    validations["VoterID_v"] = "valid" if is_valid_voterid(row.get("Voter ID")) else "invalid"

    # Name validation + same as relative name check
    if not is_text(name):
        validations["Name_v"] = "invalid"
    elif is_text(relative_name) and name.strip().lower() == relative_name.strip().lower():
        validations["Name_v"] = "invalid"
    else:
        validations["Name_v"] = "valid"

    validations["Relationship_v"] = "valid" if is_text(row.get("Relationship")) else "invalid"
    validations["RelativeName_v"] = "valid" if is_text(relative_name) else "invalid"
    validations["HouseNumber_v"] = "valid" if is_house_number(row.get("House Number")) else "invalid"
    validations["Age_v"] = "valid" if is_valid_age(row.get("Age")) else "invalid"
    validations["Gender_v"] = "valid" if is_text(row.get("Gender")) else "invalid"

    validations["All_OK"] = "Yes" if all(v == "valid" for v in validations.values()) else "No"
    return validations

def build_result_overview_sections(voter_details_rows):
    """Return two DataFrames for result_overview:
    Section 1: overall counts and rates (Metric, Value)
    Section 2: field-wise success table (Metric, total Record Count, Valid count, Invalid Count, Value)
    """
    if not voter_details_rows:
        summary_df = pd.DataFrame([
            {"Metric": "Total Records", "Value": 0},
            {"Metric": "Success Records (All_OK=Yes)", "Value": 0},
            {"Metric": "Failed Records (All_OK=No)", "Value": 0},
            {"Metric": "Success Rate (%)", "Value": 0.00},
            {"Metric": "Failure Rate (%)", "Value": 0.00},
            {"Metric": "Total/Failed Ratio (Total ÷ All_OK=No)", "Value": "N/A"},
        ])
        field_df = pd.DataFrame(columns=["Metric", "total Record Count", "Valid count", "Invalid Count", "Value"])
        return summary_df, field_df

    df = pd.DataFrame(voter_details_rows)
    total = int(len(df))

    yes_count = int((df.get("All_OK") == "Yes").sum()) if "All_OK" in df.columns else 0
    no_count  = int((df.get("All_OK") == "No").sum())  if "All_OK" in df.columns else 0

    success_rate = round((yes_count / total) * 100, 2) if total else 0.0
    failure_rate = round((no_count / total) * 100, 2) if total else 0.0
    ratio = round(total / no_count, 4) if no_count else "N/A"

    summary_df = pd.DataFrame([
        {"Metric": "Total Records", "Value": total},
        {"Metric": "Success Records (All_OK=Yes)", "Value": yes_count},
        {"Metric": "Failed Records (All_OK=No)", "Value": no_count},
        {"Metric": "Success Rate (%)", "Value": success_rate},
        {"Metric": "Failure Rate (%)", "Value": failure_rate},
        {"Metric": "Total/Failed Ratio (Total ÷ All_OK=No)", "Value": ratio},
    ])

    validation_cols = [
        "Constituency_v", "ACName_v", "PartNumber_v", "PollingStation_v", "SerialNumber_v",
        "VoterID_v", "Name_v", "Relationship_v", "RelativeName_v", "HouseNumber_v",
        "Age_v", "Gender_v"
    ]

    rows = []
    for col in validation_cols:
        if col in df.columns:
            valid_cnt = int((df[col] == "valid").sum())
            invalid_cnt = total - valid_cnt
            pct = round((valid_cnt / total) * 100, 2) if total else 0.0
            rows.append({
                "Metric": f"{col} Success (%)",
                "total Record Count": total,
                "Valid count": valid_cnt,
                "Invalid Count": invalid_cnt,
                "Value": pct
            })
        else:
            rows.append({
                "Metric": f"{col} Success (%)",
                "total Record Count": total,
                "Valid count": "N/A",
                "Invalid Count": "N/A",
                "Value": "N/A"
            })

    field_df = pd.DataFrame(rows, columns=["Metric", "total Record Count", "Valid count", "Invalid Count", "Value"])
    return summary_df, field_df

def apply_result_overview_formatting(excel_path: str):
    """Apply number formats, conditional formatting, and a bar chart to result_overview sheet.

    - Conditional formatting applies ONLY to Section 2 (field table) 'Value' cells.
    - Thresholds come from .env:
        GREEN_MIN_PCT, YELLOW_MIN_PCT, YELLOW_MAX_PCT
    """
    from openpyxl import load_workbook
    from openpyxl.styles import PatternFill, Font, Alignment
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.chart import BarChart, Reference
    from dotenv import load_dotenv
    import os

    load_dotenv()

    GREEN_MIN = float(os.getenv("GREEN_MIN_PCT", "98"))
    YELLOW_MIN = float(os.getenv("YELLOW_MIN_PCT", "95"))
    YELLOW_MAX = float(os.getenv("YELLOW_MAX_PCT", str(GREEN_MIN)))

    wb = load_workbook(excel_path)
    if "result_overview" not in wb.sheetnames:
        wb.save(excel_path)
        return

    ws = wb["result_overview"]

    # Style row 1 header (summary section)
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(1, c)
        if cell.value is None:
            continue
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # Find Section 2 header row by matching the second table headers
    section2_header_row = None
    for r in range(1, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        norm = [str(v).strip() if v is not None else "" for v in vals]
        if "total Record Count" in norm and "Valid count" in norm and "Invalid Count" in norm and "Value" in norm:
            section2_header_row = r
            break

    if not section2_header_row:
        wb.save(excel_path)
        return

    # Style Section 2 header row
    for c in range(1, ws.max_column + 1):
        cell = ws.cell(section2_header_row, c)
        if cell.value is None:
            continue
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    # Map Section 2 headers to columns
    headers2 = {}
    for c in range(1, ws.max_column + 1):
        v = ws.cell(section2_header_row, c).value
        if v is not None:
            headers2[str(v).strip()] = c

    metric_col = headers2.get("Metric", 1)
    value_col = headers2.get("Value", None)
    if not value_col:
        wb.save(excel_path)
        return

    # Format % values to 2 decimals in Section 2, and build CF range
    pct_rows = []
    for r in range(section2_header_row + 1, ws.max_row + 1):
        metric = ws.cell(r, metric_col).value
        if isinstance(metric, str) and "(%)" in metric:
            cell = ws.cell(r, value_col)
            if isinstance(cell.value, (int, float)):
                pct_rows.append(r)
                cell.number_format = "0.00"

    # Conditional formatting ONLY on Section 2 'Value' cells (no totals)
    if pct_rows:
        start_row = min(pct_rows)
        end_row = max(pct_rows)
        rng = f"{ws.cell(start_row, value_col).coordinate}:{ws.cell(end_row, value_col).coordinate}"

        fill_green = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        fill_yellow = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
        fill_red = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

        ws.conditional_formatting.add(rng, CellIsRule(operator="lessThan", formula=[str(YELLOW_MIN)], fill=fill_red))
        ws.conditional_formatting.add(rng, CellIsRule(operator="between", formula=[str(YELLOW_MIN), str(YELLOW_MAX)], fill=fill_yellow))
        ws.conditional_formatting.add(rng, CellIsRule(operator="greaterThan", formula=[str(GREEN_MIN)], fill=fill_green))

    # Bar chart for field-wise success (Section 2)
    field_rows = []
    for r in range(section2_header_row + 1, ws.max_row + 1):
        metric = ws.cell(r, metric_col).value
        val = ws.cell(r, value_col).value
        if isinstance(metric, str) and metric.endswith("_v Success (%)") and isinstance(val, (int, float)):
            field_rows.append(r)

    if field_rows:
        chart = BarChart()
        chart.type = "col"
        chart.title = "Field-wise Success (%)"
        chart.y_axis.title = "Percent"
        chart.x_axis.title = "Field"
        data = Reference(ws, min_col=value_col, min_row=min(field_rows), max_row=max(field_rows))
        cats = Reference(ws, min_col=metric_col, min_row=min(field_rows), max_row=max(field_rows))
        chart.add_data(data, titles_from_data=False)
        chart.set_categories(cats)
        chart.height = 10
        chart.width = 22
        ws.add_chart(chart, "G2")

    wb.save(excel_path)

def main():
    # Load .env variables
    load_dotenv()

    OUTPUT_FOLDER = os.getenv("OUTPUT_FOLDER")
    OUTPUT_PROCESSED_FOLDER = os.getenv("OUTPUT_PROCESSED_FOLDER")
    MERGED_FOLDER = os.getenv("MERGED_FOLDER")
    CONSTITUENCY = os.getenv("CONSTITUENCY", "default_constituency")
    HIGHLIGHT_INVALID = os.getenv("HIGHLIGHT_INVALID", "True").lower() == "true"
    MERGED_FILE_PATH = os.path.join(MERGED_FOLDER, f"{CONSTITUENCY}.xlsx")
    os.makedirs(MERGED_FOLDER, exist_ok=True)

    overview_combined = []
    voter_details_combined = []
    files_to_move = []
    processed_files = 0
    failed_files = []

    for file in os.listdir(OUTPUT_FOLDER):
        if file.endswith(".xlsx") and not file.startswith("~$"):
            file_path = os.path.join(OUTPUT_FOLDER, file)

            try:
                overview_df = pd.read_excel(file_path, sheet_name=0, engine="openpyxl")

                voter_df = pd.read_excel(file_path, sheet_name="voter_details", engine="openpyxl")

                overview_combined.append(overview_df)

                validated_rows = []
                for _, row in voter_df.iterrows():
                    row_dict = row.to_dict()
                    validations = validate_fields(row_dict)
                    full_row = {**row_dict, **validations}
                    validated_rows.append(full_row)

                voter_details_combined.extend(validated_rows)
                files_to_move.append((file_path, os.path.join(OUTPUT_PROCESSED_FOLDER, file)))
                processed_files += 1

            except Exception as e:
                print(f" Error processing: {file_path}")
                print(traceback.format_exc())
                failed_files.append(file)

    # Write Merged Excel
    if overview_combined or voter_details_combined:
        with pd.ExcelWriter(MERGED_FILE_PATH, engine='openpyxl') as writer:
            if overview_combined:
                pd.concat(overview_combined, ignore_index=True).to_excel(writer, sheet_name="overview", index=False)
            if voter_details_combined:
                pd.DataFrame(voter_details_combined).to_excel(writer, sheet_name="voter_details", index=False)
            # Result Overview (two sections)
            summary_df, field_df = build_result_overview_sections(voter_details_combined)
            summary_df.to_excel(writer, sheet_name="result_overview", index=False, startrow=0, startcol=0)
            start_row = len(summary_df) + 3
            field_df.to_excel(writer, sheet_name="result_overview", index=False, startrow=start_row, startcol=0)
            # Apply formatting + chart to result_overview
    apply_result_overview_formatting(MERGED_FILE_PATH)

# Highlight Invalid Rows
    if HIGHLIGHT_INVALID and voter_details_combined:
            wb = load_workbook(MERGED_FILE_PATH)
            ws = wb["voter_details"]
            fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
            header = [cell.value for cell in ws[1]]
            all_ok_col = header.index("All_OK") + 1

            for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
                if row[all_ok_col - 1].value == "No":
                    for cell in row:
                        cell.fill = fill

            wb.save(MERGED_FILE_PATH)

            print(f"\n Merged file created at: {MERGED_FILE_PATH}")
    else:
        print(" No data merged. Skipping merged file creation.")

    # Move processed files
    for src, dst in files_to_move:
        try:
            shutil.move(src, dst)
        except Exception as e:
            print(f" Failed to move file {src} → {dst}: {e}")

    # Summary
    print(f"\n Processed: {processed_files} file(s)")
    if failed_files:
        print(f" Failed Files ({len(failed_files)}):")
        for f in failed_files:
            print(f"   - {f}")
    else:
        print(" All files processed successfully.")


if __name__ == "__main__":
    main()
