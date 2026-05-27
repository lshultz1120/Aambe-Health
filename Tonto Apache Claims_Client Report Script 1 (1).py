
import os
import re
import pandas as pd
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
 
folder_path = r"C:\Users\lshultz\OneDrive - A-S Medication Solutions\Desktop\Aambe Health"
report_month = 4
report_year = 2026
report_month_text = str(report_month).zfill(2)
main_output_file = os.path.join(
    folder_path,
    f"{report_month_text}.{report_year}  Tonto Apache Claims_Client Report.xlsx"
)
error_output_file = os.path.join(
    folder_path,
    "Error Handle Check.xlsx"
)
claim_details_columns = [
    "Rx #","Date","Last Name","First Name","Address","City","State","Zip","Phone","DOB","Sex","NDC","Ref NDC","Drug","Form","Lot","Exp","AWP","Quantity","Days","Units","ICD9/10","Drug Cost","Patient Pays","Net Cost","OrderId","GroupName"
]
def clean_money(value):
    if pd.isna(value):
        return pd.NA
    value = str(value).strip()
    value = value.replace("$", "")
    value = value.replace(",", "")
    value = value.replace("(", "-")
    value = value.replace(")", "")
    if value == "":
        return pd.NA
    return pd.to_numeric(value, errors="coerce")
def clean_number(value):
    if pd.isna(value):
        return pd.NA
    value = str(value).strip()
    value = value.replace(",", "")
    if value == "":
        return pd.NA
    return pd.to_numeric(value, errors="coerce")
def clean_ndc(value):
    if pd.isna(value):
        return ""
    value = str(value).strip()
    if value.endswith(".0"):
        value = value[:-2]
    value = re.sub(r"[^0-9]", "", value)
    if value == "":
        return ""
    return value.zfill(11)
def clean_sa141_ndc(value):
    if pd.isna(value):
        return ""
    value = str(value).strip()
    if value.endswith(".0"):
        value = value[:-2]
    value = re.sub(r"[^0-9]", "", value)
    if value == "":
        return ""
    if len(value) == 10:
        value = value + "0"
    return value.zfill(11)
def parse_date_series(series):
    return pd.to_datetime(series, errors="coerce", dayfirst=False)
def find_file_contains(folder, text, extension=".csv"):
    matches = [
        file for file in os.listdir(folder)
        if text.lower() in file.lower()
        and file.lower().endswith(extension.lower())
        and not file.startswith("~$")
    ]
    if len(matches) == 0:
        raise FileNotFoundError(f"No {extension} file found containing '{text}' in: {folder}")
    if len(matches) > 1:
        raise ValueError(f"More than one {extension} file found containing '{text}':\n" + "\n".join(matches))
    return os.path.join(folder, matches[0])
def find_raw_claims_file(folder):
    csv_files = [
        file for file in os.listdir(folder)
        if file.lower().endswith(".csv")
        and "sa 141" not in file.lower()
        and "sa141" not in file.lower()
        and "wa173" not in file.lower()
        and "wa 173" not in file.lower()
        and not file.startswith("~$")
    ]
    if len(csv_files) == 0:
        raise FileNotFoundError("No Raw Claims CSV File Found.")
    if len(csv_files) > 1:
        raise ValueError(
            "More Than One Possible Raw Claims CSV was Found. "
            "Please Leave Only One Raw Claims CSV in the Folder.\n\n"
            + "\n".join(csv_files))
    return os.path.join(folder, csv_files[0])
def read_wa173_file(file_path):
    expected_headers = ["Comp","Cust","Ship To","Invoice","ShipDate","CombinedWith","BO","Ship Cost","Freight","S&H Charge","Ship Via","Refrig. Flag","CSR Name","Scripts #"]
    try:
        with open(file_path, "r", encoding="utf-8-sig", errors="ignore") as f:
            lines = f.readlines()
        header_row_index = None
        for i, line in enumerate(lines):
            cleaned_line = line.strip()
            split_line = re.split(r"\t|,", cleaned_line)
            split_line = [x.strip() for x in split_line]
            if split_line[:len(expected_headers)] == expected_headers:
                header_row_index = i
                break
        if header_row_index is None:
            raise ValueError(
                "Could Not Find WA173 Header Row. "
                "Expected Header Row Starting With: Comp, Cust, Ship To, Invoice, ShipDate.")
        print(f"WA173 Header Row Found on Line: {header_row_index + 1}")
        return pd.read_csv(
            file_path,
            dtype=str,
            skiprows=header_row_index,
            sep=None,
            engine="python",
            encoding="utf-8-sig")
    except pd.errors.EmptyDataError:
        print("WA173 File is Blank or Has No Rows After Header Row. Continuing Without Freight Rows.")
        return pd.DataFrame(columns=expected_headers)
def auto_fit_columns(ws):
    for column_cells in ws.columns:
        max_length = 0
        col_letter = get_column_letter(column_cells[0].column)
        for cell in column_cells:
            try:
                value_length = len(str(cell.value)) if cell.value is not None else 0
                max_length = max(max_length, value_length)
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = min(max_length + 2, 35)
def format_header_row(ws, row_num, max_col):
    header_fill = PatternFill(start_color="001A40", end_color="001A40", fill_type="solid")
    white_font = Font(color="FFFFFF", bold=True, size=14)
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"))
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row_num, column=col)
        cell.fill = header_fill
        cell.font = white_font
        cell.border = thin_border
        cell.alignment = Alignment(horizontal="center")
def format_currency_columns(ws, columns):
    for col in columns:
        for row in range(2, ws.max_row + 1):
            ws.cell(row=row, column=col).number_format = '$#,##0.00'
raw_claims_file = find_raw_claims_file(folder_path)
sa141_file = find_file_contains(folder_path, "SA 141", ".csv")
wa173_file = find_file_contains(folder_path, "WA173", ".csv")
print(f"Raw claims file found: {raw_claims_file}")
print(f"SA 141 file found: {sa141_file}")
print(f"WA173 file found: {wa173_file}")
print("Loading raw claims file...")
claims_df = pd.read_csv(raw_claims_file, dtype=str)
print("Loading SA 141 file...")
sa141_df = pd.read_csv(sa141_file, dtype=str)
print("Loading WA173 file...")
wa173_df = read_wa173_file(wa173_file)
print(f"Raw claims rows loaded: {len(claims_df):,}")
print(f"SA 141 rows loaded: {len(sa141_df):,}")
print(f"WA173 rows loaded: {len(wa173_df):,}")
required_claim_columns = [
    "Rx #","Date","Last Name","First Name","Address","City","State","Zip","Phone","DOB","Sex","NDC","Ref NDC","Drug","Form","Lot","Exp","AWP","Quantity","Days","Units","ICD9/10","Cost","Price","OrderId","GroupName"
]
missing_claim_columns = [col for col in required_claim_columns if col not in claims_df.columns]
if missing_claim_columns:
    raise ValueError(
        "The Following Required Columns are Missing from the Raw Claims File:\n"
        + "\n".join(missing_claim_columns))
required_sa141_columns = [
    "NDC#","UnitPrice","Invoice_Date","Part#","Qty"
]
missing_sa141_columns = [col for col in required_sa141_columns if col not in sa141_df.columns]
if missing_sa141_columns:
    raise ValueError(
        "The Following Required Columns are Missing from the SA 141 file:\n"
        + "\n".join(missing_sa141_columns))
required_wa173_columns = [
    "Invoice","ShipDate","Freight"
]
missing_wa173_columns = [col for col in required_wa173_columns if col not in wa173_df.columns]
if missing_wa173_columns:
    raise ValueError(
        "The Following Required Columns are Missing from the WA173 File:\n"
        + "\n".join(missing_wa173_columns))
claims_df["Original Cost"] = claims_df["Cost"]
claims_df["Original Price"] = claims_df["Price"]
claims_df["Cost"] = claims_df["Cost"].apply(clean_money)
claims_df["Price"] = claims_df["Price"].apply(clean_money)
claims_df["NDC Clean"] = claims_df["NDC"].apply(clean_ndc)
original_blank_cost_mask = claims_df["Cost"].isna()
non_company_blank_cost_mask = original_blank_cost_mask & ~claims_df["NDC Clean"].fillna("").str.startswith("50090")
removed_non_company_blank_cost_rows = claims_df.loc[non_company_blank_cost_mask].copy()
claims_df = claims_df.loc[~non_company_blank_cost_mask].copy()
original_blank_cost_mask = claims_df["Cost"].isna()
print("Backfilling Missing Claim Cost Values from SA 141 UnitPrice...")
sa141_df["NDC Clean"] = sa141_df["NDC#"].apply(clean_sa141_ndc)
sa141_df["UnitPrice Clean"] = sa141_df["UnitPrice"].apply(clean_money)
sa141_cost_lookup = (
    sa141_df
    .dropna(subset=["UnitPrice Clean"])
    .drop_duplicates(subset=["NDC Clean"], keep="first")
    .set_index("NDC Clean")["UnitPrice Clean"])
claims_df.loc[original_blank_cost_mask, "Cost"] = (
    claims_df.loc[original_blank_cost_mask, "NDC Clean"]
    .map(sa141_cost_lookup))
backfilled_cost_mask = original_blank_cost_mask & claims_df["Cost"].notna()
missing_cost_mask = original_blank_cost_mask & claims_df["Cost"].isna()
cost_backfill_rows = claims_df.loc[backfilled_cost_mask].copy()
missing_cost_rows = claims_df.loc[missing_cost_mask].copy()
print(f"Rows with Blank Cost Before SA 141 Lookup: {original_blank_cost_mask.sum():,}")
print(f"Rows where Cost was Backfilled from SA 141: {backfilled_cost_mask.sum():,}")
print(f"Rows where Cost Could not be Found: {missing_cost_mask.sum():,}")
if missing_cost_mask.any():
    claims_df = claims_df.loc[~missing_cost_mask].copy()
print("Applying TRIBAL Price rule...")
tribal_mask = claims_df["GroupName"].fillna("").str.contains("TRIBAL", case=False, na=False)
price_non_zero_mask = claims_df["Price"].fillna(0) != 0
tribal_changed_mask = tribal_mask & price_non_zero_mask
tribal_price_changes = claims_df.loc[tribal_changed_mask].copy()
tribal_price_changes["Updated Price"] = 0.00
claims_df.loc[tribal_mask, "Price"] = 0.00
print(f"Rows where TRIBAL Price was changed to 0.00: {tribal_changed_mask.sum():,}")
print("Adding $0.50 to Drug Cost...")
claims_df["Drug Cost"] = claims_df["Cost"] + 0.50
print("Calculating Patient Pays and Net Cost...")
claims_df["Patient Pays"] = claims_df["Price"]
claims_df["Net Cost"] = claims_df["Drug Cost"] - claims_df["Patient Pays"]
claim_details_df = claims_df.copy()
claim_details_df = claim_details_df.rename(columns={
    "Cost": "Original Cost"})
claim_details_df = claim_details_df[[
    "Rx #","Date","Last Name","First Name","Address","City","State","Zip","Phone","DOB","Sex","NDC","Ref NDC","Drug","Form","Lot","Exp","AWP","Quantity","Days","Units","ICD9/10","Drug Cost","Patient Pays","Net Cost","OrderId","GroupName"]]
print("Building SA 141 Ancillary Costs...")
sa141_df["Invoice_Date Parsed"] = parse_date_series(sa141_df["Invoice_Date"])
sa141_df["UnitPrice Clean"] = sa141_df["UnitPrice"].apply(clean_money)
sa141_df["Qty Clean"] = sa141_df["Qty"].apply(clean_number)
sa141_month_mask = (
    (sa141_df["Invoice_Date Parsed"].dt.month == report_month)
    & (sa141_df["Invoice_Date Parsed"].dt.year == report_year))
sa141_month_df = sa141_df.loc[sa141_month_mask].copy()
print(f"SA 141 Rows Found for Selected Month/Year: {len(sa141_month_df):,}")
sa141_ancillary_output = pd.DataFrame(columns=[
    "Item#","Charge Type","Description","Cost per Unit","Units","Total Cost"])
if not sa141_month_df.empty:
    sa141_month_df["Part Clean"] = sa141_month_df["Part#"].fillna("").str.strip().str.lower()
    sa141_ancillary_df = sa141_month_df[
        sa141_month_df["Part Clean"].isin(["mdf-001", "z_auth"])
    ].copy()
    if not sa141_ancillary_df.empty:
        sa141_ancillary_grouped = (
            sa141_ancillary_df
            .groupby(["Part Clean", "UnitPrice Clean"], dropna=False)["Qty Clean"]
            .sum()
            .reset_index())
        sa141_ancillary_rows = []
        for _, row in sa141_ancillary_grouped.iterrows():
            part_clean = row["Part Clean"]
            unit_price = row["UnitPrice Clean"]
            units = row["Qty Clean"]
            if pd.isna(unit_price) or pd.isna(units):
                continue
            if part_clean == "mdf-001":
                item = "MDF-001"
                charge_type = "SureScripts Fee"
            elif part_clean == "z_auth":
                item = "z_auth"
                charge_type = "Product Authentication Assurance"
            else:
                continue
            total_cost = unit_price * units
            sa141_ancillary_rows.append({
                "Item#": item,
                "Charge Type": charge_type,
                "Description": "",
                "Cost per Unit": unit_price,
                "Units": units,
                "Total Cost": total_cost})
        sa141_ancillary_output = pd.DataFrame(sa141_ancillary_rows)
print(f"SA 141 Ancillary Rows Added: {len(sa141_ancillary_output):,}")
print("Building WA173 Freight Costs...")
wa173_freight_output = pd.DataFrame(columns=[
    "Item#","Charge Type","Description","Cost per Unit","Units","Total Cost"])
if not wa173_df.empty:
    wa173_df["ShipDate Parsed"] = parse_date_series(wa173_df["ShipDate"])
    wa173_df["Freight Clean"] = wa173_df["Freight"].apply(clean_money)
    wa173_month_mask = (
        (wa173_df["ShipDate Parsed"].dt.month == report_month)
        & (wa173_df["ShipDate Parsed"].dt.year == report_year))
    wa173_month_df = wa173_df.loc[wa173_month_mask].copy()
else:
    wa173_month_df = pd.DataFrame()
print(f"WA173 Rows Found for Selected Month/Year: {len(wa173_month_df):,}")
if not wa173_month_df.empty:
    wa173_freight_rows = []
    for _, row in wa173_month_df.iterrows():
        freight = row["Freight Clean"]
        if pd.isna(freight):
            continue
        ship_date_value = row["ShipDate Parsed"]
        if pd.isna(ship_date_value):
            ship_date_display = row["ShipDate"]
        else:
            ship_date_display = ship_date_value.strftime("%m/%d/%Y")
        wa173_freight_rows.append({
            "Item#": row["Invoice"],
            "Charge Type": "Invoice Freight",
            "Description": ship_date_display,
            "Cost per Unit": freight,
            "Units": 1,
            "Total Cost": freight})
    wa173_freight_output = pd.DataFrame(wa173_freight_rows)
print(f"WA173 Freight Rows Added: {len(wa173_freight_output):,}")
ancillary_costs_df = pd.concat(
    [sa141_ancillary_output, wa173_freight_output],
    ignore_index=True)
if ancillary_costs_df.empty:
    ancillary_costs_df = pd.DataFrame(columns=[
        "Item#","Charge Type","Description","Cost per Unit","Units","Total Cost"])
ancillary_total = ancillary_costs_df["Total Cost"].sum()
ancillary_total_row = pd.DataFrame([{
    "Item#": "","Charge Type": "","Description": "","Cost per Unit": "","Units": "Total","Total Cost": ancillary_total}])
ancillary_costs_df = pd.concat(
    [ancillary_costs_df, ancillary_total_row],
    ignore_index=True)
print("Building Summary Tab...")
claim_summary_df = (
    claim_details_df
    .groupby("GroupName", dropna=False)[["Drug Cost", "Patient Pays", "Net Cost"]]
    .sum()
    .reset_index()
    .rename(columns={
        "GroupName": "Item","Patient Pays": "Copays","Drug Cost": "Drug Costs"}))
claims_subtotal = claim_summary_df["Net Cost"].sum()
shipping_costs = ancillary_costs_df.loc[
    ancillary_costs_df["Charge Type"] == "Invoice Freight",
    "Total Cost"].sum()
surescripts_fees = ancillary_costs_df.loc[
    ancillary_costs_df["Charge Type"] == "SureScripts Fee",
    "Total Cost"].sum()
paa_costs = ancillary_costs_df.loc[
    ancillary_costs_df["Charge Type"] == "Product Authentication Assurance",
    "Total Cost"
].sum()
supplies_costs = 0.00
ancillary_subtotal = shipping_costs + surescripts_fees + paa_costs + supplies_costs
amount_due_to_clinic = claims_subtotal + ancillary_subtotal
print(f"Saving main workbook: {main_output_file}")
with pd.ExcelWriter(main_output_file, engine="openpyxl") as writer:
    claim_details_df.to_excel(writer, sheet_name="Claim Details", index=False)
    ancillary_costs_df.to_excel(writer, sheet_name="Ancillary Costs", index=False)
    summary_start_rows = {}
    blank_df = pd.DataFrame()
    blank_df.to_excel(writer, sheet_name="Summary", index=False)
    summary_ws = writer.book["Summary"]
    summary_ws["A1"] = "Item"
    summary_ws["B1"] = "Drug Costs"
    summary_ws["C1"] = "Copays"
    summary_ws["D1"] = "Net Cost"
    current_row = 2
    for _, row in claim_summary_df.iterrows():
        summary_ws.cell(row=current_row, column=1).value = row["Item"]
        summary_ws.cell(row=current_row, column=2).value = row["Drug Costs"]
        summary_ws.cell(row=current_row, column=3).value = row["Copays"]
        summary_ws.cell(row=current_row, column=4).value = row["Net Cost"]
        current_row += 1
    summary_ws.cell(row=current_row, column=1).value = "Subtotal:"
    summary_ws.cell(row=current_row, column=4).value = claims_subtotal
    current_row += 3
    summary_ws.cell(row=current_row, column=1).value = "Item"
    summary_ws.cell(row=current_row, column=4).value = "Cost"
    ancillary_header_row = current_row
    current_row += 1
    ancillary_summary_rows = [
        ("Shipping Costs", shipping_costs),
        ("Surescripts Fees", surescripts_fees),
        ("PAA", paa_costs),
        ("Supplies", supplies_costs)]
    for item, cost in ancillary_summary_rows:
        summary_ws.cell(row=current_row, column=1).value = item
        summary_ws.cell(row=current_row, column=4).value = cost
        current_row += 1
    summary_ws.cell(row=current_row, column=1).value = "Subtotal:"
    summary_ws.cell(row=current_row, column=4).value = ancillary_subtotal
    current_row += 3
    summary_ws.cell(row=current_row, column=1).value = "Amount Due to Clinic:"
    summary_ws.cell(row=current_row, column=4).value = amount_due_to_clinic
if os.path.exists(error_output_file):
    try:
        os.remove(error_output_file)
        print("Existing Error Handle Check Workbook Removed.")
    except PermissionError:
        raise PermissionError(
            "Error Handle Check.xlsx is Currently Open. "
            "Please Close the Workbook and Rerun the Script.")
print(f"Saving error handling workbook: {error_output_file}")
with pd.ExcelWriter(error_output_file, engine="openpyxl") as writer:
    removed_non_company_blank_cost_rows.to_excel(writer, sheet_name="Removed Non 50090 Blank Cost Rows", index=False)
    missing_cost_rows.to_excel(writer, sheet_name="Removed Missing SA141 Cost Rows", index=False)
    cost_backfill_rows.to_excel(writer, sheet_name="Cost Backfill Rows", index=False)
    tribal_price_changes.to_excel(writer, sheet_name="TRIBAL Price Changes", index=False)
print("Applying workbook formatting...")
wb = load_workbook(main_output_file)
ws = wb["Claim Details"]
format_header_row(ws, 1, ws.max_column)
auto_fit_columns(ws)
claim_headers = [cell.value for cell in ws[1]]
for money_col_name in ["AWP", "Drug Cost", "Patient Pays", "Net Cost"]:
    if money_col_name in claim_headers:
        col_num = claim_headers.index(money_col_name) + 1
        for row in range(2, ws.max_row + 1):
            ws.cell(row=row, column=col_num).number_format = '$#,##0.00'
ws = wb["Ancillary Costs"]
format_header_row(ws, 1, ws.max_column)
auto_fit_columns(ws)
ancillary_headers = [cell.value for cell in ws[1]]
for money_col_name in ["Cost per Unit", "Total Cost"]:
    if money_col_name in ancillary_headers:
        col_num = ancillary_headers.index(money_col_name) + 1
        for row in range(2, ws.max_row + 1):
            ws.cell(row=row, column=col_num).number_format = '$#,##0.00'
for cell in ws[ws.max_row]:
    cell.font = Font(bold=True)
ws = wb["Summary"]
format_header_row(ws, 1, 4)
for row in range(1, ws.max_row + 1):
    if ws.cell(row=row, column=1).value == "Item" and ws.cell(row=row, column=4).value == "Cost":
        format_header_row(ws, row, 4)
for row in range(2, ws.max_row + 1):
    for col in [2, 3, 4]:
        ws.cell(row=row, column=col).number_format = '$#,##0.00'
for row in range(1, ws.max_row + 1):
    first_cell_value = ws.cell(row=row, column=1).value
    if first_cell_value in ["Subtotal:", "Amount Due to Clinic:"]:
        for col in range(1, 5):
            ws.cell(row=row, column=col).font = Font(bold=True)
auto_fit_columns(ws)
wb.save(main_output_file)
error_wb = load_workbook(error_output_file)
for ws in error_wb.worksheets:
    if ws.max_row >= 1:
        format_header_row(ws, 1, ws.max_column)
        auto_fit_columns(ws)
error_wb.save(error_output_file)
print("Done.")
print(f"Main workbook saved to: {main_output_file}")
print(f"Error handling workbook saved to: {error_output_file}")
print("")
print("Summary:")
print(f"Claim rows output: {len(claim_details_df):,}")
print(f"Missing Cost rows: {len(missing_cost_rows):,}")
print(f"Cost backfilled rows: {len(cost_backfill_rows):,}")
print(f"TRIBAL Price changes: {len(tribal_price_changes):,}")
print(f"Ancillary total: ${ancillary_total:,.2f}")
print(f"Claims subtotal: ${claims_subtotal:,.2f}")
print(f"Amount Due to Clinic: ${amount_due_to_clinic:,.2f}")
