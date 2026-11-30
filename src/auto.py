import os
import openpyxl
import win32com.client as win32

from datetime import datetime
from openpyxl.utils import range_boundaries
from openpyxl.cell.cell import MergedCell


months = {
    1: "Janeiro", 2: "Fevereiro", 3: "Março", 4: "Abril",
    5: "Maio", 6: "Junho", 7: "Julho", 8: "Agosto", 9: "Setembro",
    10: "Outubro", 11: "Novembro", 12: "Dezembro"
}


now = datetime.today()
current_year = now.year
current_month = now.month
month_name = months[current_month]
formatted_month = f"{current_month:02d}"

# Configure the root directory for your own installation.
base_dir = os.environ.get("AUTODIESEL_BASE_DIR")
if not base_dir:
    raise SystemExit("Set AUTODIESEL_BASE_DIR to the directory containing the transaction file and report folders.")

xls_file = os.path.join(base_dir, r"Transactions.xls")
xlsx_file = os.path.join(base_dir, r"Transactions.xlsx")
diesel_file = os.path.join(base_dir, fr"Registo Diários\Registo de Gasoleo Diario\GASOLEO {current_year}\{current_month} -Gasoleo {month_name} {current_year}\1 -Gasoleo {current_year}.xlsx")
adblue_file = os.path.join(base_dir, fr"Registo Diários\Registo de AdBlue Diario\Adblue {current_year}\{current_month} registo de AdBlue {month_name} {current_year}.xlsx")

def safe_write(sheet, row, col, value):
    cell = sheet.cell(row=row, column=col)
    if isinstance(cell, MergedCell):
        for merged_range in sheet.merged_cells.ranges:
            min_col, min_row, max_col, max_row = range_boundaries(str(merged_range))
            if min_row <= row <= max_row and min_col <= col <= max_col:
                sheet.cell(row=min_row, column=min_col).value = value
                return
        print(f"⚠️ Unable to write value to merged cell at ({row},{col})")
    else:
        cell.value = value

ignored_rows = {30,31,32,33,34,35,59,60,61,62,63,64}

# --- 1. Convert .xls to .xlsx if necessary ---
if os.path.exists(xls_file):
    if os.path.exists(xlsx_file):
        os.remove(xlsx_file)
        print("Old transactions.xlsx file removed.")

    excel = win32.gencache.EnsureDispatch("Excel.Application")
    wb = excel.Workbooks.Open(xls_file)
    wb.SaveAs(xlsx_file, FileFormat=51)
    wb.Close()
    print(".xls to .xlsx conversion completed successfully.")

# --- 2. Read data from transactions.xlsx ---
wb_trans = openpyxl.load_workbook(xlsx_file)
ws_trans = wb_trans.active

header = [cell.value for cell in ws_trans[1]]
try:
    idx_article = header.index("Article")
except ValueError:
    print("'Article' column not found.")
    idx_article = None

diesel_data = []
adblue_data = []

if idx_article is not None:
    for row in ws_trans.iter_rows(min_row=2, values_only=True):
        article = row[idx_article]
        if not article:
            continue

        datetime_val = row[1]   # Date/time
        vehicle = row[22]       # Vehicle
        mileage = row[23]       # Mileage
        quantity = row[11]      # Quantity

        if all([datetime_val, vehicle, mileage, quantity]):

            plate = str(vehicle)[:8]
            record = (datetime_val, plate, mileage, quantity)

            if article == "Diesel":
                diesel_data.append(record)
            elif article == "AdBlue":
                adblue_data.append(record)
else:
    print("Unable to filter data, 'Article' column not found.")

today_date = datetime.today().strftime("%d/%m/%Y")

def valid_plate(plate):
    if not isinstance(plate, str):
        return False
    plate = plate.strip().lower()
    parts = plate.split('-')
    return len(parts) == 3 and all(parts) and all(p.isalnum() for p in parts)

# --- 3A. Insert Diesel data into destination file ---
wb_diesel = openpyxl.load_workbook(diesel_file)
ws_diesel = wb_diesel.active

safe_write(ws_diesel, 4, 2, today_date)  # Date in cell B4

diesel_start_row = 7
current_row = diesel_start_row

# Variables to accumulate consecutive groups
group_quantities = []
group_times = []
group_mileages = []
group_plate = None


for i, (time_val, plate, mileage, quantity) in enumerate(diesel_data):
    if plate == group_plate:
        # Same consecutive plate -> accumulate
        group_quantities.append(quantity)
        group_times.append(time_val)
        group_mileages.append(mileage)

    else:
        # Plate changed (or first row) -> write previous group (if any)
        if group_plate is not None:
            while current_row in ignored_rows:
                current_row += 1

            total_quantity = sum(group_quantities)
            quantity_str = " + ".join(f"{q}".replace('.', ',') for q in group_quantities)
            time_ = group_times[0]
            mileage_ = group_mileages[0]

            safe_write(ws_diesel, current_row, 1, time_)             # Column A

            if valid_plate(group_plate):
                safe_write(ws_diesel, current_row, 4, group_plate)   # Column D
                safe_write(ws_diesel, current_row, 8, None)          # Clear Column H
            else:
                safe_write(ws_diesel, current_row, 4, None)          # Do not modify D
                safe_write(ws_diesel, current_row, 8, group_plate)   # Column H

            safe_write(ws_diesel, current_row, 5, mileage_)          # Column E
            safe_write(ws_diesel, current_row, 6, total_quantity)    # Column F
            if len(group_quantities) > 1:
                safe_write(ws_diesel, current_row, 7, quantity_str)  # Column G
            else:
                safe_write(ws_diesel, current_row, 7, None)
            current_row += 1

        # Start new group
        group_plate = plate
        group_quantities = [quantity]
        group_times = [time_val]
        group_mileages = [mileage]


# Write last remaining group
if group_plate is not None:
    while current_row in ignored_rows:
        current_row += 1

    total_quantity = sum(group_quantities)
    quantity_str = " + ".join(f"{q}".replace('.', ',') for q in group_quantities)
    time_ = group_times[0]
    mileage_ = group_mileages[0]

    safe_write(ws_diesel, current_row, 1, time_)             # Column A
    safe_write(ws_diesel, current_row, 4, group_plate)       # Column D
    safe_write(ws_diesel, current_row, 5, mileage_)          # Column E
    safe_write(ws_diesel, current_row, 6, total_quantity)    # Column F
    safe_write(ws_diesel, current_row, 7, quantity_str)      # Column G
    current_row += 1


wb_diesel.save(diesel_file)
print("Diesel file updated successfully:", diesel_file)

# --- 3B. Insert AdBlue data into destination file ---

if adblue_data:
    wb_adblue = openpyxl.load_workbook(adblue_file)
    ws_adblue = wb_adblue.active

    safe_write(ws_adblue, 2, 2, today_date)  # Date in cell B2 (merged)
 
    adblue_start_row = 5
    current_row = adblue_start_row

    for time_val, plate, mileage, quantity in adblue_data:
        while current_row in ignored_rows:
            current_row += 1
        safe_write(ws_adblue, current_row, 1, time_val)      # Column A
        safe_write(ws_adblue, current_row, 4, plate)         # Column D
        safe_write(ws_adblue, current_row, 5, mileage)       # Column E
        safe_write(ws_adblue, current_row, 6, quantity)      # Column F
        current_row += 1

 
    wb_adblue.save(adblue_file)
    print("AdBlue file updated successfully:", adblue_file)