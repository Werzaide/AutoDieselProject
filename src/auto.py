import os
import openpyxl
from datetime import datetime
from itertools import groupby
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
        print(f"Unable to write value to merged cell at ({row},{col})")
    else:
        cell.value = value

ignored_rows = {30,31,32,33,34,35,59,60,61,62,63,64}
# Convert .xls to .xlsx if necessary
if os.path.exists(xls_file):
    import win32com.client as win32

    if os.path.exists(xlsx_file):
        os.remove(xlsx_file)
        print("Old transactions.xlsx file removed.")
    excel = win32.DispatchEx("Excel.Application")
    try:
        wb = excel.Workbooks.Open(xls_file)
        try:
            wb.SaveAs(xlsx_file, FileFormat=51)
        finally:
            wb.Close(SaveChanges=False)
    finally:
        excel.Quit()
    print(".xls to .xlsx conversion completed successfully.")

# Read data from transactions.xlsx
wb_trans = openpyxl.load_workbook(xlsx_file)
ws_trans = wb_trans.active
header = [cell.value for cell in ws_trans[1]]
try:
    idx_article = header.index("Article")
except ValueError:
    raise SystemExit("The transaction export has no 'Article' column.")
diesel_data = []
adblue_data = []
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
wb_trans.close()

today_date = datetime.today().strftime("%d/%m/%Y")


def valid_plate(plate):
    if not isinstance(plate, str):
        return False
    plate = plate.strip().lower()
    parts = plate.split('-')
    return len(parts) == 3 and all(parts) and all(p.isalnum() for p in parts)

# Insert Diesel data into destination file
wb_diesel = openpyxl.load_workbook(diesel_file)
ws_diesel = wb_diesel.active
safe_write(ws_diesel, 4, 2, today_date)  # Date in cell B4
diesel_start_row = 7
current_row = diesel_start_row
for plate, transactions in groupby(diesel_data, key=lambda record: record[1]):
    group = list(transactions)
    while current_row in ignored_rows:
        current_row += 1

    time_val, _, mileage, _ = group[0]
    quantities = [record[3] for record in group]
    quantity_details = " + ".join(str(q).replace(".", ",") for q in quantities)

    safe_write(ws_diesel, current_row, 1, time_val)
    safe_write(ws_diesel, current_row, 4, plate if valid_plate(plate) else None)
    safe_write(ws_diesel, current_row, 5, mileage)
    safe_write(ws_diesel, current_row, 6, sum(quantities))
    safe_write(ws_diesel, current_row, 7, quantity_details if len(quantities) > 1 else None)
    safe_write(ws_diesel, current_row, 8, None if valid_plate(plate) else plate)
    current_row += 1

wb_diesel.save(diesel_file)
print("Diesel file updated successfully:", diesel_file)

# Insert AdBlue data into destination file
if adblue_data:
    wb_adblue = openpyxl.load_workbook(adblue_file)
    ws_adblue = wb_adblue.active
    safe_write(ws_adblue, 2, 2, today_date)  # Date in cell B2 (merged)
    adblue_start_row = 5
    current_row = adblue_start_row
    for time_val, plate, mileage, quantity in adblue_data:
        while current_row in ignored_rows:
            current_row += 1
        safe_write(ws_adblue, current_row, 1, time_val)
        safe_write(ws_adblue, current_row, 4, plate)
        safe_write(ws_adblue, current_row, 5, mileage)
        safe_write(ws_adblue, current_row, 6, quantity)
        current_row += 1
    wb_adblue.save(adblue_file)
    print("AdBlue file updated successfully:", adblue_file)
