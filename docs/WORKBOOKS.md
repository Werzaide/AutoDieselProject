# Workbook layout

The directory specified by `AUTODIESEL_BASE_DIR` must contain:

- `Transactions.xls` (converted to `Transactions.xlsx`) or an existing XLSX export.
- `Registo Diários/Registo de Gasoleo Diario/GASOLEO {year}/{month} -Gasoleo {month name} {year}/1 -Gasoleo {year}.xlsx`.
- `Registo Diários/Registo de AdBlue Diario/Adblue {year}/{month} registo de AdBlue {month name} {year}.xlsx`.

The month number has no leading zero. Month names and directory names remain in Portuguese to match the existing workbooks.

## Transaction export

The active worksheet must contain an `Article` header and these fixed Excel columns:

| Column | Field |
| --- | --- |
| B | Date and time |
| L | Quantity |
| W | Vehicle |
| X | Mileage |

The supported article values are `Diesel` and `AdBlue`. The first eight characters of the vehicle field are used as its identifier.

## Destination workbooks

Diesel: date in B4, transactions starting at row 7. AdBlue: date in B2, transactions starting at row 5. Columns A, D, E and F contain date/time, vehicle registration, mileage and quantity. Diesel also uses G and H for transaction details. Rows 30–35 and 59–64 are reserved.

The script uses the active worksheets. Templates must already exist. Test any layout changes on copies before updating actual records.
