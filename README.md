# AutoDieselProject

Python script that transfers fuel transactions from an Excel export into daily diesel and AdBlue logbooks. It groups consecutive diesel transactions for the same vehicle and handles merged cells and reserved rows in the destination templates.

## Setup

Requires Windows, Python 3 and Microsoft Excel (for legacy XLS conversion).

```powershell
git clone https://github.com/Werzaide/AutoDieselProject.git
cd AutoDieselProject
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
$env:AUTODIESEL_BASE_DIR = "C:\FuelLogs"
.\.venv\Scripts\python.exe src\auto.py
```

The working directory must contain the transaction export and the existing destination workbooks. See [workbook layout](docs/WORKBOOKS.md) for the required paths and columns.

The script edits the destination workbooks in place and may replace the converted XLSX file. Close the files in Excel and test on copies before using actual records. It selects the destination month and year from the current date; it does not filter transactions by date or prevent duplicate imports.

## Build a Windows executable

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements-build.txt
.\.venv\Scripts\python.exe -m PyInstaller auto.spec
```

Run `dist/auto.exe` with the same environment variable and workbook layout. Company workbooks and generated executables are not included.
