"""
Recalculate TJ_Expenditure_Analysis.xlsx in Microsoft Excel (no LibreOffice on this Mac), then scan for formula errors.
Run from financial-estimations/:   python3 ExpenditureAnalysis/analysis/recalc_excel.py
"""
import shutil, subprocess, sys
from pathlib import Path
import openpyxl

BOOK = Path(__file__).resolve().parent.parent / "TJ_Expenditure_Analysis.xlsx"
WORK = Path.home() / "Library/Containers/com.microsoft.Excel/Data/Documents/tj_expenditure.xlsx"
shutil.copy(BOOK, WORK)
osa = f'''tell application "Microsoft Excel"
open POSIX file "{WORK}"
delay 2
set wb to active workbook
calculate full
save wb
close wb saving no
end tell'''
res = subprocess.run(["osascript", "-e", osa], capture_output=True, text=True, timeout=300)
if res.returncode: sys.exit(res.stderr)
shutil.copy(WORK, BOOK)
wb = openpyxl.load_workbook(BOOK, data_only=True)
errs = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws.iter_rows() for c in row
        if isinstance(c.value, str) and c.value.startswith("#")]
print("errors:", len(errs)); [print(e) for e in errs[:30]]
