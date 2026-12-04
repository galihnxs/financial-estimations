"""Recalculate an .xlsx on Windows with LibreOffice (headless), so formula results are cached in the file.

Used by build_rab.py and build_rab_tim.py --recalc on Windows (the Mac path uses Excel via osascript).
"""
import shutil
import subprocess
import tempfile
from pathlib import Path

SOFFICE = r"C:\Program Files\LibreOffice\program\soffice.exe"


def recalc(path):
    path = Path(path)
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run([SOFFICE, "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML",
                        "--outdir", tmp, str(path)], check=True, capture_output=True)
        shutil.copyfile(Path(tmp) / path.name, path)
    print("recalculated in LibreOffice")
