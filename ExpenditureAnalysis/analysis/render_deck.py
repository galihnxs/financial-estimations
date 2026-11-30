"""
Step 7 (check): export TJ_Spending_Review.pptx to PDF through Microsoft PowerPoint (AppleScript), then to one PNG per slide.

Run from financial-estimations/:   python3 ExpenditureAnalysis/analysis/render_deck.py
There is no LibreOffice here, so PowerPoint does the rendering (same pattern as recalc_excel.py for Excel).
Writes output/deck_render/TJ_Spending_Review.pdf and slide-NN.png (needs PyMuPDF for the PNGs; the PDF alone is fine without it).
"""
import shutil
import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DECK = ROOT / "TJ_Spending_Review.pptx"
OUTD = ROOT / "output" / "deck_render"
SANDBOX = Path.home() / "Library/Containers/com.microsoft.Powerpoint/Data/Documents"
WORK, PDF = SANDBOX / "tj_deck.pptx", SANDBOX / "tj_deck.pdf"

SCRIPT = f'''
tell application "Microsoft PowerPoint"
    open POSIX file "{WORK}"
    delay 3
    set p to active presentation
    save p in POSIX file "{PDF}" as save as PDF
    close p saving no
end tell
'''


def main():
    SANDBOX.mkdir(parents=True, exist_ok=True)
    OUTD.mkdir(parents=True, exist_ok=True)
    shutil.copy(DECK, WORK)
    if PDF.exists():
        PDF.unlink()
    res = subprocess.run(["osascript", "-e", SCRIPT], capture_output=True, text=True, timeout=300)
    if res.returncode or not PDF.exists():
        sys.exit(f"PowerPoint export failed: {res.stderr}")
    shutil.copy(PDF, OUTD / "TJ_Spending_Review.pdf")
    try:
        import fitz
    except ImportError:
        print("wrote PDF only (install PyMuPDF for PNGs)")
        return
    doc = fitz.open(OUTD / "TJ_Spending_Review.pdf")
    for i, page in enumerate(doc, 1):
        page.get_pixmap(dpi=60).save(OUTD / f"slide-{i:02d}.png")
    print(f"wrote PDF and {len(doc)} PNGs to {OUTD.relative_to(ROOT.parent)}")


if __name__ == "__main__":
    main()
