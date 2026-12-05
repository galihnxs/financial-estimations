"""Ribka's fee raised to Rp5.000.000 honorarium + Rp600.000 local transport = Rp5.600.000 (Galih 5 Des 2026 malam).

Edits the latest SoW (rev, with section 6 and [ISI TANGGAL]) and keeps everything else as it is.
usage: python edit_sow_ribka_fee.py in.docx out.docx
"""
import sys

import docx

SRC, OUT = sys.argv[1:3]
D = docx.Document(SRC)


def replace_in(p, old, new):
    for r in p.runs:
        if old in r.text:
            r.text = r.text.replace(old, new)
            return True
    assert old not in p.text, f"split run: {old!r} in {p.text!r}"
    return False


hits = sum(replace_in(p, "Rp4.000.000,- (empat juta rupiah)", "Rp5.600.000,- (lima juta enam ratus ribu rupiah)")
           for p in D.paragraphs)
assert hits == 1, hits

CELL = {"Rp3.500.000": "Rp5.000.000", "Rp500.000": "Rp600.000", "Rp4.000.000": "Rp5.600.000"}
done = {k: 0 for k in CELL}
for t in D.tables:
    for row in t.rows:
        for c in row.cells:
            k = c.text.strip()
            if k in CELL:
                for p in c.paragraphs:
                    done[k] += replace_in(p, k, CELL[k])
assert all(v == 1 for v in done.values()), done
for p in D.paragraphs:
    assert "4.000.000" not in p.text and "empat juta" not in p.text, p.text
D.save(OUT)
print("saved", OUT)
