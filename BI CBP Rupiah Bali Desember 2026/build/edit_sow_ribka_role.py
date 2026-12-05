"""Ribka's role is Narasumber Pendamping, not Fasilitator Pendamping (Galih 5 Des 2026), matching the proposal and RAB.

Renames the role everywhere in the SoW and nothing else. "Pendekatan Fasilitasi" becomes "Pendekatan Penyampaian",
the heading used in the narasumber SoWs. Teman Journey's own "memfasilitasi" in section 1 stays.
usage: python edit_sow_ribka_role.py in.docx out.docx
"""
import re
import sys

import docx
from docx.oxml.ns import qn

SRC, OUT = sys.argv[1:3]
D = docx.Document(SRC)
REPL = [("Fasilitator Pendamping", "Narasumber Pendamping"), ("fasilitator pendamping", "narasumber pendamping"),
        ("Pendekatan Fasilitasi", "Pendekatan Penyampaian")]

n = 0
for part in [D.part] + [s.header.part for s in D.sections] + [s.footer.part for s in D.sections]:
    for t in part.element.iter(qn("w:t")):
        for old, new in REPL:
            if t.text and old in t.text:
                n += t.text.count(old)
                t.text = t.text.replace(old, new)

# nothing left, including text split over runs
paras = list(D.paragraphs) + [p for tb in D.tables for r in tb.rows for c in r.cells for p in c.paragraphs]
left = [p.text for p in paras if re.search(r"[Ff]asilitator [Pp]endamping|Pendekatan Fasilitasi", p.text)]
assert not left, left
D.core_properties.title = (D.core_properties.title or "").replace("Fasilitator Pendamping", "Narasumber Pendamping")
D.save(OUT)
print("saved", OUT, "| replacements:", n)
