"""Builds the Teman Journey proposal to Bank Indonesia (DPU) for the CBP Rupiah 2027 design program, Bali 10-12 Des 2026.

Usage: python build_proposal.py <template.docx> <out.docx>
Same template, cover and section order as the BSN written proposal (profile, legality, products, program,
attachments). The program section is new. Prices come from rab_data.py, so they always match the
internal RAB workbook. Tables use the BSN update-deck palette (navy, sand, cream, terracotta accent).
"""
import copy
import sys
from pathlib import Path

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

import rab_data as R

HERE = Path(__file__).resolve().parent
COVER = HERE / "cover_cbp_2027.png"

# Proposal palette (BSN "Pembaruan Akhir" deck, terracotta switched to brand #CD5D44)
NAVY_HEX, INK_HEX, SAND_HEX, CREAM_HEX, TERRA_HEX, LINE_HEX = "104A70", "163B42", "F6E3B6", "FDFAF1", "CD5D44", "E8D4AB"
NAVY, INK, SAND, TERRA = (RGBColor.from_string(h) for h in (NAVY_HEX, INK_HEX, SAND_HEX, TERRA_HEX))
WHITE, MUTED = RGBColor(0xFF, 0xFF, 0xFF), RGBColor(0x6B, 0x7A, 0x99)
FONT = "Calibri"

template, out = sys.argv[1], sys.argv[2]
d = docx.Document(template)
body = d.element.body


def find_par(start):
    for p in d.paragraphs:
        if p.text.strip().startswith(start):
            return p
    raise LookupError(start)


T = {
    "h1": find_par("Perizinan dan Legalitas"),  # Calibri H1, matches the other H1s and the TOC
    "h2": find_par("Latar Belakang Program"),
    "minor": find_par("Materi 1 - Kesiapan"),
    "body": find_par("Literasi keuangan merupakan"),
    "bullet": find_par("Keterlibatan aktif peserta"),
}
T = {k: copy.deepcopy(v._p) for k, v in T.items()}
anchor = find_par("Lampiran-lampiran Dokumen")._p

# Drop the template's old program section: from its H1 up to the attachments H1.
el = find_par("Pelatihan Metode Belajar Kreatif")._p
while el is not anchor:
    nxt = el.getnext()
    body.remove(el)
    el = nxt

for p in d.paragraphs:  # stray double comma in the template's product text
    if "penyusunan asesmen, , serta" in p.text:
        full = p.text.replace("penyusunan asesmen, , serta", "penyusunan asesmen, serta").rstrip(" -")
        for r in p.runs[1:]:
            r.text = ""
        p.runs[0].text = full


# ---------------------------------------------------------------- paragraph helpers
def ppr_flag(ppr, tag):
    if ppr.find(qn(tag)) is not None:
        return
    style = ppr.find(qn("w:pStyle"))
    ppr.insert(0 if style is None else list(ppr).index(style) + 1, OxmlElement(tag))


def add(kind, *runs, page_break=False, keep_next=False):
    """Clone a template paragraph. runs: strings, or (text, bold) tuples."""
    p = copy.deepcopy(T[kind])
    rpr = p.find(".//" + qn("w:rPr"))
    for child in list(p):
        if child.tag != qn("w:pPr"):
            p.remove(child)
    ppr = p.find(qn("w:pPr"))
    if page_break and ppr is not None:
        ppr_flag(ppr, "w:pageBreakBefore")
    if (keep_next or kind in ("h1", "h2", "minor")) and ppr is not None:
        ppr_flag(ppr, "w:keepNext")
    for item in runs:
        text, bold = (item, None) if isinstance(item, str) else item
        r = OxmlElement("w:r")
        if rpr is not None:
            new_rpr = copy.deepcopy(rpr)
            if bold is not None:
                for tag in ("w:b", "w:bCs"):
                    for old in new_rpr.findall(qn(tag)):
                        new_rpr.remove(old)
                    if bold:
                        new_rpr.append(OxmlElement(tag))
            r.append(new_rpr)
        t = OxmlElement("w:t")
        t.set(qn("xml:space"), "preserve")
        t.text = text
        r.append(t)
        p.append(r)
    anchor.addprevious(p)
    return p


def spacer(pt=4):
    p = OxmlElement("w:p")
    ppr = OxmlElement("w:pPr")
    sp = OxmlElement("w:spacing")
    sp.set(qn("w:before"), "0")
    sp.set(qn("w:after"), str(pt * 20))
    sp.set(qn("w:line"), "240")
    sp.set(qn("w:lineRule"), "auto")
    ppr.append(sp)
    p.append(ppr)
    anchor.addprevious(p)


# ---------------------------------------------------------------- table helpers
TBLPR_ORDER = ["w:tblStyle", "w:tblW", "w:jc", "w:tblBorders", "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook"]
TCPR_ORDER = ["w:tcW", "w:gridSpan", "w:vMerge", "w:tcBorders", "w:shd", "w:noWrap", "w:tcMar", "w:vAlign"]


def xml_child(parent, tag, order=None, **attrs):
    el = OxmlElement(tag)
    for k, v in attrs.items():
        el.set(qn(f"w:{k}"), str(v))
    if order:
        for old in parent.findall(qn(tag)):
            parent.remove(old)
        rank = order.index(tag)
        later = [c for c in parent if c.tag in {qn(t) for t in order[rank + 1:]}]
        if later:
            later[0].addprevious(el)
            return el
    parent.append(el)
    return el


def shade(cell, hex_fill):
    xml_child(cell._tc.get_or_add_tcPr(), "w:shd", TCPR_ORDER, val="clear", color="auto", fill=hex_fill)


def cell_borders(cell, **edges):
    """edges: side=(val, size_eighths, color)."""
    tcb = xml_child(cell._tc.get_or_add_tcPr(), "w:tcBorders", TCPR_ORDER)
    for side in ("top", "left", "bottom", "right"):
        if side in edges:
            val, sz, color = edges[side]
            xml_child(tcb, f"w:{side}", val=val, sz=sz, space=0, color=color)


def write(cell, lines, align=None, first=True):
    """lines: list of (text, size, rgb, bold[, italic]). Writes each as its own paragraph."""
    for k, spec in enumerate(lines):
        text, size, rgb, bold = spec[:4]
        italic = spec[4] if len(spec) > 4 else False
        para = cell.paragraphs[0] if (k == 0 and first) else cell.add_paragraph()
        fmt = para.paragraph_format
        fmt.space_before, fmt.space_after, fmt.line_spacing = Pt(0), Pt(2 if k < len(lines) - 1 else 0), 1.05
        if align is not None:
            para.alignment = align
        run = para.add_run(text)
        run.font.name, run.font.size, run.bold, run.italic = FONT, Pt(size), bold, italic
        run.font.color.rgb = rgb


def new_table(n_rows, widths_cm, borders=None, margins=(100, 140, 100, 140)):
    tbl = d.add_table(rows=n_rows, cols=len(widths_cm))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tblPr = tbl._tbl.tblPr
    xml_child(tblPr, "w:tblW", TBLPR_ORDER, w=sum(int(w * 567) for w in widths_cm), type="dxa")
    xml_child(tblPr, "w:tblLayout", TBLPR_ORDER, type="fixed")
    b = xml_child(tblPr, "w:tblBorders", TBLPR_ORDER)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        spec = (borders or {}).get(edge)
        if spec:
            xml_child(b, f"w:{edge}", val=spec[0], sz=spec[1], space=0, color=spec[2])
        else:
            xml_child(b, f"w:{edge}", val="nil")
    m = xml_child(tblPr, "w:tblCellMar", TBLPR_ORDER)
    for edge, w in zip(("top", "left", "bottom", "right"), margins):
        xml_child(m, f"w:{edge}", w=w, type="dxa")
    for j, gc in enumerate(tbl._tbl.tblGrid.findall(qn("w:gridCol"))):
        gc.set(qn("w:w"), str(int(widths_cm[j] * 567)))
    for row in tbl.rows:
        for j, c in enumerate(row.cells):
            c.width = Cm(widths_cm[j])
            xml_child(c._tc.get_or_add_tcPr(), "w:vAlign", TCPR_ORDER, val="center")
    return tbl


def place(tbl, gap=6, keep=True):
    for i, row in enumerate(tbl.rows):
        trPr = row._tr.get_or_add_trPr()
        xml_child(trPr, "w:cantSplit")
        if keep:
            for c in row.cells:
                for para in c.paragraphs:
                    para.paragraph_format.keep_with_next = i < len(tbl.rows) - 1
    anchor.addprevious(tbl._tbl)
    spacer(gap)
    return tbl


def table(rows, widths_cm, *, badge=False, groups=(), total=None, align_right=(), align_center=(), size=9.5, keep=True,
          margins=(100, 140, 100, 140)):
    """Funky-professional table.
    rows[0] = header (navy, white text, terracotta rule on top). Body rows zebra cream/white with sand hairlines.
    badge: first column becomes a sand chip with terracotta bold text (codes, numbers, days).
    groups: indexes of rows that are section bands (sand fill, navy bold, merged across).
    total: (label, value) appended as a navy row with sand text.
    A cell value can be a string, "**bold" string, or (title, subtitle)."""
    all_rows = rows + ([None] if total else [])
    tbl = new_table(len(all_rows), widths_cm, borders={
        "top": ("single", 24, TERRA_HEX), "bottom": ("single", 12, NAVY_HEX), "insideH": ("single", 4, LINE_HEX)},
        margins=margins)
    n = len(widths_cm)
    zebra = 0
    for i, row in enumerate(all_rows):
        tr = tbl.rows[i]
        if i == 0:
            xml_child(tr._tr.get_or_add_trPr(), "w:tblHeader")
            for j, v in enumerate(row):
                c = tr.cells[j]
                shade(c, NAVY_HEX)
                write(c, [(v, size - 0.5, WHITE, True)], align=2 if j in align_right else 1 if j in align_center else None)
            continue
        if row is None:  # total row
            label, value = total
            c = tbl.cell(i, 0).merge(tbl.cell(i, n - 2))
            shade(c, NAVY_HEX)
            write(c, [(label, 11, SAND, True)], align=2)
            v = tbl.cell(i, n - 1)
            shade(v, NAVY_HEX)
            write(v, [(value, 11, SAND, True)], align=2)
            continue
        if i in groups:
            c = tbl.cell(i, 0)
            if badge:
                shade(c, TERRA_HEX)
                write(c, [(row[0], size, WHITE, True)], align=1)
                rest = tbl.cell(i, 1).merge(tbl.cell(i, n - 1)) if n > 2 else tbl.cell(i, 1)
                shade(rest, SAND_HEX)
                write(rest, [(row[1], size + 0.5, NAVY, True)])
                if len(row) > 2 and row[-1]:
                    pass
            else:
                c = c.merge(tbl.cell(i, n - 1))
                shade(c, SAND_HEX)
                write(c, [(row[0], size + 0.5, NAVY, True)])
            zebra = 0
            continue
        zebra += 1
        fill = CREAM_HEX if zebra % 2 == 0 else "FFFFFF"
        for j, v in enumerate(row):
            c = tr.cells[j]
            al = 2 if j in align_right else 1 if j in align_center else None
            if badge and j == 0:
                shade(c, SAND_HEX)
                write(c, [(v, size, TERRA, True)], align=1)
                continue
            shade(c, fill)
            if isinstance(v, tuple):
                write(c, [(v[0], size, INK, True), (v[1], size - 1.5, MUTED, False)], align=al)
            else:
                bold = v.startswith("**")
                write(c, [(v.lstrip("*"), size, NAVY if bold else INK, bold)], align=al)
    return place(tbl, keep=keep)


def cards(items, widths_cm=None, size=9.5):
    """A row of deck-style cards. items: (style, kicker, title, body) with style navy | sand | cream."""
    n = len(items)
    widths_cm = widths_cm or [16.6 / n] * n
    gap = 0.3
    w = []
    for k, x in enumerate(widths_cm):
        w.append(x)
        if k < n - 1:
            w.append(gap)
    tbl = new_table(1, w, margins=(160, 180, 160, 180))
    for k, (style, kicker, title_, text) in enumerate(items):
        c = tbl.rows[0].cells[2 * k]
        fill, fg, kick = {"navy": (NAVY_HEX, WHITE, SAND), "sand": (SAND_HEX, NAVY, TERRA),
                          "cream": (CREAM_HEX, NAVY, TERRA)}[style]
        shade(c, fill)
        cell_borders(c, top=("single", 24, TERRA_HEX if style != "navy" else SAND_HEX))
        xml_child(c._tc.get_or_add_tcPr(), "w:vAlign", TCPR_ORDER, val="top")
        lines = [(kicker.upper(), 7.5, kick, True), (title_, 12 if style == "navy" and title_.startswith("Rp") else 11, fg, True)]
        if text:
            lines.append((text, size - 0.5, fg if style == "navy" else INK, False))
        write(c, lines)
    return place(tbl, gap=8)


def callout(kicker, text):
    """Sand note box with a terracotta bar on the left."""
    tbl = new_table(1, [16.6], margins=(140, 220, 140, 220))
    c = tbl.rows[0].cells[0]
    shade(c, CREAM_HEX)
    cell_borders(c, left=("single", 36, TERRA_HEX), top=("single", 4, LINE_HEX), bottom=("single", 4, LINE_HEX),
                 right=("single", 4, LINE_HEX))
    write(c, [(kicker.upper(), 7.5, TERRA, True), (text, 9.5, INK, False)])
    return place(tbl, gap=8)


def rupiah(n):
    return "Rp" + f"{round(n):,}".replace(",", ".")


S = R.summary()
PRICE = rupiah(S["price"])

# ================================================================= content (follows the ToR section order)
add("h1", "Penyusunan Desain Program CBP Rupiah 2027", page_break=True)

add("h2", "Latar Belakang")
add("body", "Penyusunan Program Cinta, Bangga, Paham (CBP) Rupiah 2027 perlu dilakukan secara terarah dan berbasis bukti, "
    "dengan mempertimbangkan hasil pengukuran, perkembangan kebutuhan masyarakat, serta masukan dari berbagai pemangku "
    "kepentingan. Survei Nasional CBP Rupiah dan Survei Tingkat Kelayakan Uang Rupiah menjadi dua instrumen utama untuk "
    "mengevaluasi efektivitas program sekaligus menentukan arah pengembangannya.")
add("body", "Keberhasilan Program CBP Rupiah juga ditentukan oleh efektivitas strategi komunikasi publik serta keselarasan "
    "implementasi antara kantor pusat dan Kantor Perwakilan Bank Indonesia Dalam Negeri (KPwDN). Strategi komunikasi yang tepat "
    "diperlukan agar pesan CBP Rupiah sampai secara efektif ke berbagai segmen masyarakat, sementara pengalaman pelaksanaan di "
    "daerah memastikan desain program relevan dengan karakteristik setiap wilayah.")
add("body", "Untuk itu Departemen Pengelolaan Uang (DPU) menyelenggarakan kegiatan koordinasi dan diskusi selama tiga hari yang "
    "melibatkan pakar survei, akademisi, praktisi komunikasi publik, lembaga publik, dan perwakilan KPwDN. Hasilnya menjadi "
    "landasan desain Program CBP Rupiah 2027, termasuk rumusan kegiatan, sasaran, indikator kinerja, serta pembagian peran dan "
    "rencana tindak lanjut antara kantor pusat dan KPwDN.")
add("body", "Teman Journey, sebagai tim pendukung edukasi CBP Rupiah, mendukung hari kedua dan ketiga kegiatan ini: menghadirkan "
    "narasumber Diskusi Tenaga Ahli, memfasilitasi diskusi panel, dan mengolah seluruh masukan menjadi dokumen output yang "
    "diharapkan dalam Kerangka Acuan Kerja.")

add("h2", "Tujuan dan Sasaran")
add("body", "Kegiatan ini bertujuan menghasilkan rancangan Program CBP Rupiah 2027 yang komprehensif, berbasis bukti, dan selaras "
    "antara kebijakan di kantor pusat dengan implementasi program di KPwDN. Kegiatan dibagi ke dalam tiga fokus pembahasan.",
    keep_next=True)
table([
    ["Hari", "Fokus pembahasan", "Dukungan Teman Journey"],
    ["10 Des", ("Penguatan Survei CBP Rupiah dan Survei Tingkat Kelayakan Uang Rupiah",
                "Praktik terbaik survei nasional: desain sampling, instrumen, pengumpulan data, pengendalian kualitas, dan "
                "rekomendasi penyempurnaan metodologi 2027"),
     "Dipimpin DPU bersama DSta, Beerka, BPS, dan LPS. Tim kami tiba dan menyiapkan hari kedua"],
    ["11 Des", ("Perumusan Strategi Komunikasi CBP Rupiah 2027",
                "Perspektif akademisi, pakar komunikasi publik, dan lembaga publik untuk merumuskan tema, pesan kunci, "
                "segmentasi target audiens, dan kanal komunikasi"),
     "**Menghadirkan 3 narasumber (Sesi 6 sampai 8), memfasilitasi diskusi panel (Sesi 9 dan 10)"],
    ["12 Des", ("Penguatan Implementasi Program di KPwDN",
                "Tantangan, peluang, dan praktik baik edukasi CBP Rupiah di KPwDN, membandingkan KPwDN dengan nilai survei "
                "tertinggi dan terendah, lalu menyempurnakan kegiatan, sasaran, dan indikator per wilayah"),
     "**Memfasilitasi Sesi 11 sampai 14 dan menyusun rangkuman serta rencana tindak lanjut"],
], [1.6, 8.6, 6.4], badge=True, size=9)

add("h2", "Output yang Diharapkan")
add("body", "Kerangka Acuan Kerja menetapkan lima keluaran. Teman Journey menyusun empat di antaranya. Rekomendasi survei "
    "(output 1) dirumuskan DPU dari pembahasan hari pertama.", keep_next=True)
table([
    ["No", "Output dalam Kerangka Acuan Kerja", "Kontribusi Teman Journey"],
    ["1", "Rekomendasi penyempurnaan survei 2027: indikator, cakupan, frekuensi, metodologi, dan peluang kolaborasi",
     "Di luar lingkup kami"],
    ["2", "Rumusan strategi komunikasi CBP Rupiah 2027: tema utama, pesan kunci, segmentasi target audiens, kanal",
     "**Narasumber Sesi 6 sampai 8, fasilitasi Sesi 9 dan 10, laporan rumusan"],
    ["3", "Dokumentasi tantangan dan praktik baik KPwDN, termasuk pembelajaran dari KPwDN dengan nilai survei tertinggi dan terendah",
     "**Fasilitasi Sesi 11 dan 12, matriks perbandingan KPwDN"],
    ["4", "Draf kerangka Program CBP Rupiah 2027: kegiatan, sasaran, dan indikator kinerja per wilayah",
     "**Fasilitasi Sesi 13, penyusunan draf kerangka"],
    ["5", "Rencana tindak lanjut: pembagian peran kantor pusat dan KPwDN, serta garis waktu pelaksanaan",
     "**Fasilitasi Sesi 14, penyusunan rencana tindak lanjut"],
], [1.3, 8.6, 6.7], badge=True, size=9)

add("h2", "Waktu dan Tempat")
add("body", "Kegiatan dilaksanakan di Hotel Movenpick Jimbaran, Bali, pada 10 sampai 12 Desember 2026. Peserta tiba pada "
    "9 Desember dan kembali pada 13 Desember 2026.", keep_next=True)
table([
    ["Tanggal", "Kegiatan", "Waktu"],
    ["Rabu, 9 Desember 2026", "Kedatangan peserta (check-in)", "-"],
    ["Kamis, 10 Desember 2026", "Survei: praktik terbaik dan perbaikan", "08.00-20.45"],
    ["Jumat, 11 Desember 2026", "**Strategi komunikasi", "**08.30-21.00"],
    ["Sabtu, 12 Desember 2026", "**Masukan dan penyelarasan dengan KPwDN", "**08.30-17.15"],
    ["Minggu, 13 Desember 2026", "Kepulangan peserta (check-out paling lambat sekitar 12.00)", "-"],
], [5.0, 8.4, 3.2], align_center=(2,))

add("h2", "Peserta dan Narasumber")
table([
    ["Hari", "Peserta dan narasumber"],
    ["10 Des", "Tim DPU, DSta, Beerka, BPS, dan LPS"],
    ["11 Des", "**Tim DPU, akademisi, pakar komunikasi publik, kementerian/lembaga publik, dan Teman Journey"],
    ["12 Des", "**Tim DPU, KPwDN dengan nilai survei CBP Rupiah tertinggi dan terendah, dan Teman Journey"],
], [1.6, 15.0], badge=True)
add("minor", "Narasumber Diskusi Tenaga Ahli, 11 Desember 2026")
add("body", "Teman Journey menghadirkan tiga narasumber berikut. Paparan mereka menjadi bahan langsung bagi diskusi panel "
    "Sesi 9 dan 10. Setiap narasumber menyerahkan bahan tayang dan catatan 3 sampai 5 rekomendasi kunci untuk Program CBP Rupiah.",
    keep_next=True)
table([
    ["Sesi", "Topik", "Narasumber", "Sudut pandang"],
    ["6", ("Kajian perilaku, literasi, dan edukasi publik terkait rupiah", "09.00-10.15 WITA"),
     ("Dicky C. Pelupessy, S.Psi., M.D.S., Ph.D.", "Akademisi"),
     "Mengapa paham belum tentu berubah perilaku, peran norma sosial dan komunitas, intervensi yang terbukti efektif"],
    ["7", ("Strategi pesan, kanal, dan segmentasi audiens", "10.30-11.45 WITA"),
     ("Danton Sihombing, MFA", "Tenaga ahli komunikasi visual dan branding"),
     "Arsitektur pesan kampanye, identitas visual, bauran kanal, konsistensi pusat dan daerah. Disertai handout kerangka pesan"],
    ["8", ("Praktik baik kampanye dan program publik berskala nasional", "13.45-15.15 WITA"),
     ("Ulfah Mahmudah, M.Psi.", "Kemendikdasmen"),
     "Komunikasi publik dari hulu ke hilir, tata kelola pusat dan daerah, pemantauan hasil program"],
], [1.3, 5.2, 4.6, 5.5], badge=True, size=9)

add("h2", "Metode Pelaksanaan")
add("body", "Sesuai Kerangka Acuan Kerja, setiap hari menerapkan tiga metode:", keep_next=True)
add("bullet", ("Paparan narasumber", True), " pada sesi awal untuk membagikan praktik terbaik dan hasil kajian.")
add("bullet", ("Tanya jawab", True), " seusai setiap paparan.")
add("bullet", ("Diskusi panel", True), " pada sesi akhir untuk merumuskan perbaikan survei dan strategi komunikasi.")
add("body", "Pada 12 Desember, KPwDN terundang menyampaikan masukan, tantangan, dan praktik baik dalam dua sesi. Selanjutnya "
    "peserta bersama-sama menyempurnakan kegiatan, sasaran, dan indikator kinerja per wilayah.")
add("minor", "Pendekatan fasilitasi Teman Journey")
add("bullet", ("Mulai dari bukti", True), ". Setiap panel dibuka dengan ringkasan temuan narasumber dan data survei yang relevan, "
    "supaya rumusan berpijak pada data, bukan hanya pendapat.")
add("bullet", ("Alat bantu yang terstruktur", True), ". Papan pesan (tema, pesan kunci, pesan turunan), matriks segmen dan kanal, "
    "serta matriks perbandingan KPwDN. Hasilnya langsung tercatat dalam format yang siap diolah.")
add("bullet", ("Semua peserta bersuara", True), ". Kerja kelompok kecil dan pemungutan suara prioritas, sehingga masukan "
    "KPwDN dari wilayah dengan nilai survei rendah juga terdengar.")
add("bullet", ("Rangkuman harian", True), ". Setiap akhir hari kami menyampaikan rangkuman singkat kepada Tim DPU agar hari "
    "berikutnya bisa langsung melanjutkan.")

add("h2", "Rincian Agenda per Hari")
add("minor", "Kamis, 10 Desember 2026: Survei")
add("body", "Hari pertama dipimpin DPU bersama DSta, Beerka, BPS, dan LPS. Tim Teman Journey tiba di Bali dan menyiapkan "
    "sesi hari kedua.", keep_next=True)
table([
    ["Waktu", "Agenda"],
    ["08.00-08.30", "Registrasi peserta"],
    ["08.30-09.00", "Pembukaan dan pengantar (Pimpinan DPU)"],
    ["09.00-10.30", "Sesi 1: Praktik terbaik survei nasional (desain sampling, kuesioner, pengumpulan data, kontrol kualitas)"],
    ["10.45-12.00", "Sesi 2: Praktik terbaik pelaksanaan survei dan pengukuran tingkat kelayakan uang"],
    ["13.30-15.00", "Sesi 3: Praktik terbaik survei dan praktik terkini"],
    ["15.15-17.15", "Sesi 4: Diskusi panel, identifikasi perbaikan survei CBP Rupiah dan survei kelayakan uang 2027"],
    ["19.15-20.45", "Sesi 5: Lanjutan diskusi panel"],
], [2.6, 14.0], size=9)
add("minor", "Jumat, 11 Desember 2026: Strategi Komunikasi")
table([
    ["Waktu", "Agenda", "Peran Teman Journey"],
    ["08.30-09.00", "Registrasi", "Memastikan narasumber hadir dan bahan tayang siap"],
    ["09.00-10.15", "Sesi 6: Kajian perilaku, literasi, dan edukasi publik terkait rupiah (akademisi)", "Narasumber dari kami, notulensi"],
    ["10.30-11.45", "Sesi 7: Strategi pesan, kanal, dan segmentasi audiens (pakar komunikasi)", "Narasumber dari kami, notulensi"],
    ["13.45-15.15", "Sesi 8: Praktik baik kampanye dan program publik berskala nasional (kementerian/lembaga)",
     "Narasumber dari kami, notulensi"],
    ["15.30-17.30", "**Sesi 9: Diskusi panel, merumuskan tema, pesan kunci, target audiens, dan kanal CBP Rupiah 2027",
     "**Memandu panel dengan papan pesan dan matriks segmen-kanal"],
    ["19.30-21.00", "**Sesi 10: Lanjutan diskusi panel", "**Memandu prioritas dan merangkum rumusan sementara"],
], [2.6, 8.2, 5.8], size=9)
add("body", "Jeda: coffee break 10.15-10.30 dan 15.15-15.30, ISHOMA termasuk Salat Jumat 11.45-13.45, ISHOMA 17.30-19.30.")
add("minor", "Sabtu, 12 Desember 2026: KPwDN")
table([
    ["Waktu", "Agenda", "Peran Teman Journey"],
    ["08.30-09.00", "Registrasi", "Menyiapkan matriks perbandingan KPwDN"],
    ["09.00-10.30", "**Sesi 11: Masukan, tantangan, dan praktik baik pelaksanaan program di KPwDN",
     "**Memandu berbagi cerita, mengisi matriks KPwDN tertinggi dan terendah"],
    ["10.45-12.00", "**Sesi 12: Lanjutan masukan, tantangan, dan praktik baik di KPwDN", "**Lanjutan fasilitasi dan sintesis temuan"],
    ["14.00-15.30", "**Sesi 13: Penyempurnaan kegiatan, sasaran, dan indikator kinerja program per wilayah",
     "**Memandu kerja kelompok per wilayah"],
    ["15.45-17.15", "**Sesi 14: Wrap up, rencana dan tindak lanjut", "**Memaparkan rangkuman dua hari dan draf pembagian peran"],
], [2.6, 8.2, 5.8], size=9)
add("body", "Jeda: coffee break 10.30-10.45 dan 15.30-15.45, ISHOMA 12.00-14.00.")

add("h2", "Ruang Lingkup Dukungan Teman Journey")
cards([
    ("cream", "Kegiatan", "Diskusi Tenaga Ahli dan Penyelarasan KPwDN", "Output 2 sampai 5 Kerangka Acuan Kerja"),
    ("sand", "Waktu dan tempat", "11 dan 12 Desember 2026", "Hotel Movenpick Jimbaran, Bali. Tim tiba 10 Desember"),
    ("navy", "Nilai penawaran", PRICE, "Tidak dikenai PPN. Rincian di bagian Proposal Anggaran"),
])
cards([
    ("cream", "Peran 1", "Kurasi narasumber",
     "Memilih dan menghadirkan akademisi, pakar komunikasi, dan narasumber kementerian. Menyusun lingkup kerja, memberi "
     "arahan, dan meninjau bahan tayang agar saling menyambung."),
    ("sand", "Peran 2", "Fasilitasi diskusi panel",
     "Tiga psikolog memandu Sesi 9 dan 10 (11 Desember) serta Sesi 11 sampai 14 (12 Desember) dengan alat bantu yang "
     "terstruktur."),
    ("cream", "Peran 3", "Pengolahan dan pelaporan",
     "Notulensi, sintesis, laporan rumusan strategi komunikasi, draf kerangka program 2027, dan rencana tindak lanjut."),
])

add("h2", "Jadwal Kerja")
table([
    ["Tanggal", "Kegiatan", "Keluaran"],
    ["1-4 Des", "Penandatanganan lingkup kerja narasumber, rapat persiapan dengan Tim DPU", "Lingkup kerja dan rundown final"],
    ["7 Des", "Narasumber mengirim draf bahan tayang, Teman Journey meninjau", "Masukan untuk narasumber"],
    ["9 Des", "Bahan tayang final, alat bantu diskusi siap", "Paket bahan diskusi"],
    ["11-12 Des", "**Pelaksanaan Diskusi Tenaga Ahli dan penyelarasan KPwDN", "**Notulensi dan rangkuman harian"],
    ["18 Des", "Draf laporan diserahkan ke Tim DPU", "Draf laporan"],
    ["23 Des", "Laporan akhir setelah masukan Tim DPU", "**Laporan akhir dan lampiran"],
], [2.6, 8.4, 5.6], badge=True)

add("h2", "Hasil yang Diterima Bank Indonesia")
table([
    ["Dokumen", "Isi"],
    [("Laporan rumusan strategi komunikasi 2027", "Output 2"),
     "Tema utama, pesan kunci dan turunannya, segmen target audiens, bauran kanal, beserta dasar bukti dari Sesi 6 sampai 8"],
    [("Dokumentasi praktik baik dan tantangan KPwDN", "Output 3"),
     "Matriks perbandingan KPwDN dengan nilai survei tertinggi dan terendah, pelajaran yang bisa diterapkan"],
    [("Draf kerangka Program CBP Rupiah 2027", "Output 4"),
     "Rancangan kegiatan, sasaran, dan indikator kinerja dengan penyesuaian per wilayah"],
    [("Rencana tindak lanjut", "Output 5"), "Pembagian peran kantor pusat dan KPwDN, serta garis waktu pelaksanaan 2027"],
    [("Lampiran", "Pendukung"),
     "Notulensi Sesi 6 sampai 14, bahan tayang dan catatan rekomendasi narasumber, foto hasil alat bantu diskusi"],
], [6.2, 10.4])

add("h2", "Tim Pelaksana")
add("body", "Kegiatan ditangani tim inti Teman Journey yang berlatar belakang psikologi dan berpengalaman memfasilitasi "
    "diskusi kelompok.", keep_next=True)
table([
    ["Nama", "Peran"],
    [("Rina Erithrina", "Direktur PT Indo Medika Resolusi"), "Penanggung jawab kerja sama dan narahubung dengan Tim DPU"],
    [("Riskia Ramadhina Sukriananda", "Psikolog, Universitas Indonesia"), "Fasilitator utama dan penanggung jawab laporan"],
    [("Rizkita Chaerunissa", "Fasilitator"), "Fasilitator panel, penyusun draf kerangka program dan rencana tindak lanjut"],
    [("Vania", "Fasilitator"), "Fasilitator pendamping, notulensi dan dokumentasi"],
], [6.6, 10.0])

add("h2", "Kerahasiaan Data")
add("body", "Data survei, materi internal, dan hasil diskusi hanya digunakan untuk keperluan penyusunan desain Program CBP Rupiah "
    "2027 dan hanya diserahkan kepada Bank Indonesia. Narasumber terikat lingkup kerja yang sama. Psikolog Teman Journey bekerja "
    "sesuai Kode Etik Psikologi Indonesia (HIMPSI), dan data pribadi peserta dikelola sesuai UU No. 27 Tahun 2022 tentang "
    "Pelindungan Data Pribadi.")

# ---------------------------------------------------------------- budget
add("h2", "Proposal Anggaran", page_break=True)
rows = [["Kode", "Komponen", "Volume", "Harga satuan", "Jumlah"]]
groups = []
for g, gname in R.GROUPS.items():
    groups.append(len(rows))
    rows.append([g, gname, "", "", ""])
    for l in [l for l in R.LINES if l[1] == g]:
        code, _, name, detail, qty, qu, frq, fu = l[:8]
        rows.append([code, (name, detail), f"{qty} {qu} x {frq} {fu}", rupiah(R.unit_price(l)), rupiah(R.total(l, "price"))])
rows.append(["", "**Subtotal", "", "", "**" + rupiah(S["subtotal"])])
rows.append(["", "Biaya manajemen dan koordinasi (10%)", "", "", rupiah(S["fee"])])
table(rows, [1.1, 7.4, 3.2, 2.3, 2.6], badge=True, groups=tuple(groups), total=("TOTAL ANGGARAN*", PRICE),
      align_right=(3, 4), align_center=(2,), size=8.5, margins=(50, 110, 50, 110))
add("body", "*Teman Journey bukan Pengusaha Kena Pajak, sehingga penawaran ini tidak dikenai PPN. Honorarium narasumber sudah "
    "termasuk penyusunan bahan tayang dan dikenai pajak sesuai ketentuan yang berlaku.")

add("h2", "Ketentuan")
for line in [
    "Akomodasi hotel dan konsumsi tim Teman Journey dan narasumber selama kegiatan disediakan oleh panitia Bank Indonesia di "
    "Hotel Movenpick Jimbaran.",
    "Tiket pesawat pulang-pergi Jakarta-Bali dan transportasi lokal di Bali untuk 3 tim Teman Journey dan 3 narasumber "
    "diatur oleh Teman Journey.",
    "Perubahan narasumber atau jadwal dikoordinasikan bersama Tim DPU paling lambat 7 hari sebelum kegiatan.",
    "Pembayaran dilakukan sekali setelah laporan akhir diserahkan, sesuai ketentuan dalam SPK.",
    "Penawaran berlaku 30 hari sejak tanggal proposal.",
]:
    add("bullet", line)

# House style: no long dashes, semicolons or arrows in client text.
BANNED = "—–;→"
bad = [p.text for p in d.paragraphs if any(ch in p.text for ch in BANNED)]
bad += [c.text for t in d.tables for row in t.rows for c in row.cells if any(ch in c.text for ch in BANNED)]
for b in bad:
    print("WARNING banned character:", b[:90])

apPr = anchor.find(qn("w:pPr"))
if apPr is not None:
    ppr_flag(apPr, "w:pageBreakBefore")

# ---------------------------------------------------------------- cover image
swapped = False
for section in d.sections:
    for hdr in (section.first_page_header, section.header):
        for rel in hdr.part.rels.values():
            if rel.reltype.endswith("/image") and rel.target_ref.endswith("image7.png"):
                rel.target_part._blob = COVER.read_bytes()
                swapped = True
assert swapped, "cover image not found"

toc = next(el for el in body if el.tag == qn("w:sdt"))
el = toc.getnext()
while el is not None and el.tag == qn("w:p") and not "".join(t.text or "" for t in el.iter(qn("w:t"))).strip() \
        and el.find(".//" + qn("w:br")) is None:
    nxt = el.getnext()
    body.remove(el)
    el = nxt

for instr in body.iter(qn("w:instrText")):
    if instr.text and instr.text.strip().startswith("TOC"):
        instr.text = ' TOC \\o "1-2" \\h \\z \\u '

d.core_properties.title = "Proposal Penyusunan Desain Program CBP Rupiah 2027 - Bank Indonesia"
d.save(out)
print("saved", out, "| total", PRICE)
