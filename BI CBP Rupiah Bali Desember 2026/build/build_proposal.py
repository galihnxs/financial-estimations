"""Builds the Teman Journey proposal to Bank Indonesia (DPU) for the CBP Rupiah 2027 design program. TJ supports 11 Des (top-down) and 12 Des (bottom-up). 10 Des is DPU's survey day, outside our scope.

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

# Keep the training photo from the template's product section, then drop that section: it is rebuilt below.
prod_h1 = next(p for p in d.paragraphs if p.text.strip() == "Produk")._p
photo_run = copy.deepcopy(next(r for r in body.iter(qn("w:r")) if r.find(".//" + qn("w:drawing")) is not None
                               and r.find(".//" + qn("w:drawing")) is not None))
el = prod_h1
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
    rows[0] = header (navy, white text). Body rows zebra cream/white with sand hairlines, no coloured outline.
    badge: first column becomes a sand chip with terracotta bold text (codes, numbers, days).
    groups: indexes of rows that are section bands (sand fill, navy bold, merged across).
    total: (label, value) appended as a navy row with sand text.
    A cell value can be a string, "**bold" string, or (title, subtitle)."""
    all_rows = rows + ([None] if total else [])
    tbl = new_table(len(all_rows), widths_cm, borders={
        "bottom": ("single", 6, LINE_HEX), "insideH": ("single", 4, LINE_HEX)},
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

# ================================================================= products and services (Bank Indonesia view)
def photo(caption):
    para = copy.deepcopy(T["body"])
    for child in list(para):
        if child.tag != qn("w:pPr"):
            para.remove(child)
    ppr = para.find(qn("w:pPr"))
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "center")
    ppr.append(jc)
    ppr_flag(ppr, "w:keepNext")
    run = copy.deepcopy(photo_run)
    anc = run.find(".//" + qn("wp:anchor"))
    if anc is not None:  # the template photo floats; make it inline so it sits above its caption
        inline = OxmlElement("wp:inline")
        for tag in ("wp:extent", "wp:docPr", "wp:cNvGraphicFramePr", "a:graphic"):
            child = anc.find(qn(tag))
            if child is not None:
                inline.append(child)
        anc.getparent().replace(anc, inline)
    para.append(run)
    anchor.addprevious(para)
    caption_par(caption)


def picture(path, width_cm, caption):
    """An image file from build/, centred, kept with its italic caption."""
    p = d.add_paragraph()
    p.alignment = 1
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_before = Pt(6)
    p.add_run().add_picture(str(Path(__file__).resolve().parent / path), width=Cm(width_cm))
    anchor.addprevious(p._p)
    caption_par(caption)


def caption_par(caption):
    cap = add("body", caption)
    cpr = cap.find(qn("w:pPr"))
    j2 = OxmlElement("w:jc")
    j2.set(qn("w:val"), "center")
    cpr.append(j2)
    for r in cap.iter(qn("w:rPr")):
        i = OxmlElement("w:i")
        r.append(i)


add("h1", "Produk dan Layanan", page_break=True)
add("body", "Teman Journey mendampingi organisasi dalam empat lini layanan, mulai dari mengukur kondisi awal, mengembangkan "
    "kapasitas, dan menjaga kesejahteraan pegawai, sampai mengevaluasi program. Seluruh layanan ditangani psikolog yang "
    "tersertifikasi HIMPSI, dan setiap keluaran kami susun supaya dapat langsung dipakai untuk mengambil keputusan.",
    keep_next=True)
cards([
    ("cream", "Lini 1", "Asesmen dan Pemetaan Talenta",
     "Seleksi dan fit and proper test, asesmen manajerial, pemetaan talenta, serta pemeriksaan kesehatan mental (MHCU)."),
    ("sand", "Lini 2", "Pembelajaran dan Psikoedukasi",
     "Program pelatih untuk kantor pusat dan kantor perwakilan, workshop, dan narasumber, lengkap dengan laporan dampak."),
])
cards([
    ("sand", "Lini 3", "Kesejahteraan Pegawai",
     "Program EAP, konseling individual maupun kelompok, dan psikolog yang hadir di kantor."),
    ("navy", "Lini 4", "Konsultasi dan Evaluasi Program",
     "Survei dan FGD, panel tenaga ahli, penyusunan desain program, hingga juri kompetisi."),
])

add("h2", "Rekam Jejak bersama Bank Indonesia")
add("body", "Bank Indonesia adalah mitra utama Teman Journey, dan melalui program Cinta, Bangga, Paham Rupiah kami sudah terbiasa "
    "bekerja dengan DPU dan kantor perwakilan, termasuk memahami kebutuhan pegawai yang bertugas di daerah.", keep_next=True)
table([
    ["Program", "Satuan kerja", "Yang kami kerjakan"],
    [("Edukasi Cinta, Bangga, Paham Rupiah", "Pembelajaran"), "DPU, kantor pusat dan kantor perwakilan",
     "Melatih duta dan pendidik agar dapat mengajarkan literasi rupiah dengan metode kreatif yang berbasis pengalaman"],
    [("Program kesejahteraan pegawai", "Kesejahteraan pegawai"), "KPw Sibolga",
     "Paket EAP untuk pegawai kantor daerah yang jauh dari keluarga dan sulit menjangkau psikolog"],
    [("Evaluasi Implementasi Program CBP Rupiah 2026", "Konsultasi, proposal ini"), "**DPU",
     "**Survei 46 KPwDN, FGD, narasumber Diskusi Tenaga Ahli, fasilitasi panel, dan laporan"],
], [5.4, 4.0, 7.2], size=9)
picture("photo_bi_duta_muda.jpg", 15.5,
        "Pemilihan Duta Muda dan Duta Guru Cinta, Bangga, Paham Rupiah 2025: publikasi, final, penjurian, dan sesi "
        "bersama Teman Journey")
add("body", "Di luar Bank Indonesia, kami bekerja sama dengan Kemendikdasmen dalam pelatihan kesejahteraan psikologis guru "
    "pada 9-12 Desember 2025, dan dengan Pemerintah Kabupaten Tuban dalam pelatihan guru PAUD.", keep_next=True)
picture("photo_pelatihan.jpg", 13.0,
        "Pelatihan Kesejahteraan Psikologis Guru bersama Kemendikdasmen (kiri) dan lokakarya experiential Teman Journey (kanan)")
photo("Pelatihan guru PAUD se-Kabupaten Tuban")

add("h2", "Layanan yang Dapat Kami Berikan")
add("body", "Tabel berikut merangkum layanan yang paling relevan bagi Bank Indonesia, beserta keluaran yang diterima di setiap "
    "layanan. Lingkup dan harga disesuaikan dengan kebutuhan satuan kerja.", keep_next=True)
svc = [["Lini", "Layanan dan isi", "Yang diterima Bank Indonesia"]]
svc_groups = []
for code, band, items in [
    ("1", "Asesmen dan Pemetaan Talenta", [
        (("Asesmen seleksi dan fit and proper test", "Penyesuaian kompetensi dan rubrik, tes BFI dan DISC, LGD, wawancara psikolog"),
         "Laporan komprehensif dan rekomendasi per kandidat"),
        (("Asesmen manajerial dan eksekutif", "Wawancara mendalam, dan untuk jenjang eksekutif ditambah simulasi bisnis dengan dua psikolog"),
         "Laporan serta rekomendasi pengembangan per peserta"),
        (("Pemetaan talenta", "Tes daring untuk ribuan pegawai, analisis profil per unit, talent box bersama data kinerja"),
         "Dashboard skor, laporan pemetaan, dan paparan psikolog"),
        (("Mental Health Check Up (MHCU)", "Dari skrining DASS-21 sampai lima instrumen klinis dengan konseling 30 atau 60 menit"),
         "Laporan personal bagi pegawai dan laporan agregat bagi unit SDM"),
    ]),
    ("2", "Pembelajaran dan Psikoedukasi", [
        (("Program pelatih kantor pusat (ToT)", "3 hari, hingga 40 peserta"), "Asesmen pra dan pasca serta laporan dampak"),
        (("Program pelatih regional untuk KPwDN", "1 hari, hingga 30 peserta"), "Asesmen pra dan pasca serta laporan dampak"),
        (("Workshop dan narasumber", "Lingkungan kerja yang sehat, wellbeing berbasis seni, team building, webinar"),
         "Materi, lembar kerja, dan dokumentasi kegiatan"),
    ]),
    ("3", "Kesejahteraan Pegawai", [
        (("Program EAP", "Kuota konseling daring, MHCU berkala, dan webinar psikoedukasi"), "Laporan agregat setiap kuartal"),
        (("Konseling kelompok dan psikolog di lokasi", "Sesi kelompok 5 sampai 8 orang, atau psikolog hadir 6 jam di kantor"),
         "Catatan tindak lanjut dan rujukan bagi unit SDM"),
    ]),
    ("4", "Konsultasi dan Evaluasi Program", [
        (("Survei dan FGD", "Desain instrumen, fasilitasi daring atau luring, pengolahan transkrip"), "Laporan sintesis temuan"),
        (("Panel tenaga ahli dan desain program", "Kurasi narasumber, fasilitasi panel, penyusunan kerangka program"),
         "Dokumen rumusan dan rencana tindak lanjut"),
        (("Juri ahli kompetisi", "Juri psikolog bersama juri bidang, rubrik penilaian, hadir di hari acara"),
         "Hasil penilaian dan catatan dewan juri"),
    ]),
]:
    svc_groups.append(len(svc))
    svc.append([code, band, ""])
    for what, result in items:
        svc.append(["", what, result])
table(svc, [1.1, 9.0, 6.5], badge=True, groups=tuple(svc_groups), size=8.5, keep=False, margins=(45, 120, 45, 120))

add("h2", "Cara Kami Mendampingi Bank Indonesia")
add("body", "Bagi kami, hasil yang baik lahir dari kerja sama yang tertata. Selama proyek, Tim DPU dapat mengandalkan hal-hal "
    "berikut.", keep_next=True)
table([
    ["Komitmen", "Yang Bank Indonesia dapatkan"],
    [("Narahubung tetap", "Satu pintu"), "Rina Erithrina sebagai penanggung jawab kerja sama, didampingi koordinator proyek "
     "untuk urusan harian"],
    [("Persiapan bersama", "Sebelum kegiatan"), "Rapat persiapan dan kalibrasi, sehingga lingkup dan bentuk keluaran sudah "
     "disepakati sejak awal"],
    [("Kabar berkala", "Selama proyek"), "Rangkuman harian selama kegiatan, lalu pembaruan status setiap pekan sampai "
     "laporan akhir diserahkan"],
    [("Mutu laporan", "Sebelum diserahkan"), "Setiap laporan ditinjau oleh psikolog penanggung jawab"],
    [("Evaluasi pascaproyek", "Setelah laporan akhir"), "Rapat evaluasi untuk mencatat masukan Tim DPU bagi kerja sama berikutnya"],
], [5.0, 11.6], size=9)
callout("Dukungan lanjutan 2027",
        "Setelah desain Program CBP Rupiah 2027 disepakati, kami siap mendampingi pelaksanaannya. Pelatih di kantor pusat dan "
        "KPwDN dapat kami siapkan melalui program pelatih yang dilengkapi asesmen pra dan pasca, sehingga dampak edukasi "
        "terukur sejak tahun pertama. Kami juga dapat menyediakan program kesejahteraan bagi pegawai KPwDN.")

# ================================================================= content (follows the ToR section order)
add("h1", "Evaluasi Implementasi Program Cinta Bangga Paham Rupiah Bank Indonesia 2026", page_break=True)

add("h2", "Latar Belakang")
add("body", "Program Cinta, Bangga, Paham (CBP) Rupiah 2027 perlu disusun secara terarah dan berbasis bukti, "
    "dengan mempertimbangkan hasil pengukuran, perkembangan kebutuhan masyarakat, serta masukan dari berbagai pemangku "
    "kepentingan. Survei Nasional CBP Rupiah dan Survei Tingkat Kelayakan Uang Rupiah menjadi dua instrumen utama untuk "
    "mengevaluasi efektivitas program sekaligus menentukan arah pengembangannya.")
add("body", "Keberhasilan Program CBP Rupiah juga ditentukan oleh efektivitas strategi komunikasi publik serta keselarasan "
    "implementasi antara kantor pusat dan Kantor Perwakilan Bank Indonesia Dalam Negeri (KPwDN). Strategi komunikasi yang tepat "
    "diperlukan agar pesan CBP Rupiah sampai secara efektif ke berbagai segmen masyarakat, sementara pengalaman pelaksanaan di "
    "daerah dibutuhkan agar desain program sesuai dengan karakteristik tiap wilayah.")
add("body", "Untuk itu, Departemen Pengelolaan Uang (DPU) menyelenggarakan kegiatan koordinasi dan diskusi selama tiga hari yang "
    "melibatkan pakar survei, akademisi, praktisi komunikasi publik, lembaga publik, dan perwakilan KPwDN. Hasilnya akan menjadi "
    "landasan desain Program CBP Rupiah 2027, termasuk rumusan kegiatan, sasaran, indikator kinerja, serta pembagian peran dan "
    "rencana tindak lanjut antara kantor pusat dan KPwDN.")
add("body", "Teman Journey, sebagai tim pendukung edukasi CBP Rupiah, mendukung kegiatan ini dalam tiga tahap. Sebelum kegiatan, "
    "kami menghimpun pengalaman implementasi dari 46 KPwDN melalui survei refleksi dan evaluasi, lalu mendalaminya lewat FGD "
    "daring dengan enam KPwDN. Di Bali, kami mendampingi dua hari pembahasan. Pada 11 Desember kami menghimpun masukan "
    "top-down dari narasumber Diskusi Tenaga Ahli dan Tim DPU, lalu pada 12 Desember masukan bottom-up dari KPwDN. Setelah kegiatan, kami mengolah seluruh masukan menjadi dokumen output yang diharapkan dalam Kerangka "
    "Acuan Kerja. Laporan akhirnya kami serahkan pada 23 Desember.")

add("h2", "Tujuan dan Sasaran")
add("body", "Kegiatan ini bertujuan menghasilkan rancangan Program CBP Rupiah 2027 yang berbasis bukti dan menyelaraskan "
    "kebijakan di kantor pusat dengan implementasi program di KPwDN. Dukungan Teman Journey mencakup dua hari yang saling "
    "melengkapi. Hari pertama menghimpun arah dari atas, yaitu kajian para ahli dan kebijakan kantor pusat. Hari kedua "
    "menghimpun pengalaman dari bawah, yaitu pelaksanaan program di KPwDN. Keduanya dipertemukan dalam satu rancangan "
    "program.", keep_next=True)
table([
    ["Hari", "Fokus pembahasan", "Dukungan Teman Journey"],
    ["11 Des", ("Masukan top-down: Perumusan Strategi Komunikasi CBP Rupiah 2027",
                "Perspektif akademisi, pakar komunikasi publik, lembaga publik, dan kebijakan DPU untuk merumuskan tema, "
                "pesan kunci, segmentasi target audiens, dan kanal komunikasi"),
     "**Menghadirkan 3 narasumber (Sesi 6 sampai 8), memfasilitasi diskusi panel (Sesi 9 dan 10)"],
    ["12 Des", ("Masukan bottom-up: Penguatan Implementasi Program di KPwDN",
                "Tantangan, peluang, dan praktik baik edukasi CBP Rupiah di KPwDN, membandingkan KPwDN dengan nilai survei "
                "tertinggi dan terendah, lalu menyempurnakan kegiatan, sasaran, dan indikator per wilayah"),
     "**Menyajikan sintesis survei 46 KPwDN dan FGD, memfasilitasi Sesi 11 sampai 14, menyusun rencana tindak lanjut"],
], [1.6, 8.6, 6.4], badge=True, size=9)

add("h2", "Output yang Diharapkan")
add("body", "Teman Journey menyusun output 2 sampai 5 dalam Kerangka Acuan Kerja. Penomoran berikut mengikuti Kerangka Acuan "
    "Kerja.", keep_next=True)
table([
    ["No", "Output dalam Kerangka Acuan Kerja", "Kontribusi Teman Journey"],
    ["2", "Rumusan strategi komunikasi CBP Rupiah 2027: tema utama, pesan kunci, segmentasi target audiens, kanal",
     "**Masukan top-down 11 Des: narasumber Sesi 6 sampai 8, fasilitasi Sesi 9 dan 10, laporan rumusan"],
    ["3", "Dokumentasi tantangan dan praktik baik KPwDN, termasuk pembelajaran dari KPwDN dengan nilai survei tertinggi dan terendah",
     "**Masukan bottom-up: survei 46 KPwDN dan FGD enam KPwDN sebelum kegiatan, fasilitasi Sesi 11 dan 12 pada 12 Des, "
     "matriks perbandingan KPwDN"],
    ["4", "Draf kerangka Program CBP Rupiah 2027: kegiatan, sasaran, dan indikator kinerja per wilayah",
     "**Fasilitasi Sesi 13, penyusunan draf kerangka"],
    ["5", "Rencana tindak lanjut: pembagian peran kantor pusat dan KPwDN, serta garis waktu pelaksanaan",
     "**Fasilitasi Sesi 14, penyusunan rencana tindak lanjut"],
], [1.3, 8.6, 6.7], badge=True, size=9)

add("h2", "Waktu dan Tempat")
add("body", "Sesi yang didampingi Teman Journey berlangsung di Hotel Movenpick Jimbaran, Bali, pada 11 dan 12 Desember 2026.",
    keep_next=True)
table([
    ["Tanggal", "Kegiatan", "Waktu"],
    ["Jumat, 11 Desember 2026", "**Masukan top-down: strategi komunikasi", "**08.30-21.00"],
    ["Sabtu, 12 Desember 2026", "**Masukan bottom-up: penyelarasan dengan KPwDN", "**08.30-17.15"],
], [5.0, 8.4, 3.2], align_center=(2,))

add("h2", "Peserta dan Narasumber")
table([
    ["Hari", "Peserta dan narasumber"],
    ["11 Des", "**Tim DPU, akademisi, pakar komunikasi publik, kementerian/lembaga publik, dan Teman Journey"],
    ["12 Des", "**Tim DPU, KPwDN dengan nilai survei CBP Rupiah tertinggi dan terendah, dan Teman Journey"],
], [1.6, 15.0], badge=True)
add("minor", "Narasumber Diskusi Tenaga Ahli, 11 Desember 2026")
add("body", "Tiga narasumber berikut dihadirkan oleh Teman Journey, dan paparan mereka akan menjadi bahan langsung bagi "
    "diskusi panel Sesi 9 dan 10. Setiap narasumber menyerahkan bahan tayang dan catatan 3 sampai 5 rekomendasi kunci untuk Program CBP Rupiah.",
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
add("body", "Dua hari pembahasan sengaja disusun dari dua arah:", keep_next=True)
add("bullet", ("11 Desember, top-down", True), ": narasumber memaparkan kajian dan praktik baik, peserta bertanya jawab "
    "seusai setiap paparan, lalu diskusi panel merumuskan arah strategi komunikasi dari sudut pandang ahli dan kantor pusat.")
add("bullet", ("12 Desember, bottom-up", True), ": KPwDN menyampaikan pengalaman pelaksanaan di wilayahnya, berangkat dari "
    "hasil survei 46 KPwDN dan FGD. Arah dari 11 Desember kemudian diuji dan disesuaikan dengan kondisi lapangan.")
add("minor", "Pendekatan fasilitasi Teman Journey")
add("bullet", ("Mulai dari bukti", True), ": panel 11 Desember dibuka dengan ringkasan temuan narasumber, sedangkan sesi "
    "12 Desember dibuka dengan hasil survei dan FGD KPwDN, supaya rumusan berpijak pada data.")
add("bullet", ("Alat bantu yang terstruktur", True), ": papan pesan yang memetakan tema sampai pesan turunannya dan matriks "
    "segmen-kanal pada 11 Desember, lalu matriks perbandingan KPwDN pada 12 Desember. Hasilnya langsung tercatat dalam "
    "format yang siap diolah.")
add("bullet", ("Semua peserta bersuara", True), ": kami memakai kerja kelompok kecil dan pemungutan suara prioritas, sehingga "
    "masukan KPwDN dari wilayah dengan nilai survei rendah juga terdengar.")
add("bullet", ("Rangkuman harian", True), ": setiap akhir hari kami menyampaikan rangkuman singkat kepada Tim DPU, agar "
    "pembahasan hari berikutnya bisa langsung dimulai dari situ.")

add("h2", "Rincian Agenda per Hari")
add("minor", "Jumat, 11 Desember 2026: Masukan Top-Down, Strategi Komunikasi")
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
add("minor", "Sabtu, 12 Desember 2026: Masukan Bottom-Up dari KPwDN")
table([
    ["Waktu", "Agenda", "Peran Teman Journey"],
    ["08.30-09.00", "Registrasi", "Menyiapkan matriks perbandingan KPwDN dari hasil survei dan FGD"],
    ["09.00-10.30", "**Sesi 11: Masukan, tantangan, dan praktik baik pelaksanaan program di KPwDN",
     "**Membuka dengan sintesis survei dan FGD, lalu memandu berbagi cerita"],
    ["10.45-12.00", "**Sesi 12: Lanjutan masukan, tantangan, dan praktik baik di KPwDN", "**Lanjutan fasilitasi dan sintesis temuan"],
    ["14.00-15.30", "**Sesi 13: Penyempurnaan kegiatan, sasaran, dan indikator kinerja program per wilayah",
     "**Memandu kerja kelompok per wilayah"],
    ["15.45-17.15", "**Sesi 14: Wrap up, rencana dan tindak lanjut", "**Memaparkan rangkuman dua hari dan draf pembagian peran"],
], [2.6, 8.2, 5.8], size=9)
add("body", "Jeda: coffee break 10.30-10.45 dan 15.30-15.45, ISHOMA 12.00-14.00.")

add("h2", "Ruang Lingkup Dukungan Teman Journey")
cards([
    ("cream", "Kegiatan", "Pra-kegiatan, Diskusi Tenaga Ahli, dan Penyelarasan KPwDN", "Output 2 sampai 5 Kerangka Acuan Kerja"),
    ("sand", "Waktu dan tempat", "1 sampai 23 Desember 2026", "Survei dan FGD daring, lalu Hotel Movenpick Jimbaran, Bali"),
    ("navy", "Nilai penawaran", PRICE, "Tidak dikenai PPN. Dibayar dalam dua termin"),
])
cards([
    ("cream", "Tahap 1, 1-9 Des", "Pra-kegiatan",
     "Survei refleksi dan evaluasi implementasi ke 46 KPwDN, FGD daring dengan enam KPwDN, dan laporan sintesis sebagai "
     "bahan sesi 12 Desember."),
    ("sand", "Tahap 2, 11-12 Des", "Pelaksanaan",
     "Masukan top-down dari tiga narasumber dan panel Sesi 9 dan 10, lalu masukan bottom-up dari KPwDN pada Sesi 11 "
     "sampai 14, dipandu tiga psikolog."),
    ("cream", "Tahap 3, 13-23 Des", "Pelaporan",
     "Notulensi, sintesis, laporan rumusan strategi komunikasi, draf kerangka program 2027, dan rencana tindak lanjut."),
])
add("minor", "Tahap 1: survei dan FGD KPwDN")
add("body", "Sesuai pembahasan dengan Tim DPU, survei refleksi dan evaluasi implementasi program sudah kami sebarkan ke 46 KPwDN. "
    "Hasilnya kami dalami melalui FGD daring pada 3 dan 4 Desember dengan tiga KPwDN yang pelaksanaannya sudah optimal dan "
    "tiga KPwDN yang perlu lebih optimal. Sintesis keduanya menjadi bahan pembuka Sesi 11 sampai 14, sehingga diskusi pada "
    "12 Desember langsung berangkat dari data lapangan. Laporan sintesisnya kami serahkan pada 9 Desember.", keep_next=True)
table([
    ["Langkah", "Kegiatan", "Keluaran"],
    ["1", ("Survei refleksi dan evaluasi", "46 KPwDN"),
     "Gambaran pelaksanaan program, hambatan, dan praktik baik dari sudut pandang setiap KPwDN"],
    ["2", ("Pengolahan data survei", "Per wilayah"), "Peta temuan dan dasar pemilihan topik FGD"],
    ["3", ("FGD daring", "3 KPwDN optimal dan 3 KPwDN yang perlu lebih optimal, 3-4 Des"),
     "Penjelasan di balik angka: apa yang berhasil, apa yang menghambat, dan dukungan yang dibutuhkan"],
    ["4", ("Laporan sintesis", "Diserahkan 9 Des"),
     "Ringkasan temuan dan matriks perbandingan KPwDN, sekaligus dasar briefing narasumber"],
], [1.6, 6.0, 9.0], badge=True, size=9)

add("h2", "Jadwal Kerja")
table([
    ["Tanggal", "Kegiatan", "Keluaran"],
    ["1-2 Des", "Survei refleksi dan evaluasi ke 46 KPwDN, penandatanganan lingkup kerja narasumber", "Data survei"],
    ["3-4 Des", "**FGD daring dengan enam KPwDN, rapat persiapan dengan Tim DPU", "**Notulensi FGD, rundown final"],
    ["7 Des", "Narasumber mengirim draf bahan tayang, Teman Journey meninjau dan menyelaraskan dengan temuan", "Masukan untuk narasumber"],
    ["9 Des", "**Laporan sintesis survei dan FGD, bahan tayang final, alat bantu diskusi siap", "**Laporan sintesis (Termin 1)"],
    ["11-12 Des", "**Pelaksanaan Diskusi Tenaga Ahli dan penyelarasan KPwDN", "**Notulensi dan rangkuman harian"],
    ["18 Des", "Draf laporan diserahkan ke Tim DPU", "Draf laporan"],
    ["23 Des", "Laporan akhir setelah masukan Tim DPU", "**Laporan akhir dan lampiran (Termin 2)"],
], [2.6, 8.4, 5.6], badge=True)
add("body", "Catatan: tanggal di atas masih dapat disesuaikan dan akan kami konfirmasi bersama Tim DPU, menyesuaikan jadwal "
    "KPwDN, narasumber, dan Bank Indonesia. Urutan rangkaian kegiatan dan keluarannya tetap sama.")

add("h2", "Hasil yang Diterima Bank Indonesia")
table([
    ["Dokumen", "Isi"],
    [("Laporan sintesis survei dan FGD KPwDN", "Tahap 1, 9 Des"),
     "Temuan survei 46 KPwDN, hasil FGD enam KPwDN, dan matriks perbandingan sebagai bahan sesi 12 Desember"],
    [("Laporan rumusan strategi komunikasi 2027", "Output 2"),
     "Tema utama, pesan kunci dan turunannya, segmen target audiens, bauran kanal, beserta dasar bukti dari Sesi 6 sampai 8"],
    [("Dokumentasi praktik baik dan tantangan KPwDN", "Output 3"),
     "Matriks perbandingan KPwDN dengan nilai survei tertinggi dan terendah, pelajaran yang bisa diterapkan"],
    [("Draf kerangka Program CBP Rupiah 2027", "Output 4"),
     "Rancangan kegiatan, sasaran, dan indikator kinerja dengan penyesuaian per wilayah"],
    [("Rencana tindak lanjut", "Output 5"), "Pembagian peran kantor pusat dan KPwDN, serta garis waktu pelaksanaan 2027"],
    [("Lampiran", "Pendukung"),
     "Notulensi FGD dan Sesi 6 sampai 14, bahan tayang dan catatan rekomendasi narasumber, foto hasil alat bantu diskusi"],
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
add("body", "Seluruh data dan materi dari Bank Indonesia, termasuk hasil survei KPwDN dan notulensi diskusi, hanya digunakan "
    "untuk penyusunan desain Program CBP Rupiah 2027 dan hanya diserahkan kepada Bank Indonesia. Narasumber pun terikat "
    "ketentuan yang sama melalui lingkup kerjanya. Psikolog Teman Journey bekerja "
    "sesuai Kode Etik Psikologi Indonesia (HIMPSI), dan data pribadi peserta dikelola sesuai UU No. 27 Tahun 2022 tentang "
    "Pelindungan Data Pribadi.")

# ---------------------------------------------------------------- budget
add("h2", "Proposal Anggaran", page_break=True)
# Travel as operational cost, then the two days. Allocation lives in rab_data.proposal_allocation (Galih, 1 Des 2026).
COMPONENTS = [(f"Komponen {i}", title_, note, items, amt)
              for i, (_, title_, note, items, amt) in enumerate(R.proposal_components(), start=1)]
assert sum(c[4] for c in COMPONENTS) == S["price"]

bud = new_table(len(COMPONENTS) + 2, [5.4, 7.6, 3.6], borders={
    "bottom": ("single", 6, LINE_HEX), "insideH": ("single", 4, LINE_HEX)}, margins=(90, 140, 90, 140))
for j, h in enumerate(["Komponen", "Rincian", "Subtotal"]):
    c = bud.rows[0].cells[j]
    shade(c, NAVY_HEX)
    write(c, [(h, 9, WHITE, True)], align=2 if j == 2 else None)
xml_child(bud.rows[0]._tr.get_or_add_trPr(), "w:tblHeader")
for i, (kicker, name, note, items, sub) in enumerate(COMPONENTS, start=1):
    fill = CREAM_HEX if i % 2 == 0 else "FFFFFF"
    c0, c1, c2 = bud.rows[i].cells
    for c in (c0, c1, c2):
        shade(c, fill)
    write(c0, [(kicker, 8, TERRA, True), (name, 10, NAVY, True), (note, 8, MUTED, False, True)])
    write(c1, [("\u2022  " + t, 9, INK, False) for t in items])
    write(c2, [(rupiah(sub), 10, NAVY, True)], align=2)
    xml_child(c2._tc.get_or_add_tcPr(), "w:vAlign", TCPR_ORDER, val="center")
k = len(COMPONENTS) + 1
tl = bud.cell(k, 0).merge(bud.cell(k, 1))
shade(tl, NAVY_HEX)
write(tl, [("TOTAL ANGGARAN*", 11, SAND, True)], align=2)
shade(bud.cell(k, 2), NAVY_HEX)
write(bud.cell(k, 2), [(PRICE, 11, SAND, True)], align=2)
place(bud, keep=False)
n_people = sum(n for _, n in R.PERSONNEL)
add("body", f"Total personel yang dibiayai: {n_people} orang, terdiri dari "
    + ", ".join(f"{n} {who}" for who, n in R.PERSONNEL[:-1]) + f", dan {R.PERSONNEL[-1][1]} {R.PERSONNEL[-1][0]}. "
    "Tiket pesawat dan transportasi lokal mencakup 6 orang yang berangkat ke Bali, yaitu 3 fasilitator dan 3 narasumber.")
add("body", "*Teman Journey bukan Pengusaha Kena Pajak, sehingga penawaran ini tidak dikenai PPN. Honorarium narasumber sudah "
    "termasuk penyusunan bahan tayang dan dikenai pajak sesuai ketentuan yang berlaku.")

add("minor", "Termin pembayaran")
table([["Termin", "Waktu", "Nilai"]] + [[n, w, rupiah(a)] for n, w, a in R.instalments()],
      [2.4, 10.6, 3.6], badge=True, align_right=(2,), total=("TOTAL", PRICE))

add("minor", "Ketentuan")
for line in [
    "Akomodasi hotel dan konsumsi tim Teman Journey dan narasumber selama kegiatan disediakan oleh panitia Bank Indonesia di "
    "Hotel Movenpick Jimbaran.",
    "Tiket pesawat pulang-pergi Jakarta-Bali dan transportasi lokal di Bali untuk 3 tim Teman Journey dan 3 narasumber "
    "diatur oleh Teman Journey.",
    "Perubahan narasumber atau jadwal dikoordinasikan bersama Tim DPU paling lambat 7 hari sebelum kegiatan.",
    "Pembayaran mengikuti termin di atas sesuai SPK. Penawaran berlaku 30 hari sejak tanggal proposal.",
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

# ---------------------------------------------------------------- SoW letterhead
# Same page dressing as Teman Journey's SoW documents: one full-page image (navy wave header with logo, watermark,
# navy contact footer) behind the text on every page except the cover. Page number sits white in the header band.
LETTERHEAD = Path(__file__).resolve().parent / "letterhead_sow.png"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def to_anchor(inline, w_emu, h_emu):
    """Turn an inline picture into a page-anchored picture behind the text."""
    anc = OxmlElement("wp:anchor")
    for k, v in (("distT", "0"), ("distB", "0"), ("distL", "0"), ("distR", "0"), ("simplePos", "0"),
                 ("relativeHeight", "1"), ("behindDoc", "1"), ("locked", "1"), ("layoutInCell", "1"),
                 ("allowOverlap", "1")):
        anc.set(k, v)
    sp = OxmlElement("wp:simplePos"); sp.set("x", "0"); sp.set("y", "0"); anc.append(sp)
    for tag, rel in (("wp:positionH", "page"), ("wp:positionV", "page")):
        pos = OxmlElement(tag); pos.set("relativeFrom", rel)
        off = OxmlElement("wp:posOffset"); off.text = "0"; pos.append(off); anc.append(pos)
    ext = OxmlElement("wp:extent"); ext.set("cx", str(w_emu)); ext.set("cy", str(h_emu)); anc.append(ext)
    ee = OxmlElement("wp:effectExtent")
    for k in ("l", "t", "r", "b"):
        ee.set(k, "0")
    anc.append(ee)
    anc.append(OxmlElement("wp:wrapNone"))
    for tag in ("wp:docPr", "wp:cNvGraphicFramePr", "a:graphic"):
        child = inline.find(qn(tag))
        if child is not None:
            anc.append(child)
    inline.getparent().replace(inline, anc)


for section in d.sections:
    section.top_margin = Cm(3.4)
    section.bottom_margin = Cm(2.7)
    section.header_distance = Cm(1.0)
    section.footer_distance = Cm(0.8)
    for part in (section.header, section.footer):
        for child in list(part._element):
            part._element.remove(child)
    hp = section.header.add_paragraph()
    hp.alignment = 2
    pic_run = hp.add_run()
    pic_run.add_picture(str(LETTERHEAD), width=section.page_width, height=section.page_height)
    to_anchor(pic_run._r.find(".//" + qn("wp:inline")), section.page_width, section.page_height)
    for kind, text in (("begin", None), (None, " PAGE "), ("separate", None), (None, "1"), ("end", None)):
        r = hp.add_run()
        r.font.size = Pt(9)
        r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        if kind:
            fc = OxmlElement("w:fldChar"); fc.set(qn("w:fldCharType"), kind); r._r.append(fc)
        elif text == " PAGE ":
            it = OxmlElement("w:instrText"); it.set(qn("xml:space"), "preserve"); it.text = text; r._r.append(it)
        else:
            r.text = text
    section.footer.add_paragraph()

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

d.core_properties.title = "Proposal Evaluasi Implementasi Program Cinta Bangga Paham Rupiah Bank Indonesia 2026"
d.save(out)
print("saved", out, "| total", PRICE)
