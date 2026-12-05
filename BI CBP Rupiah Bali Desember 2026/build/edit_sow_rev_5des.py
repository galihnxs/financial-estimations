"""Revise Danton + Ribka SoWs (5 Des 2026). usage: edit_sow.py danton|ribka in.docx out.docx"""
import sys, copy, docx
from docx.text.paragraph import Paragraph

KEY, SRC, OUT = sys.argv[1:4]
D = docx.Document(SRC)
body = D.element.body

def paras():
    return [Paragraph(e, D) for e in body.iterchildren() if e.tag.endswith('}p')]

def find(prefix):
    hits = [p for p in paras() if p.text.strip().startswith(prefix)]
    assert len(hits) == 1, (prefix, len(hits))
    return hits[0]

def clone_after(anchor_el, tmpl, runs):
    """Copy paragraph tmpl, keep its pPr and the formatting of its first two runs, set texts. runs=[(text,bold)]"""
    new = copy.deepcopy(tmpl._p)
    rs = new.findall('{*}r')
    tr = [r for r in rs if r.find('{*}t') is not None and (r.find('{*}t').text or '').strip()] or rs
    lab, bod = tr[0], tr[1] if len(tr) > 1 else tr[0]
    _unused = rs[0], rs[1] if len(rs) > 1 else rs[0]
    for r in rs: new.remove(r)
    for text, bold in runs:
        r = copy.deepcopy(lab if bold else bod)
        for x in list(r):
            if not x.tag.endswith('}rPr'): r.remove(x)
        from docx.oxml import OxmlElement
        t = OxmlElement('w:t'); r.append(t); t.text = text; t.set('{http://www.w3.org/XML/1998/namespace}space', 'preserve')
        rpr = r.find('{*}rPr')
        if not bold and rpr is not None:
            for b in rpr.findall('{*}b') + rpr.findall('{*}bCs'): rpr.remove(b)
        new.append(r)
    anchor_el.addnext(new)
    return Paragraph(new, D)

def set_text(p, runs):
    """replace text of paragraph keeping first (label) and second (body) run formats"""
    clone_after(p._p, p, runs)
    p._p.getparent().remove(p._p)

def replace_in(p, old, new):
    full = ''.join(r.text for r in p.runs)
    assert old in full, (old, full)
    for r in p.runs:
        if old in r.text: r.text = r.text.replace(old, new); return
    raise SystemExit(f'split run: {old!r}')

ROLE = {'danton': 'Narasumber', 'ribka': 'Fasilitator Pendamping'}[KEY]
SEC6 = [
    ('1. Representasi Kegiatan: ', f'Dalam pelaksanaan kegiatan ini, {ROLE} berperan sebagai bagian dari tim tenaga ahli yang '
     'dihadirkan oleh Teman Journey untuk Departemen Pengelolaan Uang (DPU) Bank Indonesia. Penyebutan afiliasi profesional '
     f'atau instansi lain milik {ROLE} dapat dilakukan sepanjang tetap mencantumkan peran dalam kolaborasi bersama Teman Journey.'),
    ('2. Prinsip Kolaborasi dan Rujukan Timbal Balik (Mutual Referral): ', 'Para Pihak sepakat untuk menjunjung prinsip kerja '
     'sama jangka panjang dan saling mendukung dalam pengembangan peluang bisnis lanjutan yang timbul dari kegiatan ini '
     '(termasuk namun tidak terbatas pada Program Edukasi CBP Rupiah). Khusus untuk peluang pekerjaan di bidang Program '
     'Management, Counseling Psychology, Behavioural Change, Assessment, serta unit bisnis berjalan milik Teman Journey, Para '
     'Pihak sepakat untuk mengarahkannya langsung kepada Teman Journey.'),
    ('3. Perjanjian Terpisah (Referral Fee): ', 'Ketentuan rinci mengenai mekanisme kolaborasi lanjutan, pembagian peran, dan '
     'skema referral fee timbal balik, dengan kisaran estimasi 2,5% hingga 10% dari nilai kontrak bersih beserta batas maksimum '
     '(cap) yang disepakati bersama dan berlaku selama 12 (dua belas) bulan setelah kegiatan berakhir, akan diatur dan '
     'ditandatangani dalam Perjanjian Kerja Sama / Mutual Referral Agreement terpisah di luar dokumen Scope of Work ini.'),
]

if KEY == 'danton':
    # --- bring the 2 Des docx up to the revised Google Docs version (rev PDF) ---
    p = find('Waktu: Jumat, 11 Desember'); set_text(p, [('Waktu: ', True), ('Jumat, 11 Desember 2026', False)])
    p = find('Deskripsi: Sesi ini')
    replace_in(p, 'kampanye kebijakan publik.', 'kampanye brand CBP Rupiah.')
    replace_in(p, 'memetakan segmen audiens, serta memilih bauran kanal yang tepat.', 'memetakan segmen audiens.')
    replace_in(p, 'diskusi panel (Sesi 9).', 'diskusi panel.')
    # drop the empty filler paragraphs between Deskripsi and Deliverables, put Pokok Bahasan there
    deliv = find('Deliverables Narasumber:')
    e = p._p.getnext()
    while e is not deliv._p:
        nxt = e.getnext(); assert not ''.join(e.itertext()).strip(); e.getparent().remove(e); e = nxt
    bullet_tmpl = find('Peserta memahami kerangka penyusunan')
    last = clone_after(p._p, deliv, [('Pokok Bahasan (dapat disesuaikan oleh Narasumber):', True)])
    for t in ['Esensi dan kerangka kerja brand audit: mendiagnosis kesenjangan antara identitas merek dan persepsi publik',
              'Evaluasi pengalaman dan persepsi publik (brand experience) lintas segmen (anak, pemuda, masyarakat)',
              'Sekilas tentang Mengolah Temuan Audit ke Strategi Aksi : Menerjemahkan hasil audit menjadi rekomendasi perbaikan '
              'pesan, penyegaran desain komunikasi, dan peta jalan penguatan ekuitas merek jangka panjang.',
              'Kaitan Brand Audit dengan Membangun identitas dan arsitektur pesan kampanye: tema besar, pesan kunci, dan pesan turunan.']:
        last = clone_after(last._p, bullet_tmpl, [(t, False)])
    p = find('Rp4.000.000,- (empat juta rupiah)')
    set_text(p, [('Rp15.600.000,- (lima belas juta enam ratus ribu rupiah) untuk 1 (satu) kegiatan, mencakup penyusunan bahan '
                  'paparan penyampaian materi sebagai narasumber, dan transportasi lokal.', False)])
    p = find('Tiket perjalanan, transportasi lokal')
    set_text(p, [('Tiket perjalanan dan akomodasi narasumber diatur dan ditanggung terpisah oleh penyelenggara, tidak termasuk '
                  'dalam honorarium di atas.', False)])
    p = find('Tiket perjalanan dan akomodasi')
    clone_after(p._p, p, [('Transportasi lokal masuk ke dalam total biaya yang diterima sebagai honorarium di atas.', False)])

    # --- requested changes B ---
    for cell in (c for t in D.tables for r in t.rows for c in r.cells):
        for cp in cell.paragraphs:
            if 'paparan Sesi 6' in cp.text:
                replace_in(cp, 'paparan Sesi 6', 'paparan Sesi 7')
    tbl_p = [cp for t in D.tables for r in t.rows for c in r.cells for cp in c.paragraphs if 'tanya jawab' in cp.text and 'diskusi' in cp.text]
    assert len(tbl_p) == 1
    cp = tbl_p[0]; full = cp.text
    import re
    new = re.sub(r'diskusi\s+diskusi\s*-\s*tanya jawab', 'diskusi dan tanya jawab', full); assert new != full
    for r in cp.runs[1:]: r.text = ''
    cp.runs[0].text = new
    pajak = find('Pajak dan Administrasi:')
    clone_after(pajak._p.getprevious(), pajak, [('Kerahasiaan Data: ', True), (
        'Seluruh data dan materi dari Bank Indonesia, termasuk hasil Survei Nasional CBP Rupiah, hasil FGD KPwDN, serta '
        'notulensi diskusi, hanya digunakan untuk keperluan kegiatan ini dan tidak dibagikan kepada pihak lain tanpa '
        'persetujuan tertulis dari Teman Journey.', False)])
    date_old = 'Senin, 30 November 2026'
    # layout: same margins as the other SoWs on this letterhead (Ribka's), so text clears the header wave;
    # page breaks instead of the blank filler lines Google Docs used
    from docx.shared import Cm
    from docx.oxml import OxmlElement
    for s_ in D.sections:
        s_.top_margin, s_.bottom_margin, s_.header_distance = Cm(3.6), Cm(2.9), Cm(1.0)
    def drop_blanks_before(p):
        e = p._p.getprevious()
        while e is not None and e.tag.endswith('}p') and not ''.join(e.itertext()).strip() and not e.findall('.//{*}drawing'):
            prev = e.getprevious(); e.getparent().remove(e); e = prev
    def page_break_before(p):
        p.paragraph_format.page_break_before = True
    for pref in ['Rundown Jumat', 'Annex 1:', 'Penandatanganan Scope of Work']:
        p = find(pref); drop_blanks_before(p); page_break_before(p)
    for e in list(body.iterchildren()):   # stale pageBreakBefore flags on Annex bullets
        pass
else:
    FEE = 'Rp4.000.000'
    p = find('●\tRp4.500.000,-')
    replace_in(p, 'Rp4.500.000,- (empat juta lima ratus ribu rupiah)', f'{FEE},- (empat juta rupiah)')
    tot = [c for t in D.tables for r in t.rows for c in r.cells if c.text.strip() == 'Rp4.000.000']
    assert len(tot) == 1
    replace_in(tot[0].paragraphs[0], 'Rp4.000.000', FEE)
    date_old = 'Jumat, 4 Desember 2026'

# --- Section 6 (both) ---
pajak = find('Pajak dan Administrasi:')
heading = find('5. Biaya & Jadwal Pembayaran')
h = copy.deepcopy(heading._p); pajak._p.addnext(h)
hp = Paragraph(h, D)
for r in hp.runs[1:]: r.text = ''
hp.runs[0].text = '6. Representasi dan Kolaborasi Lanjutan'
last = hp
for lab, txt in SEC6:
    last = clone_after(last._p, pajak, [(lab, True), (txt, False)])

# --- date ---
p = find(date_old)
for r in p.runs[1:]: r.text = ''
p.runs[0].text = '[ISI TANGGAL]'
D.save(OUT)
print('saved', OUT)
