# Benchmark Honorarium Narasumber (SBM Kemenkeu)

Disusun 30 Nov 2026. Acuan pagu honorarium narasumber pemerintah, pakar/praktisi/profesional (tenaga ahli non-ASN), moderator, pengajar diklat, dan peran terkait untuk kegiatan yang dibiayai APBN.

**File:**
- `Benchmark Honorarium Narasumber SBM.xlsx` — 4 sheet: (1) Pagu Honorarium, (2) Ketentuan Penting, (3) Kalkulator, (4) Dasar Hukum & Status
- `build_benchmark.py` — script openpyxl untuk membuat ulang file Excel (`python build_benchmark.py "<output>.xlsx"`)

## Status regulasi

| Regulasi | Status |
|---|---|
| **PMK 32/2025** — SBM TA 2026 | Sumber semua angka di bawah (diverifikasi dari PDF resmi JDIH). |
| **PMK 54/2026** — Standar Biaya Masukan | Ditetapkan 22 Jul 2026, berlaku 31 Jul 2026, dipakai menyusun RKA mulai **TA 2027**. Hanya memuat jenis & penjelasan; besaran ditetapkan terpisah oleh Menkeu (Pasal 3 ayat 3). |
| Penetapan besaran SBM TA 2027 | **Belum ditemukan** per 30 Nov 2026 → pakai angka TA 2026 sebagai acuan sementara, konfirmasi ulang. |

Klasifikasi tidak berubah di PMK 54/2026: narasumber/moderator/MC/panitia = **batas tertinggi** (Lamp. I); narasumber pakar/praktisi/profesional = **dapat dilampaui** (Lamp. II).

## Pagu (bruto, sebelum PPh) — PMK 32/2025

### Narasumber pemerintah (Pejabat Negara/ASN/TNI/POLRI) — batas tertinggi
| Jabatan | Satuan | Pagu |
|---|---|---|
| Menteri/setingkat/Pejabat Negara lain/Wamen/setara | OJ | Rp1.700.000 |
| Eselon I/setara | OJ | Rp1.400.000 |
| Eselon II/setara | OJ | Rp1.000.000 |
| Eselon III ke bawah/setara | OJ | Rp900.000 |

### Pakar/praktisi/profesional (tenaga ahli non-pemerintah) — dapat dilampaui
| Kegiatan | Satuan | Pagu |
|---|---|---|
| Dalam negeri | OJ | Rp1.700.000 |
| Luar negeri Kelas A (setara Menteri) | OH | USD 330 |
| Luar negeri Kelas B (setara Dubes, PNS IV/c+, Pati) | OH | USD 275 |
| Luar negeri Kelas C (setara PNS III/c–IV/b, Pamen) | OH | USD 220 |

### Pendukung acara — batas tertinggi
| Peran | Satuan | Pagu |
|---|---|---|
| Moderator | Orang/kali | Rp700.000 |
| Pembawa acara | OK | Rp400.000 |
| Panitia: Penanggung Jawab / Ketua-Waket / Sekretaris / Anggota | OK | Rp450.000 / 400.000 / 300.000 / 300.000 |

### Diklat (JP = 45 menit) — batas tertinggi
| Peran | Satuan | Pagu |
|---|---|---|
| Penceramah (Eselon II ke atas, luar unit K/L) | OJP | Rp1.000.000 |
| Pengajar luar satker | OJP | Rp300.000 |
| Pengajar dalam satker | OJP | Rp200.000 |
| Penyusunan modul | Per modul | Rp5.000.000 |
| Panitia ≤5 hari / 6–30 hari / >30 hari (PJ) | OK | Rp450.000 / 675.000 / 900.000 |

### Lainnya
| Peran | Satuan | Pagu |
|---|---|---|
| Dosen tamu nasional / internasional | OJ | Rp500.000 / Rp850.000 |
| Saksi ahli Eselon I+ / Eselon II ke bawah | Orang/kali | Rp5.600.000 / Rp4.000.000 |
| Beracara | Orang/kali | Rp1.800.000 |
| Tim Pelaksana (Anggota) SK Presiden / Menteri / Eselon I / KPA | OB | Rp1.500.000 / 750.000 / 500.000 / 300.000 |
| Rohaniwan | OK | Rp400.000 |
| Penyuluh non-ASN (SLTA → S2) | OB | Rp2.100.000 → Rp2.800.000 |

Singkatan: OJ = orang/jam (60 menit), OJP = orang/jam pelajaran (45 menit), OK = orang/kegiatan, OH = orang/hari, OB = orang/bulan.

## Ketentuan kunci

1. **Narasumber non-ASN** (psikolog praktik, akademisi PTS, konsultan) → kategori pakar/praktisi/profesional, bukan tabel eselon. Boleh > Rp1,7 jt/jam dengan justifikasi harga pasar (invoice sebelumnya, rate card, CV).
2. Narasumber pemerintah harus dari **luar K/L & BA penyelenggara**; hanya satker penyelenggara yang membayar.
3. Honor narasumber & moderator **tidak berlaku untuk diklat** → pakai penceramah/pengajar per JP. Pakar/praktisi boleh di diklat.
4. Daring hanya bila **live**, bukan rekaman.
5. MC hanya bila dihadiri Menteri, peserta ≥300, lintas K/L.
6. Panitia berhonor maks. 10% peserta luring (peserta <40 → maks. 4 orang).
7. PMK tidak membatasi jam/hari; sebagian instansi membatasi maks. 4 jam/hari — cek SBM/SBK internal klien.
8. **APBD** tidak memakai PMK SBM → pakai SSH/Perkada daerah.

## Perhitungan & pajak

- Total pagu = jumlah jam/JP/kali × pagu per satuan (kalkulator di sheet 3 memberi status: *Sesuai pagu* / *Di atas SBM – perlu justifikasi harga pasar* / *MELEBIHI PAGU – tidak boleh*).
- **PPh 21 ASN** (PP 80/2010, final): Gol. I–II 0%, Gol. III 5%, Gol. IV 15%.
- **PPh 21 non-ASN** (PMK 168/2023): 50% × bruto × tarif Pasal 17 → lapisan 5% ≈ **2,5% efektif** dari bruto.

Contoh:
- Narasumber Eselon II (Gol. IV), 2 jam → pagu 2 × Rp1.000.000 = **Rp2.000.000**; PPh 15% = Rp300.000; neto Rp1.700.000.
- Psikolog praktisi, 3 jam, usulan Rp2.000.000/jam → total Rp6.000.000 vs pagu SBM Rp5.100.000 → di atas SBM, **boleh dengan justifikasi harga pasar**; PPh ≈ 2,5% = Rp150.000.

## Belum tercakup
- Billing rate tenaga ahli/konsultan perorangan per bulan (SBM tidak lagi memuat; acuan umum: pedoman billing rate INKINDO).
- Besaran nominal SBM TA 2027.

## Sumber
- PMK 32/2025: https://jdih.kemenkeu.go.id/api/download/ccce2e9f-11fe-41ee-9da3-c7d42609b484/2025pmkeuangan032.pdf
- PMK 54/2026: https://jdih.kemenkeu.go.id/dok/pmk-54-tahun-2026/summary
