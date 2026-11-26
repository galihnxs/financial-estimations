"""Load and tag Instagram post exports for trend analysis."""
import pandas as pd, re, pathlib
RAW = pathlib.Path(__file__).resolve().parents[1] / "raw"
COLS = {"Tayangan":"views","Jangkauan":"reach","Suka":"likes","Frekuensi dibagikan":"shares",
        "Mengikuti":"follows","Komentar":"comments","Frekuensi Disimpan":"saves","Jenis postingan":"type",
        "Deskripsi":"caption","Waktu penerbitan":"published","Permalink":"url","Durasi (detik)":"duration"}
THEMES = [  # first match wins; order = specificity
  ("Hiring", r"hiring|internship|lowongan|open recruitment|we are hiring|associate psychologist|join (our|the) team"),
  ("Product/Offer", r"coreitera|career compass|promo|harga|rp ?\d|daftar|register|link di bio|booking|book now|paket|diskon|kuota|asesmen karir|konseling online|webinar|kelas|workshop|tiket"),
  ("B2B proof", r"bank indonesia|cbp rupiah|kemendikdasmen|pelatihan|bimtek|training|juri|asesor|summit|kolaborasi|bersama .* (bank|kementerian|universitas)|ojk|lps|bkkbn|karyawan|perusahaan|corporate|eap"),
  ("Education (System)", r"referen|reference|riset|research|penelitian|studi|teori|theory|tips|cara |langkah|\d\. |sindrom|burnout|overthinking|smart goal"),
]
def theme(c):
    c = str(c).lower()
    for name, pat in THEMES:
        if re.search(pat, c): return name
    return "Emotional (Heart)"
def load():
    frames = [pd.read_csv(f) for f in sorted(RAW.glob("IG_posts_*.csv"))]
    d = pd.concat(frames).drop_duplicates("ID Postingan").rename(columns=COLS)
    d["published"] = pd.to_datetime(d["published"], format="%m/%d/%Y %H:%M")
    d["month"] = d["published"].dt.to_period("M")
    d["quarter"] = d["published"].dt.to_period("Q")
    d["type"] = d["type"].str.replace(" IG","")
    d["theme"] = d["caption"].map(theme)
    for c in ["reach","follows"]: d[c] = d[c].fillna(0)
    d["saves_shares"] = d["saves"] + d["shares"]
    return d.sort_values("published").reset_index(drop=True)
