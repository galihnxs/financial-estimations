"""Machine-vision read of @temanjourney_id visuals: which looks keep people watching, visiting the profile and following.

Everything runs offline on this Mac: OpenCV (faces, cuts), Apple Vision OCR through ocrmac (text on the image), and
CLIP ViT-B/32 from Hugging Face (zero-shot archetype). No image leaves the machine. The feature cache is written to
raw/_confidential/ because OCR text from stories can contain follower handles.

Scope. Feed: reels and single images whose media file is named by the post ID (media/other). Carousels are left out:
the Meta download has no index tying a slide to its post. Stories: every story since 1 Jul 2025 in stories.json.

Pre-registered features (fixed before any result was looked at):
1. face_02     a frontal face in the first 0-2 s of a video, or on the image (OpenCV Haar, face >= 5% of the short side)
2. archetype   CLIP zero-shot on the key frame: Foto/orang, Kartu kutipan (text card), Poster acara, Promo psikolog
               (profile card or a session promo with the psychologist's photo), Kartu di atas foto (a text card, question
               sticker or reposted post over a photo). The last two were added after a visual check of the first labels.
3. words       words read by OCR on the key frame (brand logo words removed); tested as log2(1 + words)
4. pacing      reels only: cuts per 10 s and seconds to the first spoken word (.srt)
5. hook        the on-screen text (and, for reels, the first 3 s of speech) names a feeling or asks a question
Stories add cta (link, register, DM or price words on screen) as a sixth feature.
Brightness, saturation and brand-colour share are computed as description only and are not tested.

Models.
- Stories: NB GLM per outcome with offset log(impressions) or log(reach), controls = position in the day's sequence
  (1, 2-3, 4+), log stories in the sequence, video vs photo, month; errors clustered by sequence. Sequence = stories
  less than 6 hours apart. Outcomes: profile visits, replies ('Balasan'), leaving (exit or swipe to the next account),
  forward taps, and staying to the next story (next story's reach over this story's reach). 'Tanggapan' is 0 everywhere.
  Meta writes thousands with a dot ('1.082'), so values are parsed with the dot removed.
- Feed: organic posts only, NB GLM follows (and saves) ~ feature + format + half-year + named-feeling caption, offset
  log(reach), robust errors. n is small, so feed results are directional; the team gets a top-10 / bottom-10 teardown.
- Benjamini-Hochberg q-values across every test within the stories block and within the feed block.
Run: python -I -W ignore vision.py            (first run extracts features, about 10 minutes)
"""
import sys, re, json, pathlib, warnings
sys.path.insert(0, str(pathlib.Path(__file__).parent))
import numpy as np, pandas as pd
import content as c
from chat_model import bh
warnings.filterwarnings("ignore")

ROOT = pathlib.Path(__file__).resolve().parent.parent
DL = ROOT / "raw" / "_confidential" / "IG_data_download_2026-11-24" / "past_instagram_insights"
CACHE = ROOT / "raw" / "_confidential" / "vision_features.csv"
START = pd.Timestamp("2025-07-01")
BRAND = {"teman", "journey", "temanjourney", "temanjourney_id", "@temanjourney_id", "coreitera", "teman journey"}
CTA = r"link|daftar|klik|swipe|\bdm\b|whatsapp|wa\.me|register|bit\.ly|pesan sesi|book|rp ?\d|harga|promo|kuota|seat"
FEEL = r"cemas|takut|capek|lelah|bingung|overthinking|insecure|sedih|marah|kecewa|kesepian|sendirian|burnout|stres|stress|hampa|gagal|tertinggal|khawatir|anxious|anxiety|lost|tired|sad|lonely"
ARCH = {"Foto/orang": ["a photograph of a person", "a person talking to the camera", "a candid photo of people",
                       "a photograph of a room, street or object", "a photo of a cat"],
        "Kartu kutipan": ["a graphic with a short text quote on a plain colored background", "a slide with large text and little else",
                          "a text post with a few sentences"],
        "Promo psikolog": ["a profile card of a psychologist with a portrait photo, a name and a list of services",
                            "a staff profile poster with a headshot and bullet points"],
        "Kartu di atas foto": ["a screenshot of an instagram post shared inside an instagram story",
                        "a small square post card on a blurred background with an add post button"],
        "Poster acara": ["an event poster with logos, a date and a price", "a flyer advertising a webinar with speaker photos",
                         "a promotional banner with many logos and contact details"]}


# ---------------------------------------------------------------- media index
def feed_index():
    d = c.posts(); d["pid"] = d["ID Postingan"].astype(str)
    files = {p.stem: p for p in (ROOT / "media" / "other").iterdir() if p.suffix != ".srt"}
    d = d[d.pid.isin(files) & d.type.isin(["Reel", "Gambar"])].copy()
    d["path"] = d.pid.map(lambda x: str(files[x]))
    srt = {}
    for r in list(json.load(open(DL / "reels.json")).values())[0]:
        for m in r["media_map_data"].values():
            s = m.get("media_metadata", {}).get("video_metadata", {}).get("subtitles")
            if s: srt[pathlib.Path(m["uri"]).stem] = str(ROOT / s["uri"])
    d["srt"] = d.pid.map(srt)
    return d


def story_index():
    rows = []
    for r in list(json.load(open(DL / "stories.json")).values())[0]:
        if not r["media_map_data"]: continue
        m = list(r["media_map_data"].values())[0]; s = r["string_map_data"]
        g = lambda k: float(str(s.get(k, {}).get("value") or 0).replace(".", "").replace(",", ""))   # "1.082" = 1082
        rows.append(dict(sid=pathlib.Path(m["uri"]).stem, path=str(ROOT / m["uri"]), t=pd.to_datetime(m["creation_timestamp"], unit="s"),
                         reach=g("Akun yang dijangkau"), imp=g("Impresi"), fwd=g("Teruskan"), exits=g("Keluar"),
                         nav=g("Navigasi"), pv=g("Kunjungan profil"), replies=g("Balasan"), next_acct=g("Cerita selanjutnya"),
                         back=g("Kembali"), link=g("Ketukan tautan eksternal"), shares=g("Berbagi")))
    s = pd.DataFrame(rows).sort_values("t"); s = s[s.t >= START].reset_index(drop=True)
    s["seq"] = (s.t.diff() > pd.Timedelta(hours=6)).cumsum()
    s["pos"] = s.groupby("seq").cumcount() + 1; s["seq_len"] = s.groupby("seq").t.transform("size")
    s["next_reach"] = s.groupby("seq").reach.shift(-1); s["leave"] = s.exits + s.next_acct
    return s


# ---------------------------------------------------------------- frame reading
def frames(path, times=(0.3, 1.0, 2.0)):
    """RGB frames (numpy) at the given seconds for a video, or the single image. Returns (frames, key_index, duration)."""
    import cv2
    from PIL import Image
    if path.endswith(".mp4"):
        cap = cv2.VideoCapture(path); fps = cap.get(cv2.CAP_PROP_FPS) or 30; n = cap.get(cv2.CAP_PROP_FRAME_COUNT)
        out = []
        for t in times:
            cap.set(cv2.CAP_PROP_POS_FRAMES, int(min(t * fps, max(n - 1, 0)))); ok, f = cap.read()
            if ok: out.append(cv2.cvtColor(f, cv2.COLOR_BGR2RGB))
        cap.release()
        return out, min(1, len(out) - 1), n / fps
    if path.endswith(".heic"):
        import pillow_heif; pillow_heif.register_heif_opener()
    im = Image.open(path).convert("RGB"); return [np.asarray(im)], 0, 0.0


def cuts_per_10s(path, step=0.25, thr=0.45):
    """Hard cuts from the HSV-histogram distance between frames sampled every 0.25 s."""
    import cv2
    cap = cv2.VideoCapture(path); fps = cap.get(cv2.CAP_PROP_FPS) or 30; n = cap.get(cv2.CAP_PROP_FRAME_COUNT)
    prev, cuts, k = None, 0, 0
    while k * step * fps < n:
        cap.set(cv2.CAP_PROP_POS_FRAMES, int(k * step * fps)); ok, f = cap.read(); k += 1
        if not ok: break
        h = cv2.calcHist([cv2.cvtColor(cv2.resize(f, (160, 284)), cv2.COLOR_BGR2HSV)], [0, 1], None, [30, 32], [0, 180, 0, 256])
        h = cv2.normalize(h, h).flatten()
        if prev is not None and cv2.compareHist(prev, h, cv2.HISTCMP_BHATTACHARYYA) > thr: cuts += 1
        prev = h
    cap.release(); dur = n / fps
    return 10 * cuts / dur if dur else np.nan


def srt_features(p):
    if not isinstance(p, str) or not pathlib.Path(p).exists(): return np.nan, ""
    cues = re.findall(r"(\d+):(\d+):(\d+),(\d+) --> [\d:,]+\s*\n(.*?)(?:\n\n|\Z)", open(p, errors="ignore").read(), re.S)
    if not cues: return np.nan, ""
    sec = lambda h, m, s, ms: int(h) * 3600 + int(m) * 60 + int(s) + int(ms) / 1000
    first = sec(*cues[0][:4]); early = " ".join(t for *hms, t in cues if sec(*hms) < first + 3)
    return first, early.replace("\n", " ")


def _emb(o):
    """transformers 5 returns an output object; the projected embedding is its pooler_output."""
    return o if hasattr(o, "norm") else o.pooler_output


class Vision:
    def __init__(self):
        import cv2, torch
        from transformers import CLIPModel, CLIPProcessor
        self.face = cv2.CascadeClassifier(cv2.data.haarcascades + "haarcascade_frontalface_default.xml")
        self.clip = CLIPModel.from_pretrained("openai/clip-vit-base-patch32").eval()
        self.proc = CLIPProcessor.from_pretrained("openai/clip-vit-base-patch32")
        self.prompts = [p for v in ARCH.values() for p in v]; self.owner = [k for k, v in ARCH.items() for _ in v]
        with torch.no_grad():
            t = self.proc(text=self.prompts, return_tensors="pt", padding=True)
            e = _emb(self.clip.get_text_features(**t)); self.txt = e / e.norm(dim=-1, keepdim=True)
        self.torch = torch

    def faces(self, rgb):
        import cv2
        g = cv2.cvtColor(rgb, cv2.COLOR_RGB2GRAY); s = min(g.shape)
        f = self.face.detectMultiScale(g, scaleFactor=1.1, minNeighbors=9, minSize=(int(0.06 * s), int(0.06 * s)))
        return max((w * h for x, y, w, h in f), default=0) / (g.shape[0] * g.shape[1])

    def archetype(self, rgb):
        from PIL import Image
        with self.torch.no_grad():
            e = _emb(self.clip.get_image_features(**self.proc(images=Image.fromarray(rgb), return_tensors="pt")))
            e = e / e.norm(dim=-1, keepdim=True); p = (100 * e @ self.txt.T).softmax(-1)[0].numpy()
        sc = pd.Series(p, index=self.owner).groupby(level=0).sum()
        return sc.idxmax(), sc

    @staticmethod
    def ocr(rgb):
        from PIL import Image
        from ocrmac import ocrmac
        im = Image.fromarray(rgb); im.thumbnail((1200, 1200))
        r = ocrmac.OCR(im, language_preference=["id-ID", "en-US"]).recognize()
        words = [w for txt, conf, box in r for w in txt.split() if w.lower().strip(".,!?|") not in BRAND]
        area = sum(b[2] * b[3] for txt, conf, b in r if txt.lower().strip() not in BRAND)
        return " ".join(txt for txt, _, _ in r), len(words), min(area, 1.0)

    @staticmethod
    def colour(rgb):
        import cv2
        hsv = cv2.cvtColor(cv2.resize(rgb, (200, 250)), cv2.COLOR_RGB2HSV).reshape(-1, 3).astype(float)
        warm = ((hsv[:, 0] < 25) | (hsv[:, 0] > 160)) & (hsv[:, 1] > 60)
        return hsv[:, 2].mean() / 255, hsv[:, 1].mean() / 255, warm.mean()

    def item(self, path):
        fr, k, dur = frames(path)
        if not fr: return None
        key = fr[k]; arch, sc = self.archetype(key); text, words, area = self.ocr(key)
        if len(fr) > 1:                                       # a video: also read the first frame's overlay text
            t0, w0, a0 = self.ocr(fr[0]); text = text + " " + t0; words = max(words, w0); area = max(area, a0)
        b, s, w = self.colour(key)
        return dict(face_area=max(self.faces(f) for f in fr), archetype=arch, **{f"p_{k}": v for k, v in sc.items()}, ocr_text=text.strip(), words=words, text_area=area, duration=dur,
                    brightness=b, saturation=s, warm_share=w)


def extract(force=False):
    if CACHE.exists() and not force: return pd.read_csv(CACHE, dtype={"key": str})
    v = Vision(); rows = []
    feed, st = feed_index(), story_index()
    jobs = [("feed", r.pid, r.path) for r in feed.itertuples()] + [("story", r.sid, r.path) for r in st.itertuples()]
    for i, (kind, key, path) in enumerate(jobs):
        try: f = v.item(path)
        except Exception as e: f = None; print("skip", key, e)
        if f is None: continue
        f.update(kind=kind, key=key)
        if kind == "feed" and path.endswith(".mp4"): f["cuts10"] = cuts_per_10s(path)
        rows.append(f)
        if i % 100 == 0: print(f"{i}/{len(jobs)}", flush=True)
    out = pd.DataFrame(rows); out.to_csv(CACHE, index=False); return out


def relabel():
    """Recompute only the face and CLIP archetype columns (after the label check), keeping OCR and pacing."""
    F = pd.read_csv(CACHE, dtype={"key": str}); v = Vision()
    paths = dict(zip(feed_index().pid, feed_index().path)); paths.update(zip(story_index().sid, story_index().path))
    F = F.drop(columns=[k for k in F if k.startswith("p_")])
    for i, key in enumerate(F.key):
        fr, k, _ = frames(paths[key]); arch, sc = v.archetype(fr[k])
        F.loc[i, "face_area"] = max(v.faces(f) for f in fr); F.loc[i, "archetype"] = arch
        for a, p in sc.items(): F.loc[i, f"p_{a}"] = p
    F.to_csv(CACHE, index=False); return F


# ---------------------------------------------------------------- features -> tables
def hook(text):
    t = str(text).lower()
    return bool(re.search(FEEL, t) or re.search(c.FEEL, t) or "?" in t or re.search(c.QWORD, t))


def feed_table(F=None):
    F = extract() if F is None else F
    d = feed_index().merge(F[F.kind == "feed"].drop(columns="kind"), left_on="pid", right_on="key")
    sf = d.srt.map(srt_features); d["first_word_s"] = [a for a, b in sf]; d["speech3"] = [b for a, b in sf]
    d["face_02"] = d.face_area > 0
    d["hook"] = (d.ocr_text.fillna("") + " " + d.speech3.fillna("")).map(hook)
    d["lwords"] = np.log2(1 + d.words)
    d["half"] = d.published.dt.year.astype(str) + "H" + np.where(d.published.dt.month > 6, "2", "1")
    d["named"] = d.caption.fillna("").map(c._text).str.contains(r"cemas|takut|capek|lelah|bingung|overthinking|insecure|cerita|sedih|marah|kecewa")
    return d


def story_table(F=None):
    F = extract() if F is None else F
    s = story_index().merge(F[F.kind == "story"].drop(columns="kind"), left_on="sid", right_on="key")
    s["face_02"] = s.face_area > 0; s["hook"] = s.ocr_text.map(hook); s["lwords"] = np.log2(1 + s.words)
    s["cta"] = s.ocr_text.fillna("").str.lower().str.contains(CTA)
    s["video"] = s.path.str.endswith(".mp4"); s["P"] = pd.cut(s.pos, [0, 1, 3, 99], labels=["1", "2-3", "4+"]).astype(str)
    s["lseq"] = np.log(s.seq_len); s["month"] = s.t.dt.to_period("M").astype(str)
    return s


# ---------------------------------------------------------------- models
def _nb(formula, data, offset, groups=None):
    import statsmodels.formula.api as smf, statsmodels.api as sm
    kw = dict(cov_type="cluster", cov_kwds={"groups": groups}) if groups is not None else dict(cov_type="HC1")
    return smf.glm(formula, data=data, offset=offset, family=sm.families.NegativeBinomial(alpha=1.0)).fit(**kw)


def _terms(m, feat):
    """Rate ratio, CI and p for every coefficient belonging to a feature; a joint Wald p when it has several."""
    names = [n for n in m.params.index if n == feat or n.startswith(feat + "[") or n.startswith(feat + ",")]
    ci = np.exp(m.conf_int().loc[names])
    rows = [dict(term=n, rr=np.exp(m.params[n]), lo=ci.loc[n, 0], hi=ci.loc[n, 1], p=m.pvalues[n]) for n in names]
    if len(names) > 1:
        R = np.zeros((len(names), len(m.params))); [R.__setitem__((i, list(m.params.index).index(n)), 1) for i, n in enumerate(names)]
        joint = float(m.wald_test(R, scalar=True).pvalue)
    else: joint = rows[0]["p"]
    return rows, joint


STORY_FEATS = {"face_02": "face_02", "archetype": "C(archetype, Treatment('Kartu kutipan'))", "lwords": "lwords",
               "hook": "hook", "cta": "cta"}
STORY_OUT = {"profile visits": ("pv", "imp"), "replies": ("replies", "imp"), "leave (exit or swipe away)": ("leave", "imp"),
             "forward taps": ("fwd", "imp"),
             "stay to next story": ("next_reach", "reach")}


def story_models(s=None):
    s = story_table() if s is None else s
    base = "C(P, Treatment('1')) + lseq + video + C(month)"
    rows = []
    for oname, (y, off) in STORY_OUT.items():
        x = s.dropna(subset=[y]); x = x[x[off] > 0]
        for fname, term in STORY_FEATS.items():
            m = _nb(f"{y} ~ {term} + {base}", x, np.log(x[off]), groups=x.seq.values)
            key = term.split(",")[0] if term.startswith("C(") else term
            terms, joint = _terms(m, key)
            for t in terms: rows.append(dict(outcome=oname, feature=fname, **t, p_feature=joint, n=len(x)))
    r = pd.DataFrame(rows)
    q = r.drop_duplicates(["outcome", "feature"]).assign(q=lambda z: bh(z.p_feature))[["outcome", "feature", "q"]]
    return r.merge(q, on=["outcome", "feature"])


FEED_FEATS = {"face_02": "face_02", "archetype": "C(archetype, Treatment('Kartu kutipan'))", "lwords": "lwords",
              "hook": "hook", "pacing": "cuts10 + first_word_s", "speech after 3 s": "late"}
# 'speech after 3 s' was added after the pre-registered pacing test: first_word_s is skewed (median 0, max 44 s), so the
# continuous term leans on a few music-only reels. It is reported as a check, not as a separate finding.


def feed_models(d=None, outcomes=("follows", "saves")):
    d = feed_table() if d is None else d
    o = d[~d.boosted & (d.reach > 0)].copy()
    rows = []
    for y in outcomes:
        for fname, term in FEED_FEATS.items():
            reel_only = fname in ("pacing", "speech after 3 s")
            x = o if not reel_only else o[o.type.eq("Reel")].dropna(subset=["cuts10", "first_word_s"]).assign(late=lambda z: z.first_word_s > 3)
            ctrl = "half + named" + ("" if reel_only else " + type")
            if fname == "archetype":                          # a level with 0 of the outcome cannot be fitted (rate ratio 0):
                x = x[x.archetype.map(x.archetype.value_counts()) >= 5]   # report it as a row and leave it out of the model
                zero = x.groupby("archetype")[y].sum(); zero = zero[zero == 0].index
                for z in zero: rows.append(dict(outcome=y, feature=fname, term=f"{z}: 0 {y} on {int((x.archetype == z).sum())} posts",
                                                rr=0.0, lo=np.nan, hi=np.nan, p=np.nan, p_feature=np.nan, n=int((x.archetype == z).sum())))
                x = x[~x.archetype.isin(zero)]
            m = _nb(f"{y} ~ {term} + {ctrl}", x, np.log(x.reach))
            for key in ([term.split(",")[0]] if term.startswith("C(") else term.split(" + ")):
                terms, joint = _terms(m, key)
                for t in terms: rows.append(dict(outcome=y, feature=fname, **t, p_feature=joint, n=len(x)))
    r = pd.DataFrame(rows); t = r.dropna(subset=["p_feature"]).drop_duplicates(["outcome", "feature", "term"])
    q = t.assign(q=bh(t.p_feature.values))[["outcome", "feature", "term", "q"]]
    return r.merge(q, on=["outcome", "feature", "term"], how="left")


def feed_chat(d=None):
    """Chat lift (ads held equal) for posts with each binary feature, 2026 posts with a media file."""
    import chat_model as cm
    d = feed_table() if d is None else d
    p = c.posts(); p = p[(p.date >= cm.DAYS[0]) & (p.date <= cm.DAYS[-1])]
    df = cm.daily_frame(); df["anypost"] = cm.window(p.date)
    x = d[(d.date >= cm.DAYS[0]) & (d.date <= cm.DAYS[-1])]
    groups = {"face_02": x.face_02, "hook": x.hook, "Foto/orang": x.archetype.eq("Foto/orang"),
              "Kartu kutipan": x.archetype.eq("Kartu kutipan"), "Poster acara": x.archetype.eq("Poster acara")}
    rows = []
    for k, m in groups.items():
        if m.sum() < 5: continue
        df["g"] = cm.window(x.date[m.values]); rr, pval, _, ci = cm.fit(df, "g")
        rows.append(dict(group=k, posts=int(m.sum()), chat_rr=rr, lo=ci[0], hi=ci[1], p=pval))
    return pd.DataFrame(rows)


def teardown(d=None, n=10, out=None):
    """Top-n and bottom-n organic posts by follows per 1k reach within each format, as an image grid with labels."""
    from PIL import Image, ImageDraw
    d = feed_table() if d is None else d
    o = d[~d.boosted & (d.reach >= 300)].copy(); o["fr"] = 1000 * o.follows / o.reach
    sheets = {}
    for fmt, g in o.groupby("type"):
        g = g.sort_values("fr", ascending=False); k = min(n, len(g) // 2)
        for tag, part in [("top", g.head(k)), ("bottom", g.tail(k))]:
            W, H = 220, 330; sheet = Image.new("RGB", (W * 5, H * ((len(part) + 4) // 5)), "white"); dr = ImageDraw.Draw(sheet)
            for i, r in enumerate(part.itertuples()):
                fr, _, _ = frames(r.path, (1.0,)); im = Image.fromarray(fr[0]); im.thumbnail((W - 10, H - 60))
                x0, y0 = (i % 5) * W, (i // 5) * H; sheet.paste(im, (x0 + 5, y0 + 5))
                dr.text((x0 + 5, y0 + H - 52), f"{r.date:%d %b %y}  {r.fr:.1f}/1k  reach {int(r.reach)}", fill="black")
                dr.text((x0 + 5, y0 + H - 38), f"{r.archetype} | face {'Y' if r.face_02 else 'N'} | {int(r.words)} kata", fill="black")
                dr.text((x0 + 5, y0 + H - 24), f"hook {'Y' if r.hook else 'N'}" + (f" | cut {r.cuts10:.1f}/10s" if r.type == 'Reel' else ""), fill="black")
            sheets[(fmt, tag)] = (sheet, part)
            if out: sheet.save(pathlib.Path(out) / f"teardown_{fmt}_{tag}.jpg", quality=85)
    return sheets


if __name__ == "__main__":
    pd.set_option("display.width", 220); pd.set_option("display.max_rows", 200)
    F = extract()
    s = story_table(F); d = feed_table(F)
    print("stories", len(s), "sequences", s.seq.nunique(), "| feed", len(d), d.type.value_counts().to_dict(),
          "organic", int((~d.boosted).sum()))
    print("\nArchetype counts\n", pd.crosstab(pd.concat([s.archetype, d.archetype]), ["story"] * len(s) + list(d.type)))
    print("\n== STORIES (rate ratio, controls: position, sequence length, video, month; clustered by sequence)")
    print(story_models(s).round(3).to_string())
    print("\n== FEED organic (controls: format, half-year, named-feeling caption)")
    print(feed_models(d).round(3).to_string())
    print("\n== FEED chat lift, ads held equal"); print(feed_chat(d).round(3).to_string())


DECK_EXAMPLES = {  # post IDs shown on the deck slide (organic reels); top = most follows per 1k reach, bottom = 0 follows
    "top": ["18099310238141223", "18124520954476768", "18030151304702702", "18077047409105215"],
    "bottom": ["17935288763985197", "18274951405290685", "17912714850038880", "17892344607285292"]}


def deck_assets():
    """Key frames (1 s) of the example reels and the teardown sheets, written to deck/charts for build_deck.py."""
    from PIL import Image
    out = ROOT / "deck" / "charts"; d = feed_table().set_index("pid")
    for tag, ids in DECK_EXAMPLES.items():
        for i, pid in enumerate(ids, 1):
            fr, _, _ = frames(d.loc[pid, "path"], (1.0,)); im = Image.fromarray(fr[0]); im.thumbnail((540, 960))
            im.save(out / f"v_{tag}_{i}.png")
    rows = []
    for (fmt, tag), (sheet, part) in teardown().items():
        if fmt != "Reel": continue
        for i, r in enumerate(part.itertuples(), 1):            # one key frame per reel, labels go into a small CSV
            fr, _, _ = frames(r.path, (1.0,)); im = Image.fromarray(fr[0]); im.thumbnail((360, 640)); im.save(out / f"v_td_{tag}_{i}.png")
            speech = "tanpa subtitle" if pd.isna(r.first_word_s) else f"bicara detik {r.first_word_s:.0f}"
            rows.append(dict(tag=tag, i=i, date=f"{r.date:%b %Y}", fr=r.fr, follows=int(r.follows), reach=int(r.reach),
                             archetype=r.archetype, speech=speech))
    pd.DataFrame(rows).to_csv(out / "v_teardown.csv", index=False)
