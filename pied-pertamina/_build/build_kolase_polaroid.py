#!/usr/bin/env python3
"""Kolase polaroid PIED per daerah (60 x 40 cm, landscape), mengikuti contoh bingkai artefak
dari Pertamina Foundation: foto polaroid berwarna dengan ukuran berbeda, sedikit miring dan
bertumpuk di atas latar kertas koran, label pada momen inti, dan pita "Penerima Beasiswa
Sobat Istimewa" di atas foto anak.

Jalankan: python3 -I pied-pertamina/_build/build_kolase_polaroid.py [--cetak]
Tanpa --cetak hasilnya 3000 x 2000 px (pratinjau). Dengan --cetak 7087 x 4724 px (300 dpi).
Hasil: out/kolase-polaroid-{tuban,balikpapan}.jpg dan out/pigura-polaroid-{...}.jpg.

Foto di assets/polaroid-*/ diambil dari PDF "Kolase Dokumentasi PIED" (lebar 383 sampai 908 px).
Untuk cetak 60 x 40 cm, ganti dengan foto asli dari folder dokumentasi dengan nama berkas yang sama.
"""
import random
import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter, ImageFont, ImageOps

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))
from build_kolase import pigura  # noqa: E402

ROOT = HERE.parent.parent
A = HERE / "assets"
OUT = HERE / "out"
OUT.mkdir(exist_ok=True)
MONT = ROOT / "tanoto" / "fonts"

CETAK = "--cetak" in sys.argv
S = 7087 / 3000 if CETAK else 1.0  # semua ukuran di bawah ditulis untuk kanvas 3000 x 2000
W, H = round(3000 * S), round(2000 * S)

BIRU = (24, 62, 148)
MERAH = (214, 32, 60)
PUTIH = (255, 255, 255)


def font(name, size):
    return ImageFont.truetype(str(MONT / f"Montserrat-{name}.ttf"), max(8, round(size * S)))


def s(v):
    return round(v * S)


def wrap(draw, text, fnt, maxw):
    words, lines, cur = text.split(), [], ""
    for w in words:
        t = (cur + " " + w).strip()
        if draw.textlength(t, font=fnt) <= maxw or not cur:
            cur = t
        else:
            lines.append(cur)
            cur = w
    lines.append(cur)
    return lines


# ---------------------------------------------------------------- latar kertas koran
def latar(seed):
    rnd = random.Random(seed)
    bg = Image.new("RGB", (3000, 2000), (226, 224, 218))
    d = ImageDraw.Draw(bg)
    colw, gap = 250, 26
    for cx in range(20, 3000, colw + gap):
        y = rnd.randint(10, 60)
        while y < 2000:
            r = rnd.random()
            if r < 0.06:  # judul berita
                for _ in range(rnd.randint(1, 2)):
                    d.rectangle([cx, y, cx + rnd.randint(150, colw), y + 22], fill=(118, 116, 112))
                    y += 34
                y += 10
            elif r < 0.10:  # foto berita
                hh = rnd.randint(110, 220)
                d.rectangle([cx, y, cx + colw, y + hh], fill=(rnd.randint(150, 190),) * 3)
                y += hh + 18
            else:  # paragraf
                for _ in range(rnd.randint(5, 14)):
                    d.rectangle([cx, y, cx + rnd.randint(int(colw * 0.75), colw), y + 6], fill=(158, 156, 151))
                    y += 15
                d.rectangle([cx, y, cx + rnd.randint(40, 160), y + 6], fill=(158, 156, 151))
                y += 30
    bg = bg.filter(ImageFilter.GaussianBlur(1.2))
    noise = Image.effect_noise((3000, 2000), 18).convert("RGB")
    bg = Image.blend(bg, noise, 0.06)
    return bg.resize((W, H), Image.LANCZOS)


# ---------------------------------------------------------------- polaroid
def polaroid(foto, w, h, cap=None, fy=0.45, fsize=30):
    """Kartu polaroid berukuran w x h (skala 3000). Foto dipotong memenuhi bingkai."""
    w, h = s(w), s(h)
    b = max(s(12), round(0.035 * min(w, h)))
    card = Image.new("RGB", (w, h), (250, 250, 247))
    d = ImageDraw.Draw(card)
    if cap:
        f = font("ExtraBold", fsize)
        lines = wrap(d, cap, f, w - 2 * b - s(10))
        lh = round(f.size * 1.18)
        bottom = b + len(lines) * lh + round(b * 0.9)
    else:
        bottom = round(b * 2.6)
    pw, ph = w - 2 * b, h - b - bottom
    img = ImageOps.fit(Image.open(foto).convert("RGB"), (pw, ph), Image.LANCZOS, centering=(0.5, fy))
    card.paste(img, (b, b))
    d.rectangle([b, b, b + pw - 1, b + ph - 1], outline=(215, 215, 210), width=max(1, s(1)))
    if cap:
        y = b + ph + round(b * 0.55)
        for ln in lines:
            d.text((w // 2, y), ln, font=f, fill=BIRU, anchor="ma")
            y += lh
    return card


def tempel(kanvas, card, x, y, rot):
    """Tempel kartu dengan bayangan lembut dan sedikit miring. x, y pojok kiri atas skala 3000."""
    m = s(30)
    base = Image.new("RGBA", (card.width + 2 * m, card.height + 2 * m), (0, 0, 0, 0))
    sh = Image.new("L", base.size, 0)
    ImageDraw.Draw(sh).rectangle([m + s(6), m + s(10), m + card.width + s(6), m + card.height + s(10)], fill=150)
    sh = sh.filter(ImageFilter.GaussianBlur(s(9)))
    base.paste(Image.new("RGBA", base.size, (40, 40, 40, 255)), (0, 0), sh)
    base.paste(card, (m, m))
    base = base.rotate(rot, resample=Image.BICUBIC, expand=True)
    cx, cy = s(x) + card.width // 2, s(y) + card.height // 2
    kanvas.paste(base, (cx - base.width // 2, cy - base.height // 2), base)


def kartu_judul(kota, tanggal, w=740, h=345):
    w, h = s(w), s(h)
    card = Image.new("RGB", (w, h), PUTIH)
    d = ImageDraw.Draw(card)
    d.rectangle([0, 0, w - 1, h - 1], outline=BIRU, width=s(7))
    x, y = s(34), s(26)
    f1, f2, f3 = font("ExtraBold", 38), font("ExtraBold", 44), font("Bold", 29)
    d.text((x, y), "Program Sobat Istimewa &", font=f1, fill=MERAH)
    y += round(f1.size * 1.3)
    for ln in wrap(d, "Pertamina Inclusive Educators Development (PIED)", f2, w - 2 * x):
        d.text((x, y), ln, font=f2, fill=BIRU)
        y += round(f2.size * 1.17)
    y += s(10)
    d.rectangle([x, y, x + s(120), y + s(6)], fill=MERAH)
    y += s(20)
    d.text((x, y), f"{kota}, {tanggal}", font=f3, fill=(60, 60, 70))
    return card


def pita(teks, size=40):
    f = font("ExtraBold", size)
    tw = ImageDraw.Draw(Image.new("RGB", (1, 1))).textlength(teks, font=f)
    w, h = round(tw) + s(70), round(f.size * 1.9)
    card = Image.new("RGB", (w, h), PUTIH)
    d = ImageDraw.Draw(card)
    d.rectangle([0, 0, w - 1, h - 1], outline=BIRU, width=s(4))
    d.text((w // 2, h // 2), teks, font=f, fill=BIRU, anchor="mm")
    return card


# ---------------------------------------------------------------- susunan per daerah
# 23 tempat foto kegiatan pada kanvas 3000 x 2000: (x, y, lebar, tinggi, miring).
# Urutan menentukan tumpukan: yang di bawah daftar ditempel paling atas.
SLOT = {
    # baris atas, enam foto kecil di kanan kartu judul
    "a1": (770, 30, 380, 340, 2.0), "a2": (1135, 45, 380, 330, -2.5), "a3": (1500, 30, 380, 340, 1.5),
    "a4": (1865, 50, 380, 330, -2.0), "a5": (2230, 30, 380, 340, 2.5), "a6": (2595, 45, 380, 330, -1.5),
    # kolom kanan, dua kali tiga
    "b1": (2280, 390, 350, 300, -2.5), "b2": (2625, 400, 350, 300, 2.0),
    "b3": (2280, 680, 350, 300, 2.0), "b4": (2625, 690, 350, 300, -2.5),
    "b5": (2280, 970, 350, 300, -1.5), "b6": (2625, 980, 350, 300, 2.5),
    # kolom kiri
    "k1": (30, 905, 370, 300, -3.0), "k2": (385, 910, 370, 300, 3.0),
    "L1": (30, 1190, 370, 360, -2.0), "L2": (385, 1195, 370, 360, 2.5),
    "L3": (30, 1570, 730, 405, -1.5),
    "H1": (30, 365, 730, 550, 2.0),
    # tengah
    "c1": (770, 990, 410, 340, -3.0), "c2": (1160, 995, 410, 340, 2.5),
    "M1": (1560, 875, 730, 425, -2.0),
    "H3": (1565, 370, 720, 520, 1.5),
    "H2": (765, 380, 810, 620, -2.0),
}

# isi tiap tempat: (berkas, label, fokus vertikal, ukuran huruf label)
KOTA = {
    "tuban": {
        "folder": A / "polaroid-tuban",
        "kota": "Kabupaten Tuban",
        "tanggal": "26 November 2026",
        "seed": 26,
        "isi": {
            "a1": ("t018.jpg", None, 0.5, 26), "a2": ("t006.jpg", None, 0.4, 26), "a3": ("t009.jpg", None, 0.4, 26),
            "a4": ("t015.jpg", None, 0.35, 26), "a5": ("t003.jpg", None, 0.5, 26), "a6": ("t051.jpg", None, 0.4, 26),
            "b1": ("t063.jpg", None, 0.35, 26), "b2": ("t024.jpg", None, 0.3, 26),
            "b3": ("t075.jpg", None, 0.4, 26), "b4": ("t078.jpg", None, 0.35, 26),
            "b5": ("t163.jpg", None, 0.35, 26), "b6": ("t057.jpg", None, 0.4, 26),
            "k1": ("t072.jpg", None, 0.35, 26), "k2": ("t048.jpg", None, 0.4, 26),
            "L1": ("t054.jpg", "Sesi Materi", 0.35, 24), "L2": ("t045.jpg", "Sesi Studi Kasus", 0.4, 24),
            "L3": ("t066.jpg", "Sesi Diskusi dan Tanya Jawab", 0.4, 28),
            "H1": ("t160.jpg", "Plt. Kepala Dinas Pendidikan dan Kebudayaan Kabupaten Tuban", 0.6, 29),
            "c1": ("t033.jpg", None, 0.45, 26), "c2": ("t036.jpg", None, 0.45, 26),
            "M1": ("t030.jpg", "Perwakilan Fuel Terminal Manager Tuban", 0.4, 30),
            "H3": ("t-foto-bersama.jpg", "Foto Bersama Peserta dan Tamu Undangan", 0.6, 28),
            "H2": ("t-bupati.jpg", "Bupati Tuban", 0.5, 38),
        },
        "anak": ["t090.jpg", "t111.jpg", "t145.jpg", "t120.jpg", "t154.jpg", "t151.jpg", "t166.jpg"],
    },
    "balikpapan": {
        "folder": A / "polaroid-balikpapan",
        "kota": "Kota Balikpapan",
        "tanggal": "13 November 2026",
        "seed": 13,
        "isi": {
            "a1": ("b304.jpg", None, 0.4, 26), "a2": ("b310.jpg", None, 0.4, 26), "a3": ("b307.jpg", None, 0.4, 26),
            "a4": ("b320.jpg", None, 0.45, 26), "a5": ("b326.jpg", None, 0.45, 26), "a6": ("b335.jpg", None, 0.4, 26),
            "b1": ("b323.jpg", None, 0.35, 26), "b2": ("b356.jpg", None, 0.3, 26),
            "b3": ("b362.jpg", None, 0.35, 26), "b4": ("b368.jpg", None, 0.35, 26),
            "b5": ("b374.jpg", None, 0.35, 26), "b6": ("b377.jpg", None, 0.4, 26),
            "k1": ("b380.jpg", None, 0.45, 26), "k2": ("b371.jpg", None, 0.35, 26),
            "L1": ("b341.jpg", "Materi 1: Program Pembelajaran Individual", 0.3, 21),
            "L2": ("b353.jpg", "Materi 2: MoSI-Edu R2", 0.3, 22),
            "L3": ("b365.jpg", "Sesi Diskusi dan Tanya Jawab", 0.4, 28),
            "H1": ("b332.jpg", "Ketua Tim Kurikulum dan Pembelajaran Bidang Pembinaan Sekolah Dasar Kota Balikpapan", 0.3, 26),
            "c1": ("b359.jpg", None, 0.45, 26), "c2": ("b386.jpg", None, 0.4, 26),
            "M1": ("b329.jpg", "Perwakilan Pertamina Foundation", 0.3, 30),
            "H3": ("b338.jpg", "Foto Bersama Peserta dan Tamu Undangan", 0.5, 28),
            "H2": ("b347.jpg", "Manager Communication & Relation PT Pertamina Patra Niaga Region 6 Kalimantan", 0.25, 28),
        },
        "anak": ["b392.jpg", "b404.jpg", "b389.jpg", "b398.jpg", "b416.jpg", "b410.jpg", "b425.jpg"],
    },
}


def kolase(key):
    k = KOTA[key]
    rnd = random.Random(k["seed"])
    kanvas = latar(k["seed"]).convert("RGBA")
    for nama, (x, y, w, h, rot) in SLOT.items():
        f, cap, fy, fs = k["isi"][nama]
        tempel(kanvas, polaroid(k["folder"] / f, w, h, cap, fy, fs), x, y, rot)

    # foto anak penerima beasiswa: satu baris di kanan bawah
    x0, x1, y0 = 770, 2975, 1375
    n = len(k["anak"])
    cw = (x1 - x0) / n
    for i, f in enumerate(k["anak"]):
        rot = rnd.choice([-3.0, -2.0, 2.0, 3.0])
        tempel(kanvas, polaroid(k["folder"] / f, cw - 10, 590, None, 0.3), x0 + i * cw + 5, y0 + rnd.randint(-10, 10), rot)
    p = pita("Penerima Beasiswa Sobat Istimewa", 40)
    tempel(kanvas, p, (x0 + x1) / 2 - p.width / S / 2, y0 - 45, 1.0)

    tempel(kanvas, kartu_judul(k["kota"], k["tanggal"]), 45, 40, -3.0)

    hasil = kanvas.convert("RGB")
    akhiran = "-cetak" if CETAK else ""
    hasil.save(OUT / f"kolase-polaroid-{key}{akhiran}.jpg", quality=92, dpi=(300, 300) if CETAK else (127, 127))
    return hasil


if __name__ == "__main__":
    for key in KOTA:
        art = kolase(key)
        if not CETAK:
            pigura(art, f"polaroid-{key}", fw=100, ukuran=("68 cm (ukuran luar pigura)", "48 cm"))
    print("selesai:", sorted(p.name for p in OUT.glob("*polaroid*")))
