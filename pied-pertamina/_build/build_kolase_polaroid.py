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
# (berkas, x, y, w, h, miring, label, fokus vertikal, ukuran huruf label)
KOTA = {
    "tuban": {
        "folder": A / "polaroid-tuban",
        "kota": "Kabupaten Tuban",
        "tanggal": "26 November 2026",
        "seed": 26,
        "foto": [
            ("t018.jpg", 815, 40, 520, 380, 2.0, None, 0.5, 30),
            ("t006.jpg", 1350, 50, 390, 370, -2.5, None, 0.4, 30),
            ("t051.jpg", 2470, 40, 490, 380, 2.5, None, 0.4, 30),
            ("t063.jpg", 2465, 425, 490, 380, -2.0, None, 0.4, 30),
            ("t024.jpg", 2470, 815, 490, 380, 1.5, None, 0.3, 30),
            ("t045.jpg", 1760, 40, 700, 560, -1.5, "Sesi Studi Kasus", 0.35, 32),
            ("t054.jpg", 1760, 615, 700, 590, 2.0, "Sesi Materi: Integrasi PPI dan MoSI-Edu dalam Pembelajaran Adaptif", 0.35, 27),
            ("t075.jpg", 425, 990, 375, 330, 3.0, None, 0.35, 30),
            ("t009.jpg", 40, 995, 390, 330, -3.0, None, 0.4, 30),
            ("t160.jpg", 40, 375, 760, 610, 2.0, "Plt. Kepala Dinas Pendidikan dan Kebudayaan Kabupaten Tuban", 0.6, 31),
            ("t066.jpg", 40, 1335, 760, 630, -1.5, "Sesi Diskusi dan Tanya Jawab", 0.4, 32),
            ("t030.jpg", 805, 430, 950, 770, -2.0, "Perwakilan Fuel Terminal Manager Tuban", 0.4, 38),
        ],
        "anak": ["t090.jpg", "t111.jpg", "t120.jpg", "t154.jpg", "t166.jpg"],
    },
    "balikpapan": {
        "folder": A / "polaroid-balikpapan",
        "kota": "Kota Balikpapan",
        "tanggal": "13 November 2026",
        "seed": 13,
        "foto": [
            ("b320.jpg", 2470, 40, 490, 380, 2.5, None, 0.45, 30),
            ("b371.jpg", 2465, 425, 490, 380, -2.0, None, 0.45, 30),
            ("b365.jpg", 2470, 815, 490, 380, 1.5, "Sesi Diskusi", 0.4, 26),
            ("b304.jpg", 40, 1030, 390, 320, -3.0, None, 0.4, 30),
            ("b323.jpg", 425, 1025, 375, 320, 3.0, "Pembukaan oleh MC", 0.35, 24),
            ("b329.jpg", 1760, 40, 700, 560, -1.5, "Perwakilan Pertamina Foundation", 0.3, 31),
            ("b353.jpg", 1760, 615, 700, 590, 2.0, "Materi 2: MoSI-Edu R2, dari Respons Sensori menuju Kesiapan Belajar", 0.3, 27),
            ("b341.jpg", 40, 1365, 760, 600, -1.5, "Materi 1: Program Pembelajaran Individual", 0.3, 30),
            ("b332.jpg", 40, 375, 760, 650, 2.0, "Ketua Tim Kurikulum dan Pembelajaran Bidang Pembinaan Sekolah Dasar Kota Balikpapan", 0.3, 28),
            ("b338.jpg", 815, 40, 930, 600, 1.5, "Foto Bersama Peserta dan Tamu Undangan", 0.5, 32),
            ("b347.jpg", 805, 650, 950, 600, -2.0, "Manager Communication & Relation PT Pertamina Patra Niaga Region 6 Kalimantan", 0.25, 30),
        ],
        "anak": ["b392.jpg", "b404.jpg", "b398.jpg", "b416.jpg", "b425.jpg"],
    },
}


def kolase(key):
    k = KOTA[key]
    rnd = random.Random(k["seed"])
    kanvas = latar(k["seed"]).convert("RGBA")
    for f, x, y, w, h, rot, cap, fy, fs in k["foto"]:
        tempel(kanvas, polaroid(k["folder"] / f, w, h, cap, fy, fs), x, y, rot)

    # foto anak penerima beasiswa: satu baris di kanan bawah
    x0, x1, y0 = 815, 2960, 1290
    n = len(k["anak"])
    cw = (x1 - x0) / n
    for i, f in enumerate(k["anak"]):
        rot = rnd.choice([-3.0, -2.0, 2.0, 3.0])
        tempel(kanvas, polaroid(k["folder"] / f, cw - 20, 680, None, 0.3), x0 + i * cw + 10, y0 + rnd.randint(-10, 10), rot)
    p = pita("Penerima Beasiswa Sobat Istimewa", 40)
    tempel(kanvas, p, (x0 + x1) / 2 - p.width / S / 2, y0 - 55, 1.0)

    tempel(kanvas, kartu_judul(k["kota"], k["tanggal"]), 55, 45, -3.0)

    hasil = kanvas.convert("RGB")
    akhiran = "-cetak" if CETAK else ""
    hasil.save(OUT / f"kolase-polaroid-{key}{akhiran}.jpg", quality=92, dpi=(300, 300) if CETAK else (127, 127))
    return hasil


if __name__ == "__main__":
    for key in KOTA:
        art = kolase(key)
        if not CETAK:
            pigura(art, f"polaroid-{key}")
    print("selesai:", sorted(p.name for p in OUT.glob("*polaroid*")))
