#!/usr/bin/env python3
"""Membuat contoh desain kolase PIED (60 x 40 cm, landscape) dan gambar tiruannya di dalam pigura.

Jalankan dari mana saja: python3 -I pied-pertamina/_build/build_kolase.py
Hasil di pied-pertamina/_build/out/.

Catatan: foto di assets/ diambil dari laporan PDF (resolusi rendah, sekitar 1500 px).
Berkas cetak sebenarnya memakai foto asli dari folder dokumentasi (bit.ly/DokumentasiPIEDBalikpapan
dan bit.ly/DokumentasiPIEDTuban) dan disusun pada 7087 x 4724 px (300 dpi).
"""
from pathlib import Path
from PIL import Image, ImageDraw, ImageFilter, ImageFont, ImageOps

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent.parent
A = HERE / "assets"
OUT = HERE / "out"
OUT.mkdir(exist_ok=True)

MONT = ROOT / "tanoto" / "fonts"
INTER = Path("/usr/share/fonts/opentype/inter")


def font(name, size):
    path = MONT / f"Montserrat-{name}.ttf" if name in ("Bold", "ExtraBold", "SemiBold", "Medium", "Regular") else INTER / name
    return ImageFont.truetype(str(path), size)


NAVY = (11, 60, 102)
NAVY2 = (16, 92, 140)
CYAN = (52, 189, 207)
WHITE = (255, 255, 255)
INK = (29, 29, 31)
RED = (227, 30, 37)
GREEN = (125, 186, 66)
BLUE = (0, 113, 206)

W, H = 3000, 2000  # 60 x 40 cm, skala pratinjau 50 px per cm

KOTA = {
    "tuban": {
        "foto": A / "foto-tuban",
        "hero": "tuban-022.jpg",
        "grid": ["tuban-034.jpg", "tuban-035.jpg", "tuban-039.jpg", "tuban-036.jpg", "tuban-042.jpg", "tuban-033.jpg"],
        "wilayah": "Kabupaten Tuban",
        "tanggal": "Kamis, 26 November 2026",
        "tempat": "Ruang Rapat Lantai 2, Dinas Pendidikan Kabupaten Tuban",
        "angka": [("29", "guru hadir langsung"), ("21", "sekolah sasaran"), ("22", "guru Balikpapan bergabung daring")],
        "untuk": "SD Negeri Remen 2",
    },
    "balikpapan": {
        "foto": A / "foto-balikpapan",
        "hero": "balikpapan-034.jpg",
        "grid": ["balikpapan-035.jpg", "balikpapan-036.jpg", "balikpapan-038.jpg", "balikpapan-029.jpg", "balikpapan-037.jpg", "balikpapan-043.jpg"],
        "wilayah": "Kota Balikpapan",
        "tanggal": "Jumat, 13 November 2026",
        "tempat": "Atwork Coworking Space, Balikpapan",
        "angka": [("54", "guru hadir langsung"), ("24", "sekolah asal peserta"), ("24", "guru Tuban bergabung daring")],
        "untuk": "Nama Sekolah Penerima",
    },
}


def cover(img, w, h, focus=0.5):
    """Potong gambar agar memenuhi kotak w x h tanpa distorsi."""
    return ImageOps.fit(img, (w, h), method=Image.LANCZOS, centering=(0.5, focus))


def rounded(img, r):
    mask = Image.new("L", img.size, 0)
    ImageDraw.Draw(mask).rounded_rectangle([0, 0, img.size[0] - 1, img.size[1] - 1], r, fill=255)
    out = Image.new("RGBA", img.size, (0, 0, 0, 0))
    out.paste(img, (0, 0), mask)
    return out


def wrap(draw, text, fnt, maxw):
    words, lines, cur = text.split(), [], ""
    for w in words:
        t = (cur + " " + w).strip()
        if draw.textlength(t, font=fnt) <= maxw:
            cur = t
        else:
            lines.append(cur)
            cur = w
    lines.append(cur)
    return lines


def kolase(key):
    k = KOTA[key]
    c = Image.new("RGB", (W, H), WHITE)

    # Panel kiri: gradasi biru tua
    pw = 1000
    panel = Image.new("RGB", (pw, H))
    pd = ImageDraw.Draw(panel)
    for y in range(H):
        t = y / H
        col = tuple(int(NAVY[i] * (1 - t) + NAVY2[i] * t) for i in range(3))
        pd.line([(0, y), (pw, y)], fill=col)
    # pola garis halus di pojok kanan bawah panel
    for i in range(0, 900, 36):
        pd.line([(pw - i, H), (pw, H - i)], fill=(255, 255, 255), width=1)
    panel = Image.blend(panel, Image.new("RGB", panel.size, NAVY), 0.0)
    c.paste(panel, (0, 0))
    d = ImageDraw.Draw(c)

    # Kotak tempat logo (diisi logo resmi dari Pertamina Foundation)
    x0 = 90
    d.rounded_rectangle([x0, 90, x0 + 520, 230], 18, outline=(255, 255, 255), width=3)
    d.text((x0 + 260, 160), "LOGO PERTAMINA FOUNDATION", font=font("SemiBold", 26), fill=(220, 232, 245), anchor="mm")

    # Judul
    fj = font("ExtraBold", 92)
    y = 330
    for line in ["PERTAMINA", "INCLUSIVE", "EDUCATORS", "DEVELOPMENT"]:
        d.text((x0, y), line, font=fj, fill=WHITE)
        y += 104
    d.text((x0, y + 6), "2026", font=font("ExtraBold", 92), fill=CYAN)
    y += 150
    # garis tiga warna
    for i, col in enumerate([RED, GREEN, BLUE]):
        d.rectangle([x0 + i * 92, y, x0 + i * 92 + 80, y + 12], fill=col)
    y += 60
    d.text((x0, y), k["wilayah"], font=font("Bold", 58), fill=WHITE)
    y += 84
    d.text((x0, y), k["tanggal"], font=font("Medium", 38), fill=(214, 228, 242))
    y += 56
    for line in wrap(d, k["tempat"], font("Medium", 34), pw - 2 * x0):
        d.text((x0, y), line, font=font("Medium", 34), fill=(214, 228, 242))
        y += 46

    # Angka kegiatan
    y += 50
    for num, lab in k["angka"]:
        d.text((x0, y), num, font=font("ExtraBold", 76), fill=CYAN)
        nx = x0 + d.textlength(num, font=font("ExtraBold", 76)) + 26
        for j, line in enumerate(wrap(d, lab, font("SemiBold", 32), pw - nx - 60)):
            d.text((nx, y + 10 + j * 38), line, font=font("SemiBold", 32), fill=WHITE)
        y += 104

    # Kartu nama sekolah penerima
    cy = H - 330
    d.rounded_rectangle([x0, cy, pw - 90, H - 90], 24, fill=WHITE)
    d.text((x0 + 44, cy + 40), "DIPERSEMBAHKAN UNTUK", font=font("Bold", 26), fill=NAVY2)
    d.text((x0 + 44, cy + 82), k["untuk"], font=font("ExtraBold", 50), fill=NAVY)
    msg = "Terima kasih telah mendampingi anak didik penerima Beasiswa Sobat Istimewa."
    for j, line in enumerate(wrap(d, msg, font("Medium", 28), pw - 90 - x0 - 88)):
        d.text((x0 + 44, cy + 156 + j * 38), line, font=font("Medium", 28), fill=INK)

    # Foto
    gx, gy, gap = pw + 40, 40, 24
    gw = W - gx - 40
    hero_h = 1000
    hero = Image.open(k["foto"] / k["hero"]).convert("RGB")
    c.paste(rounded(cover(hero, gw, hero_h, 0.55), 20), (gx, gy), rounded(cover(hero, gw, hero_h, 0.55), 20))
    cw = (gw - 2 * gap) // 3
    ch = (H - 40 - (gy + hero_h + gap) - gap) // 2
    for i, f in enumerate(k["grid"]):
        im = rounded(cover(Image.open(k["foto"] / f).convert("RGB"), cw, ch, 0.4), 16)
        x = gx + (i % 3) * (cw + gap)
        yy = gy + hero_h + gap + (i // 3) * (ch + gap)
        c.paste(im, (x, yy), im)

    # Label kecil di foto utama
    lab = f"PIED 2026  |  {k['wilayah']}"
    fl = font("Bold", 30)
    tw = d.textlength(lab, font=fl)
    d.rounded_rectangle([gx + 30, gy + 30, gx + 30 + tw + 50, gy + 92], 30, fill=(11, 60, 102))
    d.text((gx + 55, gy + 61), lab, font=fl, fill=WHITE, anchor="lm")

    c.save(OUT / f"kolase-{key}.jpg", quality=90)
    return c


def pigura(art, key, fw=46, ukuran=("60 cm", "40 cm")):
    """Gambar tiruan kolase di dalam pigura list aluminium silver dan kaca, tergantung di dinding."""
    art = art.resize((1500, 1000), Image.LANCZOS)
    # fw: lebar list dalam px. Kolase 1500 px = 60 cm, jadi 25 px per cm. ukuran: label garis ukur luar pigura.
    BW, BH = 2100, max(1500, 170 + 1000 + 2 * fw + 160)
    bg = Image.new("RGB", (BW, BH))
    bd = ImageDraw.Draw(bg)
    for y in range(BH):
        t = y / BH
        bd.line([(0, y), (BW, y)], fill=(int(238 - 14 * t), int(235 - 14 * t), int(229 - 14 * t)))
    ox, oy = (BW - (1500 + 2 * fw)) // 2, 170
    fwid, fhei = 1500 + 2 * fw, 1000 + 2 * fw

    # bayangan
    sh = Image.new("L", (BW, BH), 0)
    ImageDraw.Draw(sh).rectangle([ox + 18, oy + 30, ox + fwid + 18, oy + fhei + 30], fill=120)
    sh = sh.filter(ImageFilter.GaussianBlur(28))
    bg.paste(Image.new("RGB", (BW, BH), (90, 88, 84)), (0, 0), sh)

    # tali gantungan (paku dan kawat di balik pigura, terlihat sedikit di atas)
    bd = ImageDraw.Draw(bg)
    bd.line([(ox + fwid * 0.3, oy + 20), (BW // 2, oy - 70), (ox + fwid * 0.7, oy + 20)], fill=(120, 120, 120), width=3)
    bd.ellipse([BW // 2 - 9, oy - 80, BW // 2 + 9, oy - 62], fill=(95, 95, 95))

    # list aluminium: gradasi logam
    frame = Image.new("RGB", (fwid, fhei))
    fd = ImageDraw.Draw(frame)
    for i in range(fw):
        t = i / fw
        v = int(232 - 70 * abs(t - 0.35))
        fd.rectangle([i, i, fwid - 1 - i, fhei - 1 - i], outline=(v, v + 2, v + 6))
    fd.rectangle([fw - 2, fw - 2, fwid - fw + 1, fhei - fw + 1], outline=(130, 134, 140), width=2)
    frame.paste(art, (fw, fw))
    # pantulan kaca
    glare = Image.new("L", (fwid, fhei), 0)
    gdraw = ImageDraw.Draw(glare)
    gdraw.polygon([(fw + 900, fw), (fw + 1250, fw), (fw + 650, fw + 1000), (fw + 300, fw + 1000)], fill=34)
    gdraw.polygon([(fw + 1300, fw), (fw + 1380, fw), (fw + 780, fw + 1000), (fw + 700, fw + 1000)], fill=22)
    glare = glare.filter(ImageFilter.GaussianBlur(6))
    frame.paste(Image.new("RGB", frame.size, WHITE), (0, 0), glare)
    bg.paste(frame, (ox, oy))

    # keterangan ukuran
    bd = ImageDraw.Draw(bg)
    fs = font("SemiBold", 30)
    yy = oy + fhei + 80
    bd.line([(ox, yy), (ox + fwid, yy)], fill=(110, 110, 110), width=2)
    for x in (ox, ox + fwid):
        bd.line([(x, yy - 14), (x, yy + 14)], fill=(110, 110, 110), width=2)
    bd.text((BW // 2, yy + 40), ukuran[0], font=fs, fill=(80, 80, 80), anchor="mm")
    xx = ox + fwid + 60
    bd.line([(xx, oy), (xx, oy + fhei)], fill=(110, 110, 110), width=2)
    for y in (oy, oy + fhei):
        bd.line([(xx - 14, y), (xx + 14, y)], fill=(110, 110, 110), width=2)
    bd.text((xx + 30, oy + fhei // 2), ukuran[1], font=fs, fill=(80, 80, 80), anchor="lm")
    bg.convert("RGB").save(OUT / f"pigura-{key}.jpg", quality=88)


if __name__ == "__main__":
    for key in KOTA:
        pigura(kolase(key), key)
    print("selesai:", sorted(p.name for p in OUT.iterdir()))
