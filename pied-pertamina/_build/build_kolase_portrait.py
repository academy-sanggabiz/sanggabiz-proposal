#!/usr/bin/env python3
"""Desain artefak PIED portrait 40 x 60 cm per kota, sesuai arahan tim 30 Desember 2026:
foto bersama besar di atas, enam foto kecil (pejabat, kegiatan, anak) di garis batas,
tempat logo Pertamina di kanan atas, lalu latar putih di bawah berisi judul kegiatan,
deskripsi kegiatan, dan label nama sekolah penerima.

Jalankan dari akar repo:
  python3 -I pied-pertamina/_build/build_kolase_portrait.py            # pratinjau 2000 x 3000 px
  python3 -I pied-pertamina/_build/build_kolase_portrait.py --cetak --semua
      # 4724 x 7087 px (300 dpi), satu berkas per sekolah di out/cetak/ (tidak di-commit)

Logo Pertamina belum ada di repo. Simpan berkas resmi dari Pertamina Foundation sebagai
assets/logo-pertamina.png (latar transparan), lalu jalankan ulang. Selama berkas itu belum ada,
kotak penanda dipakai sebagai gantinya.
"""
import re
import sys
from pathlib import Path

from PIL import Image, ImageDraw, ImageFilter, ImageFont, ImageOps

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent.parent
A = HERE / "assets"
OUT = HERE / "out"
OUT.mkdir(exist_ok=True)
MONT = ROOT / "tanoto" / "fonts"

CETAK = "--cetak" in sys.argv
SEMUA = "--semua" in sys.argv
S = 4724 / 2000 if CETAK else 1.0  # ukuran di bawah ditulis untuk kanvas 2000 x 3000 (50 px per cm)
W, H = round(2000 * S), round(3000 * S)

BIRU = (24, 62, 148)
MERAH = (214, 32, 60)
PUTIH = (255, 255, 255)
ABU = (70, 74, 84)

FOTO_BAWAH = 1800  # foto bersama dari atas sampai sini, latar putih di bawahnya


def s(v):
    return round(v * S)


def font(name, size):
    return ImageFont.truetype(str(MONT / f"Montserrat-{name}.ttf"), max(8, s(size)))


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


def sekolah():
    """Ambil daftar sekolah dari skrip proposal supaya hanya ada satu sumber."""
    js = (HERE / "build_proposal.js").read_text()
    out = {}
    for key, nama in (("balikpapan", "BALIKPAPAN"), ("tuban", "TUBAN")):
        blok = re.search(rf"const {nama} = \[(.*?)\];", js, re.S).group(1)
        out[key] = [x.replace("\\u2019", "\u2019") for x in re.findall(r'"([^"]+)"', blok)]
    return out


KOTA = {
    "balikpapan": {
        "kota": "Kota Balikpapan",
        "tanggal": "13 November 2026",
        "utama": ("foto-balikpapan/balikpapan-034.jpg", 0.45),
        "kecil": [
            ("foto-balikpapan/balikpapan-029.jpg", "Ketua Tim Kurikulum Disdikbud Kota Balikpapan", 0.3),
            ("foto-balikpapan/balikpapan-033.jpg", "Manager Comrel PT Pertamina Patra Niaga", 0.3),
            ("foto-balikpapan/balikpapan-035.jpg", "Sesi Materi", 0.35),
            ("foto-balikpapan/balikpapan-038.jpg", "Sesi Diskusi", 0.4),
            ("polaroid-balikpapan/b392.jpg", "Sobat Istimewa", 0.3),
            ("polaroid-balikpapan/b404.jpg", "Sobat Istimewa", 0.3),
        ],
        "deskripsi": "PIED 2026 di Kota Balikpapan membekali guru dari sekolah penerima Beasiswa Sobat "
                     "Istimewa untuk mendampingi anak berkebutuhan khusus di kelas. Sebanyak 54 guru dari "
                     "24 sekolah hadir langsung di Atwork Coworking Space, dan 24 guru dari Kabupaten Tuban "
                     "mengikuti secara daring.",
    },
    "tuban": {
        "kota": "Kabupaten Tuban",
        "tanggal": "26 November 2026",
        "utama": ("polaroid-tuban/t-foto-bersama.jpg", 0.45),
        "kecil": [
            ("polaroid-tuban/t-bupati.jpg", "Bupati Tuban", 0.35),
            ("polaroid-tuban/t030.jpg", "Perwakilan Fuel Terminal Manager Tuban", 0.35),
            ("foto-tuban/tuban-035.jpg", "Sesi Materi", 0.4),
            ("foto-tuban/tuban-040.jpg", "Sesi Diskusi", 0.4),
            ("polaroid-tuban/t090.jpg", "Sobat Istimewa", 0.3),
            ("polaroid-tuban/t111.jpg", "Sobat Istimewa", 0.3),
        ],
        "deskripsi": "PIED 2026 di Kabupaten Tuban membekali guru dari sekolah penerima Beasiswa Sobat "
                     "Istimewa untuk mendampingi anak berkebutuhan khusus di kelas. Sebanyak 29 guru dari "
                     "20 sekolah hadir di Dinas Pendidikan Kabupaten Tuban, dan 22 guru dari Kota "
                     "Balikpapan mengikuti secara daring.",
    },
}


def isi(foto, w, h, fy):
    im = ImageOps.exif_transpose(Image.open(A / foto)).convert("RGB")
    return ImageOps.fit(im, (w, h), Image.LANCZOS, centering=(0.5, fy))


def kartu(foto, cap, fy):
    """Foto kecil berbingkai putih dengan keterangan di bawahnya."""
    w, ph, pad, capH = s(290), s(250), s(14), s(92)
    card = Image.new("RGBA", (w, pad + ph + capH), PUTIH + (255,))
    card.paste(isi(foto, w - 2 * pad, ph, fy), (pad, pad))
    d = ImageDraw.Draw(card)
    f = font("Bold", 21)
    lines = wrap(d, cap, f, w - 2 * pad)[:3]
    lh = s(26)
    y0 = pad + ph + (capH - lh * len(lines)) // 2 + s(2)
    for i, ln in enumerate(lines):
        d.text((w // 2, y0 + i * lh + lh // 2), ln, font=f, fill=BIRU, anchor="mm")
    return card


def tempel(kanvas, card, x, y, rot):
    r = card.rotate(rot, resample=Image.BICUBIC, expand=True)
    sh = Image.new("RGBA", r.size, (0, 0, 0, 0))
    sh.putalpha(r.getchannel("A").point(lambda a: 90 if a else 0))
    sh = sh.filter(ImageFilter.GaussianBlur(s(9)))
    kanvas.alpha_composite(sh, (x + s(6), y + s(10)))
    kanvas.alpha_composite(r, (x, y))


def logo(kanvas):
    f = A / "logo-pertamina.png"
    x1, y1 = W - s(70), s(70)
    if f.exists():
        lg = Image.open(f).convert("RGBA")
        lg.thumbnail((s(380), s(170)), Image.LANCZOS)
        box = Image.new("RGBA", (lg.width + s(40), lg.height + s(30)), PUTIH + (235,))
        box.alpha_composite(lg, (s(20), s(15)))
        kanvas.alpha_composite(box, (x1 - box.width, y1))
        return
    # penanda sementara
    bw, bh = s(380), s(150)
    box = Image.new("RGBA", (bw, bh), PUTIH + (225,))
    d = ImageDraw.Draw(box)
    d.rectangle([s(6), s(6), bw - s(7), bh - s(7)], outline=MERAH, width=s(4))
    d.text((bw // 2, bh // 2 - s(16)), "LOGO PERTAMINA", font=font("ExtraBold", 30), fill=MERAH, anchor="mm")
    d.text((bw // 2, bh // 2 + s(24)), "berkas resmi menyusul", font=font("Medium", 20), fill=ABU, anchor="mm")
    kanvas.alpha_composite(box, (x1 - bw, y1))


def desain(key, nama_sekolah):
    k = KOTA[key]
    kanvas = Image.new("RGBA", (W, H), PUTIH + (255,))

    # foto bersama, lebar penuh
    f, fy = k["utama"]
    kanvas.paste(isi(f, W, s(FOTO_BAWAH), fy), (0, 0))
    # bayangan halus di bawah foto supaya baris foto kecil terbaca
    g = Image.new("L", (1, s(260)))
    for i in range(s(260)):
        g.putpixel((0, i), int(120 * (i / s(260)) ** 2))
    kanvas.alpha_composite(Image.merge("RGBA", (*Image.new("RGB", (W, s(260)), (0, 0, 0)).split(), g.resize((W, s(260))))),
                           (0, s(FOTO_BAWAH - 260)))
    logo(kanvas)

    # enam foto kecil di garis batas foto dan latar putih
    n, cw, gap = len(k["kecil"]), s(290), s(18)
    x0 = (W - (n * cw + (n - 1) * gap)) // 2
    rots = [-2.0, 1.5, -1.0, 2.0, -1.5, 1.0]
    for i, (foto, cap, fy) in enumerate(k["kecil"]):
        tempel(kanvas, kartu(foto, cap, fy), x0 + i * (cw + gap) - s(6), s(FOTO_BAWAH - 210) + (s(12) if i % 2 else 0), rots[i])

    d = ImageDraw.Draw(kanvas)
    mx = s(110)
    y = s(FOTO_BAWAH + 330)
    d.text((W // 2, y), "PROGRAM SOBAT ISTIMEWA", font=font("ExtraBold", 34), fill=MERAH, anchor="mm")
    y += s(62)
    ft = font("ExtraBold", 66)
    for ln in wrap(d, "Pertamina Inclusive Educators Development (PIED) 2026", ft, W - 2 * mx):
        d.text((W // 2, y), ln, font=ft, fill=BIRU, anchor="mm")
        y += s(80)
    d.text((W // 2, y + s(4)), f"{k['kota']}, {k['tanggal']}", font=font("SemiBold", 34), fill=ABU, anchor="mm")
    y += s(50)
    d.line([(W // 2 - s(90), y), (W // 2 + s(90), y)], fill=(245, 190, 30), width=s(6))
    y += s(46)
    fd = font("Medium", 34)
    for ln in wrap(d, k["deskripsi"], fd, W - 2 * mx - s(40)):
        d.text((W // 2, y), ln, font=fd, fill=(45, 48, 56), anchor="mm")
        y += s(50)

    # label nama sekolah penerima
    bh = s(118)
    by = H - s(95) - bh
    d.rounded_rectangle([mx, by, W - mx, by + bh], radius=s(20), fill=BIRU)
    d.text((W // 2, by + s(36)), "Untuk", font=font("Medium", 26), fill=(220, 230, 245), anchor="mm")
    fn = font("ExtraBold", 40)
    while d.textlength(nama_sekolah, font=fn) > W - 2 * mx - s(60):
        fn = ImageFont.truetype(fn.path, fn.size - 2)
    d.text((W // 2, by + s(80)), nama_sekolah, font=fn, fill=PUTIH, anchor="mm")
    return kanvas.convert("RGB")


def pigura(art, key):
    """Tiruan desain di dalam pigura aluminium silver berkaca: dalam 40 x 60 cm, luar 48 x 68 cm."""
    art = art.resize((1000, 1500), Image.LANCZOS)  # 25 px per cm
    fw = 100  # list 4 cm
    fwid, fhei = 1000 + 2 * fw, 1500 + 2 * fw
    BW, BH = 1750, 2120
    bg = Image.new("RGB", (BW, BH))
    bd = ImageDraw.Draw(bg)
    for y in range(BH):
        t = y / BH
        bd.line([(0, y), (BW, y)], fill=(int(238 - 14 * t), int(235 - 14 * t), int(229 - 14 * t)))
    ox, oy = 150, 150
    sh = Image.new("L", (BW, BH), 0)
    ImageDraw.Draw(sh).rectangle([ox + 18, oy + 30, ox + fwid + 18, oy + fhei + 30], fill=120)
    sh = sh.filter(ImageFilter.GaussianBlur(28))
    bg.paste(Image.new("RGB", (BW, BH), (90, 88, 84)), (0, 0), sh)
    bd = ImageDraw.Draw(bg)
    cx = ox + fwid // 2
    bd.line([(ox + fwid * 0.25, oy + 20), (cx, oy - 80), (ox + fwid * 0.75, oy + 20)], fill=(120, 120, 120), width=3)
    bd.ellipse([cx - 9, oy - 90, cx + 9, oy - 72], fill=(95, 95, 95))
    frame = Image.new("RGB", (fwid, fhei))
    fd = ImageDraw.Draw(frame)
    for i in range(fw):
        v = int(232 - 70 * abs(i / fw - 0.35))
        fd.rectangle([i, i, fwid - 1 - i, fhei - 1 - i], outline=(v, v + 2, v + 6))
    fd.rectangle([fw - 2, fw - 2, fwid - fw + 1, fhei - fw + 1], outline=(130, 134, 140), width=2)
    frame.paste(art, (fw, fw))
    glare = Image.new("L", (fwid, fhei), 0)
    gd = ImageDraw.Draw(glare)
    gd.polygon([(fw + 600, fw), (fw + 900, fw), (fw + 300, fw + 1500), (fw + 0, fw + 1500)], fill=30)
    glare = glare.filter(ImageFilter.GaussianBlur(6))
    frame.paste(Image.new("RGB", frame.size, PUTIH), (0, 0), glare)
    bg.paste(frame, (ox, oy))
    fs = ImageFont.truetype(str(MONT / "Montserrat-SemiBold.ttf"), 30)
    yy = oy + fhei + 70
    bd.line([(ox, yy), (ox + fwid, yy)], fill=(110, 110, 110), width=2)
    for x in (ox, ox + fwid):
        bd.line([(x, yy - 14), (x, yy + 14)], fill=(110, 110, 110), width=2)
    bd.text((cx, yy + 40), "48 cm (ukuran luar pigura)", font=fs, fill=(80, 80, 80), anchor="mm")
    xx = ox + fwid + 60
    bd.line([(xx, oy), (xx, oy + fhei)], fill=(110, 110, 110), width=2)
    for y in (oy, oy + fhei):
        bd.line([(xx - 14, y), (xx + 14, y)], fill=(110, 110, 110), width=2)
    bd.text((xx + 30, oy + fhei // 2), "68 cm", font=fs, fill=(80, 80, 80), anchor="lm")
    bg.save(OUT / f"pigura-portrait-{key}.jpg", quality=88)


if __name__ == "__main__":
    daftar = sekolah()
    hasil = []
    for key in KOTA:
        if CETAK and SEMUA:
            folder = OUT / "cetak"
            folder.mkdir(exist_ok=True)
            for i, nama in enumerate(daftar[key], 1):
                slug = re.sub(r"[^a-z0-9]+", "-", nama.lower()).strip("-")
                desain(key, nama).save(folder / f"{key}-{i:02d}-{slug}.jpg", quality=95, dpi=(300, 300))
            hasil.append(f"cetak/{key}: {len(daftar[key])} berkas")
            continue
        art = desain(key, daftar[key][0])
        art.save(OUT / f"kolase-portrait-{key}.jpg", quality=90)
        pigura(art if not CETAK else art.resize((2000, 3000)), key)
        hasil += [f"kolase-portrait-{key}.jpg", f"pigura-portrait-{key}.jpg"]
    print("selesai:", hasil)
