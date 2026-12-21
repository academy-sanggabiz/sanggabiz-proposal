#!/usr/bin/env python3
"""Gambar alur kerja empat tahap untuk proposal.

Jalankan: python3 -I pied-pertamina/_build/build_alur.py            (warna laporan, dipakai v1)
          python3 -I pied-pertamina/_build/build_alur.py --compro   (navy dan kuning compro, dipakai v2)
"""
import sys
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent.parent
OUT = HERE / "out"
OUT.mkdir(exist_ok=True)
F = ROOT / "tanoto" / "fonts"


def f(w, s):
    return ImageFont.truetype(str(F / f"Montserrat-{w}.ttf"), s)


NAVY, BLUE, CYAN, LIGHT, INK, MUTED = (27, 79, 121), (16, 92, 140), (52, 189, 207), (234, 242, 249), (29, 29, 31), (92, 95, 102)
COMPRO = "--compro" in sys.argv
if COMPRO:
    NAVY, BLUE, CYAN, LIGHT = (11, 57, 109), (11, 57, 109), (255, 192, 12), (238, 243, 249)

TAHAP = [
    ("1", "Desain", "Minggu 1", [["Pilih foto terbaik", "tiap kota"], ["Susun kolase", "60 x 40 cm"], ["Persetujuan Pertamina", "Foundation"]], "2 desain kolase"),
    ("2", "Cetak dan pigura", "Minggu 2", [["Nama sekolah di", "tiap berkas cetak"], ["Cetak uji warna"], ["Cetak dan pigura di", "vendor lokal tiap kota"]], "39 pigura siap gantung"),
    ("3", "Distribusi", "Minggu 3", [["Atur jadwal dengan", "tiap sekolah"], ["Antar dengan mobil"], ["Serah terima kepada", "kepala sekolah"]], "39 sekolah menerima"),
    ("4", "Laporan", "Minggu 4", [["Foto serah terima", "di tiap sekolah"], ["Tanda terima", "berstempel sekolah"], ["Laporan kepada", "Pertamina Foundation"]], "1 laporan distribusi"),
]

W, H = 2400, 900
im = Image.new("RGB", (W, H), "white")
d = ImageDraw.Draw(im)
bw, gap, top = 520, 40, 60
x = (W - (4 * bw + 3 * gap)) // 2
for i, (n, judul, waktu, isi, hasil) in enumerate(TAHAP):
    d.rounded_rectangle([x, top, x + bw, H - 60], 28, fill=LIGHT)
    d.rounded_rectangle([x, top, x + bw, top + 170], 28, fill=NAVY)
    d.rectangle([x, top + 120, x + bw, top + 170], fill=NAVY)
    d.ellipse([x + 30, top + 40, x + 120, top + 130], fill=CYAN)
    d.text((x + 75, top + 85), n, font=f("ExtraBold", 50), fill=(NAVY if COMPRO else "white"), anchor="mm")
    fs = 42
    while d.textlength(judul, font=f("Bold", fs)) > bw - 170:
        fs -= 2
    d.text((x + 145, top + 55 + (42 - fs) // 2), judul, font=f("Bold", fs), fill="white")
    d.text((x + 147, top + 110), waktu, font=f("Medium", 30), fill=(200, 225, 245))
    y = top + 215
    for item in isi:
        d.ellipse([x + 40, y + 14, x + 54, y + 28], fill=CYAN)
        for line in item:
            d.text((x + 70, y), line, font=f("Medium", 32), fill=INK)
            y += 44
        y += 26
    d.rounded_rectangle([x + 30, H - 200, x + bw - 30, H - 95], 18, fill="white", outline=CYAN, width=4)
    d.text((x + bw // 2, H - 147), hasil, font=f("Bold", 32), fill=BLUE, anchor="mm")
    if i < 3:
        ax = x + bw + 6
        d.polygon([(ax, H // 2 - 26), (ax + 28, H // 2), (ax, H // 2 + 26)], fill=CYAN)
    x += bw + gap
im.save(OUT / ("alur-kerja-compro.png" if COMPRO else "alur-kerja.png"))
print("selesai")
