#!/bin/sh
# Bangun alat dan ambil tangkapan layarnya ke assets/
set -e
python3 build_alat.py
T=$(mktemp -d); soffice --headless --convert-to pdf --outdir "$T" "../alat-bantu/Alat Cek WASH Sekolah - Sanggabiz.xlsx" >/dev/null 2>&1
pdftoppm -r 200 -png "$T"/*.pdf "$T/a"
python3 - "$T" <<'P'
import sys
from PIL import Image, ImageChops
for i, n in ((2, "cek"), (3, "rekap"), (4, "aksi")):
    im = Image.open(f"{sys.argv[1]}/a-{i}.png").convert("RGB")
    b = ImageChops.difference(im, Image.new("RGB", im.size, "white")).getbbox()
    im.crop((max(b[0]-16, 0), max(b[1]-16, 0), b[2]+16, b[3]+16)).save(f"assets/alat-{n}.png")
P
