"""Membuat visual SVG untuk silabus Pak DAH, lalu merender PNG lewat Chromium.

Pemakaian (dari akar repo): python3 pak-dah/_build/build_visual.py
Hasil: pak-dah/_build/visual/*.svg dan *.png
"""
import json
import os
import subprocess
from pathlib import Path

from data_silabus import BREAKS, CLOSE, LEVELS, OPEN, WINDOWS
from svgkit import (BLUE, BLUE_L, GREY, GREY_F, GREY_T, INK, LV, PINK, PINK_L, ROW_ALT, TEAL, TEAL_D,
                    TEAL_H, TEAL_L, WHITE, arrow, chip, circle, curve, icon, line, lines_needed, rect, svg,
                    text)

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "visual"
OUT.mkdir(exist_ok=True)
FILES = {}
RED = "#C8102E"
AMBER = "#F2A900"
GREEN = "#2E9E5B"


def save(name, w, h, body):
    (OUT / f"{name}.svg").write_text(svg(w, h, body), encoding="utf-8")
    FILES[name] = (w, h)


# ======================================================================
# 01 kebutuhan ke hasil
# ======================================================================
def v_kebutuhan():
    W, H = 1223, 550
    b = []
    b.append(text(0, 0, "YANG SERING TERJADI DI PEMDA", 13, True, TEAL))
    b.append(text(445, 0, "JENJANG PAK DAH", 13, True, TEAL))
    b.append(text(890, 0, "YANG BISA DIKERJAKAN PESERTA", 13, True, BLUE))
    needs = [("doc", "Kerja sama tidak terpetakan", "Dokumen sudah ditandatangani, tetapi tidak ada daftar yang menunjukkan mana yang berjalan"),
             ("clip", "Laporan menumpuk", "Laporan dibuat, tetapi tidak menunjukkan arah dan dampak kerja sama"),
             ("gauge", "Angka sulit dibaca", "Pimpinan dan TKKSD perlu gambaran cepat untuk mengambil keputusan")]
    ny = [40, 170, 300]
    mods = [("B", "Basic, 2 hari", "Mencatat kerja sama dengan rapi", "table"),
            ("I", "Intermediate, 3 hari", "Dari data ke dashboard dan laporan", "gauge"),
            ("A", "Advanced, 3 hari", "Dari data ke dampak", "chart")]
    my = [40, 170, 300]
    mh = 110
    links = {0: [0], 1: [1, 2], 2: [1]}
    for ni, targets in links.items():
        for t in targets:
            b.append(curve(335, ny[ni] + 55, 445, my[t] + mh / 2, TEAL_L, 4))
    for i, (ic, t, d) in enumerate(needs):
        y = ny[i]
        b.append(rect(0, y, 335, 110, ROW_ALT, 12, GREY))
        b.append(icon(ic, 48, y + 55, 30, TEAL_H))
        b.append(text(92, y + 18, t, 17, True, INK, width=230))
        b.append(text(92, y + 18 + 22 * lines_needed(t, 230, 17, True), d, 12.5, False, GREY_T, width=232))
    for i, (k, name, sub, ic) in enumerate(mods):
        y = my[i]
        c = LV[k]
        b.append(rect(445, y, 335, mh, WHITE, 14, c, 2.5))
        b.append(rect(445, y, 335, 8, c, 4))
        b.append(icon(ic, 445 + 48, y + 58, 30, c))
        b.append(text(445 + 92, y + 30, name, 17, True, c))
        b.append(text(445 + 92, y + 56, sub, 13.5, False, INK, width=230))
    outs = ["Mengisi dan memeriksa database kerja sama satu OPD di Google Sheet, lengkap dengan IKU-A dan IKU-B",
            "Membuat dashboard Looker Studio yang bisa difilter, lalu menulis narasi evaluasi dari angkanya",
            "Membaca tren, menulis temuan dan rekomendasi kebijakan, dan menyusun laporan evaluasi lengkap"]
    for i, o in enumerate(outs):
        y = my[i]
        b.append(arrow(782, y + mh / 2, 884, y + mh / 2, LV[mods[i][0]], 2.5, 9))
        b.append(rect(890, y, 333, mh, BLUE_L, 12))
        b.append(icon("check", 890 + 28, y + mh / 2, 16, BLUE))
        b.append(text(956, y + mh / 2, o, 13, False, INK, width=258, valign="middle"))
    y = 462
    b.append(line(0, y - 14, W, y - 14, GREY, 1.2))
    b.append(text(0, y - 4, "KETENTUAN PROGRAM", 12, True, GREY_T))
    chips = [("people", "Anggota TKKSD dan OPD"), ("laptop", "Daring, luring, atau hybrid"),
             ("calendar", "2 sampai 3 hari per level"), ("star", "Studi kasus Pemkot Yogyakarta"),
             ("pencil", "Materi bisa disesuaikan")]
    cw = (W - 4 * 14) / 5
    for i, (ic, lab) in enumerate(chips):
        x = i * (cw + 14)
        b.append(rect(x, y + 22, cw, 54, TEAL_L, 27))
        b.append(icon(ic, x + 27, y + 49, 19, TEAL_D))
        b.append(text(x + 54, y + 49, lab, 13, True, INK, valign="middle", width=cw - 60))
    save("01-kebutuhan-ke-hasil", W, H, "\n".join(b))


# ======================================================================
# 02 jenjang program
# ======================================================================
def v_jenjang():
    W, H = 1223, 560
    b = []
    cw, g = 375, 49
    hs = [300, 330, 360]
    for i, lv in enumerate(LEVELS):
        x = i * (cw + g)
        h = hs[i]
        y = 470 - h
        c = LV[lv["kode"]]
        b.append(rect(x, y, cw, h, WHITE, 16, c, 2.5))
        b.append(rect(x, y, cw, 64, c, 16))
        b.append(rect(x, y + 40, cw, 24, c, 0))
        b.append(text(x + 20, y + 14, f"LEVEL {i + 1}", 12, True, WHITE))
        b.append(text(x + 20, y + 32, lv["nama"], 22, True, WHITE))
        nses = sum(len(d) for d in lv["days"])
        b.append(text(x + cw - 20, y + 20, f"{lv['hari']} hari", 20, True, WHITE, "end"))
        b.append(text(x + cw - 20, y + 44, f"{nses} sesi", 13, False, WHITE, "end"))
        yy = y + 82
        b.append(text(x + 20, yy, lv["judul"], 16, True, INK, width=cw - 40))
        yy += 22 * lines_needed(lv["judul"], cw - 40, 16, True) + 6
        b.append(text(x + 20, yy, lv["fokus"], 12.5, False, GREY_T, width=cw - 40, lh=1.3))
        yy += 16.3 * lines_needed(lv["fokus"], cw - 40, 12.5) + 14
        b.append(text(x + 20, yy, "HASIL UTAMA", 11.5, True, c))
        yy += 18
        oh = 16 * lines_needed(lv["output"], cw - 68, 12.5, True) + 20
        b.append(rect(x + 16, yy, cw - 32, oh, BLUE_L if i else TEAL_L, 10))
        b.append(text(x + 30, yy + 10, lv["output"], 12.5, True, INK, width=cw - 68))
        if i < 2:
            b.append(arrow(x + cw + 4, 470 - 40, x + cw + g - 4, 470 - 40, GREY_F, 3, 11))
    # pita bawah: yang diteruskan
    y = 492
    for i, lv in enumerate(LEVELS):
        x = i * (cw + g)
        b.append(chip(x, y, cw, 48, lv["diteruskan"], PINK_L, INK, 12, False))
    save("02-jenjang", W, H, "\n".join(b))


# ======================================================================
# 03 alur program
# ======================================================================
def v_alur():
    W, H = 1223, 555
    b = []
    stages = [("search", "Pendaftaran", "H-14 sampai H-7",
               "Formulir pendaftaran per OPD. Peserta diminta membawa daftar dan salinan dokumen kerja sama OPD-nya.",
               "Daftar peserta dan data awal", TEAL_D),
              ("laptop", "Persiapan kelas", "H-7 sampai H-1",
               "Akun Google peserta dicek. Templat dibagikan lewat Google Drive. Kuis awal 10 soal.",
               "Templat siap di Drive", TEAL_D),
              ("people", "Kelas Basic", "2 hari", "Database kerja sama 1 OPD dan angka IKU", "Database OPD", LV["B"]),
              ("gauge", "Kelas Intermediate", "3 hari", "Dashboard Looker Studio dan narasi evaluasi", "Dashboard OPD",
               LV["I"]),
              ("chart", "Kelas Advanced", "3 hari", "Analisis dampak, temuan, rekomendasi, laporan", "Laporan evaluasi",
               LV["A"]),
              ("chat2", "Forum pasca pelatihan", "Setelah kelas",
               "Forum koordinasi, rekaman kelas, dan video tutorial templat di Google Drive.",
               "Pendampingan berlanjut", TEAL_D)]
    sw = W / 6
    b.append(line(sw / 2, 60, W - sw / 2, 60, TEAL_L, 6))
    for i, (ic, t, when, d, out, c) in enumerate(stages):
        cx = sw / 2 + i * sw
        b.append(icon(ic, cx, 60, 34, c))
        b.append(chip(cx - 82, 106, 164, 28, when, TEAL_L, TEAL_D, 12))
        b.append(text(cx, 148, t, 15.5, True, INK, "middle", width=sw - 16))
        nl = lines_needed(t, sw - 16, 15.5, True)
        b.append(text(cx, 148 + 20 * nl + 6, d, 12.5, False, GREY_T, "middle", width=sw - 24, lh=1.3))
        b.append(chip(cx - 86, 262, 172, 34, out, PINK, INK, 12))
    b.append(rect(2 * sw + 6, 20, 3 * sw - 12, 292, "none", 16, GREY_F, 1.5, "6 5"))
    b.append(text(3.5 * sw, 322, "Tiap level bisa diambil terpisah. Peserta Intermediate dan Advanced membawa hasil level sebelumnya atau memakai data contoh.",
                  12.5, False, GREY_T, "middle", width=3 * sw - 30, italic=True))
    # cara belajar
    y = 425
    b.append(line(0, y - 14, W, y - 14, GREY, 1.2))
    b.append(text(0, y - 4, "CARA BELAJAR DI SETIAP SESI", 12, True, GREY_T))
    ways = [("chat", "Contoh nyata", "Pemandu Pemkot Yogyakarta menunjukkan cara mereka bekerja"),
            ("laptop", "Praktik di laptop", "Peserta langsung mengerjakan di templat, bukan hanya mendengar"),
            ("table", "Data sendiri", "Peserta memakai data kerja sama OPD-nya sendiri, atau data contoh"),
            ("star", "Bantuan AI", "Asisten AI dipakai untuk rumus dan kalimat, lalu hasilnya dicek ulang")]
    cw = (W - 3 * 16) / 4
    for i, (ic, t, d) in enumerate(ways):
        x = i * (cw + 16)
        b.append(rect(x, y + 22, cw, 100, ROW_ALT, 12, GREY))
        b.append(icon(ic, x + 36, y + 72, 22, TEAL_H))
        b.append(text(x + 70, y + 36, t, 14, True, INK, width=cw - 84))
        b.append(text(x + 70, y + 58, d, 12, False, GREY_T, width=cw - 84))
    save("03-alur-program", W, H, "\n".join(b))


# ======================================================================
# 04 peta sesi per hari
# ======================================================================
def fmt(m):
    return f"{m // 60:02d}.{m % 60:02d}"


def place(sessions):
    """Bagi sesi ke jendela materi. Hasil: list (no, judul, mulai, selesai) per potongan."""
    segs = []
    wi, pos = 0, WINDOWS[0][0]
    for no, title, mnt, *_ in sessions:
        left = mnt
        while left > 0:
            ws, we = WINDOWS[wi]
            take = min(left, we - pos)
            segs.append((no, title, pos, pos + take))
            pos += take
            left -= take
            if pos >= we and wi + 1 < len(WINDOWS):
                wi += 1
                pos = WINDOWS[wi][0]
    return segs


def v_peta():
    W, H = 1223, 590
    b = []
    x0 = 150
    t0, t1 = 8 * 60, 16 * 60
    k = (W - x0) / (t1 - t0)
    rh, gap = 50, 8
    y = 36
    for hr in range(8, 17):
        tx = x0 + (hr * 60 - t0) * k
        b.append(line(tx, 26, tx, 26 + 8 * (rh + gap) + 6, GREY, 1))
        anc = "start" if hr == 8 else ("end" if hr == 16 else "middle")
        b.append(text(tx, 6, f"{hr:02d}.00", 11.5, hr in (8, 16), GREY_T if hr not in (8, 16) else INK, anc))
    for lv in LEVELS:
        c = LV[lv["kode"]]
        for di, day in enumerate(lv["days"]):
            b.append(text(0, y + 6, lv["nama"], 13, True, c))
            b.append(text(0, y + 26, f"Hari {di + 1}", 12, False, GREY_T))
            for s, e, lab in [OPEN + ("",), CLOSE + ("",)]:
                b.append(rect(x0 + (s - t0) * k + 1, y, (e - s) * k - 2, rh, PINK, 4))
            for s, e, lab in BREAKS:
                b.append(rect(x0 + (s - t0) * k + 1, y, (e - s) * k - 2, rh, GREY, 4))
                if e - s >= 60:
                    b.append(text(x0 + (s + e - 2 * t0) / 2 * k, y + rh / 2, lab, 11, True, GREY_T, "middle",
                                  valign="middle"))
            segs = place(day)
            for no, title, s, e in segs:
                w = (e - s) * k
                b.append(rect(x0 + (s - t0) * k + 1, y, w - 2, rh, c, 5))
                if w > 46:
                    b.append(text(x0 + (s - t0) * k + 8, y + 7, f"Sesi {no}", 11.5, True, WHITE))
                    if w > 120 and lines_needed(title, w - 14, 10) <= 2:
                        b.append(text(x0 + (s - t0) * k + 8, y + 23, title, 10, False, WHITE, width=w - 14, lh=1.15))
            y += rh + gap
    # keterangan
    ly = y + 22
    items = [(LV["B"], "Basic"), (LV["I"], "Intermediate"), (LV["A"], "Advanced"),
             (PINK, "Pembukaan dan penutupan harian"), (GREY, "Rehat dan ishoma")]
    lx = 0
    for col, lab in items:
        b.append(rect(lx, ly, 18, 18, col, 4))
        b.append(text(lx + 26, ly, lab, 12.5, False, INK))
        lx += 34 + len(lab) * 7.2
    b.append(text(W, ly, "Sesi panjang berlanjut setelah rehat", 12, False, GREY_T, "end", italic=True))
    save("04-peta-hari", W, H, "\n".join(b))


# ======================================================================
# 05 contoh aset: database dan dashboard (data rekaan)
# ======================================================================
ROWS = [
    ("1", "Promosi wisata bersama", "Kab. Tetangga A", "Antardaerah", "12/01/2025", "Berjalan", "Ya"),
    ("2", "Pelatihan pemandu wisata", "Universitas B", "Perguruan tinggi", "03/03/2025", "Berjalan", "Ya"),
    ("3", "Paket wisata desa", "PT C Travel", "Swasta", "20/05/2025", "Belum", "Ya"),
    ("4", "Festival budaya tahunan", "Kota Kembar D", "Antardaerah", "14/07/2025", "Berjalan", "Ya"),
    ("5", "Sertifikasi homestay", "Asosiasi E", "Lembaga", "02/09/2025", "Berjalan", "Ya"),
    ("6", "Aplikasi tiket terpadu", "PT F Digital", "Swasta", "18/01/2026", "Belum", "Cek"),
    ("7", "Data kunjungan wisata", "Universitas B", "Perguruan tinggi", "06/01/2026", "Berjalan", "Ya"),
    ("8", "Rute bus wisata", "Kab. Tetangga A", "Antardaerah", "10/02/2026", "Berjalan", "Ya"),
]


def gauge(cx, cy, r, pct, label, desc):
    import math
    b = []
    segs = [(0, 50, RED), (50, 75, AMBER), (75, 100, GREEN)]
    for a0, a1, col in segs:
        t0 = math.pi * (1 - a0 / 100)
        t1 = math.pi * (1 - a1 / 100)
        x1, y1 = cx + r * math.cos(t0), cy - r * math.sin(t0)
        x2, y2 = cx + r * math.cos(t1), cy - r * math.sin(t1)
        b.append(f'<path d="M{x1:.1f},{y1:.1f} A{r},{r} 0 0 1 {x2:.1f},{y2:.1f}" fill="none" stroke="{col}" '
                 f'stroke-width="14"/>')
    t = math.pi * (1 - pct / 100)
    b.append(line(cx, cy, cx + (r - 18) * math.cos(t), cy - (r - 18) * math.sin(t), INK, 3.5))
    b.append(circle(cx, cy, 6, INK))
    b.append(text(cx, cy + 14, f"{pct:g}%".replace(".", ","), 22, True, INK, "middle"))
    b.append(text(cx, cy - r - 44, label, 15, True, TEAL_D, "middle"))
    b.append(text(cx, cy - r - 24, desc, 10.5, False, GREY_T, "middle"))
    return "".join(b)


def v_contoh():
    W, H = 1223, 560
    b = []
    # kiri: lembar Google Sheet
    sx, sw = 0, 640
    b.append(rect(sx, 0, sw, 520, WHITE, 10, GREY_F, 1.2))
    b.append(rect(sx, 0, sw, 40, "#1E8E3E", 10))
    b.append(rect(sx, 24, sw, 16, "#1E8E3E", 0))
    b.append(text(sx + 16, 20, "Database Kerja Sama Daerah | Dinas Pariwisata (contoh)", 14, True, WHITE,
                  valign="middle"))
    cols = [("No", 30), ("Judul kerja sama", 160), ("Mitra", 112), ("Jenis mitra", 108), ("Tanggal PKS", 84),
            ("Pelaksanaan", 82), ("Valid", 48)]
    hy = 52
    x = sx + 8
    for nm, w in cols:
        b.append(rect(x, hy, w, 30, TEAL_L, 0, GREY, 0.8))
        b.append(text(x + 5, hy + 15, nm, 11, True, TEAL_D, valign="middle"))
        x += w
    for r, row in enumerate(ROWS):
        y = hy + 30 + r * 30
        x = sx + 8
        for (nm, w), val in zip(cols, row):
            fill = WHITE if r % 2 == 0 else ROW_ALT
            if nm == "Pelaksanaan":
                fill = "#E6F4EA" if val == "Berjalan" else "#FCE8E6"
            if nm == "Valid" and val == "Cek":
                fill = "#FEF7E0"
            b.append(rect(x, y, w, 30, fill, 0, GREY, 0.8))
            b.append(text(x + 5, y + 15, val, 10.5, nm == "Pelaksanaan", INK, valign="middle"))
            x += w
    y = hy + 30 + len(ROWS) * 30 + 16
    notes = [("#E6F4EA", "Hijau: kerja sama sudah berjalan"), ("#FCE8E6", "Merah muda: belum berjalan"),
             ("#FEF7E0", "Kuning: data perlu dicek pemeriksa")]
    for i, (f, t) in enumerate(notes):
        b.append(rect(sx + 12, y + i * 26, 18, 18, f, 3, GREY_F, 0.8))
        b.append(text(sx + 38, y + i * 26 + 1, t, 11.5, False, INK))
    b.append(text(sx + 12, y + 86, "Satu baris untuk satu dokumen. Tanggal, jenis mitra, dan status dipilih dari daftar "
                                   "sehingga tidak ada isian yang berbeda tulis.", 11.5, False, GREY_T, width=sw - 30))
    # panah
    b.append(arrow(sx + sw + 10, 250, sx + sw + 56, 250, TEAL_H, 3.5, 12))
    b.append(text(sx + sw + 33, 270, "otomatis", 10.5, True, TEAL_H, "middle"))
    # kanan: dashboard
    dx, dw = 710, 513
    b.append(rect(dx, 0, dw, 520, WHITE, 10, GREY_F, 1.2))
    b.append(rect(dx, 0, dw, 40, BLUE, 10))
    b.append(rect(dx, 24, dw, 16, BLUE, 0))
    b.append(text(dx + 16, 20, "Dashboard Kerja Sama | Looker Studio", 14, True, WHITE, valign="middle"))
    # filter
    for i, lab in enumerate(["Tahun: Semua", "Jenis mitra: Semua"]):
        b.append(rect(dx + 16 + i * 160, 52, 148, 26, ROW_ALT, 6, GREY))
        b.append(text(dx + 26 + i * 160, 65, lab + "  v", 11, False, INK, valign="middle"))
    b.append(gauge(dx + 130, 232, 84, 75, "IKU-A", "dilaksanakan sejak PKS ditandatangani"))
    b.append(gauge(dx + 383, 232, 84, 66.7, "IKU-B", "dokumen 2026 yang sudah ditindaklanjuti"))
    cards = [("8", "dokumen kerja sama"), ("6", "mitra"), ("6", "sudah berjalan")]
    cw = (dw - 32 - 2 * 10) / 3
    for i, (n, t) in enumerate(cards):
        x = dx + 16 + i * (cw + 10)
        b.append(rect(x, 290, cw, 74, ROW_ALT, 8, GREY))
        b.append(text(x + 14, 298, n, 26, True, TEAL_D))
        b.append(text(x + 14, 336, t, 11.5, False, GREY_T))
    # batang per jenis
    b.append(text(dx + 16, 378, "Jumlah kerja sama per jenis mitra", 12, True, INK))
    bars = [("Antardaerah", 3), ("Perguruan tinggi", 2), ("Swasta", 2), ("Lembaga", 1)]
    for i, (lab, n) in enumerate(bars):
        y = 402 + i * 26
        b.append(text(dx + 16, y + 2, lab, 11, False, INK))
        b.append(rect(dx + 130, y, n * 90, 18, TEAL_H, 3))
        b.append(text(dx + 136 + n * 90, y + 2, str(n), 11, True, TEAL_D))
    # catatan bawah
    b.append(text(0, 534, "Data rekaan buatan Sanggabiz untuk contoh. IKU-A: 6 dari 8 dokumen sudah berjalan (75 persen). "
                          "IKU-B: 2 dari 3 dokumen yang ditandatangani tahun 2026 sudah berjalan (66,7 persen).",
                  11.5, False, GREY_T, width=W, italic=True))
    save("05-contoh-aset", W, H, "\n".join(b))


# ======================================================================
# 06 fasilitas peserta (dari flyer)
# ======================================================================
def v_fasilitas():
    W, H = 1223, 480
    b = []
    items = [("table", "Templat Google Sheet", "Database kerja sama daerah standar untuk 1 OPD, dengan aturan isian dan hitungan IKU", "Basic"),
             ("gauge", "Templat dashboard Looker Studio", "Templat awal dan bantuan pengisian data", "Intermediate"),
             ("doc", "Templat narasi evaluasi OPD", "Mengacu laporan evaluasi kerja sama Pemkot Yogyakarta", "Intermediate dan Advanced"),
             ("cert", "Sertifikat dan forum koordinasi", "Sertifikat peserta dan akses forum koordinasi setelah pelatihan", "Semua level"),
             ("video", "Rekaman dan video tutorial", "Rekaman sesi kelas dan video cara memakai templat di Google Drive", "Semua level"),
             ("book", "Bahan latihan", "Kartu dokumen contoh, sheet latihan validasi, data contoh 3 tahun, laporan contoh", "Dipakai di kelas")]
    cw, ch, g = (W - 2 * 18) / 3, 220, 18
    for i, (ic, t, d, lv) in enumerate(items):
        x = (i % 3) * (cw + g)
        y = (i // 3) * (ch + g) + 10
        b.append(rect(x, y, cw, ch, WHITE, 14, GREY))
        b.append(rect(x, y, 8, ch, TEAL_H if i < 3 else BLUE, 4))
        b.append(icon(ic, x + 52, y + 54, 30, TEAL_H if i < 3 else BLUE))
        b.append(text(x + 98, y + 36, t, 16, True, INK, width=cw - 116))
        b.append(text(x + 26, y + 104, d, 13, False, GREY_T, width=cw - 50, lh=1.3))
        b.append(chip(x + 26, y + ch - 46, min(cw - 52, 26 + len(lv) * 7.5), 30, lv, TEAL_L, TEAL_D, 12))
    save("06-fasilitas", W, H, "\n".join(b))


# ======================================================================
# 07 persiapan
# ======================================================================
def v_persiapan():
    W, H = 1223, 540
    b = []
    cols = [("Sebelum kelas", "calendar", TEAL_D, [
        ("Pemda", "Mengirim daftar peserta per OPD dan menunjuk koordinator"),
        ("Peserta", "Membawa daftar dan salinan dokumen kerja sama OPD-nya"),
        ("Peserta", "Menyiapkan laptop dan akun Google yang aktif"),
        ("Sanggabiz", "Membagikan templat di Google Drive dan mengecek akses"),
        ("Sanggabiz", "Mengirim kuis awal 10 soal")]),
        ("Selama kelas", "people", BLUE, [
            ("Pemda", "Ruang dengan proyektor, colokan listrik, dan internet stabil"),
            ("Sanggabiz", "Pemandu, fasilitator pendamping, dan bahan latihan"),
            ("Sanggabiz", "Merekam sesi untuk peserta"),
            ("Peserta", "Mengerjakan semua latihan dengan data OPD sendiri"),
            ("Bersama", "Kelas daring memakai ruang rapat daring dan grup pesan")]),
        ("Setelah kelas", "flag", TEAL_H, [
            ("Peserta", "Melengkapi data sesuai rencana dua minggu"),
            ("Sanggabiz", "Membuka forum koordinasi pasca pelatihan"),
            ("Sanggabiz", "Mengunggah rekaman dan video tutorial"),
            ("Sanggabiz", "Mengirim laporan pelaksanaan ke Pemda"),
            ("Pemda", "Membagikan dashboard ke pimpinan dan TKKSD")])]
    who = {"Pemda": BLUE, "Peserta": TEAL_H, "Sanggabiz": "#7B4C9C", "Bersama": GREY_F}
    cw, g = (W - 2 * 24) / 3, 24
    for i, (t, ic, c, items) in enumerate(cols):
        x = i * (cw + g)
        b.append(rect(x, 0, cw, 460, ROW_ALT, 14, GREY))
        b.append(icon(ic, x + 40, 40, 24, c))
        b.append(text(x + 76, 28, t, 19, True, INK))
        for j, (w, d) in enumerate(items):
            y = 90 + j * 72
            b.append(circle(x + 30, y + 14, 8, who[w]))
            b.append(text(x + 48, y + 2, w, 12, True, who[w]))
            b.append(text(x + 48, y + 20, d, 12.5, False, INK, width=cw - 66))
        if i < 2:
            b.append(arrow(x + cw + 2, 230, x + cw + g - 2, 230, GREY_F, 3, 9))
    ly = 486
    for i, (lab, c) in enumerate(who.items()):
        b.append(circle(10 + i * 150, ly + 9, 8, c))
        b.append(text(26 + i * 150, ly, lab, 13, True, INK))
    b.append(text(W, ly, "Warna titik menunjukkan penanggung jawab", 12, False, GREY_T, "end", italic=True))
    save("07-persiapan", W, H, "\n".join(b))


# ======================================================================
# 08 evaluasi
# ======================================================================
def v_evaluasi():
    W, H = 1223, 450
    b = []
    rows = [("Akhir setiap hari", "Kepuasan dan kendala peserta lewat survei singkat di ponsel",
             "Rata-rata kepuasan minimal 4 dari 5. Kendala dibahas di awal hari berikutnya", TEAL_L, INK),
            ("Awal dan akhir level", "Kuis 10 soal yang sama sebelum dan sesudah kelas",
             "Nilai rata-rata akhir lebih tinggi dari nilai awal", TEAL_H, WHITE),
            ("Di kelas", "Hasil kerja peserta: database, dashboard, narasi, laporan",
             "Basic: database tanpa kolom kuning. Intermediate: pertanyaan pimpinan terjawab dari dashboard dalam satu menit. Advanced: 3 rekomendasi lolos daftar cek",
             BLUE, WHITE),
            ("2 minggu setelah kelas", "Isi database atau dashboard OPD yang dibagikan di forum",
             "Data OPD terisi sesuai rencana dua minggu", "#0B4F8A", WHITE)]
    b.append(text(0, 0, "KAPAN", 12.5, True, TEAL))
    b.append(text(260, 0, "YANG KAMI LIHAT", 12.5, True, TEAL))
    b.append(text(700, 0, "TANDA BERHASIL", 12.5, True, TEAL))
    y = 30
    for w, see, ok, f, c in rows:
        h = max(80, 18 * lines_needed(ok, 490, 13) + 34)
        b.append(rect(0, y, 240, h, f, 12))
        b.append(text(20, y + h / 2, w, 16, True, c, valign="middle", width=200))
        b.append(rect(254, y, 430, h, ROW_ALT, 12, GREY))
        b.append(text(274, y + h / 2, see, 13.5, False, INK, valign="middle", width=390))
        b.append(rect(698, y, 525, h, WHITE, 12, GREY))
        b.append(icon("check", 724, y + h / 2, 14, TEAL_H))
        b.append(text(750, y + h / 2, ok, 13, False, INK, valign="middle", width=460))
        y += h + 14
    b.append(text(0, y + 6, "Perubahan cara kerja OPD dalam jangka panjang, misalnya laporan tahunan yang memakai dashboard, "
                            "bisa dipantau lewat forum koordinasi. Hal ini tidak kami janjikan sebagai hasil pelatihan.",
                  12.5, False, GREY_T, width=W, italic=True))
    save("08-evaluasi", W, H, "\n".join(b))


# ======================================================================
# 09 hasil yang dibawa pulang
# ======================================================================
def v_hasil():
    W, H = 1223, 410
    b = []
    outs = []
    for lv in LEVELS:
        n = 0
        for di, day in enumerate(lv["days"]):
            for s in day:
                n += 1
                outs.append((lv["kode"], f"{lv['nama'][0]} {s[0]}", s[6]))
    cols = {"B": [], "I": [], "A": []}
    for k, tag, t in outs:
        cols[k].append((tag, t))
    cw, g = (W - 2 * 20) / 3, 20
    for i, lv in enumerate(LEVELS):
        x = i * (cw + g)
        c = LV[lv["kode"]]
        b.append(rect(x, 0, cw, 46, c, 10))
        b.append(text(x + 16, 23, f"{lv['nama']}, {lv['hari']} hari", 16, True, WHITE, valign="middle"))
        y = 58
        for tag, t in cols[lv["kode"]]:
            h = 16 * lines_needed(t, cw - 96, 12.5) + 18
            b.append(rect(x, y, cw, h, ROW_ALT, 8))
            b.append(chip(x + 8, y + h / 2 - 12, 56, 24, f"Sesi {tag.split()[1]}", TEAL_L, TEAL_D, 11))
            b.append(text(x + 76, y + h / 2, t, 12.5, False, INK, valign="middle", width=cw - 90))
            y += h + 6
    save("09-hasil", W, H, "\n".join(b))


def render():
    js = """
const { chromium } = require('playwright');
const fs = require('fs');
const files = %s;
(async () => {
  const b = await chromium.launch();
  for (const [name, w, h] of files) {
    const p = await b.newPage({ viewport: { width: w, height: h }, deviceScaleFactor: 2 });
    const svg = fs.readFileSync('%s/' + name + '.svg', 'utf8');
    await p.setContent('<html><body style="margin:0;background:transparent">' + svg + '</body></html>');
    await p.screenshot({ path: '%s/' + name + '.png', omitBackground: true, clip: { x: 0, y: 0, width: w, height: h } });
    await p.close();
  }
  await b.close();
})();
""" % (json.dumps([[n, *FILES[n]] for n in FILES]), OUT, OUT)
    js_path = OUT / "_render.js"
    js_path.write_text(js)
    subprocess.run(["node", str(js_path)], check=True,
                   env={**os.environ, "NODE_PATH": "/opt/node22/lib/node_modules"})
    js_path.unlink()


if __name__ == "__main__":
    v_kebutuhan()
    v_jenjang()
    v_alur()
    v_peta()
    v_contoh()
    v_fasilitas()
    v_persiapan()
    v_evaluasi()
    v_hasil()
    render()
    print("Visual:", ", ".join(FILES))
