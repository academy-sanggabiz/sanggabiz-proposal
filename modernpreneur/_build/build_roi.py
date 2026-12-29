# Membuat spreadsheet ROI per event Program Modernpreneur 2027 (proposal v13).
# Bentuk mengikuti contoh tim "Target_Penjualan_B2C_ROI_2027": Ringkasan, Skema ROI, Asumsi,
# Target Media, Jadwal, Log Publikasi, Rekap Media. Bedanya, kolom per event, bukan per bulan.
# Semua angka hasil memakai rumus. Angka isian sama dengan build_proposal.js v13.
import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment

OUT = os.path.join(os.path.dirname(__file__), "..", "proposal", "v13 Hitungan ROI per Event Modernpreneur 2027.xlsx")

NAVY = "1F4E78"
F_TITLE = Font(name="Arial", size=14, bold=True, color=NAVY)
F_NOTE = Font(name="Arial", size=9, italic=True, color="595959")
F_HEAD = Font(name="Arial", size=10, bold=True, color="FFFFFF")
F_BOLD = Font(name="Arial", size=10, bold=True)
F_BODY = Font(name="Arial", size=10)
F_INPUT = Font(name="Arial", size=10, color="0000FF")
FILL_HEAD = PatternFill("solid", fgColor=NAVY)
FILL_SEC = PatternFill("solid", fgColor="DDEBF7")
FILL_INPUT = PatternFill("solid", fgColor="FFF2CC")
FILL_TOTAL = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="BFBFBF")
BOX = Border(top=THIN, bottom=THIN, left=THIN, right=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

RP = '"Rp" #,##0;[Red]-"Rp" #,##0;"-"'
NUM = '#,##0;[Red]-#,##0;"-"'
NUM1 = '#,##0.0;[Red]-#,##0.0;"-"'
PCT = '0.0%;[Red]-0.0%;"-"'
PCT2 = '0.00%;[Red]-0.00%;"-"'
KALI = '0.0"x";[Red]-0.0"x";"-"'

IKLAN_ROW = 15  # baris Biaya iklan di Skema ROI
KELAS = ["Kelas online 1", "Kelas online 2", "Kelas offline"]

wb = Workbook()


def sheet(title, first=False):
    ws = wb.active if first else wb.create_sheet()
    ws.title = title
    ws.sheet_view.showGridLines = False
    return ws


def put(ws, ref, value, font=F_BODY, fill=None, fmt=None, align=None, border=True):
    c = ws[ref]
    c.value = value
    c.font = font
    if fill:
        c.fill = fill
    if fmt:
        c.number_format = fmt
    if align:
        c.alignment = align
    elif isinstance(value, str) and not value.startswith("="):
        c.alignment = WRAP
    if border:
        c.border = BOX
    return c


def title(ws, text, notes):
    put(ws, "A1", text, F_TITLE, border=False, align=Alignment(wrap_text=False))
    for i, n in enumerate(notes):
        put(ws, f"A{2 + i}", n, F_NOTE, border=False, align=Alignment(wrap_text=False))


def header(ws, row, labels, col0=1):
    for i, lab in enumerate(labels):
        c = ws.cell(row=row, column=col0 + i)
        c.value = lab
        c.font = F_HEAD
        c.fill = FILL_HEAD
        c.alignment = CENTER
        c.border = BOX


def section(ws, row, text, ncol):
    for i in range(1, ncol + 1):
        c = ws.cell(row=row, column=i)
        c.fill = FILL_SEC
        c.border = BOX
    c = ws.cell(row=row, column=1)
    c.value = text
    c.font = F_BOLD


def inp(ws, ref, value, fmt=None):
    return put(ws, ref, value, F_INPUT, FILL_INPUT, fmt)


def widths(ws, d):
    for k, v in d.items():
        ws.column_dimensions[k].width = v


# =====================================================================
# Sheet: Ringkasan (diisi rumus setelah Skema ROI selesai)
# =====================================================================
wsR = sheet("Ringkasan", first=True)
wsS = sheet("Skema ROI")
wsA = sheet("Asumsi")
wsJ = sheet("Jadwal Kelas")
wsG = sheet("Anggaran")
wsT = sheet("Target Media")
wsL = sheet("Log Publikasi")
wsM = sheet("Rekap Media")
wsI = sheet("Hitung Impas")
wsK = sheet("Skenario")

# =====================================================================
# Asumsi
# =====================================================================
title(wsA, "ASUMSI (bisa diubah)", [
    "Sel kuning dengan angka biru = isian. Angka awal diambil dari proposal v13, 21 Desember 2026.",
    "Ubah angka di sini, dan semua sheet lain ikut berubah.",
])
header(wsA, 4, ["Parameter", "Nilai", "Keterangan"])
asumsi = [
    ("Biaya platform pembayaran", 0.035, PCT, "Loket, tarif standar termasuk PPN"),
    ("Honor narasumber per jam mengajar", 1000000, RP, "STANDAR-HARGA.md bagian 4A, standar narasumber pakar"),
    ("Bagian laba Sanggabiz, kelas online", 0.5, PCT, "Sisanya untuk Modernpreneur. Risiko kelas online ditanggung bersama"),
    ("Bagian laba Sanggabiz, kelas offline", 0.7, PCT, "Sisanya untuk Modernpreneur. Honor Mas Putra di kelas offline dijamin Sanggabiz"),
    ("Porsi jasa pengelolaan yang dibayarkan ke tenaga lepas", 1.0, PCT, "100% bila seluruh jasa dibayarkan ke admin dan desainer lepas. 0% bila dikerjakan tim bergaji tetap. Dipakai untuk ROI Sanggabiz"),
    ("Tim tetap di lokasi kelas offline, di luar pendamping (orang)", 7, NUM, "Mas Putra, manajer proyek, MC, 3 kru, dokumentasi"),
    ("Peserta per pendamping praktik", 10, NUM, "Kelas offline"),
    ("Pendamping praktik paling sedikit (orang)", 2, NUM, "Kelas offline"),
    ("Batas peserta Zoom tanpa tambahan kapasitas", 100, NUM, "Akun Zoom berbayar yang sudah ada"),
]
for i, (lab, val, fmt, ket) in enumerate(asumsi):
    r = 5 + i
    put(wsA, f"A{r}", lab)
    inp(wsA, f"B{r}", val, fmt)
    put(wsA, f"C{r}", ket)
# alamat asumsi
A_FEE, A_HONOR, A_BAGI_ON, A_BAGI_OFF, A_LEPAS, A_TIM, A_PERPEND, A_MINPEND, A_ZOOM = [f"Asumsi!$B${5 + i}" for i in range(9)]

header(wsA, 15, ["Harga tiket", "Early bird", "Pre-sale", "Harga normal", "Harga rata-rata"])
harga = [(99000, 129000, 149000), (139000, 169000, 199000), (1750000, 2000000, 2500000)]
sebar = [(20, 25, 15), (15, 15, 10), (10, 12, 8)]
for i, k in enumerate(KELAS):
    r = 16 + i
    put(wsA, f"A{r}", k)
    for j, col in enumerate("BCD"):
        inp(wsA, f"{col}{r}", harga[i][j], RP)
    put(wsA, f"E{r}", f"=IFERROR(SUMPRODUCT(B{r}:D{r},B{21 + i}:D{21 + i})/SUM(B{21 + i}:D{21 + i}),0)", F_BOLD, fmt=RP)
header(wsA, 20, ["Perkiraan sebaran pembeli pada target (orang)", "Early bird", "Pre-sale", "Harga normal", "Target peserta"])
for i, k in enumerate(KELAS):
    r = 21 + i
    put(wsA, f"A{r}", k)
    for j, col in enumerate("BCD"):
        inp(wsA, f"{col}{r}", sebar[i][j], NUM)
    put(wsA, f"E{r}", f"=SUM(B{r}:D{r})", F_BOLD, fmt=NUM)
header(wsA, 25, ["Periode penjualan", "Early bird", "Pre-sale", "Harga normal"])
periode = [
    ("20 kursi pertama, 5 - 10 Januari", "11 - 19 Januari", "20 - 26 Januari"),
    ("15 kursi, alumni kelas online 1 lebih dulu, 30 Januari - 5 Februari", "6 - 13 Februari", "14 - 20 Februari"),
    ("10 kursi untuk alumni kelas online, 30 Januari - 28 Februari", "1 - 21 Maret, berhenti 3 - 15 Maret selama libur Lebaran", "22 Maret - 10 April"),
]
for i, k in enumerate(KELAS):
    r = 26 + i
    put(wsA, f"A{r}", k)
    for j, col in enumerate("BCD"):
        inp(wsA, f"{col}{r}", periode[i][j])
put(wsA, "A30", "Target peserta adalah jumlah sebaran pembeli. Harga rata-rata ditimbang dengan sebaran itu.", F_NOTE, border=False, align=Alignment(wrap_text=False))
widths(wsA, {"A": 52, "B": 22, "C": 40, "D": 22, "E": 18})
for r in range(26, 29):
    wsA.row_dimensions[r].height = 40

# =====================================================================
# Jadwal Kelas
# =====================================================================
title(wsJ, "JADWAL KELAS DAN TARGET 2027", [
    "Isi kolom kuning setelah penjualan tiap kelas ditutup: jumlah pembeli per tingkat harga.",
    "Target peserta dan harga rata-rata diambil dari sheet Asumsi.",
])
header(wsJ, 4, ["No", "Kelas", "Topik", "Tanggal", "Bentuk", "Target Peserta", "Harga Rata-rata Target", "Target Omzet",
                "Aktual Early Bird", "Aktual Pre-sale", "Aktual Harga Normal", "Peserta Aktual", "Omzet Aktual",
                "% Capaian Peserta", "% Capaian Omzet", "Harga Rata-rata Aktual"])
jadwal = [
    ("Expertise to Profitable Authority", "Selasa 26 Januari 2027, 19.30 - 21.00 WIB", "Online lewat Zoom, 90 menit"),
    ("Diamond Offer, Ide Cuan Tambahan di Ramadan", "Sabtu 20 Februari 2027, 16.00 - 17.30 WIB", "Online lewat Zoom, 90 menit"),
    ("Lima tahap bisnis jasa digital", "Sabtu 17 April 2027, 08.00 - 17.00 WIB", "Tatap muka di Jakarta, sehari penuh, pendampingan 14 hari"),
]
for i, k in enumerate(KELAS):
    r = 5 + i
    put(wsJ, f"A{r}", i + 1, fmt=NUM, align=CENTER)
    put(wsJ, f"B{r}", k, F_BOLD)
    put(wsJ, f"C{r}", jadwal[i][0])
    put(wsJ, f"D{r}", jadwal[i][1])
    put(wsJ, f"E{r}", jadwal[i][2])
    put(wsJ, f"F{r}", f"=Asumsi!E{21 + i}", fmt=NUM)
    put(wsJ, f"G{r}", f"=Asumsi!E{16 + i}", fmt=RP)
    put(wsJ, f"H{r}", f"=F{r}*G{r}", fmt=RP)
    for col in "IJK":
        inp(wsJ, f"{col}{r}", None, NUM)
    put(wsJ, f"L{r}", f"=SUM(I{r}:K{r})", fmt=NUM)
    put(wsJ, f"M{r}", f"=I{r}*Asumsi!$B${16 + i}+J{r}*Asumsi!$C${16 + i}+K{r}*Asumsi!$D${16 + i}", fmt=RP)
    put(wsJ, f"N{r}", f'=IF(L{r}=0,"",IFERROR(L{r}/F{r},0))', fmt=PCT)
    put(wsJ, f"O{r}", f'=IF(M{r}=0,"",IFERROR(M{r}/H{r},0))', fmt=PCT)
    put(wsJ, f"P{r}", f"=IF(L{r}=0,G{r},M{r}/L{r})", fmt=RP)
put(wsJ, "B8", "Jumlah", F_BOLD, FILL_TOTAL)
for col, fmt in [("F", NUM), ("H", RP), ("I", NUM), ("J", NUM), ("K", NUM), ("L", NUM), ("M", RP)]:
    put(wsJ, f"{col}8", f"=SUM({col}5:{col}7)", F_BOLD, FILL_TOTAL, fmt)
put(wsJ, "N8", '=IF(L8=0,"",IFERROR(L8/F8,0))', F_BOLD, FILL_TOTAL, PCT)
put(wsJ, "O8", '=IF(M8=0,"",IFERROR(M8/H8,0))', F_BOLD, FILL_TOTAL, PCT)
for col in "ACDEGP":
    put(wsJ, f"{col}8", None, fill=FILL_TOTAL)
widths(wsJ, {"A": 5, "B": 16, "C": 30, "D": 26, "E": 26, "F": 11, "G": 15, "H": 16, "I": 11, "J": 11, "K": 11, "L": 11, "M": 16, "N": 11, "O": 11, "P": 15})
wsJ.freeze_panes = "C5"
for r in range(5, 8):
    wsJ.row_dimensions[r].height = 42

# =====================================================================
# Anggaran
# =====================================================================
title(wsG, "ANGGARAN PER EVENT: RINCIAN PER BARIS", [
    "Kode L = biaya ke pihak lain, ditalangi Sanggabiz. Kode H = honor Mas Putra. Kode S = jasa pengelolaan Sanggabiz (tarif paruh waktu dan tenaga lepas).",
    "Vol target dihitung otomatis dari target peserta. Isi kolom kuning Jumlah Aktual untuk baris kode L dari bukti bayar.",
    "Baris H dan S adalah angka kesepakatan. Besar yang benar-benar dibayar mengikuti urutan pembayaran di sheet Skema ROI.",
])
G_HEAD = ["No", "Kelas", "Kode", "Kelompok", "Uraian", "Satuan", "Jenis Volume", "Vol Tetap", "Harga Satuan",
          "Peserta Target", "Vol Target", "Jumlah Target", "Jumlah Aktual", "Selisih"]
header(wsG, 6, G_HEAD)
H = "=" + A_HONOR
rows = {
    "Kelas online 1": [
        ("H", "Narasumber", "Honor narasumber Mas Putra, kelas 90 menit", "jam", "Tetap", 1.5, H),
        ("L", "Promosi", "Dana iklan Meta tahap uji, 5 - 7 hari", "paket", "Tetap", 1, 500000),
        ("L", "Promosi", "Dana iklan Meta tahap lanjutan, hanya bila hasil uji memenuhi batas", "paket", "Tetap", 1, 1000000),
        ("L", "Kelas", "Tambahan kapasitas Zoom 1 bulan, hanya bila peserta di atas batas", "bulan", "Zoom tambahan", None, 900000),
        ("S", "Jasa", "Admin pendaftaran dan layanan WhatsApp, 3 minggu paruh waktu", "paket", "Tetap", 1, 1000000),
        ("S", "Jasa", "Halaman pendaftaran dan formulir penyaring", "paket", "Tetap", 1, 500000),
        ("S", "Jasa", "Desain konten promosi", "paket", "Tetap", 1, 1000000),
        ("S", "Jasa", "Pengelolaan iklan", "kelas", "Tetap", 1, 500000),
        ("S", "Jasa", "Operator Zoom dan moderator", "sesi", "Tetap", 1, 500000),
    ],
    "Kelas online 2": [
        ("H", "Narasumber", "Honor narasumber Mas Putra, kelas 90 menit", "jam", "Tetap", 1.5, H),
        ("L", "Promosi", "Dana iklan Meta tahap uji, 5 - 7 hari", "paket", "Tetap", 1, 500000),
        ("L", "Promosi", "Dana iklan Meta tahap lanjutan, hanya bila hasil uji memenuhi batas", "paket", "Tetap", 1, 1000000),
        ("L", "Kelas", "Tambahan kapasitas Zoom 1 bulan, hanya bila peserta di atas batas", "bulan", "Zoom tambahan", None, 900000),
        ("S", "Jasa", "Admin pendaftaran dan layanan WhatsApp, 3 minggu paruh waktu", "paket", "Tetap", 1, 1000000),
        ("S", "Jasa", "Desain konten promosi bersama program B2C Ramadan", "paket", "Tetap", 1, 750000),
        ("S", "Jasa", "Pengelolaan iklan", "kelas", "Tetap", 1, 500000),
        ("S", "Jasa", "Operator Zoom dan moderator", "sesi", "Tetap", 1, 500000),
    ],
    "Kelas offline": [
        ("H", "Narasumber", "Honor narasumber Mas Putra, hari kelas (6 jam mengajar)", "jam", "Tetap", 6, H),
        ("H", "Narasumber", "Honor narasumber Mas Putra, sesi tindak lanjut lewat Zoom", "jam", "Tetap", 1, H),
        ("L", "Promosi", "Dana iklan Meta, sasaran Jabodetabek, Maret - April", "paket", "Tetap", 1, 3000000),
        ("L", "Hari kelas", "Paket meeting sehari penuh: ruang, 2 rehat kopi, 1 makan siang. Peserta ditambah tim di lokasi", "orang", "Peserta dan tim", None, 380000),
        ("L", "Hari kelas", "Pendamping praktik landing page, 1 orang untuk 10 peserta", "orang-hari", "Pendamping", None, 600000),
        ("L", "Hari kelas", "MC", "acara", "Tetap", 1, 750000),
        ("L", "Hari kelas", "Kru lepas: registrasi, logistik, operator", "orang-hari", "Tetap", 3, 350000),
        ("L", "Hari kelas", "Buku kerja, kartu alat kerja, tanda nama, pulpen, e-sertifikat", "set", "Per peserta", None, 85000),
        ("L", "Hari kelas", "X-banner 60 x 160 cm", "unit", "Tetap", 2, 150000),
        ("L", "Hari kelas", "Modem dan kuota internet cadangan", "paket", "Tetap", 1, 350000),
        ("L", "Hari kelas", "Terminal listrik tambahan untuk laptop peserta", "paket", "Tetap", 1, 300000),
        ("L", "Hari kelas", "Dokumentasi foto, video sorotan, 5 reels", "paket", "Tetap", 1, 3000000),
        ("L", "Hari kelas", "Transport lokal tim dan kebutuhan hari kelas", "paket", "Tetap", 1, 500000),
        ("L", "Hari kelas", "Perjalanan manajer proyek Yogyakarta - Jakarta, kereta pulang pergi", "orang", "Tetap", 1, 1000000),
        ("L", "Hari kelas", "Menginap manajer proyek, 1 malam", "kamar", "Tetap", 1, 600000),
        ("S", "Jasa", "Admin penjualan dan layanan peserta, 1,5 bulan paruh waktu", "bulan", "Tetap", 1.5, 1500000),
        ("S", "Jasa", "Desain konten promosi", "paket", "Tetap", 1, 1000000),
        ("S", "Jasa", "Pengelolaan iklan", "bulan", "Tetap", 1, 1500000),
        ("S", "Jasa", "Koordinator acara: tempat, vendor, dan tenaga lepas", "paket", "Tetap", 1, 3000000),
        ("S", "Jasa", "Desain buku kerja dan alat kerja dari materi Mas Putra", "paket", "Tetap", 1, 2500000),
        ("S", "Jasa", "Admin grup pendampingan 14 hari", "paket", "Tetap", 1, 750000),
    ],
}
JENIS = '{"Tetap","Per peserta","Pendamping","Peserta dan tim","Zoom tambahan"}'
dvJenis = DataValidation(type="list", formula1='"Tetap,Per peserta,Pendamping,Peserta dan tim,Zoom tambahan"', allow_blank=True)
dvKode = DataValidation(type="list", formula1='"L,H,S"', allow_blank=False)
wsG.add_data_validation(dvJenis)
wsG.add_data_validation(dvKode)
r = 7
no = 0
for k in KELAS:
    for kode, kel, ura, sat, jenis, vt, hs in rows[k]:
        no += 1
        put(wsG, f"A{r}", no, fmt=NUM, align=CENTER)
        put(wsG, f"B{r}", k)
        put(wsG, f"C{r}", kode, align=CENTER)
        put(wsG, f"D{r}", kel)
        put(wsG, f"E{r}", ura)
        put(wsG, f"F{r}", sat)
        inp(wsG, f"G{r}", jenis)
        if vt is None:
            put(wsG, f"H{r}", None, fmt=NUM1)
        else:
            inp(wsG, f"H{r}", vt, NUM1)
        if isinstance(hs, str):
            put(wsG, f"I{r}", hs, Font(name="Arial", size=10, color="008000"), fmt=RP)
        else:
            inp(wsG, f"I{r}", hs, RP)
        put(wsG, f"J{r}", f"=INDEX('Jadwal Kelas'!$F$5:$F$7,MATCH(B{r},'Jadwal Kelas'!$B$5:$B$7,0))", fmt=NUM)
        pend = f"MAX({A_MINPEND},ROUNDUP(J{r}/{A_PERPEND},0))"
        put(wsG, f"K{r}", f"=CHOOSE(MATCH(G{r},{JENIS},0),H{r},J{r},{pend},J{r}+{A_TIM}+{pend},IF(J{r}>{A_ZOOM},1,0))", fmt=NUM1)
        put(wsG, f"L{r}", f"=K{r}*I{r}", fmt=RP)
        if kode == "L":
            inp(wsG, f"M{r}", None, RP)
        else:
            put(wsG, f"M{r}", f"=L{r}", fmt=RP)
        put(wsG, f"N{r}", f'=IF(M{r}="","",M{r}-L{r})', fmt=RP)
        dvJenis.add(f"G{r}")
        r += 1
G_LAST = r - 1
G = lambda col: f"Anggaran!${col}$7:${col}${G_LAST}"
put(wsG, f"E{r}", "Jumlah semua kelas", F_BOLD, FILL_TOTAL)
put(wsG, f"L{r}", f"=SUM(L7:L{G_LAST})", F_BOLD, FILL_TOTAL, RP)
put(wsG, f"M{r}", f"=SUM(M7:M{G_LAST})", F_BOLD, FILL_TOTAL, RP)
for col in "ABCDFGHIJKN":
    put(wsG, f"{col}{r}", None, fill=FILL_TOTAL)
put(wsG, f"A{r + 2}", "Contoh isian Jumlah Aktual: Rp 500.000 pada baris iklan tahap uji setelah tagihan Meta keluar. Biarkan kosong bila belum ada bukti bayar.", F_NOTE, border=False, align=Alignment(wrap_text=False))
widths(wsG, {"A": 5, "B": 15, "C": 6, "D": 12, "E": 52, "F": 11, "G": 15, "H": 9, "I": 14, "J": 9, "K": 9, "L": 15, "M": 15, "N": 13})
wsG.freeze_panes = "F7"

# =====================================================================
# Target Media (dihitung mundur dari target bayar per media)
# =====================================================================
MEDIA = [
    "Instagram Mas Putra (organik)",
    "Siaran langsung Instagram",
    "WhatsApp dan email pelanggan Mas Putra",
    "Meta Ads",
    "Jaringan dan alumni Sanggabiz",
    "Program B2C Ramadan",
    "Alumni kelas online",
]
# [target bayar, pendaftar jadi bayar, reach jadi pendaftar, reach per publikasi, % anggaran iklan]
TM = {
    "Kelas online 1": [(20, .30, .003, 5000, 0), (6, .30, .02, 1500, 0), (10, .40, .03, 300, 0), (9, .30, .0015, 10000, 1),
                       (15, .35, .03, 400, 0), (0, .35, .02, 500, 0), (0, .50, .20, 60, 0)],
    "Kelas online 2": [(6, .30, .003, 5000, 0), (0, .30, .02, 1500, 0), (3, .40, .03, 300, 0), (6, .30, .0015, 10000, 1),
                       (5, .35, .03, 400, 0), (5, .35, .02, 500, 0), (15, .50, .20, 60, 0)],
    "Kelas offline": [(0, .15, .001, 5000, 0), (0, .15, .02, 1500, 0), (10, .25, .02, 300, 0), (5, .15, .001, 10000, 1),
                      (3, .25, .02, 400, 0), (0, .25, .02, 500, 0), (12, .40, .15, 100, 0)],
}
title(wsT, "TARGET REACH, PENDAFTAR, DAN BAYAR PER MEDIA, PER KELAS", [
    "Dihitung mundur dari target bayar per media: bayar, lalu pendaftar, lalu reach, lalu jumlah publikasi.",
    "Sel kuning = isian. Persen konversi dan rata-rata reach adalah CONTOH ASUMSI, bukan data akun Mas Putra. Ganti setelah ada riwayat webinar.",
    "Target bayar per media mengikuti perkiraan asal pembeli di proposal v13 Bab 2.5. Jumlahnya harus sama dengan target peserta.",
])
T_HEAD = ["Media Publikasi", "Target Bayar", "% Peserta Bayar", "Pendaftar jadi Bayar", "Reach jadi Pendaftar",
          "Rata-rata Reach per Publikasi", "Target Pendaftar", "Target Reach", "Target Jumlah Publikasi",
          "% Anggaran Iklan", "Biaya Iklan", "Biaya per Peserta Bayar", "Target Omzet", "ROI Publikasi"]
T_BLOK = {}
r0 = 6
for bi, k in enumerate(KELAS):
    put(wsT, f"A{r0}", k.upper(), F_BOLD, FILL_SEC)
    for col in "BCDEFGHIJKLMN":
        put(wsT, f"{col}{r0}", None, fill=FILL_SEC)
    header(wsT, r0 + 1, T_HEAD)
    first, last, tot = r0 + 2, r0 + 2 + len(MEDIA) - 1, r0 + 2 + len(MEDIA)
    T_BLOK[k] = (first, last, tot)
    for mi, m in enumerate(MEDIA):
        rr = first + mi
        tb, d, e, f, j = TM[k][mi]
        put(wsT, f"A{rr}", m)
        inp(wsT, f"B{rr}", tb, NUM)
        put(wsT, f"C{rr}", f"=IFERROR(B{rr}/$B${tot},0)", fmt=PCT)
        inp(wsT, f"D{rr}", d, PCT)
        inp(wsT, f"E{rr}", e, PCT2)
        inp(wsT, f"F{rr}", f, NUM)
        put(wsT, f"G{rr}", f"=IFERROR(B{rr}/D{rr},0)", fmt=NUM)
        put(wsT, f"H{rr}", f"=IFERROR(G{rr}/E{rr},0)", fmt=NUM)
        put(wsT, f"I{rr}", f"=IFERROR(ROUNDUP(H{rr}/F{rr},0),0)", fmt=NUM)
        inp(wsT, f"J{rr}", j, PCT)
        put(wsT, f"K{rr}", f"=J{rr}*'Skema ROI'!{['D', 'F', 'H'][bi]}${IKLAN_ROW}", fmt=RP)
        put(wsT, f"L{rr}", f"=IFERROR(K{rr}/B{rr},0)", fmt=RP)
        put(wsT, f"M{rr}", f"=B{rr}*'Jadwal Kelas'!$G${5 + bi}", fmt=RP)
        put(wsT, f"N{rr}", f'=IF(K{rr}=0,"Tanpa biaya",(M{rr}-K{rr})/K{rr})', fmt=PCT)
    put(wsT, f"A{tot}", "TOTAL", F_BOLD, FILL_TOTAL)
    for col, f_, fmt in [("B", f"=SUM(B{first}:B{last})", NUM), ("C", f"=SUM(C{first}:C{last})", PCT),
                         ("D", f"=IFERROR(B{tot}/G{tot},0)", PCT), ("E", f"=IFERROR(G{tot}/H{tot},0)", PCT2),
                         ("F", f"=IFERROR(H{tot}/I{tot},0)", NUM), ("G", f"=SUM(G{first}:G{last})", NUM),
                         ("H", f"=SUM(H{first}:H{last})", NUM), ("I", f"=SUM(I{first}:I{last})", NUM),
                         ("J", f"=SUM(J{first}:J{last})", PCT), ("K", f"=SUM(K{first}:K{last})", RP),
                         ("L", f"=IFERROR(K{tot}/B{tot},0)", RP), ("M", f"=SUM(M{first}:M{last})", RP),
                         ("N", f'=IF(K{tot}=0,"Tanpa biaya",(M{tot}-K{tot})/K{tot})', PCT)]:
        put(wsT, f"{col}{tot}", f_, F_BOLD, FILL_TOTAL, fmt)
    put(wsT, f"A{tot + 1}", "Cek: target bayar sama dengan target peserta, anggaran iklan 100%", F_NOTE)
    put(wsT, f"B{tot + 1}", f"=IF(B{tot}='Jadwal Kelas'!F{5 + bi},\"OK\",\"Belum sama\")", F_BOLD, align=CENTER)
    put(wsT, f"J{tot + 1}", f"=IF(ABS(J{tot}-1)<0.0001,\"OK\",\"Belum 100%\")", F_BOLD, align=CENTER)
    r0 = tot + 3
widths(wsT, {"A": 38, "B": 10, "C": 10, "D": 11, "E": 11, "F": 12, "G": 11, "H": 12, "I": 12, "J": 10, "K": 14, "L": 14, "M": 15, "N": 12})
wsT.freeze_panes = "B6"

# =====================================================================
# Log Publikasi
# =====================================================================
LOG_FIRST, LOG_LAST = 6, 305
title(wsL, "LOG PUBLIKASI: 1 BARIS = 1 POSTING, IKLAN, ATAU BROADCAST", [
    "Isi kolom kuning saja. No Kelas: 1 = Kelas online 1, 2 = Kelas online 2, 3 = Kelas offline. Media dipilih dari daftar.",
    "Konten yang sama di 2 media ditulis 2 baris. Bayar = pembeli yang datang dari publikasi ini (dari kode tautan atau pertanyaan di formulir).",
    "Baris 6 adalah contoh. Timpa atau hapus isinya setelah data asli masuk.",
])
header(wsL, 5, ["No", "Tanggal Tayang", "Media Publikasi", "Judul atau Materi Konten", "No Kelas", "Nama Kelas",
                "Biaya Publikasi", "Reach", "Pendaftar", "Bayar", "Reach jadi Pendaftar", "Pendaftar jadi Bayar",
                "Biaya per Peserta Bayar", "Omzet", "ROI Publikasi", "Cek Isian"])
dvMedia = DataValidation(type="list", formula1=f"='Target Media'!$A${T_BLOK['Kelas online 1'][0]}:$A${T_BLOK['Kelas online 1'][1]}", allow_blank=True)
dvKelas = DataValidation(type="whole", operator="between", formula1="1", formula2="3", allow_blank=True)
wsL.add_data_validation(dvMedia)
wsL.add_data_validation(dvKelas)
for rr in range(LOG_FIRST, LOG_LAST + 1):
    put(wsL, f"A{rr}", rr - LOG_FIRST + 1, fmt=NUM, align=CENTER)
    for col, fmt in [("B", "DD/MM/YYYY"), ("C", None), ("D", None), ("E", NUM), ("G", RP), ("H", NUM), ("I", NUM), ("J", NUM)]:
        inp(wsL, f"{col}{rr}", None, fmt)
    put(wsL, f"F{rr}", f'=IF(E{rr}="","",IFERROR(INDEX(\'Jadwal Kelas\'!$B$5:$B$7,E{rr}),"No kelas salah"))')
    put(wsL, f"K{rr}", f'=IF(OR(H{rr}="",I{rr}="",N(H{rr})=0),"",I{rr}/H{rr})', fmt=PCT2)
    put(wsL, f"L{rr}", f'=IF(OR(I{rr}="",J{rr}="",N(I{rr})=0),"",J{rr}/I{rr})', fmt=PCT)
    put(wsL, f"M{rr}", f'=IF(N(J{rr})=0,"",G{rr}/J{rr})', fmt=RP)
    put(wsL, f"N{rr}", f'=IF(OR(E{rr}="",J{rr}=""),"",IFERROR(J{rr}*INDEX(\'Jadwal Kelas\'!$P$5:$P$7,E{rr}),0))', fmt=RP)
    put(wsL, f"O{rr}", f'=IF(OR(N{rr}="",J{rr}=""),"",IF(N(G{rr})=0,"Tanpa biaya",(N{rr}-G{rr})/G{rr}))', fmt=PCT)
    put(wsL, f"P{rr}", f'=IF(COUNTA(B{rr}:E{rr},G{rr}:J{rr})=0,"",IF(B{rr}="","Tanggal kosong",IF(C{rr}="","Media kosong",IF(E{rr}="","No kelas kosong",IF(OR(E{rr}<1,E{rr}>3),"No kelas salah",IF(H{rr}="","Reach kosong","OK"))))))', align=CENTER)
dvMedia.add(f"C{LOG_FIRST}:C{LOG_LAST}")
dvKelas.add(f"E{LOG_FIRST}:E{LOG_LAST}")
# contoh baris
import datetime
wsL["B6"].value = datetime.date(2027, 1, 5)
wsL["C6"].value = "Instagram Mas Putra (organik)"
wsL["D6"].value = "Reels pengumuman early bird kelas online 1 (contoh)"
wsL["E6"].value = 1
wsL["G6"].value = 0
wsL["H6"].value = 4800
wsL["I6"].value = 14
wsL["J6"].value = 4
widths(wsL, {"A": 5, "B": 12, "C": 32, "D": 40, "E": 8, "F": 16, "G": 14, "H": 10, "I": 10, "J": 9, "K": 11, "L": 11, "M": 14, "N": 14, "O": 12, "P": 15})
wsL.freeze_panes = "E6"
LG = lambda col: f"'Log Publikasi'!${col}${LOG_FIRST}:${col}${LOG_LAST}"

# =====================================================================
# Rekap Media (aktual dari Log)
# =====================================================================
title(wsM, "REKAP AKTUAL PER MEDIA, PER KELAS", [
    "Terisi otomatis dari Log Publikasi. Bandingkan dengan sheet Target Media.",
])
M_HEAD = ["Media Publikasi", "Jumlah Publikasi", "Reach", "Pendaftar", "Bayar", "Target Bayar", "% Capaian Bayar",
          "Reach jadi Pendaftar", "Pendaftar jadi Bayar", "Biaya Publikasi", "Biaya per Peserta Bayar", "Omzet",
          "ROI Publikasi Target", "ROI Publikasi Aktual"]
r0 = 4
for bi, k in enumerate(KELAS):
    put(wsM, f"A{r0}", k.upper(), F_BOLD, FILL_SEC)
    for col in "BCDEFGHIJKLMN":
        put(wsM, f"{col}{r0}", None, fill=FILL_SEC)
    header(wsM, r0 + 1, M_HEAD)
    first = r0 + 2
    tf = T_BLOK[k][0]
    for mi in range(len(MEDIA)):
        rr = first + mi
        no = bi + 1
        put(wsM, f"A{rr}", f"='Target Media'!A{tf + mi}")
        put(wsM, f"B{rr}", f"=COUNTIFS({LG('C')},$A{rr},{LG('E')},{no})", fmt=NUM)
        for col, src in [("C", "H"), ("D", "I"), ("E", "J"), ("J", "G"), ("L", "N")]:
            put(wsM, f"{col}{rr}", f"=SUMIFS({LG(src)},{LG('C')},$A{rr},{LG('E')},{no})", fmt=RP if col in "JL" else NUM)
        put(wsM, f"F{rr}", f"='Target Media'!B{tf + mi}", fmt=NUM)
        put(wsM, f"G{rr}", f'=IF(E{rr}=0,"",IFERROR(E{rr}/F{rr},0))', fmt=PCT)
        put(wsM, f"H{rr}", f'=IF(C{rr}=0,"",D{rr}/C{rr})', fmt=PCT2)
        put(wsM, f"I{rr}", f'=IF(D{rr}=0,"",E{rr}/D{rr})', fmt=PCT)
        put(wsM, f"K{rr}", f'=IF(E{rr}=0,"",J{rr}/E{rr})', fmt=RP)
        put(wsM, f"M{rr}", f"='Target Media'!N{tf + mi}", fmt=PCT)
        put(wsM, f"N{rr}", f'=IF(B{rr}=0,"",IF(J{rr}=0,"Tanpa biaya",(L{rr}-J{rr})/J{rr}))', fmt=PCT)
    last = first + len(MEDIA) - 1
    tot = last + 1
    put(wsM, f"A{tot}", "TOTAL", F_BOLD, FILL_TOTAL)
    for col, fmt in [("B", NUM), ("C", NUM), ("D", NUM), ("E", NUM), ("F", NUM), ("J", RP), ("L", RP)]:
        put(wsM, f"{col}{tot}", f"=SUM({col}{first}:{col}{last})", F_BOLD, FILL_TOTAL, fmt)
    put(wsM, f"G{tot}", f'=IF(E{tot}=0,"",IFERROR(E{tot}/F{tot},0))', F_BOLD, FILL_TOTAL, PCT)
    put(wsM, f"H{tot}", f'=IF(C{tot}=0,"",D{tot}/C{tot})', F_BOLD, FILL_TOTAL, PCT2)
    put(wsM, f"I{tot}", f'=IF(D{tot}=0,"",E{tot}/D{tot})', F_BOLD, FILL_TOTAL, PCT)
    put(wsM, f"K{tot}", f'=IF(E{tot}=0,"",J{tot}/E{tot})', F_BOLD, FILL_TOTAL, RP)
    put(wsM, f"M{tot}", f"='Target Media'!N{T_BLOK[k][2]}", F_BOLD, FILL_TOTAL, PCT)
    put(wsM, f"N{tot}", f'=IF(B{tot}=0,"",IF(J{tot}=0,"Tanpa biaya",(L{tot}-J{tot})/J{tot}))', F_BOLD, FILL_TOTAL, PCT)
    r0 = tot + 2
widths(wsM, {"A": 38, "B": 11, "C": 11, "D": 11, "E": 9, "F": 9, "G": 10, "H": 11, "I": 11, "J": 14, "K": 14, "L": 14, "M": 12, "N": 12})
wsM.freeze_panes = "B4"

# =====================================================================
# Hitung Impas (tabel peserta 1 - 150)
# =====================================================================
title(wsI, "HITUNG TITIK IMPAS: SISA UANG PADA SETIAP JUMLAH PESERTA", [
    "Biaya ke pihak lain dihitung dari baris Anggaran dengan volume yang mengikuti jumlah peserta. Honor dan jasa memakai angka kesepakatan.",
    "Titik impas = jumlah peserta pertama yang membuat sisa tidak minus. Ringkasannya ada di baris 5 - 7.",
])
N_MAX = 150
I0 = 11  # baris pertama tabel
header(wsI, 4, ["Titik impas", "Kelas online 1", "Kelas online 2", "Kelas offline"])
for i, lab in enumerate(["Biaya ke pihak lain tertutup", "Ditambah honor Mas Putra", "Impas penuh (ditambah jasa Sanggabiz)"]):
    put(wsI, f"A{5 + i}", lab, F_BOLD)
put(wsI, "A8", "Peserta dihitung sampai 150. Bila tertulis lebih dari 150, titik impas belum tercapai di tabel ini.", F_NOTE, border=False, align=Alignment(wrap_text=False))
header(wsI, 10, ["Peserta"] + [f"{k}: {s}" for k in KELAS for s in ["Biaya ke pihak lain", "Sisa setelah pihak lain", "Sisa setelah honor", "Sisa penuh"]])
cols = "BCDEFGHIJKLM"
for bi, k in enumerate(KELAS):
    cL, c1, c2, c3 = cols[bi * 4: bi * 4 + 4]
    for n in range(1, N_MAX + 1):
        rr = I0 + n - 1
        if bi == 0:
            put(wsI, f"A{rr}", n, fmt=NUM, align=CENTER)
        pend = f"MAX({A_MINPEND},ROUNDUP($A{rr}/{A_PERPEND},0))"
        vol = (f"(({G('G')}=\"Tetap\")*{G('H')}+({G('G')}=\"Per peserta\")*$A{rr}+({G('G')}=\"Pendamping\")*{pend}"
               f"+({G('G')}=\"Peserta dan tim\")*($A{rr}+{A_TIM}+{pend})+({G('G')}=\"Zoom tambahan\")*($A{rr}>{A_ZOOM}))")
        put(wsI, f"{cL}{rr}", f"=SUMPRODUCT(({G('B')}=\"{k}\")*({G('C')}=\"L\")*{G('I')}*{vol})", fmt=RP)
        put(wsI, f"{c1}{rr}", f"=$A{rr}*'Jadwal Kelas'!$G${5 + bi}*(1-{A_FEE})-{cL}{rr}", fmt=RP)
        put(wsI, f"{c2}{rr}", f"={c1}{rr}-SUMIFS({G('L')},{G('B')},\"{k}\",{G('C')},\"H\")", fmt=RP)
        put(wsI, f"{c3}{rr}", f"={c2}{rr}-SUMIFS({G('L')},{G('B')},\"{k}\",{G('C')},\"S\")", fmt=RP)
    last = I0 + N_MAX - 1
    for i, c in enumerate([c1, c2, c3]):
        put(wsI, f"{'BCD'[bi]}{5 + i}", f'=IF(COUNTIF({c}{I0}:{c}{last},"<0")>={N_MAX},"lebih dari {N_MAX}",COUNTIF({c}{I0}:{c}{last},"<0")+1)', F_BOLD, fmt=NUM, align=CENTER)
widths(wsI, {"A": 36, **{c: 16 for c in cols}})
wsI.freeze_panes = f"B{I0}"

# =====================================================================
# Skema ROI (inti): per event, Target dan Aktual
# =====================================================================
title(wsS, "SKEMA ROI PER EVENT: DARI PUBLIKASI SAMPAI BAGI HASIL", [
    "Baca dari atas ke bawah. Semua angka otomatis. Isian ada di Asumsi, Jadwal Kelas, Anggaran, Target Media, dan Log Publikasi.",
    "Target = rencana proposal v13. Aktual = data yang sudah diisi. Kolom Aktual tetap kosong (tanda -) sampai jumlah peserta aktual diisi di Jadwal Kelas.",
    "Urutan pembayaran tiap kelas: biaya ke pihak lain, lalu honor Mas Putra dan jasa Sanggabiz, lalu laba dibagi (online 50:50, offline 70:30).",
])
# header 2 baris
for col, lab in [("A", "No"), ("B", "Uraian"), ("C", "Cara Hitung")]:
    put(wsS, f"{col}5", lab, F_HEAD, FILL_HEAD, align=CENTER)
    put(wsS, f"{col}6", None, F_HEAD, FILL_HEAD)
    wsS.merge_cells(f"{col}5:{col}6")
for (a, b), lab in zip([("D", "E"), ("F", "G"), ("H", "I"), ("J", "K")], KELAS + ["Total program"]):
    put(wsS, f"{a}5", lab, F_HEAD, FILL_HEAD, align=CENTER)
    put(wsS, f"{b}5", None, F_HEAD, FILL_HEAD)
    wsS.merge_cells(f"{a}5:{b}5")
    put(wsS, f"{a}6", "Target", F_HEAD, FILL_HEAD, align=CENTER)
    put(wsS, f"{b}6", "Aktual", F_HEAD, FILL_HEAD, align=CENTER)

EV = [("D", 0, "T"), ("E", 0, "A"), ("F", 1, "T"), ("G", 1, "A"), ("H", 2, "T"), ("I", 2, "A")]
TOT = [("J", "T", ["D", "F", "H"]), ("K", "A", ["E", "G", "I"])]
NC = 11
srow = {}


def baris(r, key, no, ura, cara, f_ev, fmt, f_tot="sum", bold=False):
    """f_ev(col, bi, ta, r) mengembalikan rumus. f_tot: 'sum', None, atau fungsi(col, ta, cols, r)."""
    srow[key] = r
    put(wsS, f"A{r}", no, F_BOLD if bold else F_BODY, align=CENTER)
    put(wsS, f"B{r}", ura, F_BOLD if bold else F_BODY)
    put(wsS, f"C{r}", cara, F_NOTE)
    for col, bi, ta in EV:
        v = f_ev(col, bi, ta, r)
        put(wsS, f"{col}{r}", v, F_BOLD if bold else F_BODY, fmt=fmt)
    for col, ta, cs in TOT:
        if f_tot == "sum":
            v = "=" + "+".join(f"{c}{r}" for c in cs)
        elif f_tot is None:
            v = None
        else:
            v = f_tot(col, ta, cs, r)
        put(wsS, f"{col}{r}", v, F_BOLD, FILL_TOTAL, fmt)


def ref(key, col):
    return f"{col}{srow[key]}"


online = lambda bi: bi < 2
r = 7
section(wsS, r, "A. FUNNEL PUBLIKASI", NC); r += 1
baris(r, "pub", 1, "Jumlah publikasi", "Posting, iklan, siaran langsung, broadcast",
      lambda c, bi, ta, r: f"='Target Media'!I{T_BLOK[KELAS[bi]][2]}" if ta == "T" else f"=COUNTIFS({LG('E')},{bi + 1},{LG('C')},\"<>\")", NUM); r += 1
baris(r, "reach", 2, "Reach", "Orang yang melihat publikasi",
      lambda c, bi, ta, r: f"='Target Media'!H{T_BLOK[KELAS[bi]][2]}" if ta == "T" else f"=SUMIFS({LG('H')},{LG('E')},{bi + 1})", NUM); r += 1
baris(r, "daftar", 3, "Pendaftar", "Orang yang mengisi formulir pendaftaran",
      lambda c, bi, ta, r: f"='Target Media'!G{T_BLOK[KELAS[bi]][2]}" if ta == "T" else f"=SUMIFS({LG('I')},{LG('E')},{bi + 1})", NUM); r += 1
baris(r, "n", 4, "Peserta bayar", "Dari Jadwal Kelas",
      lambda c, bi, ta, r: f"='Jadwal Kelas'!F{5 + bi}" if ta == "T" else f"='Jadwal Kelas'!L{5 + bi}", NUM, bold=True); r += 1
baris(r, "cr1", 5, "Reach jadi pendaftar", "Pendaftar dibagi reach",
      lambda c, bi, ta, r: f"=IFERROR({c}{srow['daftar']}/{c}{srow['reach']},0)", PCT2,
      lambda c, ta, cs, r: f"=IFERROR({c}{srow['daftar']}/{c}{srow['reach']},0)"); r += 1
baris(r, "cr2", 6, "Pendaftar jadi bayar", "Peserta bayar dibagi pendaftar",
      lambda c, bi, ta, r: f"=IFERROR({c}{srow['n']}/{c}{srow['daftar']},0)", PCT,
      lambda c, ta, cs, r: f"=IFERROR({c}{srow['n']}/{c}{srow['daftar']},0)"); r += 1
section(wsS, r, "B. BIAYA UNTUK MENDAPAT PESERTA", NC); r += 1
baris(r, "iklan", 7, "Biaya iklan", "Baris kelompok Promosi di Anggaran",
      lambda c, bi, ta, r: f"=SUMIFS({G('L' if ta == 'T' else 'M')},{G('B')},\"{KELAS[bi]}\",{G('D')},\"Promosi\")", RP); r += 1
assert srow["iklan"] == IKLAN_ROW  # dipakai Target Media kolom K
baris(r, "cpm", 8, "Biaya per 1.000 reach", "Biaya iklan dibagi reach, dikali 1.000",
      lambda c, bi, ta, r: f"=IFERROR({c}{srow['iklan']}/{c}{srow['reach']}*1000,0)", RP,
      lambda c, ta, cs, r: f"=IFERROR({c}{srow['iklan']}/{c}{srow['reach']}*1000,0)"); r += 1
baris(r, "cpl", 9, "Biaya iklan per pendaftar", "Biaya iklan dibagi pendaftar",
      lambda c, bi, ta, r: f"=IFERROR({c}{srow['iklan']}/{c}{srow['daftar']},0)", RP,
      lambda c, ta, cs, r: f"=IFERROR({c}{srow['iklan']}/{c}{srow['daftar']},0)"); r += 1
baris(r, "cpa", 10, "Biaya iklan per peserta bayar", "Biaya iklan dibagi peserta bayar",
      lambda c, bi, ta, r: f"=IFERROR({c}{srow['iklan']}/{c}{srow['n']},0)", RP,
      lambda c, ta, cs, r: f"=IFERROR({c}{srow['iklan']}/{c}{srow['n']},0)"); r += 1
section(wsS, r, "C. OMZET DAN BIAYA PROGRAM", NC); r += 1
baris(r, "omzet", 11, "Omzet (uang tiket)", "Peserta dikali harga per tingkat, dari Jadwal Kelas",
      lambda c, bi, ta, r: f"='Jadwal Kelas'!{'H' if ta == 'T' else 'M'}{5 + bi}", RP, bold=True); r += 1
baris(r, "fee", 12, "Biaya platform pembayaran", "Omzet dikali biaya platform di Asumsi",
      lambda c, bi, ta, r: f"={c}{srow['omzet']}*{A_FEE}", RP); r += 1
baris(r, "bersih", 13, "Pendapatan bersih", "Omzet dikurangi biaya platform",
      lambda c, bi, ta, r: f"={c}{srow['omzet']}-{c}{srow['fee']}", RP); r += 1
for key, no, ura, cara, kode in [
    ("L", 14, "Biaya ke pihak lain", "Baris kode L di Anggaran. Ditalangi Sanggabiz", "L"),
    ("H", 15, "Honor Mas Putra sesuai kesepakatan", "Baris kode H di Anggaran", "H"),
    ("S", 16, "Jasa pengelolaan Sanggabiz sesuai kesepakatan", "Baris kode S di Anggaran", "S"),
]:
    baris(r, key, no, ura, cara,
          lambda c, bi, ta, r, kode=kode: f"=IF({c}{srow['n']}=0,0,SUMIFS({G('L' if ta == 'T' else 'M')},{G('B')},\"{KELAS[bi]}\",{G('C')},\"{kode}\"))", RP); r += 1
baris(r, "biaya", 17, "Total biaya program", "Biaya platform, pihak lain, honor, dan jasa",
      lambda c, bi, ta, r: f"={c}{srow['fee']}+{c}{srow['L']}+{c}{srow['H']}+{c}{srow['S']}", RP, bold=True); r += 1
baris(r, "laba", 18, "Laba atau rugi kelas", "Omzet dikurangi total biaya program",
      lambda c, bi, ta, r: f"={c}{srow['omzet']}-{c}{srow['biaya']}", RP, bold=True); r += 1
section(wsS, r, "D. URUTAN PEMBAYARAN DAN BAGI HASIL", NC); r += 1
prev = {"D": None, "E": None, "F": "D", "G": "E", "H": "F", "I": "G"}
carry_row = r + 7  # baris "kekurangan dibawa", diisi di bawah
baris(r, "cin", 19, "Kekurangan dari kelas sebelumnya", "Kekurangan biaya pihak lain di kelas online sebelumnya",
      lambda c, bi, ta, r: 0 if prev[c] is None else f"={prev[c]}{carry_row}", RP, None); r += 1
baris(r, "avail", 20, "Sisa setelah biaya ke pihak lain", "Pendapatan bersih dikurangi biaya pihak lain dan kekurangan sebelumnya",
      lambda c, bi, ta, r: f"=IF({c}{srow['n']}=0,0,{c}{srow['bersih']}-{c}{srow['L']}+{c}{srow['cin']})", RP, None); r += 1


def f_honor(c, bi, ta, r):
    n, a, h, s = (f"{c}{srow[x]}" for x in ("n", "avail", "H", "S"))
    if online(bi):
        return f"=IF({n}=0,0,IF({a}>={h}+{s},{h},MAX(0,{a})*{h}/({h}+{s})))"
    return f"=IF({n}=0,0,{h})"


def f_jasa(c, bi, ta, r):
    n, a, h, s = (f"{c}{srow[x]}" for x in ("n", "avail", "H", "S"))
    if online(bi):
        return f"=IF({n}=0,0,IF({a}>={h}+{s},{s},MAX(0,{a})*{s}/({h}+{s})))"
    return f"=IF({n}=0,0,IF({a}-{h}>={s},{s},{a}-{h}))"


baris(r, "hP", 21, "Honor Mas Putra dibayar", "Online: turun sebanding bila uang kurang. Offline: dijamin", f_honor, RP); r += 1
baris(r, "jP", 22, "Jasa Sanggabiz dibayar", "Online: turun sebanding bila uang kurang. Offline: turun lebih dulu, bisa minus", f_jasa, RP); r += 1
baris(r, "dibagi", 23, "Laba yang dibagi", "Sisa setelah honor dan jasa",
      lambda c, bi, ta, r: f"=IF({c}{srow['n']}=0,0,MAX(0,{c}{srow['avail']}-{c}{srow['H']}-{c}{srow['S']}))", RP, bold=True); r += 1
baris(r, "sb", 24, "Bagian laba Sanggabiz", "Online 50 persen, offline 70 persen (Asumsi)",
      lambda c, bi, ta, r: f"={c}{srow['dibagi']}*{A_BAGI_ON if online(bi) else A_BAGI_OFF}", RP); r += 1
baris(r, "mp", 25, "Bagian laba Modernpreneur", "Laba yang dibagi dikurangi bagian Sanggabiz",
      lambda c, bi, ta, r: f"={c}{srow['dibagi']}-{c}{srow['sb']}", RP); r += 1
assert r == carry_row
baris(r, "cout", 26, "Kekurangan dibawa ke kelas berikutnya", "Online: bila uang tiket tidak menutup biaya pihak lain. Bila program berhenti, ditanggung Sanggabiz",
      lambda c, bi, ta, r: (f"=IF({c}{srow['n']}=0,{c}{srow['cin']},MIN(0,{c}{srow['avail']}))" if online(bi)
                            else f"=IF({c}{srow['n']}=0,{c}{srow['cin']},0)"), RP,
      lambda c, ta, cs, r: f"={cs[2]}{r}"); r += 1
baris(r, "terimaMP", 27, "Diterima Mas Putra", "Honor dibayar ditambah bagian laba",
      lambda c, bi, ta, r: f"={c}{srow['hP']}+{c}{srow['mp']}", RP, bold=True); r += 1
baris(r, "terimaSB", 28, "Diterima Sanggabiz", "Jasa dibayar ditambah bagian laba. Kolom total ikut mengurangi kekurangan yang tersisa",
      lambda c, bi, ta, r: f"={c}{srow['jP']}+{c}{srow['sb']}", RP,
      lambda c, ta, cs, r: "=" + "+".join(f"{x}{r}" for x in cs) + f"+{c}{srow['cout']}", bold=True); r += 1
section(wsS, r, "E. HASIL ROI", NC); r += 1
ratio = lambda a, b: (lambda c, bi, ta, r: f"=IFERROR({c}{srow[a]}/{c}{srow[b]},0)")
ratioT = lambda a, b: (lambda c, ta, cs, r: f"=IFERROR({c}{srow[a]}/{c}{srow[b]},0)")
baris(r, "roas", 29, "Omzet per Rp 1 biaya iklan (ROAS)", "Omzet dibagi biaya iklan", ratio("omzet", "iklan"), KALI, ratioT("omzet", "iklan")); r += 1
baris(r, "roiPub", 30, "ROI publikasi", "(Omzet dikurangi biaya iklan) dibagi biaya iklan",
      lambda c, bi, ta, r: f"=IFERROR(({c}{srow['omzet']}-{c}{srow['iklan']})/{c}{srow['iklan']},0)", PCT,
      lambda c, ta, cs, r: f"=IFERROR(({c}{srow['omzet']}-{c}{srow['iklan']})/{c}{srow['iklan']},0)"); r += 1
baris(r, "roiProg", 31, "ROI program", "Laba atau rugi kelas dibagi total biaya program", ratio("laba", "biaya"), PCT, ratioT("laba", "biaya"), bold=True); r += 1
baris(r, "keluarSB", 32, "Uang yang dikeluarkan Sanggabiz", "Biaya pihak lain yang ditalangi, ditambah jasa yang dibayarkan ke tenaga lepas",
      lambda c, bi, ta, r: f"={c}{srow['L']}+{c}{srow['S']}*{A_LEPAS}", RP); r += 1
baris(r, "hasilSB", 33, "Hasil bersih Sanggabiz", "Diterima Sanggabiz, ditambah atau dikurangi kekurangan, dikurangi jasa yang dibayarkan ke tenaga lepas",
      lambda c, bi, ta, r: f"=IF({c}{srow['n']}=0,0,{c}{srow['terimaSB']}+{c}{srow['cout']}-{c}{srow['cin']}-{c}{srow['S']}*{A_LEPAS})", RP); r += 1
baris(r, "roiSB", 34, "ROI Sanggabiz", "Hasil bersih Sanggabiz dibagi uang yang dikeluarkan Sanggabiz", ratio("hasilSB", "keluarSB"), PCT, ratioT("hasilSB", "keluarSB"), bold=True); r += 1
for key, no, ura, cara, ir in [("be1", 35, "Peserta minimal: biaya ke pihak lain tertutup", "Dari sheet Hitung Impas", 5),
                               ("be2", 36, "Peserta minimal: ditambah honor Mas Putra", "Dari sheet Hitung Impas", 6),
                               ("be3", 37, "Peserta minimal: impas penuh", "Semua biaya, honor, dan jasa tertutup", 7)]:
    baris(r, key, no, ura, cara,
          lambda c, bi, ta, r, ir=ir: f"='Hitung Impas'!{'BCD'[bi]}{ir}" if ta == "T" else None, NUM, None); r += 1
section(wsS, r, "F. CEK DATA", NC); r += 1
baris(r, "cek1", 38, "Peserta bayar: Jadwal Kelas dikurangi Log", "Sebaiknya 0. Bila positif, ada pembeli yang belum tercatat asal publikasinya",
      lambda c, bi, ta, r: None if ta == "T" else f"={c}{srow['n']}-SUMIFS({LG('J')},{LG('E')},{bi + 1})", NUM,
      lambda c, ta, cs, r: None if ta == "T" else "=" + "+".join(f"{x}{r}" for x in cs)); r += 1
baris(r, "cek2", 39, "Biaya iklan: Anggaran dikurangi Log", "Sebaiknya 0. Bila tidak, ada tagihan iklan yang belum dicatat di salah satu sheet",
      lambda c, bi, ta, r: None if ta == "T" else f"={c}{srow['iklan']}-SUMIFS({LG('G')},{LG('E')},{bi + 1},{LG('C')},\"Meta Ads\")", RP,
      lambda c, ta, cs, r: None if ta == "T" else "=" + "+".join(f"{x}{r}" for x in cs)); r += 1
baris(r, "cek3", 40, "Baris Log yang perlu diperbaiki", "Lihat kolom Cek Isian di Log Publikasi",
      lambda c, bi, ta, r: None, NUM,
      lambda c, ta, cs, r: None if ta == "T" else f"=SUMPRODUCT(({LG('P')}<>\"\")*({LG('P')}<>\"OK\"))"); r += 1
r += 1
for t in [
    "ROI publikasi hanya membandingkan omzet dengan biaya iklan, jadi selalu tampak besar. Pakai untuk memilih media.",
    "ROI program memasukkan semua biaya: platform, pihak lain, honor Mas Putra, dan jasa Sanggabiz. Pakai untuk menilai apakah sebuah kelas layak diulang.",
    "ROI Sanggabiz menghitung uang yang benar-benar keluar dari Sanggabiz. Atur porsi jasa yang dibayarkan ke tenaga lepas di sheet Asumsi.",
]:
    put(wsS, f"B{r}", t, F_NOTE, border=False, align=Alignment(wrap_text=False)); r += 1
widths(wsS, {"A": 5, "B": 40, "C": 46, "D": 15, "E": 15, "F": 15, "G": 15, "H": 15, "I": 15, "J": 16, "K": 16})
wsS.freeze_panes = "D7"

# =====================================================================
# Ringkasan
# =====================================================================
title(wsR, "RINGKASAN ROI PER EVENT, PROGRAM MODERNPRENEUR 2027", [
    "Dua kelas online lalu satu kelas offline di Jakarta, sesuai proposal v13 (21 Desember 2026). Kolom Aktual terisi otomatis dari data yang dimasukkan.",
    "Sel kuning dengan angka biru = isian, ada di sheet Asumsi, Jadwal Kelas, Anggaran, Target Media, dan Log Publikasi. Angka hitam = rumus.",
])
for col, lab in [("A", "Indikator")]:
    put(wsR, "A4", lab, F_HEAD, FILL_HEAD, align=CENTER)
    put(wsR, "A5", None, F_HEAD, FILL_HEAD)
    wsR.merge_cells("A4:A5")
for (a, b), lab in zip([("B", "C"), ("D", "E"), ("F", "G"), ("H", "I")], KELAS + ["Total program"]):
    put(wsR, f"{a}4", lab, F_HEAD, FILL_HEAD, align=CENTER)
    put(wsR, f"{b}4", None, F_HEAD, FILL_HEAD)
    wsR.merge_cells(f"{a}4:{b}4")
    put(wsR, f"{a}5", "Target", F_HEAD, FILL_HEAD, align=CENTER)
    put(wsR, f"{b}5", "Aktual", F_HEAD, FILL_HEAD, align=CENTER)
mapcol = dict(zip("BCDEFGHI", "DEFGHIJK"))
ringkas = [
    ("Peserta bayar", "n", NUM, True),
    ("Omzet", "omzet", RP, False),
    ("Total biaya program", "biaya", RP, False),
    ("Laba atau rugi kelas", "laba", RP, True),
    ("Diterima Mas Putra (honor dan bagian laba)", "terimaMP", RP, False),
    ("Diterima Sanggabiz (jasa dan bagian laba)", "terimaSB", RP, False),
    ("Hasil bersih Sanggabiz", "hasilSB", RP, False),
    ("ROI publikasi", "roiPub", PCT, False),
    ("ROI program", "roiProg", PCT, True),
    ("ROI Sanggabiz", "roiSB", PCT, True),
    ("Peserta minimal untuk impas penuh", "be3", NUM, False),
]
for i, (lab, key, fmt, bold) in enumerate(ringkas):
    rr = 6 + i
    put(wsR, f"A{rr}", lab, F_BOLD if bold else F_BODY)
    for c in "BCDEFGHI":
        sc = mapcol[c]
        v = wsS[f"{sc}{srow[key]}"].value
        val = None if v is None else f"='Skema ROI'!{sc}{srow[key]}"
        fill = FILL_TOTAL if c in "HI" else None
        put(wsR, f"{c}{rr}", val, F_BOLD if (bold or c in "HI") else F_BODY, fill, fmt)
rr = 6 + len(ringkas) + 1
header(wsR, rr, ["Capaian", "Kelas online 1", "", "Kelas online 2", "", "Kelas offline", "", "Total", ""])
for a, b in [("B", "C"), ("D", "E"), ("F", "G"), ("H", "I")]:
    wsR.merge_cells(f"{a}{rr}:{b}{rr}")
for j, (lab, key, fmt) in enumerate([("% capaian peserta", "n", PCT), ("% capaian omzet", "omzet", PCT), ("% capaian laba kelas", "laba", PCT)]):
    r2 = rr + 1 + j
    put(wsR, f"A{r2}", lab)
    for a, b, t, ak in [("B", "C", "D", "E"), ("D", "E", "F", "G"), ("F", "G", "H", "I"), ("H", "I", "J", "K")]:
        put(wsR, f"{a}{r2}", f"=IF('Skema ROI'!{ak}{srow[key]}=0,\"\",IFERROR('Skema ROI'!{ak}{srow[key]}/'Skema ROI'!{t}{srow[key]},0))", F_BOLD if a == "H" else F_BODY, FILL_TOTAL if a == "H" else None, fmt, align=CENTER)
        put(wsR, f"{b}{r2}", None, fill=FILL_TOTAL if a == "H" else None)
        wsR.merge_cells(f"{a}{r2}:{b}{r2}")
r3 = rr + 5
put(wsR, f"A{r3}", "Cara membaca", F_BOLD, border=False)
for j, t in enumerate([
    "ROI program = laba kelas dibagi seluruh biaya program. Angka ini dipakai untuk menilai kelayakan tiap event.",
    "ROI Sanggabiz = hasil bersih Sanggabiz dibagi uang yang dikeluarkan Sanggabiz (biaya pihak lain yang ditalangi dan jasa yang dibayarkan ke tenaga lepas).",
    "Kelas online dirancang untuk impas dengan sedikit laba. Laba utama program ada di kelas offline.",
    "Hasil skenario lain (berhenti setelah kelas online 1, dua kelas online saja, optimis) ada di sheet Skenario.",
]):
    put(wsR, f"A{r3 + 1 + j}", t, F_NOTE, border=False, align=Alignment(wrap_text=False))
widths(wsR, {"A": 44, **{c: 15 for c in "BCDEFGHI"}})
wsR.freeze_panes = "B6"

# =====================================================================
# Skenario
# =====================================================================
title(wsK, "SKENARIO: UBAH JUMLAH PESERTA, LIHAT HASIL KEDUA PIHAK", [
    "Kolom kuning = jumlah peserta. Isi 0 untuk kelas yang tidak dibuka. Baris terakhir bebas diisi.",
    "Hitungan memakai urutan pembayaran v13 dan harga rata-rata target. Rincian per kelas ada di kolom sebelah kanan.",
])
K_HEAD = ["Skenario", "Peserta Kelas online 1", "Peserta Kelas online 2", "Peserta Kelas offline",
          "Diterima Mas Putra", "Diterima Sanggabiz", "Hasil bersih Sanggabiz", "Laba yang dibagi", "ROI Sanggabiz"]
header(wsK, 4, K_HEAD)
SUB = ["Pendapatan bersih", "Biaya pihak lain", "Kekurangan masuk", "Sisa setelah pihak lain", "Honor dibayar",
       "Jasa dibayar", "Laba dibagi", "Bagian Sanggabiz", "Bagian Modernpreneur", "Kekurangan keluar"]
from openpyxl.utils import get_column_letter as gl
base = 11  # kolom K
put(wsK, "K3", "Rincian hitung per kelas (tidak perlu diubah)", F_BOLD, border=False, align=Alignment(wrap_text=False))
for bi, k in enumerate(KELAS):
    for si, s in enumerate(SUB):
        c = wsK.cell(row=4, column=base + bi * len(SUB) + si)
        c.value = f"{k}: {s}"
        c.font = F_HEAD
        c.fill = PatternFill("solid", fgColor="5B7FA6")
        c.alignment = CENTER
        c.border = BOX
SKN = [("Berhenti setelah kelas online 1", 25, 0, 0), ("Dua kelas online saja", 60, 40, 0),
       ("Kelas offline di batas lanjut", 60, 40, 23), ("Target", 60, 40, 30), ("Optimis", 100, 60, 40),
       ("Skenario sendiri", 45, 30, 20)]
for si_, (nm, a, b, c3) in enumerate(SKN):
    rr = 5 + si_
    put(wsK, f"A{rr}", nm, F_BOLD)
    for col, v in zip("BCD", (a, b, c3)):
        inp(wsK, f"{col}{rr}", v, NUM)
    cols_k = {}
    for bi, k in enumerate(KELAS):
        cc = [gl(base + bi * len(SUB) + i) for i in range(len(SUB))]
        cols_k[bi] = cc
        n = f"${'BCD'[bi]}{rr}"
        pBersih, pL, pIn, pAv, pH, pJ, pD, pSB, pMP, pOut = cc
        Lcol = cols[bi * 4]
        Hv = f"SUMIFS({G('L')},{G('B')},\"{k}\",{G('C')},\"H\")"
        Sv = f"SUMIFS({G('L')},{G('B')},\"{k}\",{G('C')},\"S\")"
        put(wsK, f"{pBersih}{rr}", f"={n}*'Jadwal Kelas'!$G${5 + bi}*(1-{A_FEE})", fmt=RP)
        put(wsK, f"{pL}{rr}", f"=IF({n}=0,0,INDEX('Hitung Impas'!${Lcol}${I0}:${Lcol}${I0 + N_MAX - 1},MIN({n},{N_MAX})))", fmt=RP)
        put(wsK, f"{pIn}{rr}", 0 if bi == 0 else f"={cols_k[bi - 1][9]}{rr}", fmt=RP)
        put(wsK, f"{pAv}{rr}", f"=IF({n}=0,0,{pBersih}{rr}-{pL}{rr}+{pIn}{rr})", fmt=RP)
        if online(bi):
            put(wsK, f"{pH}{rr}", f"=IF({n}=0,0,IF({pAv}{rr}>={Hv}+{Sv},{Hv},MAX(0,{pAv}{rr})*{Hv}/({Hv}+{Sv})))", fmt=RP)
            put(wsK, f"{pJ}{rr}", f"=IF({n}=0,0,IF({pAv}{rr}>={Hv}+{Sv},{Sv},MAX(0,{pAv}{rr})*{Sv}/({Hv}+{Sv})))", fmt=RP)
            put(wsK, f"{pOut}{rr}", f"=IF({n}=0,{pIn}{rr},MIN(0,{pAv}{rr}))", fmt=RP)
        else:
            put(wsK, f"{pH}{rr}", f"=IF({n}=0,0,{Hv})", fmt=RP)
            put(wsK, f"{pJ}{rr}", f"=IF({n}=0,0,IF({pAv}{rr}-{Hv}>={Sv},{Sv},{pAv}{rr}-{Hv}))", fmt=RP)
            put(wsK, f"{pOut}{rr}", f"=IF({n}=0,{pIn}{rr},0)", fmt=RP)
        put(wsK, f"{pD}{rr}", f"=IF({n}=0,0,MAX(0,{pAv}{rr}-{Hv}-{Sv}))", fmt=RP)
        put(wsK, f"{pSB}{rr}", f"={pD}{rr}*{A_BAGI_ON if online(bi) else A_BAGI_OFF}", fmt=RP)
        put(wsK, f"{pMP}{rr}", f"={pD}{rr}-{pSB}{rr}", fmt=RP)
    s = lambda idx: "+".join(f"{cols_k[b][idx]}{rr}" for b in range(3))
    put(wsK, f"E{rr}", f"={s(4)}+{s(8)}", F_BOLD, fmt=RP)
    put(wsK, f"F{rr}", f"={s(5)}+{s(7)}+{cols_k[2][9]}{rr}", F_BOLD, fmt=RP)
    jasaRiil = "+".join(f"IF(${'BCD'[b]}{rr}=0,0,SUMIFS({G('L')},{G('B')},\"{KELAS[b]}\",{G('C')},\"S\"))" for b in range(3))
    put(wsK, f"G{rr}", f"=F{rr}-({jasaRiil})*{A_LEPAS}", fmt=RP)
    put(wsK, f"H{rr}", f"={s(6)}", fmt=RP)
    keluar = "+".join(f"{cols_k[b][1]}{rr}" for b in range(3))
    put(wsK, f"I{rr}", f"=IFERROR(G{rr}/({keluar}+({jasaRiil})*{A_LEPAS}),0)", F_BOLD, fmt=PCT)
put(wsK, "A12", "Kelas offline di batas lanjut memakai 23 peserta, yaitu impas penuh kelas offline di proposal v13.", F_NOTE, border=False, align=Alignment(wrap_text=False))
widths(wsK, {"A": 34, "B": 13, "C": 13, "D": 13, "E": 17, "F": 17, "G": 17, "H": 16, "I": 13, "J": 3})
for i in range(len(SUB) * 3):
    wsK.column_dimensions[gl(base + i)].width = 15
wsK.row_dimensions[4].height = 45
wsK.freeze_panes = "B5"

for ws in wb.worksheets:
    ws.sheet_properties.tabColor = NAVY if ws.title in ("Ringkasan", "Skema ROI") else ("FFC000" if ws.title in ("Asumsi", "Jadwal Kelas", "Anggaran", "Target Media", "Log Publikasi") else "A6A6A6")

wb.save(OUT)
print("ditulis:", os.path.abspath(OUT))
print("baris skema:", srow)
