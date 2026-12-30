# Membuat Alat Cek WASH Sekolah (xlsx). Jalankan dari folder ini: python3 build_alat.py
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, DataBarRule, FormulaRule
from openpyxl.utils import get_column_letter as L

OUT = Path(__file__).resolve().parent.parent / "alat-bantu" / "Alat Cek WASH Sekolah - Sanggabiz.xlsx"
NAVY, TEAL, TM, KUN = "0B396D", "15908F", "D7ECEC", "FFF6D6"
fill = lambda c: PatternFill("solid", fgColor=c)
g = Side(style="thin", color="B8C2CC"); BOX = Border(left=g, right=g, top=g, bottom=g)
def F(b=False, c="1D1D1F", s=10): return Font(name="Arial", bold=b, color=c, size=s)

ASPEK = [
 ("A", "Air", [
  ("Air tersedia pada hari pemeriksaan", 2), ("Sumber air utama terlindung dari pencemaran", 1),
  ("Air minum siswa diolah atau berasal dari sumber aman", 1), ("Air cukup pada puncak kemarau, tanya warga sekolah per bulan", 0)]),
 ("B", "Toilet", [
  ("Toilet siswa laki-laki dan perempuan terpisah", 2), ("Pintu bisa dikunci dari dalam", 1),
  ("Toilet berfungsi dan bersih", 1), ("Cahaya dan udara di dalam toilet cukup", 2)]),
 ("C", "Cuci tangan", [
  ("Ada air mengalir dan sabun", 1), ("Tempat cuci tangan dekat toilet", 2),
  ("Keran terjangkau siswa kelas 1", 0), ("Ada waktu cuci tangan bersama", 1)]),
 ("D", "Kebersihan menstruasi", [
  ("Toilet perempuan punya air, gantungan, dan ruang untuk berganti", 1), ("Ada tempat sampah tertutup di toilet perempuan", 0),
  ("Pembalut darurat tersedia di UKS", 0), ("Siswa perempuan dan laki-laki mendapat penjelasan dari guru", 1)]),
 ("E", "Akses disabilitas", [
  ("Jalan ke toilet rata atau landai, tanpa undakan", 0), ("Pintu dan ruang toilet cukup untuk kursi roda", 0),
  ("Ada pegangan rambat di toilet", 0), ("Keran dan gagang pintu mudah dijangkau dan digerakkan", 1)]),
 ("F", "Kesiapan iklim", [
  ("Cadangan air di tandon cukup saat pasokan terputus", 1), ("Air hujan ditampung dan dimanfaatkan", 0),
  ("Sarana aman dari banjir, longsor, dan angin kencang", 2), ("Ada langkah tertulis bila air terputus", 0)]),
 ("G", "Pengelolaan", [
  ("Ada penanggung jawab harian yang ditunjuk", 1), ("Jadwal pembersihan dipasang dan dijalankan", 1),
  ("Biaya perawatan masuk anggaran sekolah (RKAS)", 0), ("Siswa ikut memberi masukan dan bisa melapor kerusakan", 1)]),
]
# nomor butir, tindakan, penanggung jawab, selesai, biaya, sumber dana, tanda berhasil
AKSI = [
 (6, "Mengganti dua kunci pintu toilet perempuan", "Komite sekolah", "Minggu 1", 150000, "BOS", "Semua pintu terkunci dari dalam"),
 (11, "Memasang pijakan tetap dan keran rendah", "Guru olahraga", "Minggu 2", 650000, "Komite", "Siswa kelas 1 cuci tangan tanpa dibantu"),
 (14, "Menyediakan tempat sampah tertutup", "Pembina UKS", "Minggu 1", 170000, "BOS", "Dikosongkan setiap hari"),
 (15, "Menyiapkan kotak pembalut darurat di UKS", "Pembina UKS", "Minggu 2", 300000, "BOS", "Stok dicek tiap Senin"),
 (17, "Membuat jalur landai dari kelas ke toilet", "Kepala sekolah", "Bulan 3", 2400000, "Komite dan desa", "Dicoba bersama pengguna kursi roda"),
 (22, "Memasang talang dan drum penampung air hujan", "Komite sekolah", "Bulan 2", 1800000, "Dana desa", "Air dipakai untuk menyiram toilet"),
 (27, "Memasukkan biaya perawatan ke RKAS", "Kepala sekolah", "Bulan 2", 0, "Tidak perlu biaya", "Tercantum di RKAS"),
]
RP = '[>=1000000]#\\.###\\.##0;[>=1000]#\\.##0;0'
wb = Workbook()

def judul(ws, t, sub, n):
    ws.sheet_view.showGridLines = False
    for r, (x, s, c, h) in enumerate([(t, 16, NAVY, 28), (sub, 10, "5C5F66", 18)], 1):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=n)
        ws.cell(r, 1, x).font = F(r == 1, c, s); ws.row_dimensions[r].height = h
        ws.cell(r, 1).alignment = Alignment(vertical="center")
def kepala(ws, r, vals):
    for j, v in enumerate(vals, 1):
        c = ws.cell(r, j, v); c.font = F(True, "FFFFFF"); c.fill = fill(TEAL); c.border = BOX
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
    ws.row_dimensions[r].height = 30
def atur(ws, lebar, landscape=True):
    for i, w in enumerate(lebar, 1): ws.column_dimensions[L(i)].width = w
    ws.page_setup.orientation = "landscape" if landscape else "portrait"; ws.page_setup.paperSize = 9
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 1; ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = ws.page_margins.top = ws.page_margins.bottom = 0.3

# 1 Panduan
ws = wb.active; ws.title = "Panduan"; judul(ws, "Alat Cek WASH Sekolah", "Dari temuan di lapangan menjadi rencana aksi sekolah", 2)
for i, (a, b) in enumerate([
 ("1. Berkeliling", "Bawa lembar cek. Periksa bersama guru, komite, dan siswa. Jangan mengisi dari ruang guru."),
 ("2. Isi nilai", "Buka lembar Cek. 0 = belum ada, 1 = ada sebagian atau rusak, 2 = ada dan berfungsi."),
 ("3. Baca hasil", "Buka lembar Rekap. Aspek dengan persentase terendah dibahas lebih dulu."),
 ("4. Pilih tindakan", "Buka lembar Rencana Aksi. Ketik nomor butir, nama butir muncul sendiri. Isi tindakan, penanggung jawab, waktu, dan biaya."),
 ("5. Ulangi", "Periksa lagi setelah tiga bulan dengan lembar yang sama, lalu bandingkan."),
 ("Kasus contoh", "Isi berkas ini adalah kasus latihan buatan fasilitator. Hapus nilai di kolom Nilai sebelum dipakai untuk sekolah Anda.")], 4):
    ws.cell(i, 1, a).font = F(True, NAVY); ws.cell(i, 2, b).font = F()
    for j in (1, 2): ws.cell(i, j).border = BOX; ws.cell(i, j).alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[i].height = 36
atur(ws, [22, 95])

# 2 Cek
ws = wb.create_sheet("Cek"); judul(ws, "Lembar Cek WASH Sekolah", "Sekolah: SD Kasus Latihan    |    Diperiksa oleh: guru, komite, dan dua siswa", 4)
kepala(ws, 4, ["No", "Yang diperiksa", "Nilai (0, 1, 2)", "Keterangan"])
dv = DataValidation(type="list", formula1='"0,1,2"', allow_blank=True); ws.add_data_validation(dv)
r, no, blok = 5, 0, []
for k, n, items in ASPEK:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    c = ws.cell(r, 1, f"{k}. {n}"); c.font = F(True, NAVY); c.fill = fill(TM); ws.row_dimensions[r].height = 18; r += 1
    a = r
    for t, v in items:
        no += 1
        for j, x in enumerate([no, t, v, f'=IF(C{r}="","Belum diisi",IF(C{r}=0,"Belum ada",IF(C{r}=1,"Sebagian","Berfungsi")))'], 1):
            c = ws.cell(r, j, x); c.font = F(); c.border = BOX; c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="left" if j == 2 else "center")
        dv.add(ws.cell(r, 3)); ws.row_dimensions[r].height = 18; r += 1
    blok.append((k, n, a, r - 1))
akhir = r - 1
for v, c in ((0, "F6C9C4"), (1, "FCE8A6"), (2, "BFE3C6")):
    ws.conditional_formatting.add(f"C5:C{akhir}", FormulaRule(formula=[f'AND(ISNUMBER(C5),C5={v})'], fill=fill(c)))
atur(ws, [6, 66, 16, 18], False); ws.freeze_panes = "A5"

# 3 Rekap
ws = wb.create_sheet("Rekap"); judul(ws, "Rekap per aspek", "Terisi sendiri dari lembar Cek", 5)
kepala(ws, 4, ["Aspek", "Nilai", "Nilai penuh", "Capaian", "Dibahas"])
for i, (k, n, a, b) in enumerate(blok, 5):
    for j, x in enumerate([f"{k}. {n}", f"=SUM(Cek!C{a}:C{b})", (b - a + 1) * 2, f"=B{i}/C{i}", f'=IF(D{i}<0.4,"Lebih dulu",IF(D{i}<0.7,"Berikutnya","Dirawat"))'], 1):
        c = ws.cell(i, j, x); c.font = F(j == 1); c.border = BOX; c.alignment = Alignment(horizontal="left" if j == 1 else "center", vertical="center")
    ws.cell(i, 4).number_format = "0%"; ws.row_dimensions[i].height = 24
e = 4 + len(blok); t = e + 1
for j, x in enumerate(["Seluruh sekolah", f"=SUM(B5:B{e})", f"=SUM(C5:C{e})", f"=B{t}/C{t}", ""], 1):
    c = ws.cell(t, j, x); c.font = F(True); c.fill = fill(TM); c.border = BOX; c.alignment = Alignment(horizontal="left" if j == 1 else "center", vertical="center")
ws.cell(t, 4).number_format = "0%"; ws.row_dimensions[t].height = 24
ws.conditional_formatting.add(f"D5:D{e}", DataBarRule("num", 0, "num", 1, color="5BC0BE"))
ws.conditional_formatting.add(f"E5:E{e}", CellIsRule(operator="equal", formula=['"Lebih dulu"'], fill=fill("F6C9C4")))
ws.conditional_formatting.add(f"E5:E{e}", CellIsRule(operator="equal", formula=['"Berikutnya"'], fill=fill("FCE8A6")))
ws.conditional_formatting.add(f"E5:E{e}", CellIsRule(operator="equal", formula=['"Dirawat"'], fill=fill("BFE3C6")))
atur(ws, [30, 12, 14, 34, 18])

# 4 Rencana aksi
ws = wb.create_sheet("Rencana Aksi"); judul(ws, "Rencana Aksi WASH Sekolah", "Ketik nomor butir dari lembar Cek. Kolom kedua terisi sendiri", 8)
kepala(ws, 4, ["Butir", "Yang diperiksa", "Tindakan", "Penanggung jawab", "Selesai", "Biaya (Rp)", "Sumber dana", "Tanda berhasil"])
for i in range(5, 15):
    v = AKSI[i - 5] if i - 5 < len(AKSI) else (None,) * 7
    row = [v[0], f'=IF(A{i}="","",INDEX(Cek!$B$5:$B${akhir},MATCH(A{i},Cek!$A$5:$A${akhir},0)))'] + list(v[1:])
    for j, x in enumerate(row, 1):
        c = ws.cell(i, j, x); c.font = F(); c.border = BOX; c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center" if j in (1, 5) else ("right" if j == 6 else "left"))
        if j == 1: c.fill = fill(KUN)
    ws.cell(i, 6).number_format = RP; ws.row_dimensions[i].height = 32 if v[0] else 16
ws.cell(15, 1, "Jumlah kebutuhan biaya").font = F(True); ws.merge_cells("A15:E15"); ws["F15"] = "=SUM(F5:F14)"
ws["F15"].number_format = RP; ws["F15"].font = F(True)
for j in range(1, 9): ws.cell(15, j).fill = fill(TM); ws.cell(15, j).border = BOX
atur(ws, [7, 38, 36, 19, 11, 14, 17, 32])
wb.save(OUT); print(OUT, no, "butir")
