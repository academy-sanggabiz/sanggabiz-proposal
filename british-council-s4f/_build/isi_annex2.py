"""Isi Annex 2 dari templat asli. Baris contoh diganti, rumus subtotal diperbaiki."""
import openpyxl, copy
from openpyxl.worksheet.cell_range import CellRange
wb=openpyxl.load_workbook('sumber/Annex 2 - Budget Form (asli).xlsx')
ws=wb['Proposed Budget - Youth Connect']
def insert(at,n):
    ms=[str(m) for m in ws.merged_cells.ranges]
    for m in ms: ws.unmerge_cells(m)
    h={r:ws.row_dimensions[r].height for r in range(1,120)}
    ws.insert_rows(at,n)
    for r in range(119,at-1,-1): ws.row_dimensions[r+n].height=h[r]
    for m in ms:
        c=CellRange(m)
        if c.min_row>=at: c.shift(row_shift=n)
        ws.merge_cells(c.coord)
    for r in range(at,at+n):
        ws.row_dimensions[r].height=h[at-1]
        for c in range(1,9): ws.cell(r,c)._style=copy.copy(ws.cell(at-1,c)._style)
insert(27,8); insert(10,1)
def row(r,a,u,q,p,k,n,h=60):
    for c,v in zip('ABCDEFGH',(a,u,q,p,k,None,f'=C{r}*D{r}',n)): ws[f'{c}{r}']=v
    ws[f'D{r}'].number_format='#,##0'; ws[f'C{r}'].number_format='#,##0'
    ws.row_dimensions[r].height=h
    for c in 'ABCDEFGH':
        al=copy.copy(ws[f'{c}{r}'].alignment); al.wrap_text=True; al.vertical='top'; ws[f'{c}{r}'].alignment=al
        ft=copy.copy(ws[f'{c}{r}'].font); ft.i=False; ws[f'{c}{r}'].font=ft
S=[('Koordinator Proyek, Muhammad Muchson Attoyib','orang-hari',40,350000,'Rencana kerja, penjangkauan, mutu, dan pelaporan','Paruh waktu, Januari sampai Desember 2027'),
('Petugas Keuangan dan Administrasi [ISI TIM: nama]','orang-hari',25,200000,'Pembayaran, bukti, dan laporan keuangan','Paruh waktu'),
("Petugas MEL dan Pelaporan, Lu'lu' Al Adhliyani",'orang-hari',20,200000,'Data awal dan akhir, laporan kelompok, laporan akhir','Paruh waktu'),
('Petugas Perlindungan Peserta [ISI TIM: nama]','orang-hari',12,250000,'Penilaian risiko, pembekalan, dan saluran pelaporan','8 hari pelatihan dan 4 hari persiapan')]
for i,x in enumerate(S): row(7+i,*x)
row(15,'Transpor lokal fasilitator ke bandara atau stasiun, pulang pergi','orang',2,250000,'Pelatihan fasilitator di Jakarta, 16 sampai 20 Januari 2027','2 CBF. Tiket antarkota dan biaya di Jakarta ditanggung British Council')
B=[('Honor fasilitator komunitas (CBF), hari pelatihan','orang-hari',16,1000000,'Pelatihan kelompok 1 dan 2','2 CBF x 4 hari x 2 kelompok. Bruto, termasuk PPh 21'),
('Honor CBF, persiapan rencana sesi dan pembekalan','orang-hari',6,500000,'Rencana sesi yang mudah diakses','2 CBF x 3 hari'),
('Juru Bahasa Isyarat (JBI)','orang-hari',16,1000000,'Akses komunikasi di pelatihan','2 JBI x 4 hari x 2 kelompok, bergantian. Setara 2 sesi x Rp 500.000 per hari'),
('Pendamping peserta','orang-hari',16,200000,'Dukungan sesuai permintaan peserta','2 pendamping x 4 hari x 2 kelompok'),
('Sewa tempat yang mudah diakses','hari',8,1250000,'Pelatihan kelompok 1 dan 2','4 hari x 2 kelompok, termasuk meja, kursi, proyektor, dan pengeras suara'),
('Makan siang dan dua kudapan','orang-hari',192,75000,'Pelatihan kelompok 1 dan 2','24 orang x 8 hari: 15 peserta, 2 CBF, 1 MF, 2 JBI, 2 pendamping, 2 tim. Makan Rp 35.000 dan kudapan 2 x Rp 20.000'),
('Transpor lokal peserta','orang-hari',120,75000,'Kehadiran peserta','30 peserta x 4 hari'),
('Tambahan transpor yang mudah diakses','orang-hari',32,100000,'Akomodasi yang layak','Perkiraan 8 peserta x 4 hari yang memerlukan kendaraan khusus'),
('Buku kerja, alat tulis, dan perlengkapan peserta','orang',30,75000,'Bahan belajar','1 set per peserta'),
('Penyesuaian bahan ke format yang mudah diakses','kelompok',2,1250000,'Teks besar, teks alternatif, takarir, atau braille','Sesuai kebutuhan peserta tiap kelompok'),
('Sewa perangkat dan koneksi internet','kelompok',2,1500000,'Literasi digital','Sewa, tanpa pembelian peralatan'),
('Penjangkauan lewat alumni Futuremakers di DIY, layanan disabilitas kampus, dan karang taruna, serta seleksi peserta','kelompok',2,1500000,'Rekrutmen 30 peserta','Transpor penjangkau, bahan undangan yang mudah diakses, dan honor penyandang disabilitas dalam tim seleksi'),
('Pemeriksaan akses tempat bersama penyandang disabilitas','kelompok',2,750000,'Daftar periksa akses','Honor dan transpor pemeriksa penyandang disabilitas')]
rb=[22]+list(range(24,36))
for r,x in zip(rb,B): row(r,*x)
C=[('Tempat pertemuan CoP yang mudah diakses','pertemuan',2,1000000,'CoP tatap muka, Mei dan Oktober 2027','Setengah hari'),
('Konsumsi CoP','orang',70,55000,'CoP tatap muka','35 orang x 2 pertemuan. Makan Rp 35.000 dan kudapan Rp 20.000'),
('Transpor peserta CoP','orang',60,75000,'CoP tatap muka','30 peserta x 2 pertemuan'),
('JBI untuk CoP','orang-sesi',8,500000,'CoP tatap muka dan daring','2 JBI x 4 pertemuan'),
('Honor CBF untuk CoP','orang-sesi',8,300000,'CoP tatap muka dan daring','2 CBF x 4 pertemuan. Bruto'),
('Tindak lanjut peserta hari ke-30 dan ke-90','orang-hari',4,500000,'Catatan langkah peserta','2 CBF x 2 putaran. Hanya peserta yang setuju dihubungi')]
for i,x in enumerate(C): row(39+i,*x)
O=[('Internet dan komunikasi proyek','bulan',10,150000,'Koordinasi, CoP daring, dan tindak lanjut'),
('Cetak dokumen dan alat tulis proyek','paket',1,1000000,'Formulir, laporan, dan arsip bukti'),
('Dokumentasi foto dan video dengan takarir','kelompok',2,1000000,'Laporan dan komunikasi, hanya dengan persetujuan peserta'),
('Pertemuan penghubung dengan pemberi kerja dan lembaga belajar','kelompok',2,750000,'Hari Connect')]
for i,(a,u,q,p,k) in enumerate(O):
    r=48+i; ws[f'A{r}']=a; ws[f'B{r}']=u; ws[f'C{r}']=f'{q} {u} x Rp '+f'{p:,}'.replace(',','.'); ws[f'E{r}']=k; ws[f'G{r}']=f'={q}*{p}'; ws.row_dimensions[r].height=48
    for c in 'ABCEGH':
        al=copy.copy(ws[f'{c}{r}'].alignment); al.wrap_text=True; al.vertical='top'; ws[f'{c}{r}'].alignment=al
for r,a,b in ((11,7,10),(19,15,18),(36,22,35),(45,39,44),(52,48,51)):
    assert 'Subtotal' in str(ws[f'E{r}'].value),(r,ws[f'E{r}'].value)
    ws[f'F{r}']=f'=SUM(F{a}:F{b})'; ws[f'G{r}']=f'=SUM(G{a}:G{b})'
assert ws['A53'].value.startswith('Total semua')
ws['F53']='=F11+F19+F36+F45+F52'; ws['G53']='=G11+G19+G36+G45+G52'
ws['D2']='PT Sangga Pelatihan Anda'; ws['D3']='=G53'; ws['D3'].number_format='[$IDR]\\ #,##0'
ws['H2']='14 Januari 2027'; ws['H3']='31 Desember 2027'
t=wb['Total Proposed Budget']; t['C4']='PT Sangga Pelatihan Anda'; t['C5']='D.I. Yogyakarta'
t['D6']="='Proposed Budget - Youth Connect'!G53"
# Jalur Empowerment tidak dilamar: kosongkan angka contoh
e=wb['Proposed Budget - Empowerment']
for r in e.iter_rows(min_row=7,max_row=43):
    if any(isinstance(c.value,str) and c.value.strip()=='Contoh' for c in r):
        for c in r[:8]:
            if type(c).__name__!='MergedCell': c.value=None
for r in range(1,70): ws.row_dimensions[r].hidden=54<=r<=60  # bagian isian British Council, tersembunyi di templat asli
from openpyxl.styles import PatternFill
from openpyxl.styles.colors import Color
for r in list(range(7,11))+[15]+rb+list(range(39,45))+list(range(48,52)):
    for c in 'ABCDEFGH':
        ft=copy.copy(ws[f'{c}{r}'].font); ft.color=Color(rgb='FF000000'); ws[f'{c}{r}'].font=ft
    if 'ISI TIM' in str(ws[f'A{r}'].value): ws[f'A{r}'].fill=PatternFill('solid',fgColor='FFFF00')
for r in (17,18): ws.row_dimensions[r].height=15
wb.save('lamaran/v2 Annex 2 - Budget Form - PT Sangga Pelatihan Anda (draf).xlsx')
