# Buku kerja analisis: data simulasi (bukan data lapangan), rumus hidup, grafik, dan matriks strategi.
import random, sys
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
random.seed(915)
wb=Workbook(); T=PatternFill("solid",fgColor="15908F"); M=PatternFill("solid",fgColor="D7ECEC"); K=PatternFill("solid",fgColor="FFF3CD")
g=Side(style="thin",color="C9D2DE"); BR=Border(g,g,g,g)
def kepala(ws,r,n,c0=1):
    for c in range(c0,c0+n): x=ws.cell(r,c); x.fill=T; x.font=Font(bold=True,color="FFFFFF",size=10); x.alignment=Alignment(wrap_text=True,vertical="center",horizontal="center"); x.border=BR
ds=wb.active; ds.title="Ringkasan"; d=wb.create_sheet("Data"); m=wb.create_sheet("Matriks strategi")
d.append(["ID","Kabupaten","Jenis kelamin","Menit ambil air (kemarau)","CTPS sesudah jamban (mengaku)","CTPS tetap saat air sulit","Ada air (diamati)","Ada sabun (diamati)","Hambatan utama","Paling dipercaya"]); kepala(d,1,10)
P={"TTS":(75,.55,.30,.45,.35),"Belu":(60,.60,.38,.55,.42),"Manggarai":(25,.72,.60,.75,.55)}
H=["Air tidak cukup","Tempat jauh dari jamban","Sabun habis atau mahal","Lupa","Merasa tangan bersih"]; O=["Kader Posyandu","Bidan atau perawat","Tokoh agama","Tokoh adat","Guru"]
n=0
for k,(mn,a,b,c,e) in P.items():
    for i in range(120):
        n+=1; y=lambda p:"Ya" if random.random()<p else "Tidak"
        d.append([f"{k[:3].upper()}-{i+1:03d}",k,random.choice(["P","P","L"]),max(0,int(random.gauss(mn,mn/3)//5*5)),y(a),y(b),y(c),y(e),random.choices(H,[5,3,2.5,1.5,1] if k!="Manggarai" else [1.5,3,2,3,2])[0],random.choices(O,[4,3,3,2,1.5])[0]])
for c,w in zip("ABCDEFGHIJ",[11,13,12,16,18,16,14,14,26,20]): d.column_dimensions[c].width=w
d.freeze_panes="A2"; d.auto_filter.ref=f"A1:J{n+1}"
ds["A1"]="Survei rumah tangga: cuci tangan pakai sabun (CTPS)"; ds["A1"].font=Font(bold=True,size=15,color="13314F")
ds["A2"]="DATA SIMULASI untuk menunjukkan bentuk laporan. Bukan hasil lapangan."; ds["A2"].font=Font(bold=True,color="8A5A00"); ds["A2"].fill=K
ds.append([]); ds.append(["Ukuran","TTS","Belu","Manggarai","Semua"]); kepala(ds,4,5)
R=f"$2:${n+1}"; rng=lambda c:f"Data!${c}$2:${c}${n+1}"
def baris(l,c):
    r=ds.max_row+1; ds.cell(r,1,l)
    for j,k in enumerate(["TTS","Belu","Manggarai"]): ds.cell(r,2+j,f'=COUNTIFS({rng("B")},"{k}",{rng(c)},"Ya")/COUNTIF({rng("B")},"{k}")')
    ds.cell(r,5,f'=COUNTIF({rng(c)},"Ya")/COUNTA({rng(c)})')
baris("Mengaku CTPS sesudah dari jamban","E"); baris("Tetap CTPS saat air sulit","F"); baris("Terlihat ada air","G"); baris("Terlihat ada sabun","H")
r=9; ds.cell(r,1,"Rata-rata menit mengambil air saat kemarau")
for j,k in enumerate(["TTS","Belu","Manggarai"]): ds.cell(r,2+j,f'=AVERAGEIF({rng("B")},"{k}",{rng("D")})').number_format="0"
ds.cell(r,5,f'=AVERAGE({rng("D")})').number_format="0"
for row in ds.iter_rows(min_row=5,max_row=9,max_col=5):
    for x in row:
        x.border=BR; x.alignment=Alignment(horizontal="left" if x.column==1 else "center")
        if x.row<9 and x.column>1: x.number_format="0%"
        if x.column==1: x.fill=M; x.font=Font(bold=True)
def tab(r0,jd,L,c):
    ds.cell(r0,1,jd); [ds.cell(r0,2+j,k) for j,k in enumerate(["TTS","Belu","Manggarai"])]; kepala(ds,r0,4)
    for i,h in enumerate(L):
        ds.cell(r0+1+i,1,h).fill=M
        for j,k in enumerate(["TTS","Belu","Manggarai"]): x=ds.cell(r0+1+i,2+j,f'=COUNTIFS({rng("B")},"{k}",{rng(c)},"{h}")/COUNTIF({rng("B")},"{k}")'); x.number_format="0%"; x.alignment=Alignment(horizontal="center")
        for j in range(1,5): ds.cell(r0+1+i,j).border=BR
tab(11,"Hambatan utama",H,"I"); tab(18,"Paling dipercaya",O,"J")
def grafik(jd,a,b,pos):
    ch=BarChart(); ch.type="col"; ch.title=jd; ch.height=6.6; ch.width=17.5; ch.gapWidth=60
    ch.add_data(Reference(ds,min_col=2,max_col=4,min_row=a,max_row=b),titles_from_data=True); ch.set_categories(Reference(ds,min_col=1,min_row=a+1,max_row=b))
    for s,w in zip(ch.series,["13314F","15908F","F2B134"]): s.graphicalProperties.solidFill=w
    ch.y_axis.numFmt="0%"; ch.y_axis.delete=False; ch.x_axis.delete=False; ch.legend.position="t"; ch.dataLabels=DataLabelList(); ch.dataLabels.showVal=True
    for z in("showSerName","showCatName","showLegendKey","showPercent"): setattr(ch.dataLabels,z,False)
    ds.add_chart(ch,pos)
grafik("Pengakuan dan pengamatan",4,8,"G2"); grafik("Hambatan utama",11,16,"G16")
ds.column_dimensions["A"].width=42
for c in "BCDE": ds.column_dimensions[c].width=12
m.append(["Audiens","Yang ditemukan","Jenis hambatan (COM-B)","Pesan kunci","Yang menyampaikan","Saluran","Ukuran"]); kepala(m,1,7)
for x in [["Ibu dan pengasuh balita","Tahu manfaat sabun, tetapi air dijatah saat kemarau","Kesempatan","Satu jeriken gantung cukup untuk tangan sekeluarga","Kader Posyandu","Kunjungan rumah, lembar balik","Rumah dengan air dan sabun dekat jamban"],["Bapak, kepala keluarga","Tempat cuci tangan dianggap urusan ibu","Kemauan","Bapak yang membuat, keluarga yang sehat","Tokoh adat, tokoh agama","Pertemuan desa, pengumuman ibadah","Jeriken gantung yang dibuat"],["Siswa SD","Sering lupa, keran jauh dari kelas","Kesempatan","Cuci tangan dulu, baru makan","Guru, pengelola UKS","Kegiatan sebelum istirahat, poster","Siswa yang terlihat mencuci tangan"]]: m.append(x)
for row in m.iter_rows(min_row=2):
    for x in row: x.alignment=Alignment(wrap_text=True,vertical="top"); x.border=BR
for c in "ABCDEFG": m.column_dimensions[c].width=27
m["A6"]="Contoh isian untuk menunjukkan cara kerja. Isi sebenarnya mengikuti temuan studi."
w=wb.create_sheet("Pengodean wawancara",2)
w.append(["Kode sumber","Kutipan (contoh isian)","Lapisan","COM-B","Kode temuan","Arti untuk komunikasi"]); kepala(w,1,6)
for x in [["TTS-FGD1-P3","Kalau kemarau, air untuk masak dulu. Tangan nanti saja.","Keluarga","Kesempatan","Air dijatah","Tunjukkan cara cuci tangan dengan sedikit air"],["TTS-IDI4","Sabun ada, tapi di dapur. Jamban di belakang.","Keluarga","Kesempatan","Letak sabun","Ajak menggantung sabun di dekat jamban"],["BEL-FGD2-P6","Mama kader yang datang ke rumah, kami dengar.","Komunitas","Kemauan","Komunikator tepercaya","Kader menjadi pembawa pesan utama"],["BEL-KII2","Setelah misa, pengumuman paling banyak didengar.","Komunitas","Kesempatan","Saluran","Siapkan naskah pengumuman dua menit"],["MGR-IDI7","Anak perempuan malu ganti pembalut di sekolah.","Lembaga","Kesempatan","Toilet sekolah","Bahas dengan guru UKS dan komite sekolah"],["MGR-FGD4-P1","Tangan tidak kotor, jadi cukup air saja.","Diri sendiri","Kemampuan","Tanda kotor","Jelaskan kuman yang tidak terlihat"]]: w.append(x)
WR={"Kesempatan":"D7ECEC","Kemauan":"FBF3FE","Kemampuan":"FFF3CD"}
for row in w.iter_rows(min_row=2):
    for x in row: x.alignment=Alignment(wrap_text=True,vertical="center"); x.border=BR
    row[3].fill=PatternFill("solid",fgColor=WR[row[3].value]); row[1].font=Font(italic=True)
for c,l in zip("ABCDEF",[15,42,14,14,22,40]): w.column_dimensions[c].width=l
w["A9"]="Kutipan disusun sebagai contoh isian, bukan ucapan warga sebenarnya."
from openpyxl.utils import get_column_letter
for ws in wb:
    for row in ws.iter_rows():
        for x in row:
            if x.value is not None:
                f=x.font; x.font=Font(name="Arial",size=15 if f.size==15 else 10,bold=f.bold,italic=f.italic,color=f.color)
    ws.page_setup.orientation="landscape"; ws.sheet_properties.pageSetUpPr.fitToPage=True; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0 if ws.title=="Data" else 1
for ws in (ds,): ws.page_setup.orientation="landscape"; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=1; ws.sheet_properties.pageSetUpPr.fitToPage=True
ds.sheet_view.showGridLines=False
wb.save(sys.argv[1])
