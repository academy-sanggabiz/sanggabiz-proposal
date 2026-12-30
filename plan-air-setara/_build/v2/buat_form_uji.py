# Formulir uji materi KIE (XLSForm): dipakai saat uji coba dengan perwakilan audiens.
import sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
wb=Workbook(); s=wb.active; s.title="survey"; c=wb.create_sheet("choices"); t=wb.create_sheet("settings")
for r in [["type","name","label","hint","required"],
["select_one bahan","bahan","Materi yang diuji","","yes"],
["select_one kab","kab","Kabupaten","","yes"],
["text","lihat","Apa yang Bapak/Ibu lihat di gambar ini?","Tulis kata-kata warga apa adanya","yes"],
["select_one paham","paham","Apa yang diminta materi ini untuk dilakukan?","Dengarkan jawabannya, lalu pilih","yes"],
["select_one mirip","mirip","Apakah orang dan tempat di gambar mirip dengan kampung ini?","","yes"],
["text","kata","Kata mana yang sulit atau terasa asing?","Catat bersama gantinya dalam bahasa setempat",""],
["select_multiple akses","akses","Yang sulit bagi responden","Diamati","yes"],
["select_one mau","mau","Setelah melihat ini, apa yang akan dicoba minggu ini?","","yes"]]: s.append(r)
for l,*x in [("bahan","lb|Lembar balik","p1|Poster cuci tangan","p2|Poster stop BABS","sk|Lembar saku menstruasi","ig|Infografis tata kelola air","ps|Pesan suara"),("kab","tts|Timor Tengah Selatan","belu|Belu","mg|Manggarai"),
("paham","tepat|Tepat, disebut dengan kata sendiri","sebagian|Sebagian","keliru|Keliru atau tidak tahu"),("mirip","ya|Ya","sebagian|Sebagian","tidak|Tidak"),
("akses","huruf|Huruf terlalu kecil","warna|Warna sulit dibedakan","baca|Tidak dapat membaca","dengar|Perlu suara atau isyarat","tidak|Tidak ada"),("mau","buat|Membuat jeriken gantung","sabun|Menaruh sabun di dekat jamban","ajak|Mengajak anggota keluarga","belum|Belum ada")]:
    for y in x: c.append([l,*y.split("|")])
c.insert_rows(1); [c.cell(1,i+1,v) for i,v in enumerate(["list_name","name","label"])]
t.append(["form_title","form_id","version"]); t.append(["Uji Materi KIE AIR SETARA","air_setara_uji_kie","v1"])
for w in wb:
    for x in w[1]: x.font=Font(bold=True,color="FFFFFF"); x.fill=PatternFill("solid",fgColor="15908F")
    for col,l in zip("ABCDE",[22,14,62,46,10]): w.column_dimensions[col].width=l
wb.save(sys.argv[1])
