# Panduan FGD dan lembar persetujuan (docx, siap diterjemahkan ke bahasa setempat).
import sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
d=Document(); s=d.sections[0]; s.page_width,s.page_height=Cm(21),Cm(29.7)
for a in("left_margin","right_margin","top_margin","bottom_margin"): setattr(s,a,Cm(1.8))
st=d.styles["Normal"]; st.font.name="Arial"; st.font.size=Pt(10); st.paragraph_format.space_after=Pt(3)
def h(t,z=13,c="145B78"):
    p=d.add_paragraph(); r=p.add_run(t); r.bold=True; r.font.size=Pt(z); r.font.color.rgb=RGBColor.from_string(c); p.paragraph_format.space_before=Pt(7); p.paragraph_format.keep_with_next=True
def tabel(rows,w):
    t=d.add_table(rows=0,cols=len(w)); t.style="Table Grid"; t.autofit=False
    for i,r in enumerate(rows):
        cs=t.add_row().cells
        for c,x,l in zip(cs,r,w):
            c.width=Cm(l); p=c.paragraphs[0]; p.paragraph_format.space_after=Pt(2); rr=p.add_run(x); rr.font.size=Pt(9.5)
            if i==0:
                rr.bold=True; rr.font.color.rgb=RGBColor(255,255,255); q=OxmlElement("w:shd"); q.set(qn("w:val"),"clear"); q.set(qn("w:fill"),"15908F"); c._tc.get_or_add_tcPr().append(q)
    for g,l in zip(t._tbl.tblGrid.findall(qn("w:gridCol")),w): g.set(qn("w:w"),str(int(l*567)))
h("Panduan FGD 1: Ibu dan pengasuh balita",16,"13314F")
d.add_paragraph("Studi Formatif SBCC, Proyek AIR SETARA. Peserta 8 sampai 10 orang, 90 menit. Fasilitator perempuan, satu pencatat. Bahasa setempat.")
h("Sebelum mulai")
for x in ["Duduk melingkar di tempat yang teduh dan bisa dicapai kursi roda.","Bacakan lembar persetujuan. Tanyakan izin merekam suara.","Siapkan kartu gambar kegiatan sehari, batu kecil untuk memilih, dan alat perekam."]: d.add_paragraph("☐  "+x)
h("Jalannya diskusi")
tabel([["Menit","Pertanyaan utama","Gali lebih dalam","Yang dicari"],
["0 sampai 10","Ceritakan pagi di rumah Ibu, dari bangun sampai anak berangkat.","Kapan air pertama kali dipakai? Untuk apa?","Kebiasaan"],
["10 sampai 30","Susun kartu gambar: air di rumah dipakai untuk apa dulu saat kemarau?","Cuci tangan ada di urutan berapa? Mengapa?","Kesempatan"],
["30 sampai 45","Kapan tangan perlu dicuci pakai sabun? Kapan cukup pakai air?","Siapa yang mengajarkan? Apa yang dirasakan setelahnya?","Kemampuan"],
["45 sampai 60","Bila ada tetangga yang tidak mencuci tangan sebelum menyuapi anak, apa kata orang?","Siapa yang boleh menegur? Siapa yang didengar?","Norma"],
["60 sampai 75","Letakkan batu di kartu orang yang paling Ibu percaya soal kesehatan anak.","Lewat apa ia biasa bicara? Bahasa apa?","Komunikator dan saluran"],
["75 sampai 90","Bila Ibu yang membuat pesan untuk kampung ini, apa bunyinya?","Bagaimana untuk bapak? Untuk nenek yang sulit melihat?","Pesan"]],[2.6,5.5,5.5,3.8])
h("Setelah selesai")
d.add_paragraph("Pencatat dan fasilitator menulis tiga hal paling menonjol pada hari yang sama, lalu mengirim rekaman ke penyimpanan terkunci.")
d.add_page_break()
h("Lembar persetujuan ikut studi",16,"13314F")
d.add_paragraph("Dibacakan dengan suara jelas dalam bahasa setempat. Satu salinan ditinggalkan kepada peserta.")
for a,b in [("Siapa kami","Kami tim peneliti untuk Proyek AIR SETARA dari Yayasan Plan International Indonesia."),("Untuk apa","Kami ingin belajar tentang kebiasaan keluarga soal air, jamban, dan kebersihan. Hasilnya dipakai untuk membuat pesan dan gambar yang cocok dengan kampung ini."),("Yang kami minta","Berbincang sekitar 45 menit untuk wawancara atau 90 menit untuk diskusi kelompok."),("Hak Bapak/Ibu","Boleh tidak ikut, boleh melewati pertanyaan, dan boleh berhenti kapan saja. Bantuan atau layanan yang diterima tidak berubah."),("Kerahasiaan","Nama tidak ditulis di laporan. Rekaman disimpan terkunci dan dihapus setelah laporan diterima."),("Bila ada keluhan","Hubungi nomor pengaduan YPII yang tertulis di kartu yang kami berikan.")]: h(a,11); d.add_paragraph(b)
h("Persetujuan",11)
for x in ["Saya mengerti penjelasan di atas dan bersedia ikut.","Saya mengizinkan suara direkam.","Saya mengizinkan foto diambil. Bila tidak, tidak apa-apa."]: d.add_paragraph("☐  "+x)
h("Untuk peserta di bawah 18 tahun",11)
for x in ["Orang tua atau wali sudah memberi izin.","Anak sudah mendengar penjelasan dan mau ikut."]: d.add_paragraph("☐  "+x)
d.add_paragraph("\nNama atau cap jempol: ________________   Tanggal: ____________   Petugas: ______________")
for p in d.paragraphs:
    for r in p.runs:
        if "[ISI TIM" in r.text: r.font.highlight_color=7
d.save(sys.argv[1])
