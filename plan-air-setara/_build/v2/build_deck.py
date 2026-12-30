#!/usr/bin/env python3
"""Deck v2 proposal teknis SBCC AIR SETARA (slide isi mulai slide 9).
Jalankan dari akar repo, lalu gabungkan dengan slide 1 sampai 8 (lihat 00-PENGETAHUAN bagian 2)."""
import copy, io, os, sys
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Inches as I, Pt
D=os.path.dirname(os.path.abspath(__file__)); ROOT=os.path.abspath(D+"/../../..")
prs=Presentation(ROOT+"/reference/format-standar/05-silabus-satu-hari-rujukan.pptx"); REF=list(prs.slides); NREF=len(REF)
T,TM,N,B,U,UB,K,G="15908F","D7ECEC","13314F","145B78","FBF3FE","E2A9F1","FFF3CD","555555"
C,L=PP_ALIGN.CENTER,PP_ALIGN.LEFT
rgb=RGBColor.from_string
def slide(judul,sub):
    s=prs.slides.add_slide(prs.slide_layouts[6])
    for k,sh in enumerate(REF[0].shapes):
        if k>=15: break
        el=copy.deepcopy(sh._element)
        for b in el.iter(qn("a:blip")): b.set(qn("r:embed"),s.part.relate_to(sh.part.related_part(b.get(qn("r:embed"))),RT.IMAGE))
        for c in el.iter(qn("p:cNvPr")): c.set("id",str(k+2))
        s.shapes._spTree.insert_element_before(el,"p:extLst")
    for sh in s.shapes:
        t={"TextBox 4":judul,"TextBox 5":sub,"TextBox 2":"2027"}.get(sh.name)
        if t:
            r=sh.text_frame.paragraphs[0].runs; r[0].text=t
            for x in r[1:]: x.text=""
    return s
def isi(tf,t,z,c,b,f,al):
    tf.word_wrap=True
    for i,line in enumerate(t if isinstance(t,list) else [t]):
        p=tf.paragraphs[0] if i==0 else tf.add_paragraph(); p.alignment=al
        if i: p.space_before=Pt(3)
        rest=line
        while rest:
            a=rest.find("[ISI TIM"); 
            if a==0: e=rest.index("]")+1; seg,rest,hl=rest[:e],rest[e:],True
            elif a>0: seg,rest,hl=rest[:a],rest[a:],False
            else: seg,rest,hl=rest,"",False
            r=p.add_run(); r.text=seg; r.font.size=Pt(z); r.font.bold=b; r.font.name=f; r.font.color.rgb=rgb(c)
            if hl:
                rp=r._r.get_or_add_rPr(); h=rp.makeelement(qn("a:highlight"),{}); h.append(h.makeelement(qn("a:srgbClr"),{"val":"FFFF00"})); rp.find(qn("a:latin")).addprevious(h)
def tx(s,x,y,w,h,t,z=11,c="222222",b=False,f="Inter",al=L,an=MSO_ANCHOR.TOP):
    o=s.shapes.add_textbox(I(x),I(y),I(w),I(h)); tf=o.text_frame; tf.margin_left=tf.margin_right=I(.04); tf.margin_top=tf.margin_bottom=I(.02); tf.vertical_anchor=an; isi(tf,t,z,c,b,f,al); return o
def kotak(s,x,y,w,h,fill="FFFFFF",line=None,sh=MSO_SHAPE.ROUNDED_RECTANGLE,r=.06):
    o=s.shapes.add_shape(sh,I(x),I(y),I(w),I(h)); o.fill.solid(); o.fill.fore_color.rgb=rgb(fill); o.shadow.inherit=False
    if sh==MSO_SHAPE.ROUNDED_RECTANGLE: o.adjustments[0]=min(.5,r/min(w,h))
    if line: o.line.color.rgb=rgb(line); o.line.width=Pt(1)
    else: o.line.fill.background()
    return o
def pic(s,f,x,y,w,h,ax=.5,ay=.5,line="C9D2DE",cap=None,crop=None):
    im=Image.open(f"{D}/{f}").convert("RGB")
    if crop: W,H=im.size; im=im.crop((int(crop[0]*W),int(crop[1]*H),int(crop[2]*W),int(crop[3]*H)))
    W,H=im.size; q=w/h
    if W/H>q: nw=int(H*q); o=int((W-nw)*ax); im=im.crop((o,0,o+nw,H))
    else: nh=int(W/q); o=int((H-nh)*ay); im=im.crop((0,o,W,o+nh))
    im.thumbnail((2400,2400)); b=io.BytesIO(); im.save(b,"JPEG",quality=88); b.seek(0)
    p=s.shapes.add_picture(b,I(x),I(y),I(w),I(h))
    if line: p.line.color.rgb=rgb(line); p.line.width=Pt(.75)
    if cap: tx(s,x-.1,y+h+.03,w+.2,.2,cap,8.5,"6B7785",al=C)
def ponsel(s,f,x,y,h=3.9,ay=0):
    w=h*.5; kotak(s,x,y,w+.16,h+.3,"1B2430",r=.18); pic(s,f,x+.08,y+.15,w,h,line=None,ay=ay); return w+.16
def poin(s,n,x,y,w,j,t,z=11):
    o=kotak(s,x,y,.36,.36,T,sh=MSO_SHAPE.OVAL); o.text_frame.margin_left=o.text_frame.margin_right=0; isi(o.text_frame,str(n),11,"FFFFFF",True,"Montserrat",C); o.text_frame.vertical_anchor=MSO_ANCHOR.MIDDLE
    tx(s,x+.45,y-.02,w-.45,.3,j,12.5,N,True,"Montserrat"); tx(s,x+.45,y+.27,w-.45,.7,t,z)
def pita(s,t,y=6.3,x=.67,w=12.0,z=11.5):
    kotak(s,x,y,w,.42,U,UB); tx(s,x+.1,y,w-.2,.42,t,z,N,True,al=C,an=MSO_ANCHOR.MIDDLE)
def tabel(s,x,y,ws,rows,rh,z=10.5,first=True):
    tb=s.shapes.add_table(len(rows),len(ws),I(x),I(y),I(sum(ws)),I(rh*len(rows))).table; tb.first_row=False; tb.horz_banding=False
    for c,w in zip(tb.columns,ws): c.width=I(w)
    for i,r in enumerate(rows):
        tb.rows[i].height=I(.36 if i==0 else rh)
        for j,v in enumerate(r):
            c=tb.cell(i,j); c.fill.solid(); c.fill.fore_color.rgb=rgb(T if i==0 else TM if j==0 and first else "FFFFFF" if i%2 else "F2F8F9"); c.vertical_anchor=MSO_ANCHOR.MIDDLE
            c.margin_left=c.margin_right=I(.08); c.margin_top=c.margin_bottom=I(.03)
            isi(c.text_frame,v,z,"FFFFFF" if i==0 else N if j==0 else "222222",i==0 or (j==0 and first),"Inter",C if i==0 else L)

# 9
s=slide("TIGA KABUPATEN, TIGA CERITA AIR","Studi Formatif SBCC, Proyek AIR SETARA. RfP-IDN/XII/2026/915")
for k,(f,n,b,t,cr,ay) in enumerate([("foto/tts-lanskap.jpg","Timor Tengah Selatan","Uab Meto","Saat kemarau, air di rumah dipakai untuk apa dulu? Kapan giliran cuci tangan?","Foto: ErwinFCG, Wikimedia Commons, CC BY-SA 4.0",.5),("foto/belu-kebun.jpg","Belu","Tetun, Bunak, Kemak","Satu kabupaten, beberapa bahasa. Pesan mana yang dipahami semua keluarga?","Foto: Fulgens duan, Wikimedia Commons, CC BY-SA 4.0",.5),("foto/manggarai-wae-rebo.jpg","Manggarai","Bahasa Manggarai","Kebiasaan baik apa yang sudah berjalan? Apa yang membuatnya bertahan?","Foto: Fitri Mayeni, Wikimedia Commons, CC BY-SA 4.0",.6)]):
    x=.67+k*4.06; pic(s,f,x,1.85,3.88,2.55,ay=ay,cap=cr); tx(s,x,4.68,3.88,.35,n,17,N,True,"Montserrat",C); tx(s,x,5.02,3.88,.28,b,11,T,True,al=C); tx(s,x+.15,5.32,3.58,.75,t,12,al=C)
pita(s,"Tugas kami: menemukan jawabannya di lapangan, lalu mengubahnya menjadi pesan yang dijalankan warga.")
# 10
s=slide("MENGAPA ORANG YANG SUDAH TAHU TETAP TIDAK MELAKUKAN","Satu contoh, cuci tangan pakai sabun, dibaca dengan COM-B dan model sosial ekologi.")
pic(s,"foto/cuci-tangan-ember.jpg",.67,1.85,3.7,3.95,ax=.12,cap="Foto: Mayordeeliteman, Nigeria, Wikimedia Commons, CC BY-SA 4.0")
tabel(s,4.6,1.85,[1.75,2.55,2.05,1.72],[["Yang dicari","Pertanyaan di rumah warga","Lapisan","Alat"],["Mampu (capability)","Kapan tangan perlu sabun, kapan cukup air?","Diri sendiri","Survei, FGD"],["Kesempatan (opportunity)","Saat kemarau, adakah air dan sabun di dekat jamban?","Keluarga, kampung, sekolah","Pengamatan, survei"],["Kemauan (motivation)","Apa kata orang bila tidak mencuci tangan sebelum menyuapi anak?","Keluarga, komunitas","FGD, wawancara"],["Aturan dan layanan","Siapa merawat sarana air? Apa isi aturan desa?","Lembaga, kebijakan","Wawancara, kaji dokumen"]],.88,11)
pita(s,"Cara baca yang sama dipakai untuk 5 Pilar STBM, kebersihan menstruasi, dan tata kelola sarana air.")
# 11
s=slide("ALUR KERJA 20 MINGGU","11 Januari sampai 30 Mei 2027. Setiap keluaran mengikuti minggu yang diminta RfP.")
x0,wk=3.3,.4685
for w in range(20): tx(s,x0+w*wk,1.83,wk,.26,str(w+1),10,G,True,al=C)
tx(s,.67,1.83,2.5,.26,"Minggu ke",10,G,True)
for i,(n,a,b,c,l) in enumerate([("Rencana awal",1,1,N,""),("Instrumen dan izin",1,2,N,"Alat siap"),("Lapangan, 3 kabupaten paralel",3,7,T,"1 kabupaten selesai dulu"),("Draf strategi",5,8,B,"Draf 1, 2, final"),("Presentasi di Kupang",9,9,"B77BE0",""),("Strategi dan rencana final",10,10,N,""),("Tulis dan gambar materi",8,13,T,"6 produk induk"),("Uji materi di 9 kelompok",12,16,B,"3 per kabupaten"),("Revisi dan berkas induk",16,20,T,"18 berkas siap cetak")]):
    y=2.15+i*.44
    if i%2==0: kotak(s,.67,y,12.0,.44,"F2F8F9",sh=MSO_SHAPE.RECTANGLE)
    tx(s,.72,y,2.6,.44,n,11.5,N,True,an=MSO_ANCHOR.MIDDLE); kotak(s,x0+(a-1)*wk+.02,y+.07,(b-a+1)*wk-.04,.3,c,r=.08)
    if l: tx(s,x0+(a-1)*wk+(0 if b-a>1 else (b-a+1)*wk+.03),y,max((b-a+1)*wk,1.6),.44,l,10,"FFFFFF" if b-a>1 else G,True,al=C if b-a>1 else L,an=MSO_ANCHOR.MIDDLE)
pita(s,"Draf 1 di minggu 5, draf 2 di minggu 7, draf final di minggu 8, strategi final di minggu 10, KIE final di minggu 20.")
# 12
s=slide("SIAPA YANG KAMI TEMUI","Jumlah yang sama di tiap kabupaten, supaya hasilnya bisa dibaca berdampingan.")
for k,(n,l) in enumerate([("360","rumah tangga disurvei"),("24","diskusi kelompok"),("45","wawancara"),("21","pengamatan sarana"),("12","desa"),("6","sekolah"),("3","Puskesmas")]):
    x=.67+k*1.735; kotak(s,x,1.85,1.59,1.02,N if k<4 else T); tx(s,x,1.9,1.59,.55,n,26,"FFFFFF",True,"Montserrat",C); tx(s,x,2.45,1.59,.36,l,9.5,"FFFFFF",al=C)
tabel(s,.67,3.08,[2.3,4.6,2.9,2.2],[["Tempat","Yang kami temui","Cara","Per kabupaten"],["Desa","Ibu, bapak, lansia, penyandang disabilitas, kader, pengurus air, tokoh adat dan agama","Survei, FGD, wawancara","4 desa, 120 rumah"],["Sekolah","Siswa, guru, pengelola UKS, komite, orang tua","FGD putri dan putra terpisah, pengamatan","1 SD, 1 SMP"],["Puskesmas","Tenaga kesehatan, kader, pengunjung","Wawancara, pengamatan","1 Puskesmas"],["Orang muda 18 sampai 29 tahun","Karang Taruna, OMK, remaja masjid, kader muda","FGD di waktu dan tempat mereka","Perempuan dan laki-laki"]],.62,11)
pita(s,"120 rumah per kabupaten cukup untuk membaca pola tiap kabupaten, dengan selisih sekitar 11 poin persen.",6.32)
# 13
s=slide("SURVEI LANGSUNG DI PONSEL ENUMERATOR","Tangkapan layar formulir survei yang sudah kami susun. Isian di layar adalah contoh.")
for k,(f,c) in enumerate([("f1","Izin dibacakan lebih dulu"),("f2","Air saat kemarau"),("f3","Jawaban spontan"),("f5","Diamati, lalu difoto")]):
    x=.67+k*2.2; ponsel(s,f"layar/{f}.jpg",x,1.82,3.86); tx(s,x-.1,6.02,2.3,.25,c,10.5,G,al=C)
for i,(j,t) in enumerate([("Tanpa sinyal","Data tersimpan di ponsel, dikirim saat ada jaringan."),("29 pertanyaan","Bahasa sehari-hari, bagian yang tidak perlu dilewati sendiri."),("Mata ikut bekerja","Jawaban warga dibandingkan dengan yang terlihat di tempat cuci tangan."),("Milik YPII","Berkas formulir diserahkan, siap dibuka di KoboToolbox.")]): poin(s,i+1,9.55,1.9+i*1.05,3.1,j,t)
pita(s,"Formulir lengkap kami lampirkan: Kuesioner Rumah Tangga, format XLSForm.")
# 14
s=slide("DATA DIPERIKSA SAAT WAWANCARA, SEBELUM TIM PULANG","Kesalahan ketahuan ketika enumerator masih di rumah warga.")
pic(s,"layar/e1.jpg",.67,1.9,4.3,3.75,crop=(0,.128,1,.56),ay=0,cap="Tangkapan layar: umur 15 tahun ditolak formulir")
for i,(j,t) in enumerate([("Di layar","Angka di luar batas ditolak. Pertanyaan wajib harus terisi sebelum dikirim."),("Sore hari","Koordinator kabupaten membaca semua isian hari itu dan menelepon enumerator bila ada yang janggal."),("Kunjungan ulang","Satu dari sepuluh rumah dihubungi lagi dengan beberapa pertanyaan yang sama."),("Setiap Jumat","YPII menerima ringkasan jumlah responden, kendala, dan rencana minggu berikutnya.")]): poin(s,i+1,5.4,1.95+i*.95,7.2,j,t,12)
pita(s,"Enumerator berlatih dua hari dan mencoba formulir di satu desa sebelum pengumpulan data dimulai.")
# 15
s=slide("DISKUSI YANG TERASA SEPERTI OBROLAN","Panduan FGD ibu dan pengasuh balita, 90 menit, dipandu dalam bahasa setempat.")
pic(s,"foto/warga-timor-berdiskusi.jpg",.67,1.85,5.0,3.75,cap="Warga TTS dalam acara adat. Foto: Frieds Koa, Wikimedia Commons, CC BY-SA 4.0")
pic(s,"layar/panduan-1.jpg",5.95,1.85,4.6,3.75,ay=0,ax=0,cap="Halaman panduan FGD yang kami lampirkan")
for i,(j,t) in enumerate([("Kartu gambar","Warga menyusun urutan pemakaian air."),("Batu kecil","Diletakkan pada orang yang paling dipercaya."),("Cerita","Obrolan dimulai dari pagi di rumah.")]): 
    tx(s,10.75,1.9+i*1.25,1.95,.3,j,13,T,True,"Montserrat"); tx(s,10.75,2.2+i*1.25,1.95,.8,t,11)
pita(s,"Fasilitator perempuan untuk kelompok ibu dan remaja putri. Kelompok bapak dan remaja putra dipisah.")
# 16
s=slide("DARI UCAPAN WARGA MENJADI TEMUAN","Setiap kutipan diberi kode, lalu dibaca artinya untuk komunikasi.")
pic(s,"layar/xl-kode.jpg",.67,1.85,12.0,2.12,ay=0,ax=0,crop=(0,0,1,.89),cap="Tangkapan layar lembar pengodean. Kutipan disusun sebagai contoh isian.")
for k,(j,t) in enumerate([("1. Tandai","Dua orang membaca transkrip yang sama secara terpisah, lalu menyamakan kode."),("2. Kelompokkan","Kode dikumpulkan per audiens, per kabupaten, perempuan dan laki-laki."),("3. Cocokkan","Hasil wawancara dibandingkan dengan angka survei dan pengamatan."),("4. Kembalikan","Temuan dibacakan ke wakil warga, supaya mereka bisa meluruskan.")]):
    x=.67+k*3.04; kotak(s,x,4.4,2.88,1.65,"F2F8F9",TM); tx(s,x+.12,4.5,2.64,.35,j,14,T,True,"Montserrat"); tx(s,x+.12,4.87,2.64,1.1,t,11.5)
pita(s,"Hasilnya: daftar pendorong dan penghambat untuk setiap audiens, lengkap dengan sumbernya.")
# 17
s=slide("ANGKA YANG LANGSUNG BISA DIBACA","Bentuk ringkasan yang diterima YPII, per kabupaten dan per perilaku.")
pic(s,"layar/xl-ringkasan.jpg",.67,1.85,8.75,3.51,cap="Tangkapan layar buku kerja analisis. Angka di dalamnya data simulasi, sumber: Sanggabiz.")
for i,(j,t) in enumerate([("Mengaku dan terlihat","Berapa yang mengaku mencuci tangan, berapa rumah yang punya sabun."),("Penghambat utama","Berbeda di tiap kabupaten, jadi pesannya pun berbeda."),("Orang yang didengar","Menentukan siapa yang menyampaikan pesan.")]): poin(s,i+1,9.65,1.95+i*1.2,3.05,j,t,11)
pita(s,"Grafik berubah sendiri saat data masuk. Buku kerjanya diserahkan kepada YPII, lengkap dengan rumusnya.",6.0)
# 18
s=slide("DARI TEMUAN MENJADI STRATEGI","Satu baris untuk satu audiens: apa pesannya, siapa yang bicara, lewat apa, diukur dengan apa.")
tabel(s,.67,1.85,[1.65,2.3,2.35,1.75,2.1,1.85],[["Audiens","Yang ditemukan","Pesan kunci","Yang bicara","Lewat apa","Diukur dari"],["Ibu dan pengasuh balita","Tahu manfaat sabun, tetapi air dijatah saat kemarau","Satu jeriken gantung cukup untuk tangan sekeluarga","Kader Posyandu","Kunjungan rumah, lembar balik","Rumah dengan air dan sabun dekat jamban"],["Bapak","Tempat cuci tangan dianggap urusan ibu","Bapak yang membuat, keluarga yang sehat","Tokoh adat, tokoh agama","Pertemuan desa, pengumuman ibadah","Jeriken gantung yang dibuat"],["Siswa SD","Sering lupa, keran jauh dari kelas","Cuci tangan dulu, baru makan","Guru, pengelola UKS","Kegiatan sebelum istirahat, poster","Siswa yang terlihat mencuci tangan"],["Remaja putri","Malu mengganti pembalut di sekolah","Menstruasi itu sehat, sekolah siap membantu","Guru perempuan, teman sebaya","Lembar saku, sesi khusus putri","Toilet sekolah yang siap dipakai"]],.86,11)
tx(s,.67,5.83,12,.25,"Contoh isian. Isi sebenarnya mengikuti temuan studi.",9.5,"6B7785",al=C)
pita(s,"Dokumen strategi juga memuat jadwal, frekuensi, risiko, dan cara menjaga kebiasaan setelah program selesai.")
# 19
s=slide("CONTOH RANCANGAN: LEMBAR BALIK CUCI TANGAN","Halaman depan untuk warga, halaman belakang untuk kader.")
pic(s,"layar/kie.jpg",.67,1.82,5.92,4.18); pic(s,"layar/kie_kader.jpg",6.75,1.82,5.92,4.18)
tx(s,.67,6.02,12,.24,"Foto: Mayordeeliteman (CC BY-SA 4.0), Emmanuel Sabote (CC0), Serenity (CC BY-SA 3.0), Justmee3001 (CC BY-SA 4.0), Wikimedia Commons, dipotong.",8.5,"6B7785",al=C)
pita(s,"Versi final memakai wajah, baju, dan tempat di NTT, dengan izin tertulis dari orang di dalamnya.")
# 20
s=slide("ENAM PRODUK KIE, TIGA KABUPATEN","18 berkas siap cetak dan siap putar, lengkap dengan berkas induk yang bisa diedit YPII.")
tabel(s,.67,1.85,[2.5,2.55,2.75],[["Produk","Untuk siapa","Dipakai di mana"],["Lembar balik","Kader dan keluarga","Kunjungan rumah, Posyandu"],["Poster cuci tangan","Siswa, pengunjung","Sekolah, Puskesmas"],["Poster stop BABS","Keluarga","Balai desa, rumah ibadah"],["Lembar saku menstruasi","Remaja putri dan putra","Sekolah, UKS"],["Infografis tata kelola air","Pengurus air, warga","Papan desa, rapat warga"],["Pesan suara","Semua, termasuk yang sulit membaca","WhatsApp, radio, pengeras suara"]],.56,11.5)
pic(s,"foto/ilustrasi-keran-jeriken-tanzania.jpg",8.75,1.85,3.92,2.94,cap="Rujukan: materi sekolah di Tanzania. SuSanA, CC BY 2.0")
tx(s,8.75,5.1,3.92,1.0,["Yang kami contoh dari gambar ini:","murid dengan kruk ikut bermain peran, alatnya mudah dibuat, dan pesannya terbaca tanpa tulisan."],11.5,N,al=C)
pita(s,"Biaya cetak tidak termasuk dalam pekerjaan ini. Spesifikasi cetak tetap kami sertakan.")
# 21
s=slide("MATERI DIUJI LANGSUNG KEPADA WARGA","9 kelompok, 3 di setiap kabupaten, sebelum materi disahkan.")
ponsel(s,"layar/u1.jpg",.75,1.82,3.86); tx(s,.5,6.02,2.6,.25,"Formulir uji materi",10.5,G,al=C)
for i,(j,t) in enumerate([("Lihat tanpa penjelasan","Warga menceritakan apa yang mereka lihat. Kata-katanya dicatat apa adanya."),("Sebutkan ajakannya","Materi diterima bila paling sedikit 8 dari 10 orang menyebut ajakannya dengan tepat."),("Cocokkan dengan kampung","Apakah orang, baju, rumah, dan bahasanya terasa dekat?"),("Coba dengan semua","Lansia, orang dengan penglihatan terbatas, dan yang tidak membaca ikut menguji."),("Perbaiki, lalu uji lagi","Bagian yang belum dipahami digambar ulang dan ditunjukkan kembali.")]): poin(s,i+1,3.35,1.88+i*.83,9.2,j,t,12)
pita(s,"YPII menerima daftar perubahan: apa kata warga, apa yang kami ubah, dan alasannya.")
# 22
s=slide("AMAN DAN BISA DIIKUTI SEMUA ORANG","Kesetaraan gender, disabilitas, inklusi sosial, dan perlindungan anak sejak pertemuan pertama.")
pic(s,"layar/panduan-2.jpg",.67,1.85,4.25,3.95,ay=0,ax=0,cap="Lembar persetujuan yang dibacakan kepada warga")
tabel(s,5.2,1.85,[2.35,5.12],[["Untuk siapa","Yang kami lakukan"],["Perempuan","Waktu diskusi mengikuti jam luang mereka. Ada tempat untuk anak kecil."],["Penyandang disabilitas","Tempat tanpa tangga, juru bahasa isyarat bila perlu, transport ditanggung."],["Anak dan remaja","Izin orang tua dan persetujuan anak. Selalu ada dua orang dewasa."],["Topik menstruasi","Kelompok putri dipandu perempuan. Pertanyaan boleh dilewati."],["Data warga","Nama tidak ditulis di laporan. Rekaman dikunci, dihapus setelah laporan diterima."]],.7,11.5)
pita(s,"Semua petugas menandatangani kebijakan safeguarding YPII sebelum turun ke lapangan.")
# 23
s=slide("TIM YANG MENGERJAKAN","Satu tim inti, tiga tim kabupaten yang bekerja bersamaan.")
for k,(j,t,n) in enumerate([("SBCC Specialist","Memimpin studi dan strategi","[ISI TIM: nama, gelar S2, pengalaman]"),("Analis data","Survei, wawancara, ringkasan","[ISI TIM: nama, pengalaman]"),("GEDSI dan perlindungan anak","Etika dan keterlibatan semua orang","[ISI TIM: nama, pengalaman]"),("Tim kreatif","Penulis, desainer, ilustrator","[ISI TIM: 3 nama, tautan portofolio]")]):
    x=.67+k*3.04; kotak(s,x,1.85,2.88,1.75,"FFFFFF",T); tx(s,x+.1,1.93,2.68,.5,j,13,N,True,"Montserrat",C); tx(s,x+.1,2.42,2.68,.3,t,10.5,G,al=C); tx(s,x+.1,2.8,2.68,.7,n,11,al=C)
for k,n in enumerate(["Timor Tengah Selatan","Belu","Manggarai"]):
    x=.67+k*4.06; kotak(s,x,3.85,3.88,2.2,TM); tx(s,x,3.93,3.88,.35,n,15,N,True,"Montserrat",C); tx(s,x+.15,4.32,3.58,1.7,["1 koordinator: [ISI TIM: nama]","1 fasilitator, penutur bahasa setempat","3 enumerator, paling sedikit 2 perempuan"],13.5,al=C)
pita(s,"Tim kabupaten bekerja di kabupatennya sendiri dari minggu 3 sampai 7, jadi tiga lokasi berjalan bersamaan.")
# 24
s=slide("KAMI SUDAH BEKERJA BERSAMA PLAN INDONESIA","TechPath Bojonegoro: pelatihan kerja untuk orang muda, tahap pertama.")
pic(s,"foto/techpath-1.jpg",.67,1.85,5.9,3.95,cap="Peserta dan tim TechPath, Bojonegoro. Dokumentasi Sanggabiz")
pic(s,"foto/techpath-2.jpg",6.75,1.85,2.88,1.88); pic(s,"foto/techpath-3.jpg",6.75,3.92,2.88,1.88,cap="Sesi kelas TechPath. Dokumentasi Sanggabiz")
for i,(j,t) in enumerate([("Paham cara kerja Plan","Laporan, dokumentasi, dan koordinasi lapangan."),("Dekat orang muda","Peserta belajar lewat praktik dan kerja kelompok."),("Materi buatan sendiri","Modul pelatihan disusun tim kami.")]): poin(s,i+1,9.85,1.95+i*1.25,2.85,j,t)
pita(s,"Portofolio KIE dan studi formatif tim inti: [ISI TIM: judul, tahun, tautan]")
# 25
s=slide("YANG MUNGKIN TERJADI DAN CARA KAMI MENGATASINYA","Disiapkan sebelum tim berangkat.")
tabel(s,.67,1.85,[3.3,5.6,3.1],[["Keadaan","Yang kami lakukan","Penanggung jawab"],["Hujan menutup jalan ke desa","Desa cadangan sudah dipilih. Ada dua hari cadangan di tiap kabupaten.","Koordinator kabupaten"],["Perilaku kemarau dikaji saat musim hujan","Kalender musim dipakai di FGD dan survei menanyakan dua musim.","SBCC Specialist"],["Warga enggan membahas menstruasi atau BABS","Bertanya lewat cerita orang ketiga, kelompok kecil, fasilitator sejenis.","GEDSI"],["Jawaban disesuaikan dengan harapan petugas","Dibandingkan dengan pengamatan di rumah dan sekolah.","Analis data"],["Istilah kesehatan sulit diterjemahkan","Penutur setempat menerjemahkan, orang lain menerjemahkan balik.","Koordinator kabupaten"]],.72,11.5)
pita(s,"Risiko baru dilaporkan ke YPII pada hari yang sama bila menyangkut keselamatan warga atau petugas.")
# 26
s=slide("LANGKAH BERIKUTNYA","Yang terjadi setelah proposal ini disetujui.")
for k,(h,j,t) in enumerate([("Hari 1 sampai 3","Pertemuan awal","Menyepakati desa, sekolah, Puskesmas, dan perilaku yang didahulukan."),("Hari 4 sampai 10","Alat diperiksa","YPII memberi masukan pada kuesioner dan panduan yang sudah kami siapkan."),("Minggu 2","Tim berlatih","Latihan dua hari di tiap kabupaten dan percobaan di satu desa."),("Minggu 3","Turun lapangan","Tiga kabupaten mulai bersamaan.")]):
    x=.67+k*3.04; kotak(s,x,1.85,2.88,2.0,"F2F8F9",TM); tx(s,x+.1,1.95,2.68,.28,h,11,T,True,al=C); tx(s,x+.1,2.25,2.68,.35,j,15,N,True,"Montserrat",C); tx(s,x+.15,2.68,2.58,1.1,t,11.5,al=C)
kotak(s,.67,4.1,5.92,1.98,"FFFFFF",T); tx(s,.85,4.18,5.6,.3,"Yang kami perlukan dari YPII",14,N,True,"Montserrat"); tx(s,.85,4.53,5.6,1.5,["•  Surat pengantar ke pemerintah kabupaten dan desa","•  Daftar desa sasaran dan data yang sudah ada","•  Kebijakan safeguarding dan panduan identitas visual","•  Satu orang penghubung di tiap kabupaten"],12)
kotak(s,6.75,4.1,5.92,1.98,"FFFFFF",T); tx(s,6.93,4.18,5.6,.3,"Lampiran yang sudah siap",14,N,True,"Montserrat"); tx(s,6.93,4.53,5.6,1.5,["•  Kuesioner rumah tangga, 29 pertanyaan","•  Panduan FGD dan lembar persetujuan","•  Formulir uji materi KIE","•  Buku kerja analisis dengan data simulasi"],12)
pita(s,"Penawaran biaya kami kirim sebagai berkas terpisah, sesuai permintaan RfP.")
# buang slide rujukan
ids=prs.slides._sldIdLst
for e in list(ids)[:NREF]: prs.part.drop_rel(e.get(qn("r:id"))); ids.remove(e)
prs.save(sys.argv[1]); print(len(prs.slides))
