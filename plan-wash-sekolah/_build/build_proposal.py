# Membuat proposal teknis dan finansial RfP-909. Jalankan dari folder ini: python3 build_proposal.py
import re, subprocess
from pathlib import Path
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH as AL, WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

OUT = Path(__file__).resolve().parent.parent / "proposal"
A = Path(__file__).resolve().parent / "assets"
NAVY, TEAL, TM, INK, MUTED = "0B396D", "15908F", "D7ECEC", "1D1D1F", "5C5F66"
RFP, JUDUL = "RfP-IDN/XII/2026/909", "Pelatihan Inclusive WASH in Schools"
FONT = "Montserrat"
rgb = RGBColor.from_string

# ---------- alat bantu ----------
def shade(c, f):
    e = OxmlElement("w:shd"); e.set(qn("w:val"), "clear"); e.set(qn("w:fill"), f); c._tc.get_or_add_tcPr().append(e)

def runs(p, text, bold=False, color=None, size=None):
    for s in re.split(r"(\[ISI TIM:[^\]]*\]|\*\*[^*]+\*\*)", text):
        if not s: continue
        isi, tb = s.startswith("[ISI TIM"), s.startswith("**")
        r = p.add_run(s[2:-2] if tb else s); r.bold = bold or isi or tb
        if isi: r.font.highlight_color = WD_COLOR_INDEX.YELLOW
        if color and not isi: r.font.color.rgb = rgb(color)
        if size: r.font.size = Pt(size)

def baru(jenis):
    d = Document(); s = d.sections[0]
    s.page_height, s.page_width = Cm(29.7), Cm(21)
    s.left_margin = s.right_margin = Cm(2); s.top_margin = Cm(1.8); s.bottom_margin = Cm(1.6)
    n = d.styles["Normal"]; n.font.name, n.font.size, n.font.color.rgb = FONT, Pt(9.5), rgb(INK)
    n.paragraph_format.space_after, n.paragraph_format.line_spacing = Pt(6), 1.15
    for k, z in (("Heading 1", 15), ("Heading 2", 11.5)):
        h = d.styles[k]; h.font.name, h.font.size, h.font.color.rgb = FONT, Pt(z), rgb(NAVY)
        for a in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"): h.element.rPr.rFonts.attrib.pop(qn(a), None)
        h.paragraph_format.space_before, h.paragraph_format.space_after = Pt(12), Pt(5)
    f = s.footer.paragraphs[0]; f.alignment = AL.CENTER
    runs(f, f"Sanggabiz  |  {jenis}  |  {RFP}  |  0877-7413-4288  |  www.sanggabiz.com  |  partnership@sanggabiz.com", color=MUTED, size=7)
    return d

def P(d, t, **k): p = d.add_paragraph(); runs(p, t, **k); return p
def B(d, items, st="List Bullet"):
    for t in items: p = d.add_paragraph(style=st); runs(p, t); p.paragraph_format.space_after = Pt(2)

def T(d, W, head, rows, strong=(), right=(), size=8.5):
    t = d.add_table(rows=1 + len(rows), cols=len(W)); t.style, t.alignment, t.autofit = "Table Grid", WD_TABLE_ALIGNMENT.CENTER, False
    for g, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), W): g.set(qn("w:w"), str(int(w * 567)))
    for i, row in enumerate([head] + rows):
        tr = t.rows[i]._tr.get_or_add_trPr(); tr.append(OxmlElement("w:cantSplit"))
        if i == 0: tr.append(OxmlElement("w:tblHeader"))
        st = (i - 1) in strong
        for j, v in enumerate(row):
            c = t.cell(i, j); c.width = Cm(W[j])
            if v == "#": shade(c, TEAL); continue
            for m, ln in enumerate(str(v).split("\n")):
                p = c.paragraphs[0] if m == 0 else c.add_paragraph()
                p.paragraph_format.space_after, p.paragraph_format.line_spacing = Pt(1), 1.05
                if j in right: p.alignment = AL.RIGHT
                if len(rows) <= 9 and i < len(rows): p.paragraph_format.keep_with_next = True
                runs(p, ln, bold=(i == 0 or st), color="FFFFFF" if i == 0 else None, size=size)
            if i == 0: shade(c, TEAL)
            elif st or j == 0: shade(c, TM)
    d.add_paragraph().paragraph_format.space_after = Pt(0); return t

def foto(d, items, tinggi=4.6, lebar=17):
    """Deret foto dipotong sama tinggi, keterangan di tengah bawah."""
    from PIL import Image
    items = [(A / f, k) for f, k in items if (A / f).exists()]
    if not items: return
    w = lebar / len(items); t = d.add_table(rows=2, cols=len(items)); t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False
    for g in t._tbl.tblGrid.findall(qn("w:gridCol")): g.set(qn("w:w"), str(int(w * 567)))
    for i, (f, k) in enumerate(items):
        im = Image.open(f).convert("RGB"); iw, ih = im.size; r = (w - .3) / tinggi
        if iw / ih > r: x = int((iw - ih * r) / 2); im = im.crop((x, 0, iw - x, ih))
        else: y = int((ih - iw / r) / 2); im = im.crop((0, y, iw, ih - y))
        q = f.parent / ("crop-" + f.stem + ".jpg"); im.thumbnail((1400, 1400)); im.save(q, quality=88)
        for z in (0, 1): t.cell(z, i).width = Cm(w)
        t.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        p = t.cell(0, i).paragraphs[0]; p.alignment = AL.CENTER; p.paragraph_format.space_after = Pt(2); p.paragraph_format.keep_with_next = True
        p.add_run().add_picture(str(q), width=Cm(w - .3)); q.unlink()
        p = t.cell(1, i).paragraphs[0]; p.alignment = AL.CENTER; runs(p, k, size=7.5, color=MUTED)

def gambar(d, f, w, k):
    p = d.add_paragraph(); p.alignment = AL.CENTER; p.paragraph_format.space_after = Pt(2); p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(A / f), width=Cm(w))
    p = d.add_paragraph(); p.alignment = AL.CENTER; runs(p, k, size=7.5, color=MUTED)

def sampul(d, jenis, pic=None):
    d.add_picture(str(A / "logo_warna.png"), width=Cm(5))
    for _ in range(2): d.add_paragraph()
    P(d, jenis.upper(), bold=True, color=TEAL, size=13)
    P(d, JUDUL, bold=True, color=NAVY, size=25)
    P(d, "Proyek AIR SETARA di Kabupaten Timor Tengah Selatan, Belu, dan Manggarai, Nusa Tenggara Timur", size=12)
    if pic and (A / pic[0]).exists(): foto(d, [pic], tinggi=8.2)
    d.add_paragraph()
    T(d, [4.5, 12.5], ["Keterangan", "Isi"], [
        ["Nomor RfP", RFP], ["Diajukan kepada", "Yayasan Plan International Indonesia (YPII)"], ["Diajukan oleh", "Sanggabiz, Yogyakarta"],
        ["Tanggal", "[ISI TIM: tanggal kirim, paling lambat 5 Januari 2027 pukul 17.00 WIB]"],
        ["Masa berlaku", "45 hari kalender sejak batas akhir pemasukan proposal"]], size=9.5)
    d.add_page_break()

def simpan(d, nama):
    f = OUT / f"{nama}.docx"; d.save(f)
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(OUT), str(f)], check=True, capture_output=True)

SS = "Foto: SuSanA Secretariat, CC BY 2.0"

# ---------- proposal teknis ----------
def teknis():
    d = baru("Proposal Teknis"); H = d.add_heading
    sampul(d, "Proposal Teknis", ("ctps.jpg", f"Tempat cuci tangan sekolah yang memakai air hujan dan dapat dijangkau pengguna kursi roda, Tanzania. {SS}"))

    H("1. Surat pengantar", 1)
    P(d, "Yth. Tim Pengadaan Yayasan Plan International Indonesia,")
    P(d, f"Kami mengajukan proposal {JUDUL} untuk {RFP}. Setelah tiga hari pelatihan, setiap sekolah peserta pulang membawa hasil pemeriksaan sarana airnya sendiri dan satu rencana aksi yang memuat penanggung jawab, waktu, biaya, dan tanda keberhasilan.")
    P(d, "Kami menyiapkan dua tim fasilitator untuk TTS dan Belu yang berjalan pada tanggal yang sama. Ketua tim dan ahli GEDSI kemudian melanjutkan ke Manggarai dengan membawa perbaikan dari dua lokasi pertama. Proposal finansial kami sampaikan dalam berkas terpisah.")
    P(d, "Hormat kami,\n[ISI TIM: nama, jabatan, tanda tangan, nomor WhatsApp]")

    H("2. Yang kami pahami", 1)
    P(d, "AIR SETARA membangun sarana air dan sanitasi di desa, sekolah, dan Puskesmas, mengubah kebiasaan, dan menguatkan tata kelola. Pelatihan ini menyiapkan orang yang akan memakai dan merawat sarana itu di sekolah. TOR menyebut ukuran keberhasilannya dengan jelas: guru dan komite mampu mengenali masalah secara terbuka, memilih perbaikan yang paling penting, dan memastikan fasilitas tetap digunakan serta dirawat.")
    T(d, [5.2, 5.9, 5.9], ["Keadaan yang dihadapi sekolah", "Akibatnya bagi siswa", "Yang dilakukan di pelatihan"], [
        ["Toilet ada, tetapi pintu tidak bisa dikunci atau air tidak mengalir", "Siswa perempuan menahan diri atau pulang. Studi Plan Indonesia dan SMERU (2018) mencatat 79 persen pelajar perempuan tidak pernah mengganti pembalut di sekolah", "Peserta memeriksa toilet dengan lembar cek yang menilai fungsi, bukan hanya keberadaan"],
        ["Undakan, pintu yang belum cukup untuk kursi roda, dan keran tinggi", "Siswa penyandang disabilitas dan kelas rendah bergantung pada orang lain", "Peserta mencoba sendiri jalur ke toilet dengan kursi roda dan penutup mata"],
        ["Air cukup saat hujan, habis saat kemarau", "Kebersihan terhenti berbulan-bulan", "Peserta membuat kalender air sekolah selama 12 bulan"],
        ["Sarana rusak tanpa penanggung jawab dan biaya", "Sarana baru kembali tidak terpakai", "Peserta menyusun jadwal rawat dan memasukkannya ke anggaran sekolah"]])
    P(d, "**Tiga hal soal waktu yang sudah kami perhitungkan.** Februari adalah musim hujan di NTT, sehingga air di sekolah tampak cukup. Karena itu pemeriksaan selalu disertai pertanyaan tentang bulan kering. Perjalanan darat juga perlu waktu cadangan. Selain itu, 15 sampai 25 Februari 2027 bertepatan dengan masa Prapaskah dan perkiraan bulan Ramadan. Kami menyesuaikan jeda dan ibadah peserta bersama YPII.")

    H("3. Cara kami bekerja", 1)
    P(d, "Setiap modul mengikuti urutan yang sama: peserta melihat keadaan nyata, mencoba alatnya, lalu memakainya untuk sekolah sendiri. Penjelasan fasilitator dibuat singkat. Sebagian besar waktu dipakai untuk memeriksa, berdiskusi, dan menulis rencana.")
    T(d, [3.3, 8.7, 5], ["Tahap", "Yang kami kerjakan", "Hasil untuk YPII"], [
        ["1. Menyepakati", "Konsultasi awal dengan tim AIR SETARA. Membaca data sekolah sasaran, menanyakan kebutuhan akses peserta, dan menyepakati lokasi praktik", "D1. Catatan awal: metodologi, jadwal, pembagian fasilitator, kebutuhan logistik"],
        ["2. Menyiapkan", "Menyusun 7 modul, presentasi, studi kasus NTT, lembar cek, kuis awal dan akhir, serta lembar rencana aksi. YPII meninjau sebelum dicetak", "D2. Paket bahan pelatihan"],
        ["3. Melatih", "Tiga hari di setiap kabupaten, dengan praktik memeriksa sekolah pada hari kedua. Tim bertemu setiap sore untuk memperbaiki hari berikutnya", "D3. Pelatihan di tiga lokasi dan dokumentasinya"],
        ["4. Mengumpulkan", "Memeriksa kelengkapan rencana aksi setiap sekolah dan membandingkan kuis awal dengan kuis akhir", "D4. Rencana aksi sekolah dan hasil kuis"],
        ["5. Melaporkan", "Laporan per lokasi, lalu gabungan tiga kabupaten dengan masalah yang paling sering muncul dan saran tindak lanjut", "D5. Laporan akhir"]])

    H("4. Agenda tiga hari", 1)
    P(d, "Jam ditulis dalam WITA. Susunan ini sama di tiga kabupaten, sedangkan contoh kasusnya disesuaikan.")
    T(d, [2.6, 4.8, 4.8, 4.8], ["Waktu", "Hari 1: Mengenali", "Hari 2: Memeriksa", "Hari 3: Merencanakan"], [
        ["08.00 - 08.30", "Pembukaan, kesepakatan kelas, kuis awal", "Ulasan hari pertama oleh peserta", "Temuan sekolah ditempel di dinding"],
        ["08.30 - 10.15", "Modul 1. WASH di sekolah dan standarnya", "Modul 4. Kebersihan menstruasi", "Modul 7. Membaca nilai dan memilih prioritas"],
        ["10.15 - 10.30", "Rehat", "Rehat", "Rehat"],
        ["10.30 - 12.15", "Modul 2. Siapa yang tertinggal (GEDSI)", "Modul 5. Air dan iklim", "Modul 6. Pengelolaan, perawatan, dan biaya"],
        ["12.15 - 13.15", "Makan siang dan ibadah", "Makan siang dan ibadah", "Makan siang dan ibadah"],
        ["13.15 - 15.00", "Modul 2 lanjutan. Mencoba jalur ke toilet", "Modul 7. Praktik memeriksa sekolah", "Modul 7. Menulis rencana aksi sekolah"],
        ["15.00 - 15.15", "Rehat", "Rehat di lokasi", "Rehat"],
        ["15.15 - 16.30", "Modul 3. Sarana yang bisa dipakai semua anak", "Praktik lanjutan dan mengisi nilai", "Pameran rencana, masukan dinas dan Puskesmas"],
        ["16.30 - 17.00", "Rangkuman dan umpan balik", "Rangkuman dan umpan balik", "Kuis akhir, kesepakatan peran, penutupan"]], size=8)
    P(d, "**Pembagian kelompok.** Satu kelompok terdiri atas kepala sekolah atau guru, komite, petugas Puskesmas, dan remaja dari wilayah yang sama. Bappeda, Dinas Pendidikan, dan Dinas Kesehatan bergabung sebagai pemberi masukan pada pameran hari ketiga, sehingga rencana sekolah langsung didengar pihak yang bisa membantunya.")

    H("5. Silabus", 1)
    P(d, "Tujuh modul berikut memuat seluruh topik minimum pada RfP dan TOR.")
    W, HD = [3, 4.2, 5.6, 4.2], ["Modul", "Yang dipelajari", "Kegiatan peserta", "Alat, media, dan hasil"]
    T(d, W, HD, [
        ["**Modul 1**\nKonsep, standar, dan indikator WASH in Schools\nHari 1, 1 jam 45 menit",
         "Air minum, sanitasi, cuci tangan, dan kebersihan menstruasi di sekolah\nHubungannya dengan kesehatan, belajar, dan perlindungan anak\nStandar dan indikator nasional",
         "Peserta mengurutkan foto sarana sekolah dari yang belum layak sampai layak, lalu menjelaskan alasannya. Fasilitator mencocokkan urutan itu dengan indikator. Setiap sekolah menandai posisinya sendiri.",
         "**Alat:** foto cetak, stiker warna\n**Media:** presentasi, ringkasan standar\n**Hasil:** posisi awal setiap sekolah"],
        ["**Modul 2**\nGEDSI, universal design, dan partisipasi anak\nHari 1, 3 jam 30 menit",
         "Siapa yang sulit memakai sarana dan mengapa\nUniversal design dan penyesuaian yang layak\nCara mendengar anak dengan aman",
         "Peserta berjalan ke toilet hotel dengan kursi roda, penutup mata, atau sambil mendampingi anak usia dini. Mereka mencatat setiap titik berhenti. Narasumber penyandang disabilitas menanggapi catatan itu dari pengalamannya.",
         "**Alat:** kursi roda, penutup mata, meteran\n**Media:** kartu cerita siswa\n**Hasil:** daftar hambatan dan usul perbaikannya"],
        ["**Modul 3**\nFasilitas air, sanitasi, dan higiene yang inklusif\nHari 1, 1 jam 15 menit",
         "Jalur landai, lebar pintu, pegangan, dan ruang gerak\nKeamanan, privasi, cahaya, dan udara\nTempat cuci tangan dan air minum untuk semua tinggi badan",
         "Peserta menandai ukuran toilet dengan lakban di lantai, lalu mencoba berputar dengan kursi roda di dalamnya. Setelah itu mereka memperbaiki denah toilet sekolah yang kurang aman.",
         "**Alat:** lakban, meteran, kursi roda\n**Media:** foto fasilitas, denah\n**Hasil:** denah toilet yang sudah diperbaiki"]], size=8)
    foto(d, [("toilet.jpg", f"Toilet sekolah dengan jalur landai, pintu lebih lebar, dudukan, dan pegangan, Tanzania. {SS}"), ("ramp.jpg", f"Jalur landai berpegangan dengan bidang datar di depan pintu, Tanzania. {SS}")], tinggi=5.6)
    P(d, "Foto seperti ini dipakai di Modul 1 dan 3. Peserta mencari bagian yang sudah baik dan yang masih bisa ditingkatkan, lalu membandingkannya dengan sekolah masing-masing.")
    T(d, W, HD, [
        ["**Modul 4**\nKebersihan menstruasi (MHM)\nHari 2, 1 jam 45 menit",
         "Menstruasi sebagai hal yang wajar\nKebutuhan siswa perempuan di sekolah\nPrivasi, air, sabun, tempat sampah tertutup\nMengurangi stigma",
         "Kelompok memilah kartu mitos dan fakta. Peserta laki-laki dan perempuan bersama-sama berlatih menjawab pertanyaan siswa. Setiap sekolah menyusun isi kotak darurat di UKS.",
         "**Alat:** kartu mitos dan fakta, contoh pembalut, kotak\n**Media:** cerita siswa\n**Hasil:** daftar isi kotak darurat dan guru penanggung jawab"],
        ["**Modul 5**\nClimate-Resilient WASH\nHari 2, 1 jam 45 menit",
         "Kekeringan, banjir, longsor, dan angin terhadap sarana\nHemat air, menjaga sumber, menampung hujan\nKesiapan saat air terputus",
         "Peserta mengisi kalender air 12 bulan dari ingatan warga sekolah. Mereka menghitung kebutuhan air per hari, membandingkannya dengan isi tandon, lalu menulis langkah bila air terputus tiga hari.",
         "**Alat:** kertas plano, stiker, kalkulator\n**Media:** peta risiko kabupaten\n**Hasil:** kalender air dan langkah darurat"],
        ["**Modul 6**\nTata kelola, O&M, dan pembiayaan\nHari 3, 1 jam 45 menit",
         "Peran pemda, sekolah, komite, siswa, dan warga\nJadwal operasi dan pemeliharaan\nSumber biaya dan pemantauan",
         "Setiap kelompok membagi tugas dengan kartu peran sampai tidak ada tugas tanpa pemilik. Mereka menghitung biaya sabun, kunci, keran, dan pengurasan selama satu tahun.",
         "**Alat:** kartu peran, daftar harga setempat\n**Media:** contoh jadwal rawat\n**Hasil:** jadwal rawat dan biaya satu tahun"],
        ["**Modul 7**\nAsesmen dan rencana aksi\nHari 2 dan 3, sekitar 6 jam",
         "Cara memeriksa bersama siswa\nMembaca nilai per aspek\nMemilih prioritas\nMenulis rencana yang bisa dijalankan",
         "Kelompok mengunjungi sekolah, membagi peran sebagai pemeriksa, pewawancara, dan pencatat, lalu mengisi lembar cek. Esoknya mereka menilai sekolah sendiri dan menulis rencana aksi. Kelompok lain memberi masukan saat pameran.",
         "**Alat:** lembar cek, meteran, papan jalan\n**Media:** lembar rencana aksi\n**Hasil:** satu rencana aksi per sekolah"]], size=8)
    foto(d, [("group.jpg", f"Cuci tangan bersama di sekolah, Manolo Fortich, Filipina. {SS}"), ("girls.jpg", f"Cuci tangan di toilet siswa perempuan, Shëngjin, Albania. {SS}")], tinggi=5.2)

    H("6. Contoh alat yang dibawa pulang", 1).paragraph_format.page_break_before = True
    P(d, "Alat Cek WASH Sekolah membantu sekolah berpindah dari temuan ke tindakan. Lembar cek dicetak untuk dipakai di lapangan. Versi Excel menghitung nilai dan menyusun rekap secara otomatis. Gambar di bawah adalah tampilan alat dengan satu kasus latihan buatan fasilitator.")
    gambar(d, "alat-cek.png", 11.6, "Lembar cek: 28 butir dalam 7 aspek, dinilai 0, 1, atau 2")
    gambar(d, "alat-rekap.png", 11.6, "Rekap: aspek dengan capaian terendah dibahas lebih dulu")
    gambar(d, "alat-aksi.png", 16.8, "Rencana aksi: tindakan, penanggung jawab, waktu, biaya, sumber dana, dan tanda berhasil")
    P(d, "Pada kasus ini toilet sekolah mendapat 75 persen, tetapi akses disabilitas hanya 13 persen. Sekolah mendahulukan perbaikan yang bisa selesai dalam dua minggu, seperti kunci pintu dan tempat sampah tertutup, lalu menjadwalkan jalur landai. Bila YPII sudah memiliki instrumen AIR SETARA, kami menyesuaikan alat ini agar datanya bisa digabung.")

    H("7. Inklusi dan perlindungan peserta", 1)
    B(d, ["Formulir pendaftaran menanyakan kebutuhan akses, makanan, dan ibadah. Kami menyiapkan huruf besar, pendamping, atau juru bahasa isyarat sesuai jawaban peserta.",
          "Penyandang disabilitas hadir sebagai narasumber di setiap kabupaten. Kami menghubungi organisasi penyandang disabilitas setempat melalui YPII.",
          "Setiap kelompok bergiliran memilih juru bicara, sehingga perempuan dan remaja mendapat giliran yang sama.",
          "Peserta di bawah 18 tahun hadir dengan izin orang tua dan pendamping. Fasilitator tidak pernah berdua saja dengan anak.",
          "Siswa diajak bicara tentang sarana, tidak diminta menceritakan pengalaman pribadi. Foto diambil setelah ada persetujuan tertulis.",
          "Seluruh tim menandatangani kebijakan safeguarding YPII sebelum berangkat. Laporan atau kekhawatiran diteruskan ke jalur resmi YPII pada hari yang sama."])

    H("8. Tim dan kesiapan tiga lokasi", 1)
    T(d, [4, 6.2, 6.8], ["Peran", "Tugas", "Personel"], [
        ["Ketua tim, ahli WASH in Schools", "Mutu seluruh pelatihan, Modul 1, 3, dan 7, laporan akhir", "[ISI TIM: nama, pendidikan, tahun pengalaman, CV terlampir]"],
        ["Ahli GEDSI dan MHM", "Modul 2 dan 4, safeguarding, akses peserta", "[ISI TIM: nama, pendidikan, tahun pengalaman, CV terlampir]"],
        ["Ahli sanitasi dan ketahanan iklim", "Memimpin tim Belu, Modul 1, 3, 5, dan 7", "[ISI TIM: nama, pendidikan, tahun pengalaman, CV terlampir]"],
        ["Ahli pendidikan dan tata kelola", "Modul 2, 4, dan 6 di Belu", "[ISI TIM: nama, pendidikan, tahun pengalaman, CV terlampir]"],
        ["Fasilitator setempat, 3 orang", "Mendampingi kelompok, bahasa setempat, dokumentasi", "[ISI TIM: satu nama per kabupaten]"],
        ["Koordinator program", "Jadwal, bahan, data kuis, komunikasi dengan YPII", "[ISI TIM: nama dari Sanggabiz]"]])
    T(d, [4.1, 4.3, 4.3, 4.3], ["Kesiapan", "TTS (Soe)", "Belu (Atambua)", "Manggarai"], [
        ["Tanggal pelatihan", "15 - 17 Februari 2027", "15 - 17 Februari 2027", "23 - 25 Februari 2027"],
        ["Fasilitator utama", "Ketua tim dan ahli GEDSI", "Ahli sanitasi dan ahli tata kelola", "Ketua tim dan ahli GEDSI"],
        ["Pendamping", "1 fasilitator setempat", "1 fasilitator setempat", "1 fasilitator setempat"],
        ["Tiba di lokasi", "14 Februari", "13 Februari", "21 Februari"],
        ["Pengganti bila berhalangan", "[ISI TIM: nama]", "[ISI TIM: nama]", "Salah satu ahli dari tim Belu"]])
    P(d, "Setiap tim menguasai ketujuh modul. Modul 5 dan 6 di TTS dan Manggarai dibawakan ketua tim dengan bahan yang disiapkan ahli terkait.")

    H("9. Jadwal kerja", 1)
    P(d, "Jadwal dimulai setelah kontrak ditandatangani dan mengikuti tanggal tentatif YPII.")
    K = ["25 Jan", "1 Feb", "8 Feb", "15 Feb", "22 Feb", "1 Mar", "15 Mar"]
    G = lambda *on: ["#" if i in on else "" for i in range(7)]
    T(d, [6.5] + [1.5] * 7, ["Kegiatan, minggu mulai"] + K, [
        ["Konsultasi awal dan D1"] + G(0), ["Penyusunan bahan, tinjauan YPII, D2"] + G(0, 1, 2), ["Cetak bahan dan persiapan lokasi"] + G(2),
        ["Pelatihan TTS dan Belu"] + G(3), ["Perbaikan bahan dari dua lokasi"] + G(3), ["Pelatihan Manggarai"] + G(4),
        ["Rekap rencana aksi dan kuis, D4"] + G(4, 5), ["Draf laporan akhir"] + G(5), ["Laporan akhir setelah masukan YPII, D5"] + G(6)], size=8)

    H("10. Cara mengetahui pelatihan berhasil", 1)
    T(d, [3.6, 6.7, 6.7], ["Kapan", "Yang kami lihat", "Tanda berhasil"], [
        ["Awal dan akhir", "Kuis yang sama dikerjakan dua kali, hasil dipilah menurut peran dan jenis kelamin", "Nilai rata-rata naik di setiap lokasi. Topik yang belum naik dicatat di laporan"],
        ["Setiap sore", "Umpan balik tertulis singkat dan catatan fasilitator", "Perbaikan sudah dipakai keesokan harinya"],
        ["Hari kedua", "Lembar cek dari dua kelompok di sekolah yang sama", "Nilainya berdekatan. Perbedaannya dibahas sampai sepakat"],
        ["Hari ketiga", "Kelengkapan rencana aksi", "Setiap rencana punya penanggung jawab, waktu, biaya, dan tanda berhasil"],
        ["Setelah pelatihan", "Rekap prioritas semua sekolah", "YPII memiliki daftar tindak lanjut per kabupaten"]])

    H("11. Risiko dan cara menanganinya", 1)
    T(d, [6, 11], ["Yang mungkin terjadi", "Yang kami siapkan"], [
        ["Hujan, longsor, atau penerbangan ditunda", "Tim tiba satu sampai dua hari sebelumnya. Bahan cetak dikirim lebih awal dan salinan digital dibawa setiap fasilitator"],
        ["Fasilitator berhalangan pada tanggal TTS dan Belu", "Fasilitator pengganti ditetapkan sejak catatan awal. Semua fasilitator mengikuti gladi bersama"],
        ["Sekolah praktik tidak bisa dikunjungi", "Praktik memakai sarana di tempat pelatihan dan foto sekolah milik peserta"],
        ["Peserta datang dari instansi dengan latar yang jauh berbeda", "Kelompok campuran, kartu peran, dan bahasa sehari-hari. Fasilitator setempat membantu bahasa daerah"],
        ["Topik menstruasi terasa canggung", "Dimulai dengan kartu mitos dan fakta. Ahli GEDSI memandu, dan peserta boleh bertanya lewat kertas"],
        ["Tanggal atau tempat berubah", "Perubahan disepakati tertulis. Susunan tiga hari tetap dipakai"]])

    H("12. Pengalaman Sanggabiz", 1)
    P(d, "Sanggabiz berkantor di Sleman, Yogyakarta. Kami mengelola pelatihan dari penyusunan modul sampai pelaporan, dan melibatkan perempuan serta penyandang disabilitas dalam layanan kami. Pengalaman berikut menunjukkan kemampuan kami merancang modul, memfasilitasi pelatihan, dan mengelola banyak kelas. Keahlian teknis WASH dibawa oleh para ahli pada bagian 8.")
    T(d, [5.4, 6.6, 5], ["Program", "Yang dikerjakan", "Waktu dan peserta"], [
        ["TechPath Bojonegoro, Plan Indonesia", "Pelatihan pemasaran digital, konten, dan kesiapan kerja untuk kaum muda, dari awal sampai akhir", "Desember 2025 - Maret 2026, 69 peserta"],
        ["Kelas LingoTalk", "Pengelolaan lebih dari 350 kelas untuk 28 lebih lembaga pemerintah dan nonpemerintah", "Sejak Juli 2023, lebih dari 1.000 peserta"],
        ["Program Prakerja", "Pelatihan layanan pelanggan, akuntansi UMKM, dan kewirausahaan", "2023 dan 2024, sekitar 4.000 peserta"],
        ["Otoritas Jasa Keuangan Yogyakarta", "Pelatihan dengan simulasi dan studi kasus", "April 2025, 50 peserta"]])
    foto(d, [("techpath-1.jpg", "Diskusi kelas TechPath Bojonegoro. Foto: Sanggabiz"), ("techpath-2.jpg", "Latihan bersama peserta TechPath Bojonegoro. Foto: Sanggabiz")], tinggi=5.4)
    P(d, "Referensi klien: [ISI TIM: nama dan kontak yang sudah memberi izin]")

    H("13. Kesesuaian dengan RfP", 1)
    T(d, [10.5, 6.5], ["Yang diminta", "Lokasi di proposal"], [
        ["Pemahaman TOR, pendekatan, dan metodologi", "Bagian 2, 3, dan 6"], ["Agenda, jadwal, dan materi minimum tujuh modul", "Bagian 4, 5, dan 9"],
        ["Strategi inklusi dan manajemen risiko", "Bagian 7 dan 11"], ["Komposisi tim, pembagian peran, ketersediaan di tiap lokasi", "Bagian 8, CV di lampiran"],
        ["Portofolio dan referensi klien", "Bagian 12"], ["Profil dan legalitas", "Bagian 12 dan lampiran"], ["Penawaran biaya", "Berkas terpisah"]])
    P(d, "**Lampiran:** [ISI TIM: CV personel kunci, akta pendirian, NIB, NPWP, surat PKP bila ada, profil perusahaan]")
    H("Sumber", 2)
    B(d, ["RfP-IDN/XII/2026/909 dan TOR lampirannya, YPII, 23 Desember 2026.",
          "Angka 79 persen: studi Plan Indonesia dan SMERU Research Institute 2018, dikutip dalam siaran pers Plan Indonesia tentang Buku Panduan STBM di Sekolah/Madrasah, 13 September 2022.",
          "Foto fasilitas: SuSanA Secretariat melalui Wikimedia Commons, lisensi CC BY 2.0, dipotong menyesuaikan halaman. Foto-foto itu contoh dari negara lain dan tidak menggambarkan sekolah sasaran AIR SETARA."])
    simpan(d, "v1 Proposal Teknis WASH in Schools - Sanggabiz")

# ---------- anggaran ----------
ANG = [
 ("A. Honorarium", [
  ("Ketua tim, ahli WASH in Schools", 18, "orang-hari", 2000000), ("Ahli GEDSI dan MHM", 14, "orang-hari", 1500000),
  ("Ahli sanitasi dan ketahanan iklim", 10, "orang-hari", 1500000), ("Ahli pendidikan dan tata kelola", 8, "orang-hari", 1500000),
  ("Fasilitator setempat, 3 orang x 5 hari", 15, "orang-hari", 600000), ("Koordinator program", 15, "orang-hari", 600000)]),
 ("B. Persiapan materi", [
  ("Penyusunan 7 modul, presentasi, dan instrumen", 1, "paket", 6000000), ("Cetak modul dan alat kerja peserta, 3 x 40 orang", 120, "set", 75000),
  ("Bahan praktik: sewa kursi roda, penutup mata, meteran, kartu, plano", 3, "lokasi", 1000000)]),
 ("C. Perjalanan", [
  ("Pesawat Jawa - Kupang, sekali jalan", 3, "tiket", 2500000), ("Pesawat Kupang - Labuan Bajo, sekali jalan", 3, "tiket", 1500000),
  ("Pesawat Labuan Bajo - Jawa, sekali jalan", 1, "tiket", 2500000), ("Transport dari dan ke bandara", 4, "orang", 300000)]),
 ("D. Akomodasi dan uang harian", [
  ("Penginapan tim: Soe 8, Atambua 10, Manggarai 10, Kupang 3", 31, "kamar-malam", 500000), ("Uang harian tim ahli", 37, "orang-hari", 200000)]),
 ("E. Transport lokal", [
  ("Mobil, pengemudi, dan bahan bakar: 5, 6, dan 6 hari", 17, "hari", 800000), ("Transport fasilitator setempat", 3, "orang", 500000)]),
 ("F. Biaya lain", [
  ("Narasumber penyandang disabilitas", 3, "orang", 500000), ("Dukungan akses peserta", 3, "lokasi", 1000000),
  ("Asuransi perjalanan", 4, "orang", 250000), ("Komunikasi, pengiriman bahan, administrasi", 1, "paket", 1500000)]),
]
rp = lambda n: f"{n:,.0f}".replace(",", ".")

def finansial():
    d = baru("Proposal Finansial"); H = d.add_heading
    sampul(d, "Proposal Finansial")
    rows, strong, sub, langsung = [], [], [], 0
    for g, it in ANG:
        s = sum(v * h for _, v, _, h in it); langsung += s; sub.append((g, s))
        strong.append(len(rows)); rows.append([g, "", "", "", rp(s)])
        rows += [[u, rp(v), sat, rp(h), rp(v * h)] for u, v, sat, h in it]
    fee = round(langsung * .10); ppn = round((langsung + fee) * .11); total = langsung + fee + ppn
    for a, b in (("Biaya langsung", langsung), ("Fee 10 persen", fee), ("PPN, tarif efektif 11 persen", ppn), ("TOTAL PENAWARAN", total)):
        strong.append(len(rows)); rows.append([a, "", "", "", rp(b)])
    H("1. Ringkasan", 1)
    P(d, f"Total penawaran untuk pelatihan tiga hari di tiga kabupaten adalah **Rp {rp(total)}**, sudah termasuk fee dan pajak.")
    T(d, [11, 6], ["Kelompok biaya", "Jumlah (Rp)"], [[g, rp(s)] for g, s in sub] + [["Fee 10 persen", rp(fee)], ["PPN, tarif efektif 11 persen", rp(ppn)], ["TOTAL PENAWARAN", rp(total)]], strong=(8,), right=(1,), size=9.5)
    H("2. Rincian hari kerja", 1)
    T(d, [6, 2.2, 2.2, 2.2, 2.2, 2.2], ["Personel", "Persiapan", "TTS atau Belu", "Manggarai", "Laporan", "Jumlah"], [
        ["Ketua tim", "6", "4", "4", "4", "18"], ["Ahli GEDSI dan MHM", "4", "4", "4", "2", "14"], ["Ahli sanitasi dan iklim", "4", "4", "", "2", "10"],
        ["Ahli pendidikan dan tata kelola", "3", "4", "", "1", "8"], ["Fasilitator setempat, 3 orang", "3", "8", "4", "", "15"], ["Koordinator program", "7", "3", "2", "3", "15"]], right=(1, 2, 3, 4, 5))
    P(d, "Hari di lokasi terdiri atas satu hari persiapan dan tiga hari pelatihan. Hari perjalanan tidak dikenai honorarium.")
    H("3. Rincian biaya", 1)
    T(d, [8, 1.7, 2.5, 2.3, 2.7], ["Uraian", "Volume", "Satuan", "Harga satuan (Rp)", "Jumlah (Rp)"], rows, strong=strong, right=(1, 3, 4), size=8)
    H("4. Asumsi", 1)
    B(d, ["Peserta sekitar 40 orang per kabupaten. Penambahan peserta hanya menambah biaya cetak Rp 75.000 per orang sebelum fee dan pajak.",
          "Pelatihan TTS dan Belu berlangsung bersamaan pada 15 sampai 17 Februari 2027, Manggarai pada 23 sampai 25 Februari 2027.",
          "Dua ahli berangkat dari Jawa dan dua ahli dari Kupang.", "Bahan ditinjau YPII satu kali sebelum dicetak dan laporan akhir satu kali sebelum diselesaikan."], "List Number")
    H("5. Tidak termasuk", 1)
    B(d, ["Tempat pelatihan, konsumsi, serta perlengkapan ruang.", "Transport, penginapan, dan uang harian peserta, termasuk kendaraan peserta ke sekolah praktik.",
          "Biaya pelaksanaan rencana aksi di sekolah.", "Biaya akibat perubahan tanggal setelah tiket dibeli, bila perubahan berasal dari luar tim kami."])
    P(d, "Penawaran berlaku 45 hari kalender sejak batas akhir pemasukan proposal. Pengaturan pembayaran mengikuti perjanjian dengan YPII. Bila YPII menanggung sebagian pos di atas, pos itu kami keluarkan dari penawaran.")
    P(d, "Hormat kami,\n[ISI TIM: nama, jabatan, tanda tangan]")
    simpan(d, "v1 Proposal Finansial WASH in Schools - Sanggabiz")
    print("langsung", rp(langsung), "fee", rp(fee), "ppn", rp(ppn), "total", rp(total)); print([(g, rp(s)) for g, s in sub])

if __name__ == "__main__":
    teknis(); finansial()
