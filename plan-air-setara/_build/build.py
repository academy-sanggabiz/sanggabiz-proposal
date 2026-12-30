# Membuat proposal teknis dan finansial RfP-915. Jalankan dari folder ini: python3 build.py
import re, subprocess
from pathlib import Path
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

OUT = Path(__file__).resolve().parent.parent / "proposal"
NAVY, INK, MUTED = "0B396D", "1D1D1F", "5C5F66"
RFP = "RfP-IDN/XII/2026/915"
JUDUL = "Studi Formatif Komunikasi Perubahan Perilaku Sosial (SBCC)"
rgb = lambda h: RGBColor.from_string(h)


def shade(cell, fill):
    el = OxmlElement("w:shd")
    el.set(qn("w:val"), "clear"); el.set(qn("w:fill"), fill)
    cell._tc.get_or_add_tcPr().append(el)


def runs(par, text, bold=False, color=None, size=None):
    for part in re.split(r"(\[ISI TIM:[^\]]*\]|\*\*[^*]+\*\*)", text):
        if not part:
            continue
        isi, tebal = part.startswith("[ISI TIM"), part.startswith("**")
        r = par.add_run(part[2:-2] if tebal else part)
        r.bold = bold or isi or tebal
        if isi:
            r.font.highlight_color = WD_COLOR_INDEX.YELLOW
        if color:
            r.font.color.rgb = rgb(color)
        if size:
            r.font.size = Pt(size)


def doc_baru(jenis):
    d = Document()
    s = d.sections[0]
    s.page_height, s.page_width = Cm(29.7), Cm(21)
    s.left_margin = s.right_margin = Cm(2); s.top_margin = s.bottom_margin = Cm(1.8)
    st = d.styles["Normal"]
    st.font.name, st.font.size, st.font.color.rgb = "Montserrat", Pt(9.5), rgb(INK)
    st.paragraph_format.space_after, st.paragraph_format.line_spacing = Pt(6), 1.15
    for n, sz in (("Heading 1", 15), ("Heading 2", 11.5)):
        h = d.styles[n]
        h.font.name, h.font.size, h.font.color.rgb = "Montserrat", Pt(sz), rgb(NAVY)
        for a in ("w:asciiTheme", "w:hAnsiTheme", "w:cstheme", "w:eastAsiaTheme"):
            h.element.rPr.rFonts.attrib.pop(qn(a), None)
        h.paragraph_format.space_before, h.paragraph_format.space_after = Pt(12), Pt(6)
    f = s.footer.paragraphs[0]
    f.alignment = WD_ALIGN_PARAGRAPH.CENTER
    runs(f, f"Sanggabiz  |  {jenis}  |  {RFP}  |  0877-7413-4288  |  www.sanggabiz.com  |  partnership@sanggabiz.com", color=MUTED, size=7)
    return d


def P(d, text, **kw):
    p = d.add_paragraph(); runs(p, text, **kw); return p


def B(d, items, style="List Bullet"):
    for t in items:
        p = d.add_paragraph(style=style); runs(p, t); p.paragraph_format.space_after = Pt(2)


def H(d, text, level=1):
    return d.add_heading(text, level)


def T(d, widths, header, rows, strong=(), right=(), size=8.5):
    t = d.add_table(rows=1 + len(rows), cols=len(widths))
    t.style, t.alignment, t.autofit = "Table Grid", WD_TABLE_ALIGNMENT.CENTER, False
    for g, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), widths):
        g.set(qn("w:w"), str(int(w * 567)))
    for i, row in enumerate([header] + rows):
        tr = t.rows[i]._tr.get_or_add_trPr()
        tr.append(OxmlElement("w:cantSplit"))
        if i == 0:
            tr.append(OxmlElement("w:tblHeader"))
        for j, val in enumerate(row):
            c = t.cell(i, j); c.width = Cm(widths[j])
            p = c.paragraphs[0]; p.paragraph_format.space_after = Pt(0); p.paragraph_format.line_spacing = 1.05
            if j in right:
                p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            fill = NAVY if i == 0 else ("EEF3F9" if (i - 1) in strong else None)
            if val == "■":
                shade(c, "0E7C86"); continue
            runs(p, str(val), bold=(i == 0 or (i - 1) in strong), color="FFFFFF" if i == 0 else None, size=size)
            if fill:
                shade(c, fill)
    d.add_paragraph().paragraph_format.space_after = Pt(0)
    return t


def sampul(d, jenis):
    d.add_picture("logo_warna.png", width=Cm(5.5))
    for _ in range(5):
        d.add_paragraph()
    P(d, jenis.upper(), bold=True, color="0E7C86", size=13)
    P(d, JUDUL, bold=True, color=NAVY, size=24)
    P(d, "Proyek AIR SETARA: air, sanitasi, dan higiene di Kabupaten Timor Tengah Selatan, Belu, dan Manggarai, Nusa Tenggara Timur", size=12)
    for _ in range(4):
        d.add_paragraph()
    T(d, [4.5, 12.5], ["Keterangan", "Isi"], [
        ["Nomor RfP", RFP],
        ["Diajukan kepada", "Yayasan Plan International Indonesia"],
        ["Diajukan oleh", "Sanggabiz, Yogyakarta"],
        ["Tanggal", "[ISI TIM: tanggal kirim, paling lambat 5 Januari 2027]"],
        ["Masa berlaku", "45 hari kalender sejak batas akhir pemasukan proposal"],
    ], size=10)
    d.add_page_break()


def teknis():
    d = doc_baru("Proposal Teknis")
    sampul(d, "Proposal Teknis")

    H(d, "1. Surat pengantar")
    P(d, "Yth. Tim Pengadaan Yayasan Plan International Indonesia,")
    P(d, f"Kami mengajukan proposal untuk {RFP}, {JUDUL}, pada Proyek AIR SETARA. Kami menawarkan satu tim yang mengerjakan studi, strategi, dan materi KIE dari awal sampai berkas induk diserahkan, dengan koordinator lapangan di masing-masing kabupaten sehingga pengumpulan data berjalan serentak. Proposal finansial kami sampaikan dalam berkas terpisah. Penawaran ini berlaku 45 hari sejak batas akhir pemasukan.")
    P(d, "Hormat kami,")
    P(d, "[ISI TIM: nama, jabatan, tanda tangan, nomor WhatsApp]")
    H(d, "Profil Sanggabiz", 2)
    P(d, "Sanggabiz berkantor di Sleman, Yogyakarta, dan bekerja di bidang pelatihan, pengembangan modul, serta layanan operasional untuk perusahaan, lembaga, dan pelaku usaha. Layanan kami melibatkan perempuan, termasuk para ibu, dan penyandang disabilitas. Kami menjadi pelaksana tahap pertama TechPath, pelatihan untuk kaum muda bersama Plan Indonesia di Bojonegoro.")
    P(d, "Dokumen legalitas terlampir: [ISI TIM: akta pendirian, NIB, NPWP, dan surat PKP bila ada]")

    H(d, "2. Yang kami pahami")
    P(d, "AIR SETARA meningkatkan akses layanan air, sanitasi, dan higiene yang inklusif, berkelanjutan, dan tahan iklim di tiga kabupaten melalui sarana, edukasi, komunikasi perubahan perilaku, dan penguatan tata kelola. Sarana yang dibangun baru memberi manfaat bila dipakai dan dirawat. Karena itu YPII perlu tahu lebih dulu apa yang dilakukan warga sekarang, mengapa, siapa yang mereka dengar, dan lewat saluran apa.")
    P(d, "Kekeringan, perubahan pola hujan, dan keterbatasan sumber air ikut membentuk kebiasaan itu. Perempuan, anak perempuan, orang muda, penyandang disabilitas, dan kelompok marjinal menanggung hambatan yang lebih berat. Studi ini harus mendengar mereka secara langsung, dan hasilnya harus bisa dipakai oleh kader, guru, tenaga kesehatan, serta tokoh setempat.")
    T(d, [5.5, 11.5], ["Pertanyaan YPII", "Jawaban yang akan diserahkan"], [
        ["Apa yang dilakukan warga sekarang", "Gambaran praktik per kabupaten untuk tujuh kelompok perilaku"],
        ["Apa yang menghambat dan mendorong", "Profil tiap audiens, dari diri sendiri sampai aturan dan sarana"],
        ["Siapa yang didengar", "Daftar tokoh, sumber informasi, dan saluran per audiens"],
        ["Norma, tabu, dan mitos apa yang berlaku", "Daftar temuan, terutama soal menstruasi, beserta cara menanggapinya"],
        ["Apa yang harus dikomunikasikan", "Pesan kunci, komunikator, saluran, jadwal, dan frekuensi"],
        ["Materi apa yang dipakai", "Berkas induk KIE yang sudah diuji coba"],
    ])

    H(d, "3. Pendekatan dan metode")
    H(d, "3.1 Cara kami membaca perilaku", 2)
    P(d, "Kami memakai dua alat yang juga disebut dalam RfP. **COM-B** menanyakan tiga hal untuk setiap perilaku: apakah orang mampu melakukannya, apakah ada kesempatan dan sarananya, dan apakah ia mau. **Model sosial ekologi** menelusuri pengaruh dari diri sendiri, keluarga dan teman, komunitas, sekolah dan Puskesmas, sampai kebijakan dan lingkungan. Contohnya cuci tangan pakai sabun: warga bisa saja tahu manfaatnya, tetapi air dijatah saat kemarau dan sabun tidak diletakkan di dekat jamban. Pesan untuk keadaan itu berbeda dengan pesan untuk orang yang belum tahu.")
    P(d, "Keputusan strategi diambil dengan urutan ini: perilaku mana yang didahulukan, hambatan mana yang bisa diatasi komunikasi, dan hambatan mana yang perlu sarana atau aturan. Hambatan jenis terakhir kami catat sebagai masukan untuk komponen sarana dan tata kelola AIR SETARA.")
    H(d, "3.2 Cara mengumpulkan data", 2)
    T(d, [4, 8.5, 4.5], ["Cara", "Yang dicari", "Jumlah usulan, tiga kabupaten"], [
        ["Kaji dokumen", "Data kabupaten, laporan STBM, program UKS, Posyandu, Puskesmas", "Sebelum lapangan"],
        ["Survei rumah tangga", "Pengetahuan, sikap, dan praktik saat ini", "360 rumah tangga, 120 per kabupaten"],
        ["Diskusi kelompok terarah (FGD)", "Norma, tabu, mitos, pengalaman bersama, tata kelola air", "24 kelompok"],
        ["Wawancara mendalam (IDI) dan informan kunci (KII)", "Tokoh agama, adat, masyarakat, pemerintah desa, kader, guru, tenaga kesehatan, penyandang disabilitas", "45 wawancara"],
        ["Pengamatan", "Toilet, tempat cuci tangan, air minum, sampah, limbah, titik air", "21 lokasi"],
    ])
    P(d, "Usulan lokasi per kabupaten: 4 desa, 1 SD, 1 SMP, dan 1 Puskesmas. Desa dipilih bersama YPII agar mewakili akses air yang berbeda, letak pesisir atau pegunungan, dan jarak ke pusat kabupaten. Survei 120 rumah tangga per kabupaten cukup untuk membaca pola di tingkat kabupaten dengan selisih kira-kira 11 poin persen. Angka ini tidak untuk membandingkan antar desa. Bila YPII memerlukan data dasar yang lebih rinci, jumlah sampel kami sesuaikan.")
    H(d, "3.3 Siapa yang kami dengar", 2)
    T(d, [3.5, 8, 5.5], ["Lokus", "Kelompok", "Cara utama"], [
        ["Desa", "Orang tua, kepala keluarga, remaja, lansia, penyandang disabilitas, kader, Pokja STBM atau AMPL, KPSPAM atau BUMDes, pemerintah desa, tokoh", "Survei, FGD terpisah perempuan dan laki-laki, wawancara"],
        ["Sekolah", "Siswa termasuk yang disabilitas, guru, kepala sekolah, komite, orang tua, pengelola UKS", "FGD siswa dengan pendamping, wawancara, pengamatan"],
        ["Puskesmas", "Tenaga kesehatan, kader, pengasuh dan warga yang berkunjung", "Wawancara, pengamatan"],
        ["Orang muda 18 sampai 29 tahun", "Karang Taruna, OMK dan remaja gereja, remaja masjid, kader muda, orang muda dengan disabilitas", "FGD, wawancara"],
    ])
    H(d, "3.4 Analisis dan mutu data", 2)
    B(d, [
        "Data survei dicatat di ponsel dan diperiksa koordinator kabupaten setiap sore.",
        "Catatan dan rekaman wawancara ditranskrip, lalu dikelompokkan menurut perilaku, audiens, dan jenis hambatan.",
        "Temuan diterima bila muncul di paling sedikit dua sumber, misalnya survei dan pengamatan. Temuan yang baru muncul di satu sumber ditandai.",
        "Temuan sementara dibacakan kembali kepada perwakilan warga sebelum strategi difinalkan.",
        "Instrumen diterjemahkan ke bahasa setempat, diterjemahkan balik, dan dicoba di lapangan sebelum dipakai.",
    ])
    H(d, "3.5 Etika dan perlindungan anak", 2)
    B(d, [
        "Setiap responden memberi persetujuan setelah dijelaskan. Anak ikut hanya dengan izin orang tua atau wali dan kesediaan anak sendiri.",
        "Diskusi menstruasi dipandu fasilitator perempuan, terpisah dari laki-laki.",
        "Anak tidak diwawancarai sendirian di ruang tertutup. Tim menandatangani kode perilaku safeguarding YPII sebelum lapangan.",
        "Nama responden diganti kode. Foto diambil hanya dengan izin.",
    ])

    H(d, "4. Strategi inklusi (GEDSI)")
    T(d, [4, 13], ["Kelompok atau hal", "Yang kami lakukan"], [
        ["Perempuan dan anak perempuan", "FGD terpisah, waktu dipilih di luar jam mengambil air dan memasak, fasilitator perempuan"],
        ["Penyandang disabilitas", "Diundang lewat kader dan organisasi setempat, didampingi juru bahasa isyarat atau pendamping, lokasi mudah dicapai, wawancara di rumah bila diminta"],
        ["Lansia dan warga yang tidak lancar membaca", "Pertanyaan lisan dalam bahasa setempat, memakai gambar"],
        ["Orang muda", "Dilibatkan sebagai responden dan penguji materi"],
        ["Materi KIE", "Tanpa stereotip gender, menampilkan perempuan, anak, dan disabilitas sebagai pelaku, tersedia versi teks besar dan audio"],
    ])

    H(d, "5. Keluaran")
    H(d, "5.1 Strategi SBCC dan rencana implementasi", 2)
    P(d, "Satu dokumen berisi kerangka perubahan perilaku, profil dan segmentasi audiens, integrasi GEDSI, tujuan komunikasi, pesan kunci dan pendukung, komunikator, saluran dan produk per audiens, jadwal dan frekuensi, risiko dan mitigasi, serta kerangka pemantauan dan rencana keberlanjutan setelah AIR SETARA selesai. Disertai ringkasan dua halaman untuk pemerintah daerah dan desa. Bahasa Indonesia dan Bahasa Inggris.")
    H(d, "5.2 Media KIE", 2)
    T(d, [5, 8, 4], ["Produk induk usulan", "Pemakai dan tempat", "Penyesuaian"], [
        ["Lembar balik rumah tangga", "Kader saat kunjungan rumah dan Posyandu", "3 kabupaten"],
        ["Poster cuci tangan", "Rumah, sekolah, Puskesmas", "3 kabupaten"],
        ["Poster air minum, sampah, dan limbah", "Balai desa, titik air", "3 kabupaten"],
        ["Lembar saku menstruasi", "Siswi, guru, pengelola UKS", "3 kabupaten"],
        ["Infografis tata kelola air", "KPSPAM, BUMDes, pemerintah desa", "3 kabupaten"],
        ["Pesan suara pendek", "Pengeras suara rumah ibadah, pertemuan, ponsel", "Bahasa setempat"],
    ])
    P(d, "Jenis dan jumlah akhir ditetapkan dari temuan studi bersama YPII, dalam batas enam produk induk. Setiap produk diuji coba kepada perwakilan audiens di tiap kabupaten, direvisi, lalu diserahkan sebagai berkas induk yang bisa diedit dan dicetak ulang, mengikuti panduan identitas visual YPII dan ketentuan donor. Biaya cetak tidak termasuk.")
    P(d, "Contoh di halaman berikut menunjukkan gaya yang kami tuju: satu pesan utama, gambar yang bisa dipahami tanpa membaca panjang, dan saran yang bisa dilakukan saat air terbatas. Contoh ini dibuat sebelum studi, sehingga isinya akan berubah mengikuti temuan.")
    d.add_page_break()
    d.add_picture("contoh-kie.png", height=Cm(23.5))
    d.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    c = P(d, "Contoh rancangan lembar KIE cuci tangan pakai sabun. Belum diuji coba.", size=8)
    c.alignment = WD_ALIGN_PARAGRAPH.CENTER
    d.add_page_break()

    H(d, "6. Jadwal dan rencana kerja")
    P(d, "Kegiatan mulai minggu ke-2 Januari 2027 dan berlangsung 20 minggu. Minggu 1 adalah 11 sampai 17 Januari, minggu 20 adalah 24 sampai 30 Mei.")
    kolom = ["1", "2", "3", "4", "5", "6", "7", "8", "9", "10", "11-13", "14-16", "17-20"]
    rencana = [
        ("Inception dan kaji dokumen", [0]), ("Instrumen, protokol, izin, terjemahan", [0, 1]),
        ("Rekrut dan latih enumerator", [1]), ("Lapangan di tiga kabupaten", [2, 3, 4, 5, 6]),
        ("Draf 1 (data kabupaten pertama)", [4]), ("Draf 2 (data tiga kabupaten)", [6]), ("Draf final", [7]),
        ("Presentasi temuan di Kupang", [8]), ("Finalisasi strategi", [9]),
        ("Rancang konsep dan materi KIE", [7, 8, 9]), ("Uji coba di tiga kabupaten", [10]),
        ("Revisi dan versi mudah akses", [11]), ("Berkas induk dan serah terima", [12]),
    ]
    T(d, [5.2] + [0.8] * 10 + [1.25] * 3, ["Kegiatan / minggu"] + kolom,
      [[n] + ["■" if i in a else "" for i in range(len(kolom))] for n, a in rencana], size=7)
    P(d, "Agar Draf 1 bisa terbit di minggu ke-5, satu kabupaten dijadwalkan menuntaskan data inti pada minggu ke-4. Urutan kabupaten ditetapkan saat inception menurut akses jalan dan kesiapan desa.")
    H(d, "Kesiapan tiga lokasi", 2)
    T(d, [4, 13], ["Per kabupaten", "Isi"], [
        ["Tim lapangan", "1 koordinator kabupaten, 1 fasilitator FGD, 3 enumerator setempat, didukung penerjemah bahasa daerah"],
        ["Bahasa", "Instrumen dan materi dalam Bahasa Indonesia dan bahasa setempat yang disepakati saat inception"],
        ["Latihan", "2 hari: instrumen, etika, safeguarding, cara mewawancarai penyandang disabilitas, uji coba"],
        ["Koordinasi", "Laporan lapangan harian, rapat tim mingguan dengan YPII"],
    ])

    H(d, "7. Manajemen risiko")
    T(d, [6, 11], ["Risiko", "Cara mengatasi"], [
        ["Musim hujan membuat desa sulit dicapai", "Desa terjauh didahulukan, dua hari cadangan per kabupaten, desa pengganti disepakati sejak awal"],
        ["Lapangan jatuh di musim hujan, padahal perilaku kemarau ikut dikaji", "Memakai kalender musim saat wawancara dan FGD untuk menelusuri kebiasaan saat air sulit"],
        ["Izin desa, sekolah, atau etik lebih lama", "Surat diajukan minggu pertama dengan dukungan YPII, kebutuhan izin etik dipastikan saat inception"],
        ["Topik menstruasi dan buang air besar sensitif", "Fasilitator setempat sejenis kelamin, tokoh perempuan dan guru diajak sejak awal"],
        ["Jawaban survei mengikuti yang dianggap baik", "Dibandingkan dengan pengamatan sarana dan cerita di FGD"],
        ["Anggota tim berhalangan", "Setiap peran kunci punya pengganti yang ikut pengarahan"],
        ["Resistensi norma terhadap pesan", "Pesan diuji coba dan disampaikan lewat tokoh yang dipercaya"],
    ])

    H(d, "8. Tim")
    T(d, [4.2, 6.8, 6], ["Peran", "Tugas dan syarat", "Nama"], [
        ["SBCC Specialist, ketua tim", "Memimpin studi dan strategi. S2, paling sedikit 5 tahun studi formatif atau desain SBCC", "[ISI TIM: nama dan CV]"],
        ["Analis data", "Sampel, survei, analisis", "[ISI TIM: nama dan CV]"],
        ["Ahli GEDSI dan perlindungan anak", "Instrumen, etika, tinjauan materi", "[ISI TIM: nama dan CV]"],
        ["Manajer proyek", "Jadwal, koordinasi dengan YPII, logistik, laporan", "[ISI TIM: nama dan CV]"],
        ["3 koordinator kabupaten", "Izin, enumerator, mutu data. Menguasai bahasa dan adat setempat", "[ISI TIM: nama TTS, Belu, Manggarai]"],
        ["3 fasilitator FGD dan 9 enumerator", "Direkrut dari kabupaten masing-masing", "Direkrut setelah kontrak [ISI TIM: sebut calon bila ada]"],
        ["Penulis, desainer, ilustrator", "Konsep, naskah, gambar, berkas induk. Portofolio KIE paling sedikit 3 tahun", "[ISI TIM: nama dan tautan portofolio]"],
        ["Penerjemah bahasa daerah", "Instrumen dan materi", "[ISI TIM: nama]"],
    ])

    H(d, "9. Pengalaman kami")
    P(d, "Pekerjaan di bawah ini menunjukkan kemampuan menyusun materi, memfasilitasi pelatihan, dan mengelola program. Pengalaman studi formatif, WASH, dan SBCC dibawa oleh anggota tim pada bab 8.")
    T(d, [6.5, 10.5], ["Pekerjaan", "Yang relevan"], [
        ["TechPath tahap pertama, pelatihan kesiapan kerja kaum muda bersama Plan Indonesia di Bojonegoro, 2025 sampai 2026", "Bekerja dengan cara kerja Plan, mengelola peserta muda dari awal sampai akhir"],
        ["Pengembangan modul dan video pembelajaran Futuremakers", "Menerjemahkan materi menjadi bahan yang mudah dipakai"],
        ["Pelatihan komunikasi digital untuk lembaga keuangan, OJK Yogyakarta (April 2025, 50 peserta)", "Menyusun pesan sesuai audiens dan aturan"],
        ["Pelatihan UMKM Rumah BUMN di berbagai kota, termasuk Labuan Bajo", "Memfasilitasi warga dengan latar beragam"],
    ])
    P(d, "Portofolio dan referensi tim: [ISI TIM: portofolio KIE dan studi dari anggota tim, serta referensi klien]")

    H(d, "10. Yang kami perlukan dari YPII")
    B(d, [
        "Daftar desa, sekolah, dan Puskesmas sasaran, serta kontak pendamping masyarakat.",
        "Surat pengantar kepada pemerintah daerah, desa, dan sekolah.",
        "Data dan laporan proyek yang sudah ada.",
        "Panduan identitas visual, ketentuan donor, dan kebijakan safeguarding.",
        "Tanggapan atas tiap draf dalam 5 hari kerja.",
        "Ruang, undangan, dan konsumsi presentasi di Kupang. [ISI TIM: sesuaikan dengan jawaban klarifikasi]",
    ])
    d.save(OUT / "v1 Proposal Teknis SBCC AIR SETARA - Sanggabiz.docx")


# ---------- anggaran ----------
# (uraian, volume, satuan, frekuensi, satuan frekuensi, harga satuan)
ANGGARAN = [
    ("A. Honorarium", [
        ("SBCC Specialist, ketua tim", 1, "orang", 45, "hari", 2_000_000),
        ("Analis data", 1, "orang", 30, "hari", 1_500_000),
        ("Ahli GEDSI dan perlindungan anak", 1, "orang", 20, "hari", 1_500_000),
        ("Manajer proyek", 1, "orang", 40, "hari", 800_000),
        ("Koordinator kabupaten", 3, "orang", 35, "hari", 600_000),
        ("Fasilitator FGD", 3, "orang", 15, "hari", 600_000),
        ("Enumerator, termasuk latihan", 9, "orang", 12, "hari", 300_000),
        ("Penulis naskah KIE", 1, "orang", 18, "hari", 1_000_000),
        ("Desainer grafis", 1, "orang", 30, "hari", 1_000_000),
        ("Ilustrator", 1, "orang", 22, "hari", 1_000_000),
    ]),
    ("B. Persiapan instrumen dan materi", [
        ("Terjemahan instrumen ke bahasa daerah", 3, "bahasa", 1, "paket", 2_000_000),
        ("Perlengkapan lapangan, cetak instrumen dan persetujuan", 3, "kabupaten", 1, "paket", 2_000_000),
        ("Penyesuaian materi KIE ke bahasa daerah", 3, "bahasa", 1, "paket", 2_000_000),
        ("Rekaman pesan suara", 3, "bahasa", 1, "paket", 1_000_000),
        ("Cetak bahan uji coba KIE", 3, "kabupaten", 1, "paket", 1_000_000),
    ]),
    ("C. Perjalanan", [
        ("Tiket Jawa - Kupang pergi pulang, tim inti", 3, "orang", 2, "kali jalan", 2_500_000),
        ("Tiket Jawa - Kupang pergi pulang, presentasi temuan", 2, "orang", 2, "kali jalan", 2_500_000),
        ("Penerbangan atau darat di NTT menuju kabupaten", 3, "orang", 4, "kali jalan", 1_400_000),
        ("Koordinator kabupaten ke presentasi di Kupang", 3, "orang", 2, "kali jalan", 1_000_000),
    ]),
    ("D. Akomodasi dan uang harian", [
        ("Penginapan tim inti di kabupaten dan Kupang", 3, "orang", 10, "malam", 600_000),
        ("Uang harian tim inti saat di lapangan", 3, "orang", 12, "hari", 300_000),
        ("Penginapan tim presentasi di Kupang", 2, "orang", 2, "malam", 600_000),
        ("Penginapan koordinator di Kupang", 3, "orang", 2, "malam", 500_000),
        ("Penginapan dan makan enumerator saat latihan", 3, "kabupaten", 2, "hari", 700_000),
    ]),
    ("E. Transport lokal", [
        ("Sewa mobil dan sopir untuk lapangan", 3, "kabupaten", 14, "hari", 800_000),
        ("Transport harian enumerator dan fasilitator", 12, "orang", 10, "hari", 100_000),
    ]),
    ("F. Biaya lain", [
        ("Konsumsi dan transport peserta FGD", 24, "FGD", 10, "orang", 75_000),
        ("Tanda terima kasih responden survei", 360, "orang", 1, "kali", 25_000),
        ("Sesi uji coba KIE", 9, "sesi", 10, "orang", 75_000),
        ("Juru bahasa isyarat dan pendamping disabilitas", 3, "kabupaten", 3, "hari", 750_000),
        ("Transkrip rekaman", 69, "rekaman", 1, "kali", 200_000),
        ("Izin penelitian daerah dan surat", 3, "kabupaten", 1, "paket", 750_000),
        ("Pulsa, internet, dan aplikasi pengumpulan data", 1, "paket", 5, "bulan", 1_000_000),
        ("Asuransi perjalanan tim lapangan", 18, "orang", 1, "paket", 150_000),
    ]),
]
rp = lambda n: f"{n:,.0f}".replace(",", ".")
sub = {k: sum(v * f * h for _, v, _, f, _, h in baris) for k, baris in ANGGARAN}
D = sum(sub.values()); FEE = round(D * 0.10); PPN = round((D + FEE) * 0.11); TOTAL = D + FEE + PPN


def finansial():
    d = doc_baru("Proposal Finansial")
    sampul(d, "Proposal Finansial")
    H(d, "1. Ringkasan")
    T(d, [11, 6], ["Kelompok biaya", "Jumlah (Rp)"],
      [[k, rp(v)] for k, v in sub.items()] + [["Biaya langsung", rp(D)], ["Fee 10 persen", rp(FEE)], ["PPN 11 persen", rp(PPN)], ["Total penawaran", rp(TOTAL)]],
      strong=(len(sub), len(sub) + 3), right=(1,), size=10)
    P(d, "PPN ditampilkan dengan tarif efektif 11 persen. [ISI TIM: konfirmasi status PKP. Bila bukan PKP, hapus baris PPN dan hitung ulang total]")
    H(d, "2. Rincian")
    rows, strong, no = [], [], 0
    for k, baris in ANGGARAN:
        strong.append(len(rows)); rows.append(["", k, "", "", "", rp(sub[k])])
        for u, v, sv, f, sf, h in baris:
            no += 1
            rows.append([no, u, f"{v} {sv}", f"{f} {sf}", rp(h), rp(v * f * h)])
    T(d, [0.8, 6.4, 2.3, 2.4, 2.4, 2.7], ["No", "Uraian", "Volume", "Lama", "Harga satuan", "Jumlah"], rows, strong=tuple(strong), right=(4, 5), size=8)
    H(d, "3. Termin yang diusulkan")
    T(d, [9, 3, 5], ["Keluaran", "Porsi", "Jumlah (Rp)"], [
        ["Laporan inception dan instrumen (minggu 2)", "30%", rp(round(TOTAL * .3))],
        ["Draf 2 temuan tiga kabupaten (minggu 7)", "30%", rp(round(TOTAL * .3))],
        ["Strategi SBCC final (minggu 10)", "20%", rp(round(TOTAL * .2))],
        ["Berkas induk KIE (minggu 20)", "20%", rp(TOTAL - 2 * round(TOTAL * .3) - round(TOTAL * .2))],
    ], right=(2,))
    P(d, "Usulan ini mengikuti pembayaran berbasis keluaran di RfP dan terbuka dibahas saat kontrak.")
    H(d, "4. Asumsi")
    B(d, [
        "Lokasi studi per kabupaten: 4 desa, 2 sekolah, 1 Puskesmas.",
        "Data: 360 rumah tangga, 24 FGD, 45 wawancara, 21 pengamatan.",
        "KIE: paling banyak 6 produk induk, disesuaikan untuk 3 kabupaten, dengan 1 putaran uji coba dan 2 putaran revisi.",
        "Tarif sudah termasuk persiapan dan penulisan laporan. Potongan PPh mengikuti aturan dan tidak menambah harga.",
        "Penawaran berlaku 45 hari sejak batas akhir pemasukan proposal.",
    ])
    H(d, "5. Tidak termasuk")
    B(d, [
        "Cetak dan penggandaan media KIE, penayangan radio atau media massa.",
        "Biaya komisi etik penelitian, bila diperlukan.",
        "Tempat, undangan, dan konsumsi presentasi di Kupang.",
        "Pelaksanaan kampanye dan pelatihan kader sesudah strategi selesai.",
        "Tambahan lokasi, sampel, atau produk di luar asumsi. Dihitung dengan harga satuan di atas.",
    ])
    d.save(OUT / "v1 Proposal Finansial SBCC AIR SETARA - Sanggabiz.docx")


teknis(); finansial()
for f in sorted(OUT.glob("*.docx")):
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(OUT), str(f)], check=True, stdout=subprocess.DEVNULL)
for k, v in sub.items():
    print(k, rp(v))
print("D", rp(D), "fee", rp(FEE), "PPN", rp(PPN), "total", rp(TOTAL))
