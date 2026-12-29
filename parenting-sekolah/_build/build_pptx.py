"""Membuat proposal seminar parenting dalam bentuk PPTX 16:9 agar bisa diunggah ke Canva.

Jalankan: python3 build_pptx.py  (data sesi dan anggaran dibaca dari data.json, hasil ekstrak build_proposal.js)
Semua teks berupa kotak teks biasa dan tabel dibuat dari kotak, supaya rapi dan bisa diedit di Canva.
Huruf Montserrat (tersedia di Canva).
"""
import json, os, re
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree

HERE = os.path.dirname(os.path.abspath(__file__))
A = lambda f: os.path.join(HERE, "assets", f)
OUT = os.path.join(HERE, "..", "proposal", "v1 Proposal Seminar Parenting untuk Sekolah.pptx")
DATA = json.load(open(os.path.join(HERE, "data.json")))
NAVY, TEAL, TEAL_L, GOLD, SOFT, INK, MUTED, WHITE, LINE = "0F2B46", "15908F", "D7ECEC", "FFC857", "F2F8F9", "1D1D1F", "5C6670", "FFFFFF", "C9D9DC"
FONT = "Montserrat"
SW, SH, ML = 13.333, 7.5, 0.6
CW = SW - 2 * ML
JUDUL = "Seminar Parenting untuk Wali Murid"
prs = Presentation(); prs.slide_width, prs.slide_height = Inches(SW), Inches(SH)
NO = [0]
rgb = RGBColor.from_string


def shape(s, x, y, w, h, fill=None, line=None, lw=1, r=None):
    sh = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if r else MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    if r: sh.adjustments[0] = min(0.5, r / min(w, h))
    if fill: sh.fill.solid(); sh.fill.fore_color.rgb = rgb(fill)
    else: sh.fill.background()
    if line: sh.line.color.rgb = rgb(line); sh.line.width = Pt(lw)
    else: sh.line.fill.background()
    sh.shadow.inherit = False
    return sh


def _runs(p, txt, size, bold, color):
    for part in re.split(r"(\*\*[^*]+\*\*|\[ISI TIM:[^\]]*\])", txt):
        if not part: continue
        b, c, isi = bold, color, part.startswith("[ISI TIM")
        if part.startswith("**"): part, b = part[2:-2], True
        r = p.add_run(); r.text = part
        f = r.font; f.size, f.bold, f.name = Pt(size), b or isi, FONT; f.color.rgb = rgb(INK if isi else c)
        rPr = r._r.get_or_add_rPr()
        if isi:
            hl = etree.SubElement(rPr, qn("a:highlight")); etree.SubElement(hl, qn("a:srgbClr")).set("val", "FFF200")
        for tag in ("a:latin", "a:ea", "a:cs"):
            el = rPr.find(qn(tag))
            if el is None: el = etree.SubElement(rPr, qn(tag))
            el.set("typeface", FONT)


def text(s, x, y, w, h, paras, size=13, bold=False, color=INK, align="l", anchor="t", after=4, spacing=1.1, box=None):
    tb = box or s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame; tf.word_wrap = True
    if box is None: tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]
    paras = [paras] if isinstance(paras, str) else paras
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align]
        p.line_spacing, p.space_after = spacing, Pt(after)
        if isinstance(para, tuple):
            t, sz, b, c = (list(para) + [None] * 4)[:4]
            _runs(p, t, sz or size, bold if b is None else b, c or color)
        else: _runs(p, para, size, bold, color)
    return tb


def box(s, x, y, w, h, paras, fill=SOFT, line=LINE, size=12, color=INK, r=0.1, pad=0.15, anchor="t", bold=False, align="l", after=4):
    sh = shape(s, x, y, w, h, fill=fill, line=line, r=r)
    tf = sh.text_frame; tf.margin_left = tf.margin_right = Inches(pad); tf.margin_top = tf.margin_bottom = Inches(pad * 0.7)
    text(s, 0, 0, 0, 0, paras, size=size, color=color, anchor=anchor, bold=bold, align=align, after=after, box=sh)
    return sh


def pill(s, x, y, w, h, label, fill=GOLD, color=NAVY, size=11):
    return box(s, x, y, w, h, [label], fill=fill, line=None, size=size, color=color, r=h / 2, pad=0.08, anchor="m", bold=True, align="c", after=0)


def lines_needed(t, w, size):
    cpl = max(4, int(w * 72 / (size * 0.56)))
    n = 0
    for part in (t if isinstance(t, list) else [t]):
        n += max(1, -(-len(re.sub(r"\*\*|\[ISI TIM:|\]", "", part)) // cpl))
    return n


def grid(s, x, y, widths, header, rows, size=11, first_fill=None, zebra=True, hdr_fill=TEAL, align_right_from=None, bold_first=True, pad=0.22):
    def rh(cells):
        return max(lines_needed(c, w - 0.3, size) for c, w in zip(cells, widths)) * size * 1.25 / 72 + pad
    cx = lambda i: x + sum(widths[:i])
    if header:
        h = rh(header) if False else 0.42
        for i, t in enumerate(header):
            box(s, cx(i), y, widths[i], h, [t], fill=hdr_fill, line=WHITE, size=size - 1, color=WHITE, r=None, pad=0.1, anchor="m", bold=True, align="r" if align_right_from is not None and i >= align_right_from else "l", after=0)
        y += h
    for ri, row in enumerate(rows):
        if isinstance(row, dict):  # baris kelompok
            box(s, x, y, sum(widths), 0.3, [row["g"]], fill=TEAL_L, line=WHITE, size=size, color=NAVY, r=None, pad=0.1, anchor="m", bold=True, after=0); y += 0.3; continue
        h = rh(row)
        for i, t in enumerate(row):
            fill = first_fill if (i == 0 and first_fill) else (SOFT if zebra and ri % 2 else WHITE)
            box(s, cx(i), y, widths[i], h, [t] if isinstance(t, str) else t, fill=fill, line=LINE, size=size, color=NAVY if i == 0 and bold_first else INK, r=None, pad=0.1, anchor="m", bold=(i == 0 and bold_first), align="r" if align_right_from is not None and i >= align_right_from else "l", after=2)
        y += h
    return y


def slide(title, eyebrow=None, dark=False):
    s = prs.slides.add_slide(prs.slide_layouts[6]); NO[0] += 1
    if dark:
        shape(s, 0, 0, SW, SH, fill=NAVY); return s
    shape(s, 0, 0, SW, 0.12, fill=TEAL); shape(s, 0.6, 0, 1.4, 0.12, fill=GOLD)
    s.shapes.add_picture(A("logo_color.png"), Inches(ML), Inches(0.3), height=Inches(0.36))
    text(s, SW - ML - 5, 0.38, 5, 0.3, [eyebrow or "PENAWARAN SEMINAR PARENTING"], size=10, bold=True, color=TEAL, align="r")
    text(s, ML, 0.85, CW, 0.7, [title], size=28, bold=True, color=NAVY)
    shape(s, ML, 1.5, 0.9, 0.06, fill=GOLD)
    text(s, ML, SH - 0.38, 9, 0.25, ["Sanggabiz Academy  |  " + JUDUL], size=9, color=MUTED)
    text(s, SW - ML - 1, SH - 0.38, 1, 0.25, [str(NO[0])], size=9, color=MUTED, align="r")
    return s


# ---------- 1 sampul ----------
s = slide("", dark=True)
shape(s, 0, 6.3, SW, 0.1, fill=GOLD)
s.shapes.add_picture(A("logo_white.png"), Inches(0.8), Inches(0.7), height=Inches(0.5))
text(s, 0.8, 2.0, 10, 0.4, ["PENAWARAN UNTUK SEKOLAH"], size=14, bold=True, color=GOLD)
text(s, 0.8, 2.5, 10.5, 1.8, [JUDUL], size=46, bold=True, color=WHITE, spacing=1.0)
text(s, 0.8, 4.4, 10, 0.8, ["Dua jam bersama psikolog di pertemuan wali murid, pelaksanaan Januari 2027"], size=18, color="DCE6F2")
text(s, 0.8, 5.35, 8, 0.4, ["Disiapkan untuk Kepala Sekolah dan Pengurus  [ISI TIM: nama sekolah]"], size=13, color="DCE6F2")
text(s, 0.8, 6.65, 8, 0.4, ["Sanggabiz Academy  |  Desember 2026"], size=13, bold=True, color=WHITE)

# ---------- 2 ringkasan ----------
s = slide("Ringkasan Penawaran")
text(s, ML, 1.8, 7.3, 1.9, ["Awal Januari adalah waktu ketika banyak sekolah mengumpulkan wali murid, biasanya untuk membahas hasil belajar semester sebelumnya. Kami menawarkan satu seminar parenting dua jam yang masuk ke pertemuan itu, dipandu psikolog, dengan anggaran yang ringkas untuk sekolah.",
     "Wali murid ikut berlatih. Mereka berpasangan mengganti kalimat yang menutup obrolan dengan anak, menyusun satu aturan keluarga tentang gawai dan jam tidur, lalu pulang membawa kartu saku."], size=13, after=8, spacing=1.15)
for i, (a, b) in enumerate([("2 jam", "Dipandu psikolog, di sela pertemuan wali murid"), ("Sampai 60", "Wali murid, duduk berkelompok dengan latihan dan diskusi"), ("Mulai Rp 2.970.000", "Tiga paket per sekolah")]):
    box(s, 8.3, 1.8 + i * 0.82, 4.4, 0.74, [(a, 16, True, NAVY), (b, 9.5, False, MUTED)], fill=SOFT, line=GOLD, anchor="m", pad=0.15, after=0)
rows = [["Untuk wali murid", "Satu kalimat baru, satu aturan keluarga, dan kartu saku orang tua untuk dibawa pulang"],
        ["Untuk sekolah", "Kegiatan yang langsung dirasakan wali murid, tanpa mengganggu jadwal belajar siswa, dan rekap kepuasan di akhir acara"],
        ["Untuk guru BK dan wali kelas", "Bahasa yang sama saat membicarakan anak dengan orang tua, serta tahu ke mana kasus yang lebih berat dirujuk"],
        ["Disiapkan sekolah", "Ruangan, kursi, sound system, proyektor, dan konsumsi wali murid bila ada"]]
grid(s, ML, 4.35, [2.8, 9.3], None, rows, size=11, first_fill=TEAL_L, pad=0.16)
box(s, ML, 6.4, CW, 0.55, ["**Satu seminar tidak mengubah pola asuh dalam semalam.** Targetnya satu kalimat dan satu aturan yang dicoba minggu itu. Ini pendidikan umum, bukan konseling atau tes psikologi."], fill="FFF6DC", line=GOLD, size=10, anchor="m", pad=0.15)

# ---------- 3 mengapa ----------
s = slide("Mengapa Parenting, dan Mengapa Sekarang")
for i, (a, b, c) in enumerate([("34,9 persen", "Remaja usia 10 sampai 17 tahun mengalami satu masalah kesehatan mental atau lebih dalam 12 bulan terakhir (I-NAMHS 2022)", "Seminar membahas tanda yang perlu diperhatikan orang tua"),
                              ("2,6 persen", "Remaja dengan masalah tersebut yang mendapat dukungan layanan (I-NAMHS 2022)", "Seminar menjelaskan ke mana meminta bantuan, dimulai dari guru BK")]):
    box(s, ML + i * 6.15, 1.8, 5.95, 1.95, [(a, 30, True, TEAL), (b, 11.5, False, INK), (c, 11, True, NAVY)], fill=SOFT, anchor="m", pad=0.25, after=4)
text(s, ML, 3.8, CW, 0.3, ["Sumber: Hasil Survei I-NAMHS, diumumkan UGM, 24 Oktober 2022. Data nasional, bukan gambaran siswa di sekolah Bapak dan Ibu."], size=9, color=MUTED)
text(s, ML, 4.2, 6, 0.3, ["Yang ingin diubah"], size=15, bold=True, color=NAVY)
grid(s, ML, 4.6, [6.05, 6.05], ["Yang sering terjadi di rumah", "Yang dituju setelah seminar"], [
    ["Orang tua menasihati dulu, anak berhenti bercerita", "Orang tua mendengarkan dan menyebut perasaan anak, baru mengarahkan"],
    ["Aturan gawai dan jam tidur berubah-ubah", "Ada aturan tertulis yang disepakati dan dijelaskan alasannya"],
    ["Orang tua mencari bantuan setelah masalah besar", "Orang tua tahu tanda awal dan ke mana meminta bantuan"]], size=11, bold_first=False)

# ---------- 4 rundown ----------
s = slide("Isi Seminar: Rundown 120 Menit", "SILABUS")
grid(s, ML, 1.8, [1.9, 3.6, 6.6], ["Waktu (WIB)", "Kegiatan", "Yang terjadi"], [
    ["09.00 - 09.10", "Pembukaan dan pemanasan", "Setiap wali murid menuliskan satu kalimat yang paling sering diucapkan kepada anaknya"],
    ["09.10 - 09.35", "**Sesi 1.** Memahami yang sedang dialami anak", "Membaca dua situasi sehari-hari, menebak perasaan anak, penjelasan singkat pemateri"],
    ["09.35 - 10.05", "**Sesi 2.** Kalimat yang membuka obrolan", "Latihan berpasangan: satu bercerita, satu hanya mendengarkan. Mengganti kalimat yang menutup obrolan"],
    ["10.05 - 10.35", "**Sesi 3.** Aturan yang hangat dan tegas", "Kelompok menyusun satu aturan keluarga dari satu kasus, lalu mempresentasikannya"],
    ["10.35 - 10.50", "**Sesi 4.** Kapan perlu bantuan", "Tanda yang perlu diperhatikan, tempat meminta bantuan, tanya jawab"],
    ["10.50 - 11.00", "Penutup", "Menulis satu kalimat untuk dicoba minggu ini, mengisi kuesioner kepuasan, menerima kartu saku"]], size=12)
text(s, ML, 6.7, CW, 0.3, ["Jam mulai bisa digeser mengikuti susunan pertemuan wali murid."], size=10, color=MUTED)

# ---------- 5 jenjang ----------
s = slide("Contoh Kasus Menurut Jenjang", "SILABUS")
text(s, ML, 1.75, CW, 0.5, ["Sekolah memilih jenjang yang paling dekat dengan wali muridnya. Kasus latihan di sesi 2 dan 3 disesuaikan, alur seminarnya sama."], size=13)
for i, (j, k, f) in enumerate([("SD", "Anak menunda PR sampai malam. Anak menangis tidak mau berangkat sekolah.", "Rutinitas harian, jam tidur, dan batas waktu gawai"),
                               ("SMP", "Anak mulai menutup diri dan hanya bicara lewat ponsel. Anak marah karena teman sebaya.", "Emosi, pergaulan, dan media sosial"),
                               ("SMA", "Anak tertekan soal nilai dan pilihan kuliah. Anak berbohong tentang tempat pergi.", "Kepercayaan, tekanan nilai, dan membicarakan masa depan")]):
    x = ML + i * 4.1
    box(s, x, 2.6, 3.9, 0.6, [j], fill=[TEAL, TEAL, NAVY][i], line=None, size=18, color=WHITE, bold=True, anchor="m", pad=0.2, r=0.1, after=0)
    box(s, x, 3.2, 3.9, 3.2, [("Contoh kasus", 10, True, TEAL), (k, 13, False, INK), ("", 6), ("Fokus pembahasan", 10, True, TEAL), (f, 13, True, NAVY)], fill=SOFT, pad=0.25, after=4)

# ---------- 6-9 sesi ----------
for sesi in DATA["SESI"]:
    s = slide(sesi["judul"].replace(" dan Menjaga Diri Orang Tua", ""), "RINCIAN SESI  |  " + sesi["waktu"].split(",")[0])
    pill(s, SW - ML - 3.2, 0.85, 3.2, 0.4, sesi["waktu"], size=10)
    box(s, ML, 1.8, 3.3, 2.2, [("Yang dipelajari", 11, True, TEAL), (sesi["belajar"], 12, False, INK)], fill=SOFT, pad=0.2)
    box(s, ML, 4.15, 3.3, 1.2, [("Alat dan media", 11, True, TEAL), (sesi["alat"], 11.5, False, INK)], fill=SOFT, pad=0.2)
    box(s, ML, 5.5, 3.3, 1.3, [("Hasil", 11, True, NAVY), (sesi["hasil"], 11.5, True, NAVY)], fill=TEAL_L, line=None, pad=0.2)
    box(s, 4.15, 1.8, SW - ML - 4.15, 5.0, [("Kegiatannya", 11, True, TEAL)] + [(f"{i + 1}. {k}", 14.5, False, INK) for i, k in enumerate(sesi["kegiatan"])], fill=WHITE, line=LINE, pad=0.3, after=12)

# ---------- 10 kartu saku ----------
s = slide("Contoh Alat yang Dibawa Pulang: Kartu Saku Orang Tua")
s.shapes.add_picture(A("kartu-saku-depan.png"), Inches(ML), Inches(1.75), height=Inches(5.3))
s.shapes.add_picture(A("kartu-saku-belakang.png"), Inches(ML + 3.95), Inches(1.75), height=Inches(5.3))
for i, (a, b) in enumerate([("Apa ini", "Satu kartu A6 dua sisi untuk setiap wali murid. Pegangan singkat supaya isi seminar tidak hilang begitu sampai di rumah."),
                            ("Catatan", "Ini kartu contoh. Contoh kalimat disesuaikan dengan jenjang yang dipilih sekolah, dan logo sekolah bisa ditambahkan."),
                            ("Dipakai di", "Sesi 2 untuk latihan kalimat, sesi 3 sebagai pegangan aturan, dan penutup untuk menulis komitmen.")]):
    box(s, 8.45, 1.75 + i * 1.8, 4.3, 1.65, [(a, 11, True, TEAL), (b, 12, False, INK)], fill=SOFT, pad=0.2, anchor="m")

# ---------- 11 alur dan pemateri ----------
s = slide("Alur Program dan Pemateri")
s.shapes.add_picture(A("alur.png"), Inches(ML), Inches(1.8), width=Inches(CW))
text(s, ML, 4.55, 5, 0.3, ["Pemateri"], size=15, bold=True, color=NAVY)
text(s, ML, 4.95, 5.9, 1.2, ["Psikolog berizin praktik yang berpengalaman mendampingi anak usia sekolah dan keluarganya. Dipilih di kota sekolah atau dekat dengannya, supaya tidak ada biaya perjalanan yang dibebankan ke sekolah."], size=12)
grid(s, 6.9, 4.55, [1.9, 3.9], None, [["Nama dan gelar", "[ISI TIM: nama, gelar, nomor izin praktik]"], ["Pengalaman", "[ISI TIM: dua baris profil]"], ["Foto", "[ISI TIM: foto pemateri]"]], size=11, first_fill=TEAL_L)

# ---------- 12 disiapkan sekolah ----------
s = slide("Yang Disiapkan Sekolah dan Di Luar Penawaran")
box(s, ML, 1.8, 5.95, 4.7, [("Yang disiapkan sekolah", 14, True, NAVY), "Ruangan yang muat untuk wali murid, dengan kursi, sound system, dan proyektor.", "Waktu 120 menit di dalam atau di sekitar pertemuan wali murid.", "Satu orang penghubung, biasanya guru BK atau wali kelas, untuk mengatur tanggal dan membagikan undangan digital.", "Konsumsi wali murid bila sekolah ingin menyediakannya. Tidak termasuk dalam paket."], fill=SOFT, pad=0.3, size=12.5, after=10)
box(s, ML + 6.15, 1.8, 5.95, 4.7, [("Di luar penawaran ini", 14, True, NAVY), "Konseling pribadi untuk satu keluarga atau tes psikologi untuk siswa.", "Biaya perjalanan pemateri bila sekolah jauh dari kota pemateri. Dibicarakan lebih dulu.", "Cetak kartu saku di atas 60 wali murid. Tambahan Rp 5.500 per orang, sudah termasuk fee."], fill=WHITE, line=LINE, pad=0.3, size=12.5, after=10)

# ---------- 13 paket ----------
s = slide("Tiga Paket", "ANGGARAN")
paket = [("Paket 1", "Seminar Inti", "Rp 2.970.000", "Seminar 2 jam, kartu saku, kuesioner kepuasan", "Sekolah yang ingin satu acara ringkas di pertemuan wali murid", TEAL),
         ("Paket 2", "Seminar dan Kelompok", "Rp 3.740.000", "Paket 1, ditambah kuesioner awal wali murid dan fasilitator kelompok", "Sekolah dengan wali murid banyak, yang butuh latihan kelompok tertib", TEAL),
         ("Paket 3", "Seminar dan Tindak Lanjut", "Rp 4.950.000", "Paket 2, ditambah tanya jawab online 1 jam dan ringkasan 2 halaman untuk sekolah", "Sekolah yang ingin ada kelanjutan dan bahan laporan untuk yayasan", NAVY)]
for i, (a, b, c, d, e, col) in enumerate(paket):
    x = ML + i * 4.1
    box(s, x, 1.8, 3.9, 1.4, [(a, 11, True, GOLD), (b, 17, True, WHITE), (c, 20, True, WHITE)], fill=col, line=None, pad=0.25, anchor="m", after=2)
    box(s, x, 3.2, 3.9, 2.9, [("Isi", 10, True, TEAL), (d, 12, False, INK), ("", 6), ("Cocok untuk", 10, True, TEAL), (e, 12, False, INK)], fill=SOFT, pad=0.25, after=4)
text(s, ML, 6.3, CW, 0.5, ["Dasar hitung: sampai 60 wali murid, ruangan dan perlengkapan dari sekolah. Berlaku untuk pelaksanaan Januari 2027.  [ISI TIM: konfirmasi status PKP, tulis \"sudah termasuk pajak\" atau tambahkan baris PPN 11 persen]"], size=10.5, color=MUTED)

# ---------- 14 anggaran ----------
s = slide("Rincian Anggaran per Baris", "ANGGARAN")
rp = lambda n: f"{n:,}".replace(",", ".")
BAR = DATA["BARIS"]
rows = []
for b in BAR:
    if "tahap" in b: rows.append({"g": b["tahap"]})
    else: rows.append([b["u"]] + [rp(v) if v else "-" for v in b["v"]])
D = [sum(b["v"][i] for b in BAR if "v" in b) for i in range(3)]
F = [round(d * 0.1) for d in D]
T = [d + f for d, f in zip(D, F)]
assert T == [2970000, 3740000, 4950000], T
rows += [["**Biaya langsung**"] + [f"**{rp(x)}**" for x in D], ["**Fee 10 persen**"] + [f"**{rp(x)}**" for x in F]]
y = grid(s, ML, 1.75, [7.4, 1.57, 1.57, 1.56], ["Komponen", "Paket 1", "Paket 2", "Paket 3"], rows, size=9, align_right_from=1, bold_first=False, pad=0.1)
box(s, ML, y, 7.4, 0.36, ["Total per sekolah"], fill=NAVY, line=None, size=11, color=WHITE, bold=True, r=None, pad=0.1, anchor="m", after=0)
for i, t in enumerate(T):
    box(s, ML + 7.4 + [0, 1.57, 3.14][i], y, [1.57, 1.57, 1.56][i], 0.36, ["Rp " + rp(t)], fill=NAVY, line=None, size=10, color=WHITE, bold=True, r=None, pad=0.1, anchor="m", align="r", after=0)

# ---------- 15 langkah ----------
s = slide("Langkah Berikutnya")
for i, (a, b) in enumerate([("Pilih paket dan jenjang", "Sekolah menentukan paket dan jenjang yang paling dekat dengan wali muridnya"), ("Tentukan tanggal", "Kami mencocokkan dengan pertemuan wali murid, paling lambat 14 hari sebelum acara"),
                            ("Undangan dan materi", "Kami mengirim undangan digital dan menyesuaikan contoh kasus. Paket 2 dan 3 memulai kuesioner awal"), ("Hari pelaksanaan", "Seminar 2 jam dan pembagian kartu saku"),
                            ("Setelah acara", "Rekap kepuasan untuk semua paket. Paket 3 ditambah tanya jawab online dan ringkasan")]):
    y = 1.8 + i * 0.78
    box(s, ML, y, 0.6, 0.62, [str(i + 1)], fill=GOLD, line=None, size=16, color=NAVY, bold=True, anchor="m", align="c", r=0.1, pad=0, after=0)
    box(s, ML + 0.7, y, 6.9, 0.62, [f"**{a}.** {b}"], fill=SOFT, size=11.5, anchor="m", pad=0.15, after=0)
box(s, 8.5, 1.8, 4.2, 3.8, [("Kontak program", 11, True, GOLD), ("[ISI TIM: nama, jabatan, nomor WhatsApp]", 12, False, WHITE), ("", 6), ("partnership@sanggabiz.com", 13, True, WHITE), ("WhatsApp 0877-7413-4288", 13, False, WHITE), ("www.sanggabiz.com", 13, False, WHITE)], fill=NAVY, line=None, pad=0.3, after=5)
text(s, ML, 6.0, CW, 0.7, ["Rujukan: UGM, 24 Oktober 2022. Hasil Survei I-NAMHS: Satu dari Tiga Remaja Indonesia Memiliki Masalah Kesehatan Mental. https://ugm.ac.id/id/berita/23086-hasil-survei-i-namhs-satu-dari-tiga-remaja-indonesia-memiliki-masalah-kesehatan-mental"], size=9, color=MUTED)

os.makedirs(os.path.dirname(OUT), exist_ok=True)
prs.save(OUT); print("ditulis:", OUT, NO[0], "slide")
