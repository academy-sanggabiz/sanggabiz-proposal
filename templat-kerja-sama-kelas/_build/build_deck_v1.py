"""Templat deck konsep kerja sama pembukaan kelas Sanggabiz (umum, bisa dipakai untuk mitra mana pun).

Pola berasal dari proyek Modernpreneur, konsep v11, dan dibakukan di STANDAR-PROPOSAL-KERJA-SAMA-KELAS.md.
Semua bentuk dibuat sebagai objek PowerPoint asli supaya tim bisa mengubah teksnya langsung.
Tempat isian ditulis [ISI TIM: ...] dengan stabilo kuning.

Jalankan: python3 build_deck.py
"""
import copy
import re
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

HERE = Path(__file__).resolve().parent
OUT = HERE.parent / "v1 Templat Konsep Kerja Sama Pembukaan Kelas - Sanggabiz.pptx"

NAVY = RGBColor(0x0B, 0x39, 0x6D)
NAVY_L = RGBColor(0xDC, 0xE6, 0xF2)
GOLD = RGBColor(0xFF, 0xC0, 0x0C)
GOLD_L = RGBColor(0xFF, 0xF4, 0xCC)
INK = RGBColor(0x1D, 0x1D, 0x1F)
MUTED = RGBColor(0x5C, 0x5F, 0x66)
BG = RGBColor(0xF5, 0xF8, 0xFC)
LINE = RGBColor(0xC9, 0xD2, 0xDE)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GO, GO_L = RGBColor(0x1F, 0x7A, 0x4D), RGBColor(0xE3, 0xF2, 0xEA)
MID, MID_L = RGBColor(0xB7, 0x79, 0x1F), RGBColor(0xFD, 0xF1, 0xDC)
STOP, STOP_L = RGBColor(0xB4, 0x23, 0x18), RGBColor(0xFC, 0xE8, 0xE6)
FONT = "Arial"

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]
nomor = [0]


# ---------- alat bantu ----------
def _highlight(run):
    rpr = run._r.get_or_add_rPr()
    hl = etree.SubElement(rpr, qn("a:highlight"))
    clr = etree.SubElement(hl, qn("a:srgbClr"))
    clr.set("val", "FFF200")


def isi_paragraf(p, teks, size=14, bold=False, color=INK, align=PP_ALIGN.LEFT):
    """Teks biasa, dengan bagian [ISI TIM: ...] diberi stabilo kuning."""
    p.alignment = align
    bagian = re.split(r"(\[ISI TIM:[^\]]*\])", teks)
    for b in bagian:
        if not b:
            continue
        r = p.add_run()
        r.text = b
        f = r.font
        f.name = FONT
        f.size = Pt(size)
        f.bold = bold or b.startswith("[ISI TIM")
        f.color.rgb = INK if b.startswith("[ISI TIM") else color
        if b.startswith("[ISI TIM"):
            _highlight(r)


def tulis(tf, baris, size=14, bold=False, color=INK, align=PP_ALIGN.LEFT, jarak=4):
    """baris: list. Tiap item str atau (str, opsi)."""
    first = True
    for item in baris:
        teks, opsi = (item, {}) if isinstance(item, str) else item
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.space_after = Pt(opsi.get("jarak", jarak))
        isi_paragraf(p, teks, opsi.get("size", size), opsi.get("bold", bold), opsi.get("color", color), opsi.get("align", align))


def teks(slide, x, y, w, h, baris, anchor=MSO_ANCHOR.TOP, **kw):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, m, Inches(0.04))
    tulis(tf, baris, **kw)
    return tb


def kotak(slide, x, y, w, h, fill, baris=None, line=None, bulat=True, anchor=MSO_ANCHOR.TOP, pad=0.15, **kw):
    s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if bulat else MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    if bulat:
        s.adjustments[0] = 0.08
    s.fill.solid()
    s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(1.25)
    s.shadow.inherit = False
    tf = s.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    for m in ("margin_left", "margin_right"):
        setattr(tf, m, Inches(pad))
    for m in ("margin_top", "margin_bottom"):
        setattr(tf, m, Inches(0.1))
    if baris:
        tulis(tf, baris, **kw)
    return s


def panah(slide, x, y, w=0.35, h=0.32, color=MUTED):
    s = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = color
    s.line.fill.background()
    s.shadow.inherit = False
    return s


def catatan(slide, isi):
    slide.notes_slide.notes_text_frame.text = isi


def halaman(judul, sub=None):
    s = prs.slides.add_slide(BLANK)
    nomor[0] += 1
    teks(s, 0.6, 0.35, 10.2, 0.7, [(judul, {"size": 28, "bold": True, "color": NAVY})])
    bar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.62), Inches(1.08), Inches(1.2), Inches(0.07))
    bar.fill.solid()
    bar.fill.fore_color.rgb = GOLD
    bar.line.fill.background()
    if sub:
        teks(s, 0.6, 1.25, 12.0, 0.5, [(sub, {"size": 15, "color": MUTED})])
    tab = kotak(s, 10.95, 0.3, 1.78, 0.55, NAVY, bulat=True)
    s.shapes.add_picture(str(HERE / "assets" / "logo_white.png"), Inches(11.21), Inches(0.45), height=Inches(0.25))
    teks(s, 0.6, 7.0, 9, 0.35, [("Sanggabiz  |  Konsep kerja sama pembukaan kelas", {"size": 10, "color": MUTED})])
    teks(s, 11.7, 7.0, 1.0, 0.35, [(str(nomor[0] + 1), {"size": 10, "color": MUTED, "align": PP_ALIGN.RIGHT})])
    return s


def sembunyikan(slide):
    slide._element.set("show", "0")


# ---------- 1. Sampul ----------
s = prs.slides.add_slide(BLANK)
latar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
latar.fill.solid()
latar.fill.fore_color.rgb = NAVY
latar.line.fill.background()
s.shapes.add_picture(str(HERE / "assets" / "logo_white.png"), Inches(0.8), Inches(0.7), height=Inches(0.45))
teks(s, 0.8, 2.0, 11.5, 0.5, [("KONSEP KERJA SAMA", {"size": 16, "bold": True, "color": GOLD})])
teks(s, 0.8, 2.55, 11.5, 1.6, [("Perjalanan Membuka Kelas Bersama", {"size": 44, "bold": True, "color": WHITE})])
teks(s, 0.8, 3.65, 11.0, 1.0, [("[ISI TIM: nama program atau mitra] bersama Sanggabiz, melangkah setahap demi setahap", {"size": 20, "color": NAVY_L})])
garis = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(4.75), Inches(5.5), Inches(0.06))
garis.fill.solid()
garis.fill.fore_color.rgb = GOLD
garis.line.fill.background()
teks(s, 0.8, 5.1, 11.0, 1.4, [
    ("Disiapkan untuk [ISI TIM: nama dan jabatan pimpinan mitra]", {"size": 16, "color": NAVY_L}),
    ("Diajukan oleh Sanggabiz", {"size": 16, "bold": True, "color": WHITE}),
    ("[ISI TIM: tanggal]", {"size": 16, "color": NAVY_L}),
])
catatan(s, "Pembuka. Sampaikan bahwa ini konsep untuk diskusi pertama. Isinya ide besar dan cara melangkah, belum membahas biaya.")

# ---------- 2. Kenapa ----------
s = halaman("Kenapa kita mulai dari langkah awal", "Yang sudah berjalan kita hargai. Yang baru kita uji bersama lebih dulu")
kartu = [
    ("Yang sudah berjalan", NAVY_L, NAVY, ["[ISI TIM: program mitra yang sudah berjalan, misalnya kelas online sejak 6 tahun]", "Program ini sudah terbukti diminati audiensnya."]),
    ("Yang baru", GOLD_L, NAVY, ["Format kelas yang baru, misalnya kelas tatap muka.", "Menjalankannya bersama Sanggabiz, dengan jaringan kedua pihak."]),
    ("Karena itu", BG, NAVY, ["Kita uji kecocokannya dulu dengan satu langkah awal, sebelum tempat disewa atau kelas besar dibuka."]),
]
for i, (judul, fill, warna, isi) in enumerate(kartu):
    x = 0.6 + i * 4.1
    kotak(s, x, 1.95, 3.85, 2.55, fill, [(judul, {"size": 18, "bold": True, "color": warna, "jarak": 10})] + [(t, {"size": 14}) for t in isi])
    if i < 2:
        panah(s, x + 3.86, 3.05, 0.22, 0.3)
teks(s, 0.6, 4.75, 12, 0.4, [("Tiga hal yang ingin kita jawab bersama", {"size": 16, "bold": True, "color": NAVY})])
tanya = [
    "Apakah cara kerja bersama Sanggabiz cocok untuk audiens [ISI TIM: mitra]?",
    "Apakah programnya menarik audiens kedua pihak?",
    "Berapa peminat yang siap ikut kelas berikutnya di [ISI TIM: kota]?",
]
for i, t in enumerate(tanya):
    x = 0.6 + i * 4.1
    b = kotak(s, x, 5.25, 3.85, 1.4, WHITE, line=LINE)
    tulis(b.text_frame, [(f"{i + 1}", {"size": 22, "bold": True, "color": GOLD, "jarak": 2}), (t, {"size": 13})])
catatan(s, "Tekankan bahwa kita tidak meragukan program mitra. Yang diuji adalah hal yang baru: format baru dan kerja sama dengan Sanggabiz.")

# ---------- 3. Gambaran perjalanan ----------
s = halaman("Gambaran perjalanan", "Tiga langkah. Di antara langkah ada titik keputusan yang kita putuskan bersama")
langkah = [
    ("Langkah 1", "Langkah awal", "[ISI TIM: bentuk, misalnya satu kelas online satu malam]", NAVY),
    ("Titik keputusan", "Lanjut, ubah cara, atau berhenti dulu", "", None),
    ("Langkah 2", "Kelas utama", "[ISI TIM: bentuk, misalnya workshop tatap muka sehari di kota sasaran]", NAVY),
    ("Titik keputusan", "Lanjut, ubah cara, atau berhenti dulu", "", None),
    ("Langkah 3", "Program lanjutan", "[ISI TIM: bentuk, misalnya coaching kelompok dan pendampingan]", NAVY),
]
x = 0.6
for label, judul, isi, warna in langkah:
    if warna:
        w = 2.75
        b = kotak(s, x, 2.05, w, 2.9, BG, line=LINE)
        head = kotak(s, x, 2.05, w, 0.95, NAVY, bulat=True)
        tulis(head.text_frame, [(label, {"size": 12, "bold": True, "color": GOLD, "jarak": 0}), (judul, {"size": 18, "bold": True, "color": WHITE})])
        teks(s, x + 0.12, 3.12, w - 0.24, 1.7, [(isi, {"size": 13})])
    else:
        w = 1.45
        g = kotak(s, x, 2.25, w, 2.5, WHITE, line=NAVY)
        tulis(g.text_frame, [(label, {"size": 11, "bold": True, "color": MUTED, "align": PP_ALIGN.CENTER, "jarak": 6})])
        for j, (c, cl, lab) in enumerate([(GO, GO_L, "Lanjut"), (MID, MID_L, "Ubah cara"), (STOP, STOP_L, "Berhenti dulu")]):
            kotak(s, x + 0.12, 2.82 + j * 0.6, w - 0.24, 0.48, cl, [(lab, {"size": 11, "bold": True, "color": c, "align": PP_ALIGN.CENTER})], anchor=MSO_ANCHOR.MIDDLE, pad=0.04)
    x += w
    if x < 12.0:
        panah(s, x + 0.02, 3.35, 0.2, 0.3)
        x += 0.25
kotak(s, 0.6, 5.35, 12.1, 1.25, GOLD_L, [
    ("Prinsipnya sederhana", {"size": 15, "bold": True, "color": NAVY, "jarak": 4}),
    ("Setiap langkah baru berjalan bila angka di titik keputusan sebelumnya terpenuhi. Batasnya kita sepakati bersama sebelum langkah awal dibuka.", {"size": 14}),
], anchor=MSO_ANCHOR.MIDDLE)
catatan(s, "Jelaskan alurnya dari kiri ke kanan. Titik keputusan membuat setiap langkah aman untuk kedua pihak, karena kita tidak membuka langkah berikutnya sebelum angkanya mendukung.")

# ---------- 4. Langkah awal ----------
s = halaman("Langkah awal: satu kelas bersama", "Satu kelas dengan dua tugas")
kotak(s, 0.6, 1.95, 5.95, 3.3, NAVY_L, [
    ("1. Patokan", {"size": 22, "bold": True, "color": NAVY, "jarak": 10}),
    ("Angka dari kelas ini kita catat bersama dan kita pakai untuk merencanakan kelas utama.", {"size": 15, "jarak": 8}),
    ("Rencana berikutnya memakai angka audiens sendiri, bukan perkiraan.", {"size": 15}),
])
kotak(s, 6.75, 1.95, 5.95, 3.3, GOLD_L, [
    ("2. Pintu pendaftaran", {"size": 22, "bold": True, "color": NAVY, "jarak": 10}),
    ("Di akhir kelas, peserta diajak mengamankan kursi kelas utama lebih awal.", {"size": 15, "jarak": 8}),
    ("Jumlah peminat yang sudah memastikan kursinya menjadi ukuran utama di titik keputusan.", {"size": 15}),
])
info = [("Bentuk", "[ISI TIM: misalnya kelas online, satu malam]"), ("Waktu", "[ISI TIM: bulan dan tahun]"), ("Pengajar", "[ISI TIM: nama pengajar dari mitra]"), ("Tema", "[ISI TIM: tema, dipilih dari survei minat]")]
for i, (k, v) in enumerate(info):
    x = 0.6 + i * 3.05
    kotak(s, x, 5.5, 2.9, 1.15, BG, [(k, {"size": 12, "bold": True, "color": MUTED, "jarak": 2}), (v, {"size": 13})], line=LINE)
catatan(s, "Langkah awal bukan menguji apakah orang mau belajar dari mitra. Itu sudah terbukti. Yang kita lihat adalah kerja sama yang baru dan peminat kelas berikutnya.")

# ---------- 5. Yang dipelajari ----------
s = halaman("Yang kita pelajari dari langkah awal", "Enam angka yang kita catat dan kegunaannya untuk langkah berikutnya")
patokan = [
    ("Jumlah peserta dan asal kotanya", "Memilih kota dan ukuran kelas utama"),
    ("Peserta yang datang lewat jaringan Sanggabiz", "Melihat peran promosi Sanggabiz dan membagi kerja pemasaran"),
    ("Harga yang dirasa pas oleh peserta", "Menentukan harga kelas utama dan program lanjutan"),
    ("Cara promosi yang paling berhasil", "Memilih cara promosi kelas utama"),
    ("Kehadiran dan kepuasan peserta", "Menilai kecocokan materi dan cara mengajar"),
    ("Peminat kelas utama", "Memutuskan kapan dan sebesar apa kelas utama dibuka"),
]
for i, (a, b) in enumerate(patokan):
    col, row = i % 3, i // 3
    x, y = 0.6 + col * 4.1, 1.95 + row * 2.4
    kotak(s, x, y, 3.85, 2.2, BG, [(f"{i + 1}", {"size": 20, "bold": True, "color": GOLD, "jarak": 2}), (a, {"size": 15, "bold": True, "color": NAVY, "jarak": 8}), ("Dipakai untuk: " + b, {"size": 13, "color": MUTED})], line=LINE)
catatan(s, "Angka nomor 2 penting untuk Sanggabiz: dengan tautan pendaftaran terpisah, kita tahu berapa peserta yang datang lewat jaringan Sanggabiz.")

# ---------- 6. Titik keputusan ----------
s = halaman("Titik keputusan", "Kita berhenti sejenak, melihat angka, lalu memutuskan bersama")
pilihan = [
    ("Lanjut", GO, GO_L, "Angka mencapai batas yang disepakati.", "Langkah berikutnya kita jalankan sesuai rencana."),
    ("Ubah cara", MID, MID_L, "Angka mendekati batas.", "Kita sesuaikan: kelas dibuat lebih ringkas, waktunya digeser, atau tema dan caranya diganti."),
    ("Berhenti dulu", STOP, STOP_L, "Angka jauh di bawah batas.", "Langkah berikutnya ditunda. Langkah awal bisa diulang dengan cara lain, lalu kita lihat lagi bersama."),
]
for i, (judul, c, cl, kapan, apa) in enumerate(pilihan):
    x = 0.6 + i * 4.1
    b = kotak(s, x, 1.95, 3.85, 3.4, cl)
    tulis(b.text_frame, [(judul, {"size": 22, "bold": True, "color": c, "jarak": 10}), ("Bila: " + kapan, {"size": 15, "bold": True, "jarak": 8}), (apa, {"size": 14})])
kotak(s, 0.6, 5.6, 12.1, 1.05, NAVY_L, [("Batas di setiap titik kita sepakati bersama sebelum langkah awal dibuka. Selain angka utama, kita juga melihat kepuasan peserta dan peserta dari jaringan Sanggabiz untuk memilih cara.", {"size": 14})], anchor=MSO_ANCHOR.MIDDLE)
catatan(s, "Di konsep, batas ditulis tanpa angka. Angka batas dihitung dari titik impas setiap kelas dan dibahas setelah ide besar disepakati.")

# ---------- 7. Peran ----------
s = halaman("Peran masing-masing", "Dikerjakan bersama, dengan pembagian yang jelas")
baris_peran = [
    ("Langkah", "[ISI TIM: nama mitra]", "Sanggabiz"),
    ("Persiapan", "Berbagi data audiens dan pelanggan, menyetujui tema dan halaman pendaftaran", "Mempelajari data, menyusun survei minat, merancang kelas dan halaman pendaftaran"),
    ("Langkah awal", "Mengajar, menyapa audiens, mengundang pelanggan lama", "Mengajak jaringan dan alumni Sanggabiz, mengurus pendaftaran dan jalannya kelas, mencatat angka patokan"),
    ("Kelas utama", "Mengajar", "Menyiapkan dan menjalankan acara, mendampingi peserta, survei peserta"),
    ("Program lanjutan", "Mendampingi peserta", "Pengaturan pertemuan, pengelolaan grup pendampingan, laporan"),
    ("Titik keputusan", "Memutuskan bersama", "Menyiapkan laporan angka dan usulan langkah"),
]
tbl = s.shapes.add_table(len(baris_peran), 3, Inches(0.6), Inches(1.9), Inches(12.1), Inches(4.7)).table
lebar = [2.3, 4.9, 4.9]
for j, w in enumerate(lebar):
    tbl.columns[j].width = Inches(w)
for i, row in enumerate(baris_peran):
    for j, val in enumerate(row):
        c = tbl.cell(i, j)
        c.fill.solid()
        c.fill.fore_color.rgb = NAVY if i == 0 else (NAVY_L if j == 0 else (WHITE if i % 2 else BG))
        tf = c.text_frame
        tf.word_wrap = True
        c.margin_left = c.margin_right = Inches(0.12)
        c.margin_top = c.margin_bottom = Inches(0.08)
        tf.paragraphs[0].text = ""
        isi_paragraf(tf.paragraphs[0], val, size=14 if i == 0 else 13, bold=(i == 0 or j == 0), color=WHITE if i == 0 else (NAVY if j == 0 else INK))
catatan(s, "Pembagian ini bisa disesuaikan dengan kekuatan mitra. Yang penting setiap pekerjaan punya pemilik yang jelas.")

# ---------- 8. Prinsip ----------
s = halaman("Prinsip kerja sama", "Perjalanan ini milik kedua pihak")
prinsip = [
    ("Bersama", "Dikerjakan bersama, diputuskan bersama."),
    ("Setahap demi setahap", "Langkah berikutnya berjalan setelah titik keputusan terpenuhi."),
    ("Angka nyata", "Keputusan diambil dari angka, bukan perkiraan."),
    ("Peran jelas", "Mitra memegang materi dan panggung, Sanggabiz memegang persiapan dan jalannya kelas."),
    ("Data milik bersama", "Peserta datang dari jaringan kedua pihak. Cara memakai dan menjaganya disepakati bersama."),
    ("Laporan terbuka", "Angka disampaikan terbuka di setiap titik keputusan."),
    ("Bisa diulang", "Semua yang dipelajari dicatat untuk kota atau tema lain."),
    ("Terbuka untuk masukan", "Konsep ini titik awal. Usulan mitra sangat kami harapkan."),
]
for i, (judul, isi) in enumerate(prinsip):
    col, row = i % 4, i // 4
    x, y = 0.6 + col * 3.07, 1.95 + row * 2.4
    kotak(s, x, y, 2.87, 2.2, BG if row == 0 else GOLD_L, [(f"{i + 1}. {judul}", {"size": 15, "bold": True, "color": NAVY, "jarak": 8}), (isi, {"size": 13})], line=LINE)
catatan(s, "Prinsip nomor 5: data peserta milik bersama karena peserta datang dari jaringan kedua pihak. Prinsip nomor 8: ajak mitra memberi masukan.")

# ---------- 9. Dibahas setelah ide besar disepakati ----------
s = halaman("Dibahas setelah ide besar disepakati", "Supaya diskusi pertama fokus pada arah, hal biaya dan teknis kita bahas sesudahnya")
hal = [
    ("Promosi berbayar", "Perlu atau tidak, seberapa besar, siapa yang menalangi"),
    ("Platform kelas online", "Memakai akun yang sudah ada atau perlu berlangganan"),
    ("Pendaftaran dan pembayaran peserta", "Platform yang dipakai dan potongannya"),
    ("Tempat dan konsumsi kelas utama", "Pilihan tempat dan cara menyesuaikan dengan jumlah peserta"),
    ("Jasa tim Sanggabiz", "Bentuk dan besarnya di setiap langkah"),
    ("Pembagian hasil", "Untuk setiap langkah"),
    ("Tanda jadi peserta", "Besarnya dan cara pengembaliannya bila kelas batal"),
    ("Pengelolaan data bersama", "Cara memakai, menyimpan, dan menjaga data peserta"),
]
for i, (a, b) in enumerate(hal):
    col, row = i % 2, i // 2
    x, y = 0.6 + col * 6.1, 1.9 + row * 1.12
    kotak(s, x, y, 5.95, 0.98, WHITE, [(a, {"size": 15, "bold": True, "color": NAVY, "jarak": 2}), (b, {"size": 13, "color": MUTED})], line=LINE, anchor=MSO_ANCHOR.MIDDLE)
teks(s, 0.6, 6.45, 12.1, 0.45, [("Daftar ini bisa bertambah sesuai masukan [ISI TIM: mitra]. Hitungan awalnya sudah kami siapkan dan siap dibawa saat diskusi.", {"size": 13, "color": MUTED})])
catatan(s, "Bila mitra bertanya soal biaya, sampaikan bahwa hitungan awal sudah ada dan akan dibahas setelah ide besarnya disepakati. Bawa proposal lengkap sebagai cadangan.")

# ---------- 10. Langkah berikutnya ----------
s = halaman("Langkah berikutnya", "Dari diskusi konsep sampai langkah awal berjalan")
urut = [
    ("Diskusi konsep", "[ISI TIM: waktu]"),
    ("Berbagi data dengan perjanjian kerahasiaan", "[ISI TIM: waktu]"),
    ("Menyepakati tema dan batas titik keputusan", "[ISI TIM: waktu]"),
    ("Membahas biaya dan teknis", "[ISI TIM: waktu]"),
    ("Langkah awal berjalan", "[ISI TIM: waktu]"),
]
for i, (a, b) in enumerate(urut):
    x = 0.6 + i * 2.46
    shp = s.shapes.add_shape(MSO_SHAPE.CHEVRON if i else MSO_SHAPE.PENTAGON, Inches(x), Inches(2.3), Inches(2.5), Inches(1.0))
    shp.fill.solid()
    shp.fill.fore_color.rgb = NAVY if i < 4 else GOLD
    shp.line.fill.background()
    shp.shadow.inherit = False
    tf = shp.text_frame
    tf.word_wrap = True
    tulis(tf, [(str(i + 1), {"size": 22, "bold": True, "color": WHITE if i < 4 else NAVY, "align": PP_ALIGN.CENTER})])
    teks(s, x + 0.1, 3.5, 2.25, 1.4, [(a, {"size": 14, "bold": True, "color": NAVY, "jarak": 6}), (b, {"size": 13})])
kotak(s, 0.6, 5.35, 12.1, 1.25, BG, [("Setelah langkah awal, kita bertemu lagi di titik keputusan pertama untuk melihat angkanya bersama.", {"size": 15})], line=LINE, anchor=MSO_ANCHOR.MIDDLE)
catatan(s, "Isi waktu sesuai kesepakatan di rapat. Usahakan langkah awal berjalan 4 sampai 6 minggu setelah diskusi konsep.")

# ---------- 11. Kontak ----------
s = prs.slides.add_slide(BLANK)
latar = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
latar.fill.solid()
latar.fill.fore_color.rgb = NAVY
latar.line.fill.background()
s.shapes.add_picture(str(HERE / "assets" / "logo_white.png"), Inches(0.8), Inches(0.7), height=Inches(0.45))
teks(s, 0.8, 2.3, 11.5, 1.0, [("Mari kita diskusikan bersama", {"size": 40, "bold": True, "color": WHITE})])
teks(s, 0.8, 3.4, 11.5, 0.8, [("Kami menantikan masukan dan usulan untuk perjalanan ini.", {"size": 20, "color": NAVY_L})])
teks(s, 0.8, 4.6, 11.5, 1.8, [
    ("[ISI TIM: nama penanggung jawab, jabatan, nomor WhatsApp]", {"size": 16, "color": WHITE, "jarak": 8}),
    ("WhatsApp 0877-7413-4288  |  partnership@sanggabiz.com  |  www.sanggabiz.com", {"size": 16, "color": NAVY_L}),
])
catatan(s, "Penutup. Ajak mitra menyampaikan masukan, lalu sepakati waktu langkah berikutnya.")

# ---------- 12. Petunjuk untuk tim (slide tersembunyi) ----------
s = halaman("Untuk tim: cara memakai templat ini", "Slide ini disembunyikan dan tidak tampil saat presentasi")
petunjuk = [
    "Cari semua tulisan berstabilo kuning [ISI TIM: ...] dan ganti dengan data mitra.",
    "Isi bentuk langkah 1 sampai 3 sesuai program mitra. Contoh: kelas online, workshop tatap muka, coaching.",
    "Jangan menulis angka biaya di deck ini. Biaya dibahas setelah ide besar disepakati, memakai proposal lengkap.",
    "Sebelum diskusi, siapkan hitungan awal (titik impas, skenario hasil tiap pihak) sebagai cadangan.",
    "Ikuti STANDAR-PROPOSAL-KERJA-SAMA-KELAS.md di repo sanggabiz-proposal. Contoh nyata: folder modernpreneur/, konsep v11 dan proposal v8.",
    "Simpan deck mitra di folder proyek mitra itu, jangan menimpa templat ini.",
]
b = kotak(s, 0.6, 1.95, 12.1, 4.7, BG, line=LINE)
tulis(b.text_frame, [(f"{i + 1}. {t}", {"size": 16, "jarak": 12}) for i, t in enumerate(petunjuk)])
sembunyikan(s)
catatan(s, "Slide petunjuk untuk tim. Tersembunyi saat presentasi.")

prs.save(OUT)
print("ditulis:", OUT)
