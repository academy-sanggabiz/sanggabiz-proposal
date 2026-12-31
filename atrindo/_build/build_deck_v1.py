#!/usr/bin/env python3
"""Pembangun proposal pelatihan manajer PT Atrindo Asia Global, trainer Dwi Andi Rohmatika.

Bentuk halaman menyalin rujukan silabus Sanggabiz (Tipe 4), lalu digabung dengan slide pembuka 1-8.
Jalankan dari akar repo:
    node atrindo/_build/render_lembar.js
    python3 atrindo/_build/build_deck_v1.py
"""
import copy
import os
import sys
import tempfile

from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tools"))
from gabung_proposal import gabung  # noqa: E402

TPL = os.path.join(ROOT, "reference", "format-standar", "05-silabus-satu-hari-rujukan.pptx")
ASSET = os.path.join(ROOT, "atrindo", "_build", "assets")
OUT = os.path.join(ROOT, "atrindo", "proposal", "v1 Proposal Pelatihan Manajer - PT Atrindo Asia Global.pptx")

prs = Presentation(TPL)
REF = list(prs.slides)
R_RUNDOWN, R_MODUL, R_DIDAPAT, R_ASET, R_BIAYA = REF[0], REF[1], REF[4], REF[5], REF[6]
N_REF = len(REF)
CHROME = 15
TEAL, BIRU, NAVY, UNGU = "15908F", "145B78", "13314F", "6D4BB8"
KIRI = PP_ALIGN.LEFT


# ------------------------------------------------------------------ utilitas (dari asia-pramulia/_build)
def _next_id(slide):
    ids = [int(e.get("id")) for e in slide.shapes._spTree.iter(qn("p:cNvPr"))]
    return max(ids + [1]) + 1


def copy_shape(shape, dst):
    el = copy.deepcopy(shape._element)
    for blip in el.iter(qn("a:blip")):
        rid = blip.get(qn("r:embed"))
        part = shape.part.related_part(rid)
        blip.set(qn("r:embed"), dst.part.relate_to(part, RT.IMAGE))
    for c in el.iter(qn("p:cNvPr")):
        c.set("id", str(_next_id(dst)))
    dst.shapes._spTree.insert_element_before(el, "p:extLst")
    return dst.shapes[-1]


def new_slide(src, upto=None, skip=()):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    for i, sh in enumerate(src.shapes):
        if upto is not None and i >= upto:
            break
        if sh.name in skip:
            continue
        copy_shape(sh, s)
    return s


def find(slide, name):
    for sh in slide.shapes:
        if sh.name == name:
            return sh
    raise KeyError(name)


def move(sh, x=None, y=None, w=None, h=None):
    if x is not None:
        sh.left = Inches(x)
    if y is not None:
        sh.top = Inches(y)
    if w is not None:
        sh.width = Inches(w)
    if h is not None:
        sh.height = Inches(h)


# ------------------------------------------------------------------ utilitas teks
def _highlight(run_el):
    """Stabilo kuning untuk penanda [ISI TIM: ...] sesuai ATURAN-PENULISAN.md."""
    rpr = run_el.find(qn("a:rPr"))
    hl = rpr.makeelement(qn("a:highlight"), {})
    clr = hl.makeelement(qn("a:srgbClr"), {"val": "FFFF00"})
    hl.append(clr)
    latin = rpr.find(qn("a:latin"))
    if latin is not None:
        latin.addprevious(hl)
    else:
        rpr.append(hl)


def _split_isi_tim(p):
    for r in list(p.findall(qn("a:r"))):
        t = r.find(qn("a:t")).text or ""
        if "[ISI TIM" not in t:
            continue
        a = t.index("[ISI TIM")
        b = t.index("]", a) + 1
        parts = [(t[:a], False), (t[a:b], True), (t[b:], False)]
        prev = r
        for txt, mark in parts:
            if not txt:
                continue
            nr = copy.deepcopy(r)
            nr.find(qn("a:t")).text = txt
            if mark:
                _highlight(nr)
            prev.addnext(nr)
            prev = nr
        r.getparent().remove(r)


def set_paras(txbody, items):
    """Ganti isi paragraf dengan tetap memakai format paragraf rujukan.

    items: daftar paragraf. Satu paragraf berupa str (satu run) atau list str (run berurutan).
    Paragraf ke-i memakai paragraf rujukan ke-i, atau paragraf rujukan terakhir bila kurang.
    """
    ps = txbody.findall(qn("a:p"))
    for p in ps:
        txbody.remove(p)
    for i, item in enumerate(items):
        p = copy.deepcopy(ps[min(i, len(ps) - 1)])
        runs = p.findall(qn("a:r"))
        texts = [item] if isinstance(item, str) else list(item)
        for r in runs:
            p.remove(r)
        if not runs:
            txbody.append(p)
            continue
        anchor = p.find(qn("a:endParaRPr"))
        for j, t in enumerate(texts):
            r = copy.deepcopy(runs[min(j, len(runs) - 1)])
            r.find(qn("a:t")).text = t
            if anchor is not None:
                anchor.addprevious(r)
            else:
                p.append(r)
        _split_isi_tim(p)
        txbody.append(p)


def set_text(shape, items):
    set_paras(shape.text_frame._txBody, items if isinstance(items, list) else [items])


def header(slide, judul, sub):
    set_text(find(slide, "TextBox 4"), judul)
    set_text(find(slide, "TextBox 5"), sub)


# ------------------------------------------------------------------ utilitas tabel
def rebuild_table(tbl_shape, rows, templates, widths=None):
    """rows: daftar (kunci_template, [isi sel]). Isi sel: str, list paragraf, atau dict."""
    tbl = tbl_shape.table._tbl
    trs = tbl.findall(qn("a:tr"))
    tpl = {k: copy.deepcopy(trs[i]) for k, i in templates.items()}
    for tr in trs[1:]:
        tbl.remove(tr)
    for key, cells in rows:
        tr = copy.deepcopy(tpl[key])
        for tc, val in zip(tr.findall(qn("a:tc")), cells):
            if val is None:
                continue
            bold = None
            if isinstance(val, dict):
                bold = val.get("bold")
                val = val["text"]
            set_paras(tc.find(qn("a:txBody")), val if isinstance(val, list) else [val])
            if bold is not None:
                for rpr in tc.iter(qn("a:rPr")):
                    rpr.set("b", "1" if bold else "0")
        tbl.append(tr)
    if widths:
        for gc, w in zip(tbl.find(qn("a:tblGrid")).findall(qn("a:gridCol")), widths):
            gc.set("w", str(int(Inches(w))))
    return tbl


def set_header_row(tbl_shape, labels):
    tr = tbl_shape.table._tbl.findall(qn("a:tr"))[0]
    for tc, lab in zip(tr.findall(qn("a:tc")), labels):
        set_paras(tc.find(qn("a:txBody")), [lab])


def text(slide, x, y, w, h, t, size, color="111111", bold=False, font="Inter", align=PP_ALIGN.CENTER):
    tf = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)).text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = t
    f = r.font
    f.size, f.bold, f.name = Pt(size), bold, font
    f.color.rgb = RGBColor.from_string(color)


def cards(judul, sub, isi, catatan):
    """Halaman tiga kartu dan satu kotak catatan."""
    s = new_slide(R_DIDAPAT)
    header(s, judul, sub)
    for (tj, ti), (head_, butir) in zip(
            [("TextBox 19", "TextBox 20"), ("TextBox 24", "TextBox 25"), ("TextBox 29", "TextBox 30")], isi):
        set_text(find(s, tj), head_)
        set_text(find(s, ti), [["•  ", b] for b in butir])
    set_text(find(s, "TextBox 32"), [list(catatan)])
    return s


def besarkan(tabel_, f):
    """Perbesar huruf tabel rujukan karena isinya lebih ringkas."""
    for n in tabel_._element.iter(qn("a:rPr"), qn("a:endParaRPr")):
        if n.get("sz"):
            n.set("sz", str(int(int(n.get("sz")) * f)))


def rundown(judul, sub, gambaran, angka, rows):
    s = new_slide(R_RUNDOWN)
    header(s, judul, sub)
    set_text(find(s, "TextBox 16"), gambaran)
    for (nb, db), (a, lab, d) in zip(
            [("TextBox 18", "TextBox 19"), ("TextBox 21", "TextBox 22"), ("TextBox 24", "TextBox 25")], angka):
        set_text(find(s, nb), [a, lab])
        set_text(find(s, db), d)
    out, n = [], 0
    for jam, keg, isi in rows:
        if not isi:
            out.append(("rehat", [jam, keg, ""]))
        else:
            out.append(("a" if n % 2 == 0 else "b", [jam, keg, isi]))
            n += 1
    rebuild_table(find(s, "Table 26"), out, {"a": 1, "b": 2, "rehat": 5})
    besarkan(find(s, "Table 26"), 1.2)
    for baris in find(s, "Table 26").table.rows:
        baris.height = Inches(0.345)


def modul(judul, baris):
    s = new_slide(R_MODUL)
    header(s, judul, "Apa yang dipelajari, apa yang dilakukan peserta, dan apa hasilnya.")
    rows = [("a" if k == 0 else "b", [
        [lab, nama, jam], ["• " + t for t in pelajari], ["• " + t for t in giat],
        [["Alat: ", alat], ["Media: ", media]], hasil])
        for k, (lab, nama, jam, pelajari, giat, alat, media, hasil) in enumerate(baris)]
    rebuild_table(find(s, "Table 16"), rows, {"a": 1, "b": 2})
    besarkan(find(s, "Table 16"), 1.15)


def kotak(slide, x, y, w, h, isi, garis=None, bentuk=MSO_SHAPE.ROUNDED_RECTANGLE, sudut=0.05):
    sh = slide.shapes.add_shape(bentuk, Inches(x), Inches(y), Inches(w), Inches(h))
    if bentuk == MSO_SHAPE.ROUNDED_RECTANGLE:
        sh.adjustments[0] = sudut
    for e in sh._element.iter(qn("a:effectRef")):
        e.set("idx", "0")
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor.from_string(isi)
    if garis:
        sh.line.color.rgb = RGBColor.from_string(garis)
        sh.line.width = Pt(1)
    else:
        sh.line.fill.background()
    return sh


def kosong(judul, sub_):
    s = new_slide(R_DIDAPAT, upto=CHROME)
    header(s, judul, sub_)
    return s


def tabel(slide, x, y, lebar, tinggi, rows, size=11):
    """Tabel bebas kolom dengan gaya rujukan: kepala teal, kolom pertama teal muda."""
    t = slide.shapes.add_table(len(rows), len(lebar), Inches(x), Inches(y),
                               Inches(sum(lebar)), Inches(tinggi * len(rows))).table
    for c, w in zip(t.columns, lebar):
        c.width = Inches(w)
    for i, row in enumerate(rows):
        t.rows[i].height = Inches(tinggi)
        for j, v in enumerate(row):
            c = t.cell(i, j)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            c.fill.solid()
            c.fill.fore_color.rgb = RGBColor.from_string(
                TEAL if i == 0 else "D7ECEC" if j == 0 else "FFFFFF" if i % 2 else "F2F8F9")
            r = c.text_frame.paragraphs[0].add_run()
            r.text = v
            r.font.size, r.font.name, r.font.bold = Pt(size), "Inter", i == 0 or j == 0
            r.font.color.rgb = RGBColor.from_string("FFFFFF" if i == 0 else NAVY if j == 0 else "222222")
    return t


# ---------------- 9. kebutuhan
cards("YANG KAMI PAHAMI DARI KEBUTUHAN ATRINDO",
      "Pelatihan tatap muka untuk 5 - 7 manajer di Jakarta Selatan, selama 2 atau 3 hari.",
      [("Pesertanya manajer", ["Mereka memimpin tim sekaligus mengejar target",
                               "Keputusan mereka memengaruhi penjualan, layanan di lapangan, dan biaya",
                               "Kelompok 5 - 7 orang memberi ruang untuk membahas kasus tiap peserta"]),
       ("Tujuh topik, satu alur", ["Tujuh topik wajib dibahas semuanya",
                                   "Tiap topik menghasilkan satu bagian dari rencana kerja peserta",
                                   "Hasil satu sesi dipakai di sesi berikutnya"]),
       ("Kasus dekat dengan pekerjaan", ["Contoh memakai situasi usaha pengendalian hama",
                                         "Misalnya perpanjangan kontrak, keluhan pelanggan, dan keselamatan teknisi",
                                         "Kasus disesuaikan setelah obrolan awal dengan Atrindo"])],
      ["Tujuan akhirnya: ",
       "tiap manajer pulang dengan rencana kerja 90 hari yang sudah dibahas bersama trainer dan rekan sesama manajer."])

# ---------------- 10. kerangka R.E.A.L
s = kosong("KERANGKA R.E.A.L™ DARI DWI ANDI ROHMATIKA",
           "Dari strategi menjadi gerak sehari-hari. Kerangka ini dipakai Ibu Dwi Andi dalam pelatihan dan pendampingannya.")
s.shapes.add_picture(os.path.join(ASSET, "da-bicara.jpg"), Inches(0.67), Inches(1.9), Inches(2.95), Inches(2.86))
text(s, 0.67, 4.85, 2.95, 0.3, "Dwi Andi Rohmatika", 13, NAVY, True, "Montserrat")
text(s, 0.67, 5.14, 2.95, 0.3, "Trainer utama program ini", 10.5, "555555")
REAL = [("R", "Rhythm", "Membangun ritme kerja", TEAL,
         "Tim punya jadwal dan angka yang ditinjau rutin.", "Business Knowledge", "Future Market"),
        ("E", "Execution", "Menjalankan prioritas", BIRU,
         "Prioritas diubah menjadi tindakan yang bisa diukur.", "Sales Management", "Risk Management"),
        ("A", "Alignment", "Menyelaraskan orang", NAVY,
         "Orang, tujuan, dan antarbagian bergerak ke arah yang sama.", "People Management", None),
        ("L", "Leadership", "Memberi contoh", UNGU,
         "Pemimpin jelas, dipercaya, dan bertanggung jawab.", "Growth Mindset", "Leadership")]
for k, (h, nama, indo, warna, arti, t1, t2) in enumerate(REAL):
    x = 3.87 + k * 2.23
    kotak(s, x, 1.9, 2.1, 3.55, "FFFFFF", "CFE0E3")
    kotak(s, x, 1.9, 2.1, 1.12, warna, sudut=0.1)
    text(s, x, 1.88, 2.1, 0.65, h, 32, "FFFFFF", True, "Montserrat")
    text(s, x, 2.56, 2.1, 0.35, nama, 14, "FFFFFF", True, "Montserrat")
    text(s, x + 0.05, 3.1, 2.0, 0.3, indo, 11, warna, True)
    text(s, x + 0.08, 3.4, 1.94, 0.85, arti, 10.5, "222222")
    for m, t in enumerate([t1, t2]):
        if t:
            kotak(s, x + 0.12, 4.42 + m * 0.46, 1.86, 0.38, "D7ECEC", sudut=0.3)
            text(s, x + 0.12, 4.44 + m * 0.46, 1.86, 0.3, t, 10, NAVY, True)
kotak(s, 0.67, 5.72, 12.0, 0.72, "FBF3FE", "E2A9F1", sudut=0.12)
text(s, 0.88, 5.86, 11.58, 0.4, "Tujuh topik dari Atrindo ditempatkan di empat bagian ini. "
     "Peserta mengisi keempat bagiannya sepanjang pelatihan sampai menjadi rencana 90 hari.", 12)

# ---------------- 11. peta topik
s = kosong("PETA TUJUH TOPIK WAJIB", "Semua topik dibahas di kedua opsi. Opsi 3 hari memberi waktu praktik yang lebih panjang.")
PETA = [("1. Managerial / Business Knowledge", "Rhythm", "Angka apa yang perlu saya lihat tiap minggu?", 75, 135, "Hari 1", "Hari 1"),
        ("2. Future Market", "Rhythm", "Ke mana kebutuhan pelanggan kita bergerak?", 75, 150, "Hari 1", "Hari 1"),
        ("3. Sales Management", "Execution", "Bagaimana target dibagi menjadi pekerjaan tim?", 90, 150, "Hari 1", "Hari 2"),
        ("4. Risk Management", "Execution", "Apa yang bisa salah, dan siapa yang mencegahnya?", 75, 105, "Hari 1", "Hari 2"),
        ("5. People Management", "Alignment", "Bagaimana membuat tim jelas tugasnya dan mau berkembang?", 90, 180, "Hari 2", "Hari 2 dan 3"),
        ("6. Growth Mindset", "Leadership", "Bagaimana saya dan tim belajar dari hasil yang meleset?", 60, 75, "Hari 2", "Hari 3"),
        ("7. Leadership", "Leadership", "Contoh apa yang harus terlihat dari saya?", 90, 105, "Hari 2", "Hari 3")]
rows = [["Topik", "Bagian R.E.A.L™", "Pertanyaan yang dijawab", "Opsi 2 hari", "Opsi 3 hari"]]
rows += [[a, b, c, f"{h2}, {m2} menit", f"{h3}, {m3} menit"] for a, b, c, m2, m3, h2, h3 in PETA]
rows += [["Rencana 90 hari", "Keempatnya", "Apa yang saya jalankan mulai minggu depan?", "Hari 2, 75 menit", "Hari 3, 60 menit"]]
tabel(s, 0.67, 1.9, [2.9, 1.4, 4.0, 1.65, 2.05], 0.44, rows, 10.5)
kotak(s, 0.67, 6.14, 12.0, 0.5, "FBF3FE", "E2A9F1", sudut=0.15)
j2, j3 = sum(p[3] for p in PETA), sum(p[4] for p in PETA)
text(s, 0.88, 6.22, 11.58, 0.32, f"Waktu untuk tujuh topik: {str(round(j2/60, 2)).replace('.', ',')} jam pada opsi 2 hari "
     f"dan {j3 // 60} jam pada opsi 3 hari, di luar pembukaan, kuis, dan rehat.", 11.5)

# ---------------- 12-13. rundown opsi 2 hari
rundown("SILABUS OPSI 2 HARI, HARI 1: RHYTHM DAN EXECUTION",
        "5 - 7 manajer, 09.00 - 16.30 WIB, di kantor pusat Atrindo, Wisma Pede, Tebet",
        "Peserta membaca angka dan arah pasar lebih dulu, lalu mengubahnya menjadi target penjualan dan daftar risiko yang dijaga.",
        [("4", "TOPIK", "Business Knowledge, Future Market, Sales, dan Risk Management."),
         ("5 - 7", "PESERTA", "Tiap manajer mendapat giliran membahas kasusnya."),
         ("2", "PENDAMPING", "Trainer utama dan satu fasilitator di ruangan.")],
        [("09.00 - 09.30", "Pembukaan dan kuis awal", "Tiap manajer menyebut satu tantangan terbesar di bagiannya."),
         ("09.30 - 10.45", "Modul 1. Managerial / Business Knowledge", "Membaca laporan sederhana dan memilih angka yang ditinjau rutin."),
         ("10.45 - 11.00", "Rehat", ""),
         ("11.00 - 12.15", "Modul 2. Future Market", "Memetakan perubahan pelanggan dan pesaing, lalu memilih peluang."),
         ("12.15 - 13.15", "Istirahat, salat, dan makan siang", ""),
         ("13.15 - 14.45", "Modul 3. Sales Management", "Membagi target menjadi kegiatan mingguan tim penjualan."),
         ("14.45 - 15.00", "Rehat", ""),
         ("15.00 - 16.15", "Modul 4. Risk Management", "Menyusun peta risiko dan menunjuk penanggung jawabnya."),
         ("16.15 - 16.30", "Rangkuman hari pertama", "Peserta mengisi bagian R dan E di rencana 90 hari.")])
rundown("SILABUS OPSI 2 HARI, HARI 2: ALIGNMENT DAN LEADERSHIP",
        "5 - 7 manajer, 09.00 - 16.30 WIB, di kantor pusat Atrindo, Wisma Pede, Tebet",
        "Hari kedua membahas orang yang menjalankan rencana itu: cara mengarahkan tim, belajar dari kegagalan, dan memberi contoh.",
        [("3", "TOPIK", "People Management, Growth Mindset, dan Leadership."),
         ("Praktik", "BERMAIN PERAN", "Percakapan sulit dengan anggota tim dicoba langsung."),
         ("90 hari", "RENCANA KERJA", "Tiap manajer mempresentasikan rencananya sendiri.")],
        [("09.00 - 09.15", "Pemanasan", "Mengulang hasil hari pertama."),
         ("09.15 - 10.45", "Modul 5. People Management", "Memperjelas tugas tim dan berlatih memberi masukan."),
         ("10.45 - 11.00", "Rehat", ""),
         ("11.00 - 12.00", "Modul 6. Growth Mindset", "Membedah satu target yang meleset tanpa mencari siapa yang salah."),
         ("12.00 - 13.00", "Istirahat, salat, dan makan siang", ""),
         ("13.00 - 14.30", "Modul 7. Leadership", "Mengambil keputusan dalam simulasi dan menerima masukan rekan."),
         ("14.30 - 14.45", "Rehat", ""),
         ("14.45 - 16.00", "Rencana 90 hari", "Presentasi singkat tiap manajer, lalu tanggapan trainer dan rekan."),
         ("16.00 - 16.30", "Kuis akhir, survei, dan penutupan", "Pembagian sertifikat.")])

# ---------------- 14-17. modul
R3 = "Presentasi, diskusi kelompok"


def jam(i):
    return f"{PETA[i][3]} menit (2 hari) atau {PETA[i][4]} menit (3 hari)"


modul("RHYTHM: MODUL 1 DAN 2", [
    ("Modul 1", "Managerial / Business Knowledge", jam(0),
     ["Hubungan penjualan, biaya, laba, dan uang kas", "Tugas manajer: merencanakan, membagi, memantau",
      "Memilih angka yang ditinjau tiap minggu"],
     ["Peserta menerima laporan bulanan sebuah perusahaan contoh.",
      "Berpasangan, mereka mencari tiga hal yang perlu ditanyakan.",
      "Tiap manajer memilih paling banyak lima angka untuk bagiannya.",
      "Mereka menyusun jadwal rapat singkat untuk meninjau angka itu."],
     "Laporan contoh, kalkulator, kertas plano", "Presentasi, latihan membaca laporan",
     "Daftar angka penting dan jadwal rapat rutin tiap bagian."),
    ("Modul 2", "Future Market", jam(1),
     ["Perubahan kebutuhan pelanggan", "Gerak pesaing dan teknologi", "Memilih peluang yang layak dicoba lebih dulu"],
     ["Peserta menempel perubahan yang mereka lihat di lapangan pada peta besar di dinding.",
      "Kelompok memilih dua perubahan yang paling berpengaruh.",
      "Mereka membuat dua cerita: bila pasar naik dan bila pasar turun.",
      "Tiap cerita diberi satu langkah persiapan."],
     "Kertas plano, catatan tempel, stiker", R3,
     "Dua peluang pilihan dan langkah persiapannya."),
])
modul("EXECUTION: MODUL 3 DAN 4", [
    ("Modul 3", "Sales Management", jam(2),
     ["Memecah target tahunan menjadi kegiatan mingguan", "Membaca tahap penawaran sampai kontrak",
      "Menjaga pelanggan agar memperpanjang kontrak"],
     ["Peserta menggambar perjalanan calon pelanggan dari kontak pertama sampai kontrak.",
      "Mereka menandai tahap tempat penawaran paling sering berhenti.",
      "Target contoh dibagi menjadi jumlah kunjungan dan penawaran per minggu.",
      "Satu peserta memimpin rapat penjualan tiruan selama 10 menit."],
     "Papan tahap penjualan, kartu pelanggan, spidol", "Latihan kasus, bermain peran",
     "Papan penjualan dan agenda rapat mingguan tim."),
    ("Modul 4", "Risk Management", jam(3),
     ["Mengenali risiko operasi, keselamatan, pelanggan, dan keuangan", "Menilai mana yang didahulukan",
      "Menetapkan pencegahan dan penanggung jawab"],
     ["Kelompok mendapat kartu kejadian, misalnya keluhan pelanggan besar atau bahan kimia salah simpan.",
      "Mereka menaruh kartu di peta: seberapa sering dan seberapa berat.",
      "Tiga risiko teratas diberi langkah pencegahan.",
      "Tiap langkah diberi nama penanggung jawab dan tanggal cek."],
     "Kartu kejadian, peta risiko besar", "Simulasi, diskusi kelompok",
     "Peta risiko dengan tiga prioritas dan penanggung jawabnya."),
])
modul("ALIGNMENT DAN LEADERSHIP: MODUL 5 DAN 6", [
    ("Modul 5", "People Management", jam(4),
     ["Membuat tugas dan ukuran kerja yang jelas", "Membagi pekerjaan sesuai kemampuan orang",
      "Memberi masukan dan menangani perbedaan pendapat"],
     ["Peserta menulis ulang satu tugas yang sering disalahpahami timnya.",
      "Bertiga, mereka memerankan manajer, anggota tim, dan pengamat.",
      "Manajer memberi masukan atas hasil kerja yang belum sesuai.",
      "Pengamat menyebut kalimat yang membantu, lalu peran bertukar."],
     "Kartu peran, pengatur waktu, lembar catatan", "Bermain peran, diskusi",
     "Pembagian tugas yang jelas dan pengalaman memberi masukan."),
    ("Modul 6", "Growth Mindset", jam(5),
     ["Cara pandang yang mau belajar dan yang menutup diri", "Membahas kegagalan tanpa saling menyalahkan",
      "Mendorong tim berani mencoba"],
     ["Tiap manajer memilih satu target yang pernah meleset.",
      "Rekan bertanya: apa yang terjadi, apa yang dipelajari, apa yang dicoba berikutnya.",
      "Peserta mengganti kalimat yang mematikan ide menjadi pertanyaan.",
      "Mereka memilih satu percobaan yang ringan untuk timnya."],
     "Kartu kalimat, kertas tulis", "Cerita pengalaman, diskusi berpasangan",
     "Satu percobaan tim yang bisa dimulai minggu berikutnya."),
])
modul("LEADERSHIP: MODUL 7 DAN RENCANA 90 HARI", [
    ("Modul 7", "Leadership", jam(6),
     ["Mengenali gaya memimpin diri sendiri", "Mengambil keputusan saat informasi belum lengkap",
      "Membangun kepercayaan dan tanggung jawab"],
     ["Peserta memimpin kelompok dalam situasi mendesak dengan informasi yang datang bertahap.",
      "Setelah keputusan diambil, rekan menyebut apa yang membuat mereka percaya atau ragu.",
      "Trainer membahas pilihan lain yang bisa diambil.",
      "Tiap manajer menulis satu perilaku yang akan ia ubah."],
     "Kartu situasi, pengatur waktu", "Simulasi, umpan balik rekan",
     "Satu komitmen perilaku yang bisa dilihat oleh timnya."),
    ("Penutup", "Rencana 90 hari", "75 menit (2 hari) atau 60 menit (3 hari)",
     ["Menggabungkan hasil tujuh modul", "Memilih prioritas 30, 60, dan 90 hari", "Meminta dukungan yang dibutuhkan"],
     ["Peserta melengkapi empat bagian R.E.A.L™ di lembar rencana.",
      "Tiap manajer mempresentasikan rencananya secara singkat.",
      "Trainer dan rekan memberi satu pertanyaan dan satu saran.",
      "Direksi dapat hadir di sesi ini untuk mendengar langsung."],
     "Lembar rencana 90 hari", "Presentasi peserta",
     "Satu rencana kerja 90 hari untuk tiap manajer."),
])

# ---------------- 18. opsi 3 hari
s = kosong("SILABUS OPSI 3 HARI", "Topik dan kegiatan utamanya sama dengan opsi 2 hari. Waktu tambahan dipakai untuk praktik. Pukul 09.00 - 16.30 WIB.")
HARI3 = [
    ("Hari 1: Rhythm", TEAL, [
        ("09.00 - 09.30", "Pembukaan dan kuis awal", 1), ("09.30 - 10.30", "Modul 1. Business Knowledge", 1),
        ("10.30 - 10.45", "Rehat", 0), ("10.45 - 12.00", "Modul 1. Lanjutan", 1), ("12.00 - 13.00", "Makan siang dan salat", 0),
        ("13.00 - 14.30", "Modul 2. Future Market", 1), ("14.30 - 14.45", "Rehat", 0), ("14.45 - 15.45", "Modul 2. Lanjutan", 1),
        ("15.45 - 16.30", "Mengisi bagian R", 1)],
     "Tambahan: berlatih dengan angka bagian sendiri bila Atrindo mengizinkan."),
    ("Hari 2: Execution dan Alignment", BIRU, [
        ("09.00 - 09.15", "Pemanasan", 1), ("09.15 - 10.30", "Modul 3. Sales Management", 1), ("10.30 - 10.45", "Rehat", 0),
        ("10.45 - 12.00", "Modul 3. Lanjutan", 1), ("12.00 - 13.00", "Makan siang dan salat", 0),
        ("13.00 - 14.45", "Modul 4. Risk Management", 1), ("14.45 - 15.00", "Rehat", 0),
        ("15.00 - 16.30", "Modul 5. People Management", 1)],
     "Tambahan: rapat penjualan tiruan dicoba bergantian oleh semua peserta."),
    ("Hari 3: Alignment dan Leadership", UNGU, [
        ("09.00 - 10.30", "Modul 5. Lanjutan", 1), ("10.30 - 10.45", "Rehat", 0), ("10.45 - 12.00", "Modul 6. Growth Mindset", 1),
        ("12.00 - 13.00", "Makan siang dan salat", 0), ("13.00 - 14.45", "Modul 7. Leadership", 1), ("14.45 - 15.00", "Rehat", 0),
        ("15.00 - 16.00", "Presentasi rencana 90 hari", 1), ("16.00 - 16.30", "Kuis akhir dan penutupan", 1)],
     "Tambahan: percakapan sulit dari pengalaman tiap manajer diperankan."),
]
for k, (judul_, warna, baris, tambah) in enumerate(HARI3):
    x = 0.67 + k * 4.06
    kotak(s, x, 1.85, 3.88, 4.75, "FFFFFF", "CFE0E3", sudut=0.03)
    kotak(s, x, 1.85, 3.88, 0.46, warna, sudut=0.12)
    text(s, x + 0.1, 1.91, 3.7, 0.33, judul_, 13, "FFFFFF", True, "Montserrat")
    for i, (w, t, isi) in enumerate(baris):
        y = 2.42 + i * 0.365
        if isi:
            kotak(s, x + 0.12, y, 3.64, 0.32, "F2F8F9", bentuk=MSO_SHAPE.RECTANGLE)
        text(s, x + 0.12, y + 0.01, 1.25, 0.28, w, 10, NAVY if isi else "888888", align=KIRI)
        text(s, x + 1.33, y + 0.01, 2.45, 0.28, t, 10, "111111" if isi else "888888", bool(isi), align=KIRI)
    kotak(s, x + 0.12, 5.8, 3.64, 0.66, "FBF3FE", "E2A9F1", sudut=0.1)
    text(s, x + 0.17, 5.86, 3.54, 0.55, tambah, 10)

# ---------------- 19. profil trainer
s = kosong("TRAINER UTAMA: DWI ANDI ROHMATIKA", "MBA, Judge Business School, University of Cambridge  |  CEO Sanggabiz")
kotak(s, 0.67, 1.85, 3.0, 4.75, "D7ECEC", sudut=0.04)
pic = s.shapes.add_picture(os.path.join(ASSET, "da-berdiri.png"), Inches(0), Inches(1.98), height=Inches(8.0))
pic.crop_bottom = 1 - 4.62 / 8.0
pic.height = Inches(4.62)
pic.left = Inches(0.67 + 1.5) - pic.width // 2
text(s, 3.95, 1.85, 8.7, 0.75, "Konsultan dan trainer yang menangani perusahaan multinasional, BUMN, lembaga nirlaba, dan pemerintah. "
     "Pelatihannya berfokus pada kepemimpinan yang bisa dijalankan di pekerjaan sehari-hari.", 13, align=KIRI)
for k, (a, b) in enumerate([("400+", "proyek"), ("100+", "organisasi"), ("50+", "korporasi, BUMN, lembaga nirlaba, dan pemerintah")]):
    x = 3.95 + k * 2.94
    kotak(s, x, 2.7, 2.8, 1.08, "F2F8F9", "CFE0E3", sudut=0.1)
    text(s, x, 2.72, 2.8, 0.55, a, 26, TEAL, True, "Montserrat")
    text(s, x, 3.22, 2.8, 0.5, b, 10.5, "333333")
rows = [["Bidang yang diajarkan", "Contoh topik Ibu Dwi Andi", "Dipakai di program ini"],
        ["Kepemimpinan dan orang", "Leadership for 1st Time Managers, Job Description and KPI, Relationship Management", "Modul 5, 6, 7"],
        ["Bisnis dan strategi", "Product Management, Ideation and Innovation, Entrepreneurship", "Modul 1, 2, 4"],
        ["Produk dan pemasaran", "How to Sell and Close the Deal, Basic Digital Marketing", "Modul 3"],
        ["Keuangan dan operasi", "Basic Finance for Decision Making, Customer Loyalty & Retention", "Modul 1, 3"]]
tabel(s, 3.95, 3.95, [2.2, 4.72, 1.76], 0.46, rows, 10.5)
text(s, 3.95, 6.36, 8.7, 0.28, "Sumber: Rate Card Dwi Andi Rohmatika 2026.", 9, "777777", align=KIRI)

# ---------------- 20. pengalaman dan testimoni
s = kosong("PENGALAMAN DAN KATA PESERTA", "Beberapa kegiatan Ibu Dwi Andi dan tanggapan peserta pelatihan kepemimpinannya.")
for k, (fn, a, b) in enumerate([("da-ojk.jpg", "Otoritas Jasa Keuangan", "Pemasaran digital dan lembaga keuangan"),
                               ("da-indosat.jpg", "Indosat Ooredoo Hutchison", "Komunikasi, AI, dan perubahan karier"),
                               ("da-pecahtelur.jpg", "Pecah Telur", "Segmen inspirasi")]):
    y = 1.85 + k * 1.6
    s.shapes.add_picture(os.path.join(ASSET, fn), Inches(0.67), Inches(y), Inches(1.48), Inches(1.48))
    text(s, 2.25, y + 0.35, 2.55, 0.32, a, 11.5, NAVY, True, align=KIRI)
    text(s, 2.25, y + 0.68, 2.55, 0.5, b, 10.5, "444444", align=KIRI)
TESTI = [("Septi, HR Supervisor, Whocpa Asia", TEAL,
          "Pelatihan leadership ini sangat relevan dengan pekerjaan saya di bidang HR. Materi disampaikan dengan jelas dan "
          "mudah dipahami, serta cukup aplikatif untuk diterapkan dalam pengelolaan tim sehari-hari."),
         ("Muhammad, Supervisor, PT Jaring Synergy Mandiri", BIRU,
          "Program ini sangat bermanfaat dan membuka wawasan saya sebagai first-time manager. Materinya lengkap, interaktif, "
          "dan memotivasi saya untuk menjadi pemimpin yang lebih baik ke depannya."),
         ("Rizky, Manager, PT Ulive Education Center", NAVY,
          "Pembicara sangat menguasai materi dan mampu menyampaikan dengan baik. Sesi pelatihan terasa interaktif dan "
          "memberikan banyak insight baru yang relevan dengan peran saya sebagai manager."),
         ("Ambar, CEO, PT VILABS", UNGU,
          "Pelatihan ini memberikan manfaat nyata bagi pekerjaan saya. Selain materinya relevan, fasilitator juga mendorong "
          "partisipasi aktif sehingga suasana belajar menjadi lebih hidup dan efektif.")]
for k, (n, w, t) in enumerate(TESTI):
    x, y = 5.0 + (k % 2) * 3.9, 1.85 + (k // 2) * 2.4
    kotak(s, x, y, 3.77, 2.28, "F2F8F9", "CFE0E3", sudut=0.05)
    kotak(s, x, y + 0.12, 0.07, 2.04, w, bentuk=MSO_SHAPE.RECTANGLE)
    text(s, x + 0.15, y + 0.1, 3.5, 1.6, "\u201c" + t + "\u201d", 11, "222222", align=KIRI)
    text(s, x + 0.15, y + 1.83, 3.55, 0.3, n, 10, w, True, align=KIRI)

# ---------------- 21. yang didapat
cards("YANG DIDAPAT PT ATRINDO ASIA GLOBAL",
      "Hasil yang bisa langsung dipakai di tiap bagian sesudah pelatihan.",
      [("Untuk tiap manajer", ["Rencana kerja 90 hari miliknya sendiri",
                               "Daftar angka yang ditinjau dan jadwal rapat rutin",
                               "Papan penjualan, peta risiko, dan pembagian tugas",
                               "Modul cetak dan sertifikat"]),
       ("Untuk direksi dan HR", ["Bahasa kerja yang sama di antara para manajer",
                                 "Rencana tiap manajer yang bisa dipantau 30, 60, dan 90 hari",
                                 "Laporan evaluasi berisi hasil kuis, pengamatan, dan saran tindak lanjut"]),
       ("Cara kami melihat hasilnya", ["Kuis yang sama di awal dan akhir",
                                       "Pengamatan trainer saat praktik dan simulasi",
                                       "Mutu rencana 90 hari tiap manajer",
                                       "Survei kepuasan peserta"])],
      ["Peran direksi. ",
       "Rencana lebih mudah berjalan bila direksi meninjaunya bersama tiap manajer pada hari ke-30, 60, dan 90."])

# ---------------- 22. contoh aset
s = kosong("CONTOH BAWAAN PESERTA: RENCANA 90 HARI", "Satu lembar yang diisi bertahap selama pelatihan, mengikuti empat bagian R.E.A.L™.")
s.shapes.add_picture(os.path.join(ASSET, "lembar-rencana-90-hari.png"), Inches(0.67), Inches(1.85), Inches(7.5))
for k, (a, b) in enumerate([
        ("Apa ini", "Rencana kerja pribadi tiap manajer dalam satu halaman, supaya mudah dibaca ulang dan dibahas dengan atasan."),
        ("Cara mengisinya", "Bagian R dan E diisi setelah Modul 1 sampai 4. Bagian A dan L diisi setelah Modul 5 sampai 7."),
        ("Dipakai di", "Presentasi penutup, lalu pertemuan dengan atasan pada hari ke-30, 60, dan 90.")]):
    y = 1.85 + k * 1.63
    kotak(s, 8.42, y, 4.25, 1.5, "F2F8F9", "CFE0E3", sudut=0.07)
    text(s, 8.57, y + 0.1, 3.95, 0.3, a, 13, TEAL, True, "Montserrat", KIRI)
    text(s, 8.57, y + 0.45, 3.95, 0.95, b, 11.5, "222222", align=KIRI)

# ---------------- hitungan anggaran
TARIF_TRAINER = 60_000_000


def anggaran(h):
    return [("Persiapan", [("Manajer proyek: koordinasi dan persiapan", {2: 0.25, 3: 0.35}[h], "orang-bulan", 8_000_000),
                           ("Obrolan awal dan pemetaan kebutuhan peserta", 1, "paket", 1_000_000),
                           ("Penyusunan modul, kasus, dan lembar kerja", 1, "paket", {2: 5_000_000, 3: 7_000_000}[h])]),
            ("Pelaksanaan", [("Trainer utama, Dwi Andi Rohmatika", h, "hari", TARIF_TRAINER),
                             ("Fasilitator pendamping", h, "hari", 600_000),
                             ("Modul cetak dan perlengkapan peserta", 7, "set", 75_000),
                             ("Sertifikat cetak", 7, "lembar", 10_000),
                             ("Perjalanan pulang pergi trainer dan fasilitator", 2, "orang", 1_000_000),
                             (f"Penginapan, 2 kamar x {h} malam", 2 * h, "kamar-malam", 600_000)]),
            ("Evaluasi", [("Kuis awal, kuis akhir, dan survei", 1, "paket", 1_000_000),
                          ("Laporan evaluasi", 1, "paket", 2_000_000)])]


def rp(v):
    return f"{int(round(v)):,}".replace(",", ".")


def hitung(h):
    d = sum(v * p for _, it in anggaran(h) for _, v, _, p in it)
    return d, d * 0.10, d * 1.10


T2, T3 = hitung(2)[2], hitung(3)[2]

# ---------------- 23. perbandingan
s = kosong("PERBANDINGAN OPSI DAN CAKUPAN BIAYA", "Kedua opsi memakai trainer, topik, dan bahan yang sama. Harga berlaku untuk paling banyak 7 peserta.")
rows = [["", "Opsi 2 hari", "Opsi 3 hari"],
        ["Total sebelum PPN", "Rp " + rp(T2), "Rp " + rp(T3)],
        ["Waktu tujuh topik", f"{str(round(j2/60, 2)).replace('.', ',')} jam", f"{j3 // 60} jam"],
        ["Kasus yang dipakai", "Kasus contoh usaha sejenis", "Kasus contoh dan data bagian sendiri"],
        ["Latihan bergantian", "Satu putaran per latihan", "Lebih dari satu putaran per latihan"],
        ["Cocok bila", "Waktu para manajer terbatas", "Atrindo ingin waktu praktik lebih panjang"]]
tabel(s, 0.67, 1.85, [2.4, 4.8, 4.8], 0.385, rows, 11.5)
for x, a, warna, butir in [
    (0.67, "Sudah termasuk", TEAL, ["Trainer utama dan satu fasilitator pendamping", "Modul cetak dan perlengkapan 7 peserta", "Sertifikat cetak untuk tiap peserta",
                                   "Kuis, survei, dan laporan evaluasi", "Perjalanan dan penginapan trainer serta fasilitator", "Pajak penghasilan atas honor trainer dan fasilitator"]),
    (6.76, "Belum termasuk", BIRU, ["PPN, bila dikenakan", "Ruang pelatihan, layar, dan proyektor", "Makan siang dan kudapan",
                                   "Peserta di atas 7 orang", "Dokumentasi foto dan video profesional"])]:
    kotak(s, x, 4.32, 5.91, 2.32, "FFFFFF", "CFE0E3", sudut=0.05)
    kotak(s, x, 4.32, 5.91, 0.4, warna, sudut=0.12)
    text(s, x + 0.15, 4.36, 5.6, 0.3, a, 12.5, "FFFFFF", True, "Montserrat", KIRI)
    for i, b in enumerate(butir):
        text(s, x + 0.15, 4.77 + i * 0.295, 5.6, 0.28, "•  " + b, 11, "222222", align=KIRI)


# ---------------- 24-25. anggaran
def halaman_biaya(h):
    rows, no = [], 0
    for g, items in anggaran(h):
        rows.append(("g", [" ", g, " ", " ", " "]))
        for nama, vol, sat, harga in items:
            no += 1
            rows.append(("i", [str(no), nama, f"{str(vol).replace('.', ',')} {sat}", rp(harga), rp(vol * harga)]))
    d, fee, akhir = hitung(h)
    rows += [("s", [" ", "Jumlah biaya langsung", " ", " ", rp(d)]), ("f", [" ", "Fee 10 persen", " ", " ", rp(fee)]),
             ("t", [" ", "Total sebelum PPN", " ", " ", rp(akhir)])]
    s = new_slide(R_BIAYA)
    header(s, f"RINCIAN ANGGARAN OPSI {h} HARI", "Untuk 5 - 7 manajer di kantor pusat Atrindo, Wisma Pede, Tebet, Jakarta Selatan.")
    t = find(s, "Table 16")
    rebuild_table(t, rows, {"g": 1, "i": 2, "s": 20, "f": 21, "t": 22})
    for r in t.table.rows:
        r.height = Inches(0.25)
    set_text(find(s, "TextBox 18"), [f"Total opsi {h} hari", "Rp " + rp(akhir), "Belum termasuk PPN."])
    set_text(find(s, "TextBox 20"), ["Pajak",
                                     f"• Bila PPN dikenakan (efektif 11%): Rp {rp(akhir * 0.11)}",
                                     f"• Total dengan PPN: Rp {rp(akhir * 1.11)}",
                                     "• PPh 23 dipotong Atrindo saat pembayaran dan tidak menambah harga"])
    set_text(find(s, "TextBox 22"), ["Disediakan Atrindo", "• Ruang, layar, dan proyektor", "• Makan siang dan kudapan"])
    set_text(find(s, "TextBox 24"), "Status PPN: [ISI TIM: konfirmasi status PKP]. Harga trainer mengikuti Rate Card 2026.")


halaman_biaya(2)
halaman_biaya(3)

# ---------------- 26. waktu persiapan dan langkah berikutnya
s = kosong("WAKTU PERSIAPAN DAN LANGKAH BERIKUTNYA", "Perkiraan kami 4 minggu dari konfirmasi tertulis sampai hari pelaksanaan.")
MG = [("Minggu 1", "Konfirmasi dan obrolan awal", "Opsi dan tanggal ditetapkan. Kami berbicara dengan HR dan direksi, lalu manajer mengisi formulir singkat.", TEAL),
      ("Minggu 2", "Menyusun materi", "Modul, kasus, dan lembar kerja disesuaikan dengan pekerjaan para manajer.", BIRU),
      ("Minggu 3", "Persetujuan isi", "Atrindo meninjau materi. Kami memperbaiki sesuai masukan.", NAVY),
      ("Minggu 4", "Cetak dan pelaksanaan", "Modul dicetak, ruang diperiksa, lalu pelatihan berjalan 2 atau 3 hari.", UNGU),
      ("Sesudahnya", "Laporan evaluasi", "Laporan diserahkan paling lambat 7 hari kerja setelah pelatihan.", "555555")]
for k, (a, b, c, w) in enumerate(MG):
    x = 0.67 + k * 2.42
    sh = kotak(s, x, 1.85, 2.32, 0.5, w, bentuk=MSO_SHAPE.PENTAGON)
    text(s, x, 1.93, 2.2, 0.33, a, 12.5, "FFFFFF", True, "Montserrat")
    kotak(s, x, 2.45, 2.22, 1.75, "F2F8F9", "CFE0E3", sudut=0.05)
    text(s, x + 0.05, 2.52, 2.12, 0.5, b, 11.5, w, True)
    text(s, x + 0.05, 2.98, 2.12, 1.2, c, 10.5, "222222")
for k, (a, butir) in enumerate([
        ("Yang perlu diputuskan Atrindo", ["Opsi 2 hari atau 3 hari", "Dua pilihan tanggal pelaksanaan", "Penanggung jawab dari pihak Atrindo"]),
        ("Bahan yang membantu kami", ["Daftar manajer dan bagian yang dipimpin", "Tantangan yang paling sering muncul", "Data yang boleh dipakai sebagai latihan"])]):
    x = 0.67 + k * 6.09
    kotak(s, x, 4.42, 5.91, 1.45, "FFFFFF", "CFE0E3", sudut=0.06)
    text(s, x + 0.15, 4.48, 5.6, 0.32, a, 12.5, NAVY, True, "Montserrat", KIRI)
    for i, b in enumerate(butir):
        text(s, x + 0.15, 4.83 + i * 0.31, 5.6, 0.28, "•  " + b, 11.5, "222222", align=KIRI)
kotak(s, 0.67, 6.03, 12.0, 0.58, "FBF3FE", "E2A9F1", sudut=0.15)
text(s, 0.88, 6.14, 11.58, 0.36, "Tanggal dikunci setelah konfirmasi tertulis, menyesuaikan jadwal Ibu Dwi Andi dan para manajer.", 12)

# ------------------------------------------------------------------ buang halaman rujukan, lalu gabung
sld = prs.slides._sldIdLst
for el in list(sld)[:N_REF]:
    prs.part.drop_rel(el.get(qn("r:id")))
    sld.remove(el)
os.makedirs(os.path.dirname(OUT), exist_ok=True)
SAMPUL = {
    "PROPOSAL TEAM BUILDING": "PROPOSAL PELATIHAN MANAJER",
    "Dari Hafal Menjadi Kebiasaan": "Dari Strategi Menjadi Gerak",
    "Internalisasi Visi, Misi, dan Core Values Resinda Group di Resinda Hotel Karawang":
        "Tujuh topik kepemimpinan dan bisnis bersama Dwi Andi Rohmatika, dengan kerangka R.E.A.L™",
    "26 - 27 Januari 2027   ·   Sekitar 200 peserta": "Opsi 2 atau 3 hari   ·   5 - 7 manajer",
    "Untuk: Resinda Group": "Untuk: PT Atrindo Asia Global",
}
with tempfile.TemporaryDirectory() as d:
    isi = os.path.join(d, "isi.pptx")
    prs.save(isi)
    print("slide:", gabung(isi, OUT, 0, SAMPUL))
print("2 hari", rp(T2), "| 3 hari", rp(T3))
