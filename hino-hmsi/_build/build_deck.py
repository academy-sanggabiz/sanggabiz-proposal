#!/usr/bin/env python3
"""Pembangun proposal Inventory Data Automation & Dashboard Development untuk PT HMSI.

Bentuk halaman menyalin berkas rujukan silabus Sanggabiz (Tipe 4). Slide 1 sampai 8 dari rujukan PPT.
Jalankan dari akar repo:
    python3 hino-hmsi/_build/render_dashboard.py
    python3 hino-hmsi/_build/build_deck.py
"""
import copy
import os
import sys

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
ASSET = os.path.join(ROOT, "hino-hmsi", "_build", "assets")
ISI = os.path.join(ROOT, "hino-hmsi", "_build", "isi-sementara.pptx")
OUT = os.path.join(ROOT, "hino-hmsi", "proposal",
                   "v4 Proposal Inventory Data Automation - PT HMSI.pptx")

prs = Presentation(TPL)
REF = list(prs.slides)
R_RUNDOWN, R_MODUL, R_DIDAPAT, R_ASET, R_BIAYA = REF[0], REF[1], REF[4], REF[5], REF[6]
N_REF = len(REF)
DEMO = "https://claude.ai/artifact/R2b3dNVtDzBVPsuTLXgrkE"
CHROME = 15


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
    besarkan(find(s, "Table 26"), 1.2, 0.33)


def modul(judul, baris):
    s = new_slide(R_MODUL)
    header(s, judul, "Apa yang dipelajari, apa yang dilakukan peserta, dan apa hasilnya.")
    rows = [("a" if k == 0 else "b", [
        [lab, nama, jam], ["• " + t for t in pelajari], ["• " + t for t in giat],
        [["Alat: ", alat], ["Media: ", media]], hasil])
        for k, (lab, nama, jam, pelajari, giat, alat, media, hasil) in enumerate(baris)]
    rebuild_table(find(s, "Table 16"), rows, {"a": 1, "b": 2})
    besarkan(find(s, "Table 16"), 1.2)


def besarkan(sh, f, tinggi=None):
    """Perbesar huruf tabel agar terbaca, karena halaman masih punya ruang."""
    for n in sh._element.iter(qn("a:rPr"), qn("a:endParaRPr")):
        if n.get("sz"):
            n.set("sz", str(int(round(int(n.get("sz")) * f / 50) * 50)))
    if tinggi:
        for row in sh.table.rows:
            row.height = Inches(tinggi)


# ------------------------------------------------------------------ bentuk visual
def kotak(s, x, y, w, h, isi="", latar="FFFFFF", garis=None, bentuk=MSO_SHAPE.ROUNDED_RECTANGLE,
          align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, pad=0.12, sudut=0.06):
    """isi: daftar paragraf (teks, ukuran, warna, tebal)."""
    sh = s.shapes.add_shape(bentuk, Inches(x), Inches(y), Inches(w), Inches(h))
    if bentuk == MSO_SHAPE.ROUNDED_RECTANGLE:
        sh.adjustments[0] = min(0.5, sudut / min(w, h))
    st = sh._element.find(qn("p:style"))  # gaya bawaan membawa bayangan
    if st is not None:
        sh._element.remove(st)
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor.from_string(latar)
    if garis:
        sh.line.color.rgb = RGBColor.from_string(garis)
        sh.line.width = Pt(1)
    else:
        sh.line.fill.background()
    tf = sh.text_frame
    tf.word_wrap, tf.vertical_anchor = True, anchor
    tf.margin_left = tf.margin_right = Inches(pad)
    tf.margin_top = tf.margin_bottom = Inches(0.07)
    for i, (t, size, color, bold) in enumerate(isi or []):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_after = Pt(3)
        r = p.add_run()
        r.text = t
        r.font.size, r.font.bold, r.font.name = Pt(size), bold, "Inter"
        r.font.color.rgb = RGBColor.from_string(color)
        _split_isi_tim(p._p)
    return sh


def panah(s, x, y, w=0.26, h=0.3, warna="34BDCF"):
    kotak(s, x, y, w, h, latar=warna, bentuk=MSO_SHAPE.RIGHT_ARROW)


def halaman(judul, sub):
    s = new_slide(R_DIDAPAT, upto=CHROME)
    header(s, judul, sub)
    return s


def catatan(s, y, tebal, isi, h=0.62):
    sh = kotak(s, 0.67, y, 12.0, h, [(tebal, 11, "13314F", True)], "FBF3FE", "E2A9F1", anchor=MSO_ANCHOR.MIDDLE, pad=0.2)
    r = sh.text_frame.paragraphs[0].add_run()
    r.text = isi
    r.font.size, r.font.name = Pt(11), "Inter"
    r.font.color.rgb = RGBColor.from_string("222222")
    _split_isi_tim(sh.text_frame.paragraphs[0]._p)


def tabel(s, x, y, lebar, kepala, baris, tinggi, size=10.5):
    """Tabel gaya Tipe 4."""
    g = s.shapes.add_table(len(baris) + 1, len(lebar), Inches(x), Inches(y), Inches(sum(lebar)),
                           Inches(0.32 + tinggi * len(baris)))
    pr = g._element.find(".//" + qn("a:tblPr"))
    for a in list(pr.attrib):
        del pr.attrib[a]
    for c in list(pr):
        pr.remove(c)
    t = g.table
    for i, w in enumerate(lebar):
        t.columns[i].width = Inches(w)
    for i, row in enumerate([kepala] + baris):
        t.rows[i].height = Inches(0.32 if i == 0 else tinggi)
        for j, v in enumerate(row):
            c = t.cell(i, j)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            c.margin_left = c.margin_right = Inches(0.1)
            c.margin_top = c.margin_bottom = Inches(0.03)
            c.fill.solid()
            latar = "15908F" if i == 0 else "D7ECEC" if j == 0 else "F2F8F9" if i % 2 == 0 else "FFFFFF"
            c.fill.fore_color.rgb = RGBColor.from_string(latar)
            tcpr = c._tc.get_or_add_tcPr()
            for k, sisi in enumerate(("a:lnL", "a:lnR", "a:lnT", "a:lnB")):
                ln = tcpr.makeelement(qn(sisi), {"w": "9525"})
                isi_ = ln.makeelement(qn("a:solidFill"), {})
                isi_.append(isi_.makeelement(qn("a:srgbClr"), {"val": "FFFFFF"}))
                ln.append(isi_)
                tcpr.insert(k, ln)
            r = c.text_frame.paragraphs[0].add_run()
            r.text = v
            r.font.size, r.font.name, r.font.bold = Pt(size), "Inter", i == 0 or j == 0
            r.font.color.rgb = RGBColor.from_string("FFFFFF" if i == 0 else "13314F" if j == 0 else "222222")
            _split_isi_tim(c.text_frame.paragraphs[0]._p)
    return t


# ================================================================== ISI
# ---------------- 9. kebutuhan
s = halaman("YANG KAMI PAHAMI DARI KEBUTUHAN HMSI",
            "Dari pengolahan data yang sebagian masih manual menjadi satu dashboard yang cukup di-refresh.")
UBAH = [("Sumber data", "Beberapa report ERP dalam file Excel terpisah, ditambah master list yang dikelola manual.",
         "Semua file masuk ke folder yang disepakati dan terbaca otomatis."),
        ("Cara mengolah", "Sebagian memakai formula. Menggabungkan dan merapikan data makan waktu sebelum bisa dianalisis.",
         "Langkah pengolahan disimpan sekali di Power Query, lalu diulang lewat Refresh All."),
        ("Hasil", "Analisis dan laporan belum memakai satu sumber data yang sama.",
         "Satu Master Inventory Dashboard, delapan modul, untuk seluruh depo."),
        ("Kemampuan tim", "Menurut satu jawaban asesmen awal: terbiasa memakai formula, baru pernah mencoba Power Query.",
         "Minimal 4 Key User bisa refresh, memeriksa hasil, dan menangani kendala dasar.")]
text(s, 2.75, 1.82, 4.6, 0.3, "Sekarang", 13, "555555", True, "Montserrat")
text(s, 7.85, 1.82, 4.82, 0.3, "Setelah program", 13, "15908F", True, "Montserrat")
for i, (a, b, c) in enumerate(UBAH):
    y = 2.18 + i * 0.88
    kotak(s, 0.67, y, 1.95, 0.78, [(a, 12, "FFFFFF", True)], "145B78", anchor=MSO_ANCHOR.MIDDLE)
    kotak(s, 2.75, y, 4.6, 0.78, [(b, 11, "222222", False)], "F3F4F5", "D9D9D9", anchor=MSO_ANCHOR.MIDDLE)
    panah(s, 7.47, y + 0.24)
    kotak(s, 7.85, y, 4.82, 0.78, [(c, 11, "13314F", True)], "D7ECEC", anchor=MSO_ANCHOR.MIDDLE)
catatan(s, 5.85, "Ukuran berhasilnya: ",
        "dashboard benar-benar berjalan dengan data ERP HMSI, dan tim Inventory bisa memeliharanya sendiri. "
        "Karena itu materi Excel dasar cukup disegarkan sebentar, sisanya praktik.")

# ---------------- 10. alur
s = halaman("ALUR PROGRAM: 2 HARI, 3 HARI, 1 BULAN",
            "Operasional Inventory tetap berjalan karena hanya tim inti yang mendampingi live project.")
TAHAP = [("Persiapan", "2 minggu sebelum Hari 1", "Seluruh peserta dan PIC data",
          ["Asesmen awal online untuk 20 peserta", "Kami memeriksa contoh file ERP dan master list",
           "HMSI menyetujui definisi KPI"], "Data dan definisi KPI siap"),
         ("Training", "Hari 1 dan 2", "Seluruh peserta, sekitar 20 orang",
          ["Mengambil, merapikan, dan menggabungkan data", "Data model dan dashboard sederhana",
           "Latihan sendiri, lalu berkelompok"], "Tiap kelompok punya query dan dashboard sederhana"),
         ("Live project", "Hari 3 sampai 5", "Tim inti 4 - 6 orang dan PIC data",
          ["Memetakan data ERP yang asli", "Membangun query dan data model",
           "Menyusun dashboard dan mencocokkan dengan ERP"], "Prototype Master Inventory Dashboard"),
         ("Pendampingan", "Minggu 1 sampai 4", "Tim inti, 2 sesi per minggu",
          ["Memperbaiki query dan KPI", "Melengkapi delapan modul",
           "Uji terima, dokumentasi, dan serah terima"], "Dashboard siap dipakai operasional")]
for i, (a, b, c, d, e) in enumerate(TAHAP):
    x = 0.67 + i * 3.06
    kotak(s, x, 1.85, 2.82, 0.82, [(a, 15, "FFFFFF", True), (b, 10.5, "FFFFFF", False)], "145B78", anchor=MSO_ANCHOR.MIDDLE)
    kotak(s, x, 2.73, 2.82, 2.1, [(c, 11, "15908F", True)] + [("•  " + t, 11, "222222", False) for t in d], "FFFFFF", "C9D3D8")
    kotak(s, x, 4.9, 2.82, 0.78, [("Hasil", 9.5, "15908F", True), (e, 11, "13314F", True)], "D7ECEC", anchor=MSO_ANCHOR.MIDDLE)
    if i < 3:
        panah(s, x + 2.83, 2.12, 0.22, 0.28)
catatan(s, 5.88, "Lima hari kerja, 40 jam. ",
        "Sekitar 30 persen paparan dan demonstrasi, 70 persen praktik dan pengerjaan project dengan data HMSI.")

# ---------------- 11. alur data
s = halaman("DARI FILE ERP KE SATU DASHBOARD",
            "Setelah dibangun, pembaruan data cukup dua langkah: taruh file terbaru di folder, lalu klik Refresh All.")
LAPIS = [("1. Folder sumber", "Report ERP dan master list disimpan di folder yang disepakati"),
         ("2. Power Query", "File dibaca, dirapikan, dan digabung secara otomatis"),
         ("3. Data model", "Part, depo, dan transaksi dihubungkan lewat kode yang sama"),
         ("4. Perhitungan", "Rumus KPI mengikuti definisi yang disetujui HMSI"),
         ("5. Dashboard", "Delapan modul dalam satu tampilan untuk seluruh depo")]
for i, (a, b) in enumerate(LAPIS):
    x = 0.67 + i * 2.44
    kotak(s, x, 1.88, 2.24, 1.22, [(a, 12.5, "FFFFFF", True), (b, 10.5, "FFFFFF", False)],
          ["145B78", "15808A", "15808A", "15808A", "13314F"][i], anchor=MSO_ANCHOR.MIDDLE)
    if i < 4:
        panah(s, x + 2.23, 2.36, 0.22, 0.26)
text(s, 0.67, 3.27, 12.0, 0.3, "Delapan modul dan kelompok yang mengerjakannya", 13, "13314F", True, "Montserrat")
KEL = [("Kelompok 1", "Integrasi data", ["Data ERP, master data, pemetaan, dan susunan query yang dipakai semua modul"]),
       ("Kelompok 2", "Posisi stok", ["1. Stock on Hand", "2. Stock Aging", "4. Excess dan Slow Moving", "7. Stock Distribution per Depot"]),
       ("Kelompok 3", "Pergerakan dan ketahanan", ["3. Stock Movement", "5. Stock Month / Coverage"]),
       ("Kelompok 4", "Pasokan dan layanan", ["6. Fill Rate / Availability", "8. PO Outstanding / Supply"])]
for i, (a, b, c) in enumerate(KEL):
    x = 0.67 + i * 3.06
    kotak(s, x, 3.65, 2.82, 1.95, [(a, 10.5, "15908F", True), (b, 13, "13314F", True)] + [(t, 11, "222222", False) for t in c],
          "F2F8F9", "C9D3D8")
catatan(s, 5.85, "Berkas terbuka. ",
        "Workbook, query, dan dokumentasi diserahkan dalam bentuk yang bisa diedit, sehingga tim HMSI dapat mengembangkannya sendiri.")

# ---------------- 12. peran AI
s = halaman("AI MEMBANTU DI SETIAP LANGKAH", "AI mempercepat pekerjaan menyusun dan merapikan. Tim HMSI tetap memeriksa angka dan mengambil keputusan.")
tabel(s, 0.67, 1.85, [2.1, 5.5, 4.4], ["Langkah", "Yang dibantu AI", "Yang diperiksa tim"], [
    ["Persiapan", "Membaca contoh report, menandai kolom yang tidak konsisten, dan menyusun draf kamus data",
     "PIC data membetulkan arti kolom dan kode"],
    ["Mengolah data", "Menyarankan langkah Power Query dan menjelaskan arti pesan kesalahan dengan bahasa biasa",
     "Peserta mencocokkan jumlah baris dan total"],
    ["Menghitung KPI", "Menulis draf rumus dari definisi yang sudah disetujui",
     "Process owner memeriksa rumus dengan contoh hitungan"],
    ["Merancang dashboard", "AI agent menyusun draf dashboard dari permintaan tertulis: susunan, grafik, dan penyaring",
     "Tim memilih rancangan dan memperbaikinya di Excel"],
    ["Menguji", "Membandingkan total antar report dan menunjukkan baris yang selisih",
     "Key User menelusuri penyebabnya di ERP"],
    ["Memakai dan merawat", "Menyusun draf ringkasan bulanan dan panduan pengguna",
     "Key User menyetujui sebelum dibagikan"]], 0.56, 11)
catatan(s, 5.75, "Data HMSI tetap terjaga. ",
        "Kami memakai alat AI yang diizinkan HMSI. Bila belum ada izin, latihan memakai data contoh atau data yang sudah disamarkan. "
        "Dashboard tetap berjalan di Excel dan tetap bisa di-refresh tanpa AI.", 0.75)

# ---------------- 13-16. training
rundown("SILABUS HARI 1: MERAPIKAN DAN MENGGABUNGKAN DATA",
        "Training untuk seluruh peserta, 08.00 - 17.00 WIB, di kantor HMSI",
        "Peserta mengolah beberapa file ERP dari nol, lalu melihat datanya ikut berubah saat file bulan baru ditambahkan.",
        [("20", "PESERTA", "Dibagi empat kelompok, masing-masing lima orang."),
         ("4", "TRAINER", "Mengajar bergantian dan mendampingi kelompok."),
         ("1", "LAPTOP PER ORANG", "Setiap peserta mengerjakan sendiri sebelum berdiskusi.")],
        [("08.00 - 08.30", "Pembukaan", "Tujuan program, hasil asesmen awal, dan pembagian kelompok."),
         ("08.30 - 10.00", "Modul 1. Mengambil data ERP", "Peserta menghubungkan Excel ke folder dan membaca beberapa report."),
         ("10.00 - 10.15", "Rehat", ""),
         ("10.15 - 12.00", "Modul 1. Merapikan data", "Memperbaiki tanggal, kode part, dan data ganda, dengan saran dari AI."),
         ("12.00 - 13.00", "Istirahat, salat, dan makan siang", ""),
         ("13.00 - 15.00", "Modul 2. Menggabungkan data", "Menumpuk file bulanan dan mencocokkan transaksi dengan master."),
         ("15.00 - 15.15", "Rehat", ""),
         ("15.15 - 16.30", "Modul 2. Uji Refresh All", "File bulan baru ditambahkan. AI membantu mencari baris yang selisih."),
         ("16.30 - 17.00", "Kuis singkat dan rangkuman", "Tiap peserta mencatat satu report kerjanya yang bisa diotomasi.")])
modul("SILABUS TRAINING: MODUL 1 DAN 2", [
    ("Modul 1", "Mengambil dan merapikan data ERP", "Hari 1, 08.30 - 12.00 WIB",
     ["Menghubungkan Excel ke file dan folder ERP", "Merapikan format tanggal, angka, dan kode",
      "Menulis pertanyaan yang jelas ke AI dan memeriksa jawabannya"],
     ["Trainer menunjukkan satu report ERP yang belum rapi, peserta menebak apa yang akan salah bila langsung dihitung.",
      "Peserta memasukkan report itu ke Power Query dan mengikuti langkah demi langkah.",
      "Peserta merapikan report kedua. Bila buntu, peserta bertanya ke AI dan menguji sarannya.",
      "Teman sebangku saling memeriksa jumlah baris dan total."],
     "Laptop dengan Excel, alat AI, contoh file ERP, master list", "Demonstrasi langsung, modul cetak",
     "Setiap peserta punya query yang merapikan dua report ERP."),
    ("Modul 2", "Menggabungkan beberapa report", "Hari 1, 13.00 - 16.30 WIB",
     ["Append: menumpuk file dengan susunan sama", "Merge: mencocokkan transaksi dengan master part dan depo",
      "Mengenali data ganda dan data yang tidak punya pasangan"],
     ["Peserta menggabungkan file stok beberapa bulan menjadi satu tabel.",
      "Peserta mencocokkan stok dengan master part. AI membantu mengelompokkan kode yang tidak ditemukan.",
      "Trainer memberi file bulan baru. Peserta menaruhnya di folder dan menjalankan Refresh All.",
      "Kelompok membandingkan total sebelum dan sesudah refresh."],
     "Laptop, file stok beberapa bulan, master part, master depo", "Latihan sendiri, diskusi kelompok",
     "Satu tabel gabungan yang ikut diperbarui saat file baru masuk."),
])
rundown("SILABUS HARI 2: MENYUSUN DASHBOARD YANG BISA DI-REFRESH",
        "Training untuk seluruh peserta, 08.00 - 17.00 WIB, di kantor HMSI",
        "Tabel yang sudah rapi dihubungkan dan dihitung. Tiap kelompok lalu merancang dashboard sederhana bersama AI agent.",
        [("4", "DASHBOARD", "Satu dashboard sederhana dari setiap kelompok."),
         ("4 - 6", "TIM INTI", "Tiap kelompok menunjuk wakil untuk live project."),
         ("Kuis", "AWAL DAN AKHIR", "Soal setara, untuk melihat perubahan tiap orang.")],
        [("08.00 - 08.30", "Ulasan Hari 1", "Peserta memperbaiki query yang sengaja dibuat gagal."),
         ("08.30 - 10.00", "Modul 3. Query yang bisa dipakai ulang", "Membuat parameter lokasi folder dan pengaman bila format berubah."),
         ("10.00 - 10.15", "Rehat", ""),
         ("10.15 - 12.00", "Modul 3. Data model", "Menghubungkan tabel stok, transaksi, part, dan depo."),
         ("12.00 - 13.00", "Istirahat, salat, dan makan siang", ""),
         ("13.00 - 15.00", "Modul 4. Perhitungan dan PivotTable", "Menghitung KPI dari data model. AI menulis draf rumus, peserta mengujinya."),
         ("15.00 - 15.15", "Rehat", ""),
         ("15.15 - 16.30", "Modul 4. Dashboard bersama AI agent", "Kelompok menulis permintaan, agent membuat draf, kelompok memperbaikinya."),
         ("16.30 - 17.00", "Presentasi, kuis akhir, dan tim inti", "Kelompok menunjukkan hasil dan menunjuk wakilnya.")])
modul("SILABUS TRAINING: MODUL 3 DAN 4", [
    ("Modul 3", "Query yang bisa dipakai ulang dan data model", "Hari 2, 08.30 - 12.00 WIB",
     ["Parameter dan query yang dipakai berulang", "Satu baris data mewakili apa (data grain)",
      "Menghubungkan tabel master dan transaksi lewat kode kunci"],
     ["Peserta memindahkan folder, lalu memperbaiki query cukup dengan mengganti satu parameter.",
      "Kelompok menandai tiap tabel: foto stok harian, catatan transaksi, atau master.",
      "Peserta menghubungkan tabel di data model dan mencoba satu hubungan yang salah untuk melihat akibatnya.",
      "Kelompok menjelaskan susunan datanya di kertas plano."],
     "Laptop, data hasil Hari 1, kertas plano, spidol", "Demonstrasi, latihan kelompok",
     "Data model yang menghubungkan stok, transaksi, part, dan depo."),
    ("Modul 4", "Perhitungan KPI dan dashboard", "Hari 2, 13.00 - 16.30 WIB",
     ["Menghitung KPI di data model sesuai definisi HMSI", "Merancang PivotTable, grafik, dan penyaring bersama AI agent",
      "Memeriksa angka sebelum dipakai"],
     ["Peserta menghitung stok, umur stok, dan stock month dari data yang sama.",
      "Kelompok menulis kebutuhan dashboardnya. AI agent membuat draf, lalu kelompok membangunnya di Excel.",
      "Kelompok lain mencoba memakai dashboard itu dan memberi masukan.",
      "Kelompok mencocokkan total dashboard dengan report asalnya."],
     "Laptop, alat AI, daftar definisi KPI, lembar cek angka", "Praktik kelompok, presentasi singkat",
     "Satu dashboard sederhana per kelompok yang bisa di-refresh."),
])

# ---------------- 17. live project
s = halaman("SILABUS LIVE PROJECT: HARI 3 SAMPAI 5",
            "Tim inti 4 - 6 orang bekerja bersama trainer dengan data ERP HMSI, 08.00 - 17.00 WIB.")
LIVE = [("Hari 3. Memetakan data", "Trainer dan PIC data membuka setiap report ERP satu per satu.\n"
         "AI menyusun draf kamus data, tim menandai kolom yang dipakai dan data yang belum tersedia.\n"
         "AI agent membuat dua atau tiga rancangan dashboard. Tim memilih, process owner memeriksa rumus KPI.",
         "Laptop, report ERP, master list, daftar definisi KPI, kertas plano",
         "Peta data dari sumber ke dashboard, daftar kekurangan data, dan rancangan dashboard"),
        ("Hari 4. Menggabungkan data", "Tim inti membuat query untuk tiap sumber data, dibantu trainer dan AI.\n"
         "Tabel dihubungkan di data model dan rumus KPI dipasang.\n"
         "Tiap kali satu sumber selesai, totalnya langsung dicocokkan dengan ERP.",
         "Laptop, folder bersama, lembar pencocokan angka",
         "Data seluruh sumber yang tersedia sudah terhubung dalam satu workbook"),
        ("Hari 5. Menyusun dan menguji", "Tim membangun rancangan pilihan di Excel, dengan penyaring depo dan periode.\n"
         "File periode lain dimasukkan untuk menguji Refresh All.\n"
         "Tim menunjukkan prototype kepada Project Owner dan mencatat daftar perbaikan.",
         "Laptop, proyektor, daftar isu",
         "Prototype Master Inventory Dashboard dan daftar perbaikan untuk masa pendampingan")]
t = tabel(s, 0.67, 1.85, [2.1, 5.4, 2.1, 2.4], ["Hari dan fokus", "Kegiatan tim inti", "Alat dan media", "Hasil"],
          [[a, "", c, d] for a, b, c, d in LIVE], 1.17)
for i, (_, b, _, _) in enumerate(LIVE):
    tf = t.cell(i + 1, 1).text_frame
    for j, k in enumerate(b.split("\n")):
        p = tf.paragraphs[0] if j == 0 else tf.add_paragraph()
        r = p.runs[0] if j == 0 else p.add_run()
        r.text = "• " + k
        r.font.size, r.font.name = Pt(10.5), "Inter"
        r.font.color.rgb = RGBColor.from_string("222222")
catatan(s, 5.92, "Tentang prototype Hari 5. ",
        "Modul yang datanya siap tampil lebih dulu. Delapan modul lengkap ditargetkan pada minggu kedua pendampingan.")

# ---------------- 18. pendampingan
s = halaman("PENDAMPINGAN 1 BULAN SETELAH TRAINING",
            "Peserta kembali ke pekerjaan rutin. Kami mendampingi tim inti sampai dashboard siap dipakai.")
MG = [("Query dan KPI", "Perbaikan query, pemetaan data, dan rumus KPI dari daftar Hari 5", "Query berjalan dengan data terbaru"),
      ("Integrasi", "Semua modul digabung ke dalam satu dashboard master", "8 modul terintegrasi"),
      ("Validasi", "Uji terima, pencocokan dengan ERP dibantu AI, dan uji file periode baru", "Hasil dashboard disetujui"),
      ("Serah terima", "Panduan dari draf AI yang sudah diperiksa, alih pengetahuan, dan presentasi akhir", "Dashboard siap operasional")]
for i, (a, b, c) in enumerate(MG):
    x = 0.67 + i * 3.06
    kotak(s, x, 1.88, 2.82, 0.7, [(f"Minggu {i + 1}", 10.5, "FFFFFF", False), (a, 14, "FFFFFF", True)], "145B78", anchor=MSO_ANCHOR.MIDDLE)
    kotak(s, x, 2.64, 2.82, 1.0, [(b, 11, "222222", False)], "FFFFFF", "C9D3D8", anchor=MSO_ANCHOR.MIDDLE)
    for j in range(2):
        kotak(s, x + j * 1.44, 3.72, 1.38, 0.36, [(f"Sesi {i * 2 + j + 1}", 10.5, "13314F", True)], "BDE9EF",
              align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    kotak(s, x, 4.16, 2.82, 0.66, [("Target", 9.5, "15908F", True), (c, 11, "13314F", True)], "D7ECEC", anchor=MSO_ANCHOR.MIDDLE)
    if i < 3:
        panah(s, x + 2.83, 2.09, 0.22, 0.28)
for i, (a, b) in enumerate([("8 sesi konsultasi online", "Dua kali seminggu, 1 - 2 jam per sesi, membahas kendala yang sedang dihadapi tim inti."),
                            ("Pengerjaan di antara sesi", "Kami memperbaiki query dan dashboard. Pertanyaan teknis dijawab lewat surel atau grup yang disepakati."),
                            ("1 sesi akhir tatap muka", "Presentasi hasil, serah terima berkas, dan uji praktik Key User di kantor HMSI.")]):
    kotak(s, 0.67 + i * 4.06, 5.02, 3.88, 1.12, [(a, 12, "13314F", True), (b, 10.5, "222222", False)], "F2F8F9", "C9D3D8")
text(s, 0.67, 6.3, 12.0, 0.25, "Kemajuan tiap modul dicatat di daftar isu bersama, sehingga HMSI bisa melihat apa yang sudah selesai dan apa yang masih dikerjakan.", 10.5, "555555")

# ---------------- 19-20. contoh aset: demo yang bisa dibuka
s = halaman("COBA SENDIRI: DEMO MASTER INVENTORY DASHBOARD",
            "Demo interaktif buatan Sanggabiz. Semua nama dan angka rekaan, dan bagian AI di dalamnya simulasi.")
PIC = s.shapes.add_picture(os.path.join(ASSET, "demo-atas.png"), Inches(0.67), Inches(1.85), height=Inches(4.7))
gx = 0.67 + PIC.width / 914400 + 0.2
kotak(s, gx, 1.85, 12.67 - gx, 1.12, [("Buka demo di sini", 14, "13314F", True), (DEMO.replace("https://", ""), 10.5, "13314F", False)],
      "BDE9EF", "34BDCF", anchor=MSO_ANCHOR.MIDDLE, pad=0.18)
for i, (a, b) in enumerate([("Klik Refresh All", "Data Desember masuk dan semua modul dihitung ulang."),
                            ("Tanya asisten AI", "Misalnya, stok mana yang bisa dipindah antar depo."),
                            ("Minta tampilan baru", "AI agent menyusun grafik baru dari permintaan yang dipilih.")]):
    kotak(s, gx, 3.09 + i * 1.17, 12.67 - gx, 1.12, [(a, 12.5, "15908F", True), (b, 11, "222222", False)],
          "F2F8F9", "C9D3D8", anchor=MSO_ANCHOR.MIDDLE, pad=0.18)
s = halaman("DEMO: MODUL DASHBOARD DAN TAMPILAN BARU", "Baris pertama ditambahkan AI agent simulasi. Dua baris berikutnya modul tetap. Stock on Hand dan Fill Rate ada di bagian atas demo. Data rekaan.")
PIC = s.shapes.add_picture(os.path.join(ASSET, "demo-modul.png"), Inches(0.67), Inches(1.85), height=Inches(4.7))
gx = 0.67 + PIC.width / 914400 + 0.2
for i, (a, b) in enumerate([("Yang langsung terlihat", "Depo dengan stok terlalu lama, part yang jarang bergerak, dan PO yang terlambat."),
                            ("Saring sesuai kebutuhan", "Pilih depo atau kategori part, seluruh angka ikut berubah."),
                            ("Untuk project HMSI", "Dibangun di Microsoft Excel Desktop dengan data HMSI. Susunan akhir mengikuti definisi KPI yang disetujui.")]):
    kotak(s, gx, 1.85 + i * 1.6, 12.67 - gx, 1.5, [(a, 12.5, "15908F", True), (b, 11, "222222", False)],
          "F2F8F9", "C9D3D8", anchor=MSO_ANCHOR.MIDDLE, pad=0.18)

# ---------------- 21-22. trainer, dari CV yang dikirim 31 Desember 2026
TR = [
    ("TRAINER EXCEL, DATA, DAN AI", "Dua trainer yang memandu peserta mengolah data sampai menjadi dashboard.", [
        ("trainer-muchson", "Muhammad Muchson Attoyibi", "Trainer Excel dan AI untuk pekerjaan",
         "Memandu training dan pemakaian AI di setiap modul",
         ["Mengajar Microsoft Excel dan Google Sheets di Alterra Academy",
          "Memandu 20+ program pelatihan untuk lebih dari 1.500 peserta",
          "Mengelola 400+ peserta Kampus Merdeka, kelulusan 97%, kepuasan 4,9 dari 5",
          "Mengajar pemakaian AI untuk HR, manajemen proyek, dan produktivitas"],
         "Excel, pengolahan data, AI, kurikulum", "S2 Pendidikan Kejuruan, Universitas Negeri Malang"),
        ("trainer-amanatul", "Amanatul Amriyah", "Data scientist, Excel dan Power BI",
         "Membangun query, data model, dan KPI bersama tim inti",
         ["Data scientist di Angusta Systems (Sydney), Delta Dunia Makmur, dan Aisensum",
          "Mencari pola dan kejanggalan di data keuangan dan transaksi untuk audit",
          "Menganalisis data transaksi 20+ klien dari berbagai industri",
          "Mengambil dan membersihkan data dari beberapa sumber saat magang di Telkom Indonesia"],
         "Excel, Power BI, SQL, Python", "S1 Matematika, IPB University")]),
    ("TRAINER KPI DAN OPERASIONAL", "Dua trainer yang membantu dashboard sesuai dengan cara kerja dan keputusan sehari-hari.", [
        ("trainer-yoga", "Yoga Pratama Samsugiharja", "Konsultan analisis data dan perbaikan proses",
         "Mendampingi definisi KPI dan cara membaca dashboard",
         ["Menyusun ukuran KPI dan menilai 364 program kemitraan Pemerintah Kota Yogyakarta",
          "Memperbaiki efisiensi kerja di PT Pupuk Iskandar Muda dengan Lean Six Sigma",
          "Membuat model prioritas kunjungan wajib pajak untuk BPKAD Kota Yogyakarta",
          "Memimpin pertumbuhan 16 kota di GoTo, 2018 sampai 2023"],
         "Lean Six Sigma, SQL, BigQuery, Python", "S1 Manajemen, Universitas Gadjah Mada"),
        ("trainer-dwi-andi", "Dwi Andi Rohmatika", "Praktisi operasional dan soft skill",
         "Menghubungkan dashboard dengan kebutuhan operasional",
         ["13+ tahun memimpin operasi, layanan pelanggan, dan pengembangan produk",
          "Mengelola ratusan ribu interaksi pelanggan dan menjaga mutu layanan",
          "Memimpin tim lintas fungsi dengan transaksi berskala besar",
          "Melatih leadership, komunikasi, dan kesiapan kerja"],
         "Operasional, leadership, komunikasi", None)])]
for judul, sub, dua in TR:
    s = halaman(judul, sub)
    for i, (f_, nama, bidang, peran, butir, ahli, didik) in enumerate(dua):
        y = 1.85 + i * 2.37
        kotak(s, 0.67, y, 12.0, 2.22, latar="FFFFFF", garis="C9D3D8")
        s.shapes.add_picture(os.path.join(ASSET, f_ + ".png"), Inches(0.87), Inches(y + 0.26), Inches(1.7))
        kotak(s, 2.7, y + 0.14, 3.2, 1.05, [(nama, 13.5, "13314F", True), (bidang, 11, "15908F", True)], pad=0.05)
        kotak(s, 2.75, y + 1.2, 3.1, 0.82, [("Peran di program ini", 9.5, "15908F", True), (peran, 10.5, "13314F", True)],
              "D7ECEC", anchor=MSO_ANCHOR.MIDDLE)
        kotak(s, 6.05, y + 0.14, 4.2, 1.95, [("Pengalaman", 11, "15908F", True)] + [("•  " + b_, 10.5, "222222", False) for b_ in butir])
        kotak(s, 10.3, y + 0.14, 2.3, 1.95, [("Keahlian", 11, "15908F", True), (ahli, 10.5, "222222", False)]
              + ([("Pendidikan", 11, "15908F", True), (didik, 10.5, "222222", False)] if didik else []))

# ---------------- 23. yang didapat
cards("YANG DIDAPAT PT HMSI", "Semua berkas kerja diserahkan dalam bentuk yang bisa diedit.",
      [("Untuk seluruh peserta", ["Asesmen awal untuk melihat kebutuhan tiap orang", "Modul cetak dan file latihan dua hari",
                                  "Query dan dashboard buatan sendiri", "Contoh permintaan ke AI untuk pekerjaan inventory", "Sertifikat elektronik"]),
       ("Untuk tim Inventory", ["Workbook Power Query untuk semua sumber data yang disepakati", "Master Inventory Dashboard, delapan modul",
                                "Data model dan dataset siap pakai", "Alih pengetahuan ke minimal 4 Key User"]),
       ("Dokumen serah terima", ["Peta data dan kamus data", "Definisi KPI dan rumus yang disetujui process owner",
                                 "Panduan pengguna dan dokumen teknis", "Laporan uji terima, pencocokan ERP, dan daftar isu"])],
      ["Tim pelaksana. ", "Empat trainer Sanggabiz dan satu manajer proyek yang mengatur jadwal, data, serta pelaporan."])

# ---------------- 24. ukuran keberhasilan
s = halaman("CARA KITA MELIHAT KEBERHASILAN",
            "Ukuran dan kriteria penerimaan mengikuti TNA HMSI bagian 11 dan 13. Target final disepakati setelah waktu kerja dan kualitas data awal diketahui.")
tabel(s, 0.67, 1.85, [2.3, 2.35, 3.1], ["Yang dilihat", "Tanda berhasil", "Cara memeriksa"], [
    ["Kelengkapan dashboard", "8 dari 8 modul", "Setiap modul tampil benar di dashboard master"],
    ["Waktu olah data manual", "Berkurang minimal 70%", "Waktu sebelum dan sesudah program dibandingkan"],
    ["Ketepatan angka", "Cocok 100% pada kontrol yang disepakati", "Total dan sampel dicocokkan dengan ERP"],
    ["Refresh data", "Refresh berhasil", "File periode baru dimasukkan lewat folder"],
    ["Kemampuan Key User", "Minimal 4 orang", "Uji praktik refresh, cek hasil, dan kendala dasar"],
    ["Pemakaian harian", "Proses terpilih memakai query baru", "Dipantau pada siklus pengolahan data"]], 0.56)
text(s, 8.75, 1.87, 3.92, 0.3, "Penilaian peserta dan project", 13, "13314F", True, "Montserrat", PP_ALIGN.LEFT)
for i, (a, b) in enumerate([("Kemampuan Power Query", 30), ("Merapikan dan menggabungkan data", 20), ("Perhitungan inventory", 15),
                            ("Otomasi dan refresh", 15), ("Master dashboard", 10), ("Presentasi akhir", 10)]):
    y = 2.24 + i * 0.55
    text(s, 8.75, y, 3.92, 0.24, a, 10.5, "222222", align=PP_ALIGN.LEFT)
    kotak(s, 8.85, y + 0.27, 3.1 * b / 30, 0.17, latar="15908F", bentuk=MSO_SHAPE.RECTANGLE)
    text(s, 8.85 + 3.1 * b / 30, y + 0.22, 0.7, 0.25, f"{b}%", 10.5, "13314F", True, align=PP_ALIGN.LEFT)
catatan(s, 5.75, "Batas yang perlu diketahui. ",
        "Hasil tiap modul bergantung pada ketersediaan dan konsistensi data sumber. Bila ada kolom yang belum tersedia, "
        "kami mencatatnya di Hari 3 dan membahas pilihannya dengan process owner.", 0.75)

# ---------------- 25. anggaran
GRUP = [
    ("Persiapan", [("Manajer proyek: koordinasi, jadwal, dan pelaporan", 0.75, "orang-bulan", 8_000_000),
                   ("Pemeriksaan contoh data ERP dan definisi KPI", 2, "orang-hari", 2_000_000),
                   ("Penyusunan modul, file latihan, dan soal kuis", 1, "paket", 5_000_000)]),
    ("Training 2 hari", [("Tim trainer, tatap muka 8 jam per hari", 2, "hari", 20_000_000),
                         ("Modul cetak dan perlengkapan peserta", 20, "set", 75_000)]),
    ("Live project 3 hari", [("Trainer utama, pendamping project", 3, "orang-hari", 2_000_000),
                             ("Asisten trainer, pendamping project", 3, "orang-hari", 1_000_000)]),
    ("Pendampingan 1 bulan", [("Sesi konsultasi online, termasuk persiapan", 8, "sesi", 1_000_000),
                              ("Perbaikan query dan dashboard di antara sesi", 8, "orang-hari", 1_000_000),
                              ("Pendampingan uji terima dan pencocokan ERP", 2, "orang-hari", 1_000_000),
                              ("Sesi akhir dan serah terima tatap muka", 1, "orang-hari", 2_000_000),
                              ("Panduan pengguna, kamus data, dan dokumen teknis", 1, "paket", 3_000_000)]),
    ("Evaluasi dan pendukung", [("Asesmen awal, penilaian, survei, dan laporan akhir", 1, "paket", 3_000_000),
                                ("Transport tim ke Jatake", 16, "orang-hari", 150_000),
                                ("Kesekretariatan dan sertifikat elektronik", 1, "paket", 750_000)]),
]


def rp(v):
    return f"{int(round(v)):,}".replace(",", ".")


rows, no, total = [], 0, 0
for g, items in GRUP:
    rows.append(("g", [" ", g, " ", " ", " "]))
    for nama, vol, sat, harga in items:
        no += 1
        total += vol * harga
        rows.append(("i", [str(no), nama, f"{str(vol).replace('.', ',')} {sat}", rp(harga), rp(vol * harga)]))
TRAINER = 2 * 20_000_000  # tarif paket, sudah memuat fee (keputusan pengguna 31 Desember 2026)
fee = (total - TRAINER) * 0.10
akhir = total + fee
rows += [("s", [" ", "Jumlah biaya langsung", " ", " ", rp(total)]),
         ("f", [" ", "Fee 10 persen, di luar baris tim trainer training", " ", " ", rp(fee)]),
         ("t", [" ", "Total penawaran", " ", " ", rp(akhir)])]
s = new_slide(R_BIAYA)
header(s, "RINCIAN ANGGARAN", "Satu paket untuk 20 peserta: training, live project, dan pendampingan 1 bulan di kantor HMSI, Jatake.")
tb = find(s, "Table 16")
rebuild_table(tb, rows, {"g": 1, "i": 2, "s": 20, "f": 21, "t": 22})
for r in tb.table.rows:
    r.height = Inches(0.178)
for c in tb._element.iter(qn("a:tcPr")):
    c.set("marT", "9000")
    c.set("marB", "9000")
set_text(find(s, "TextBox 18"), ["Total penawaran", "Rp " + rp(akhir),
                                 "Tidak ada tambahan PPN karena Sanggabiz bukan PKP."])
set_text(find(s, "TextBox 20"), ["Sudah termasuk",
                                 "• Empat trainer dan satu manajer proyek",
                                 "• Modul, file latihan, dan sertifikat elektronik",
                                 "• 8 sesi online dan 1 sesi akhir tatap muka",
                                 "• Workbook, dashboard, dan seluruh dokumen",
                                 "• Transport tim ke kantor HMSI"])
set_text(find(s, "TextBox 22"), ["Disediakan HMSI",
                                 "• Ruang, proyektor, internet, dan konsumsi",
                                 "• Laptop dengan Excel Desktop dan akun AI yang diizinkan"])
set_text(find(s, "TextBox 24"), "Konsumsi dan penginapan tidak termasuk. Transport dihitung dari sekitar Jakarta dan Tangerang. "
         "Penambahan modul di luar delapan modul TNA dihitung terpisah.")

# ---------------- 26. langkah berikutnya
cards("LANGKAH BERIKUTNYA", "Agar tiga hari live project dipakai untuk membangun, data perlu siap sebelum Hari 1.",
      [("Yang kami perlukan dari HMSI", ["Daftar report ERP dan contoh filenya, idealnya 3 - 6 bulan, dengan data sensitif disamarkan",
                                         "Definisi resmi aging, excess, slow moving, stock month, fill rate, dan availability",
                                         "1 Project Owner, minimal 4 Key User, dan PIC tiap report"]),
       ("Jadwal persiapan", ["14 hari sebelum: rapat awal, daftar data, dan asesmen peserta",
                             "10 hari sebelum: contoh data kami terima",
                             "5 hari sebelum: hasil pemeriksaan data dan KPI dibahas",
                             "1 hari sebelum: folder, akses, dan laptop dicek"]),
       ("Yang kita jaga bersama", ["Format report ERP tetap, atau perubahan diberitahukan",
                                   "Kode part, depo, dan gudang sama di semua report",
                                   "Versi Excel mendukung Power Query dan Data Model",
                                   "Akses data dan alat AI mengikuti kebijakan HMSI"])],
      ["Tanggal pelaksanaan ", "belum ditentukan. Bila penawaran ini disetujui, kami mengusulkan rapat awal untuk "
       "memilih tanggal dan memeriksa ketersediaan data."])

# ------------------------------------------------------------------ buang halaman rujukan, lalu gabung
sld = prs.slides._sldIdLst
for el in list(sld)[:N_REF]:
    prs.part.drop_rel(el.get(qn("r:id")))
    sld.remove(el)
prs.save(ISI)
os.makedirs(os.path.dirname(OUT), exist_ok=True)
n = gabung(ISI, OUT, 0, {
    "PROPOSAL TEAM BUILDING": "PROPOSAL PELATIHAN DAN LIVE PROJECT",
    "Dari Hafal Menjadi Kebiasaan": "Inventory Data Automation & Dashboard Development",
    "Internalisasi Visi, Misi, dan Core Values Resinda Group di Resinda Hotel Karawang":
        "Dari file ERP yang terpisah menjadi satu Master Inventory Dashboard, dirancang bersama AI agent",
    "26 - 27 Januari 2027   ·   Sekitar 200 peserta": "2 hari training  ·  3 hari live project  ·  1 bulan pendampingan",
    "Untuk: Resinda Group": "Untuk: PT Hino Motors Sales Indonesia",
})
# sampul: judul klien ini lebih panjang dari rujukan, jadi hurufnya disesuaikan
akhir_prs = Presentation(OUT)
for el in akhir_prs.slides[0]._element.iter(qn("p:sp")):
    isi_teks = "".join(x.text or "" for x in el.iter(qn("a:t")))
    f = 0.8 if isi_teks.startswith("Inventory Data") else 0.88 if isi_teks.startswith("2 hari") else None
    for rpr in el.iter(qn("a:rPr")) if f else ():
        rpr.set("sz", str(int(int(rpr.get("sz")) * f)))
    for sp in el.iter(qn("a:spcPts")) if f else ():
        sp.set("val", str(int(int(sp.get("val")) * f)))
# tautan demo dipasang setelah penggabungan
for sl in akhir_prs.slides:
    for sh in sl.shapes:
        if sh.has_text_frame and DEMO[8:] in sh.text_frame.text:
            sh.click_action.hyperlink.address = DEMO
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    if DEMO[8:] in r.text:
                        r.hyperlink.address = DEMO
akhir_prs.save(OUT)
os.remove(ISI)
print("tersimpan:", OUT, "slide", n, "langsung", rp(total), "total", rp(akhir))
