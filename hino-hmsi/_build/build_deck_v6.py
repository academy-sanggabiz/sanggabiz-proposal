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
                   "v6 Proposal Inventory Data Automation - PT HMSI.pptx")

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


# ================================================================== ISI (v6, versi ringkas)
A, T, B, H = "13314F", "15908F", "145B78", "222222"
MUDA, PUTIH, GARIS, TENGAH = "D7ECEC", "FFFFFF", "C9D3D8", MSO_ANCHOR.MIDDLE


def butir(isi, size=12.5):
    return [("•  " + b, size, H, False) for b in isi]


# ---------------- 9. kebutuhan
s = halaman("DARI OLAH DATA MANUAL KE SEKALI KLIK", "Yang berubah di tim Inventory HMSI")
text(s, 2.95, 1.8, 4.3, 0.35, "Sekarang", 15, "555555", True, "Montserrat")
text(s, 7.85, 1.8, 4.82, 0.35, "Setelah program", 15, T, True, "Montserrat")
for i, (a, b, c) in enumerate([
        ("Sumber data", "Banyak file ERP terpisah", "Satu folder, terbaca otomatis"),
        ("Cara mengolah", "Rumus dan salin manual", "Klik Refresh All"),
        ("Hasil", "Laporan dari sumber berbeda", "Satu dashboard, delapan modul"),
        ("Tim", "Baru mengenal Power Query", "4 Key User merawat sendiri")]):
    y = 2.25 + i * 1.05
    kotak(s, 0.67, y, 2.1, 0.92, [(a, 14, PUTIH, True)], B, anchor=TENGAH, pad=0.18)
    kotak(s, 2.95, y, 4.3, 0.92, [(b, 14, "555555", False)], "F3F4F5", "D9D9D9", anchor=TENGAH, pad=0.2)
    panah(s, 7.41, y + 0.31)
    kotak(s, 7.85, y, 4.82, 0.92, [(c, 15, A, True)], MUDA, anchor=TENGAH, pad=0.2)

# ---------------- 10. alur
s = halaman("ALUR PROGRAM", "Pekerjaan harian tetap berjalan. Setelah training, cukup tim inti yang terlibat.")
for i, (a, b, c, d, e) in enumerate([
        ("2 minggu", "Persiapan", "Peserta dan PIC data", ["Asesmen online", "Cek contoh data", "Sepakati KPI"], "Data siap"),
        ("2 hari", "Training", "20 peserta", ["Rapikan data", "Gabungkan data", "Buat dashboard"], "4 dashboard latihan"),
        ("3 hari", "Live project", "Tim inti 4 - 6 orang", ["Petakan data ERP", "Hubungkan data", "Susun dashboard"], "Prototype"),
        ("1 bulan", "Pendampingan", "Tim inti", ["2 sesi per minggu", "Lengkapi modul", "Uji dan serah terima"], "Siap dipakai")]):
    x = 0.67 + i * 3.06
    kotak(s, x, 1.9, 2.82, 1.25, [(a, 25, PUTIH, True), (b, 14, "BDE9EF", True)], B, anchor=TENGAH, pad=0.2)
    kotak(s, x, 3.23, 2.82, 1.95, [(c, 12.5, T, True)] + butir(d, 13.5), PUTIH, GARIS, anchor=TENGAH, pad=0.2)
    kotak(s, x, 5.26, 2.82, 0.95, [("Hasil", 11, T, True), (e, 14.5, A, True)], MUDA, anchor=TENGAH, pad=0.2)
    if i < 3:
        panah(s, x + 2.83, 2.38, 0.22, 0.28)

# ---------------- 11. alur data
s = halaman("TARUH FILE, KLIK REFRESH ALL", "Data ERP mengalir sendiri sampai ke dashboard.")
for i, (a, b) in enumerate([("Folder", "File ERP terbaru"), ("Power Query", "Rapikan dan gabung"), ("Data model", "Part dan depo terhubung"),
                            ("KPI", "Definisi resmi HMSI"), ("Dashboard", "Seluruh depo")]):
    x = 0.67 + i * 2.44
    kotak(s, x, 1.95, 2.24, 1.25, [(a, 15, PUTIH, True), (b, 11.5, PUTIH, False)],
          [B, "15808A", "15808A", "15808A", A][i], anchor=TENGAH, align=PP_ALIGN.CENTER)
    if i < 4:
        panah(s, x + 2.23, 2.44, 0.22, 0.26)
text(s, 0.67, 3.5, 12.0, 0.35, "Delapan modul dashboard", 15, A, True, "Montserrat")
for i, (a, b) in enumerate([("Stock on Hand", "Stok sekarang"), ("Stock Aging", "Umur stok"), ("Stock Movement", "Barang masuk dan keluar"),
                            ("Excess dan Slow Moving", "Stok berlebih dan lambat"), ("Stock Month", "Stok cukup berapa bulan"),
                            ("Fill Rate", "Permintaan terpenuhi"), ("Stock Distribution", "Sebaran antar depo"), ("PO Outstanding", "Pesanan belum datang")]):
    kotak(s, 0.67 + i % 4 * 3.06, 4.0 + i // 4 * 1.15, 2.82, 1.02, [(a, 13.5, A, True), (b, 12, "555555", False)],
          "F2F8F9", GARIS, anchor=TENGAH, pad=0.2)

# ---------------- 12. peran AI
s = halaman("AI MEMBANTU DI SETIAP LANGKAH", "AI menyusun draf. Tim HMSI memeriksa dan memutuskan.")
for i, (a, b, c) in enumerate([
        ("Persiapan", "Menyusun draf kamus data", "Arti kolom dan kode"), ("Olah data", "Menyarankan langkah Power Query", "Jumlah baris dan total"),
        ("Hitung KPI", "Menulis draf rumus", "Contoh hitungan"), ("Rancang dashboard", "AI agent membuat pilihan tampilan", "Rancangan terbaik"),
        ("Uji", "Mencari baris yang selisih", "Penyebabnya di ERP"), ("Rawat", "Menyusun ringkasan dan panduan", "Isi sebelum dibagikan")]):
    x, y = 0.67 + i % 3 * 4.06, 1.9 + i // 3 * 1.98
    kotak(s, x, y, 3.88, 1.85, latar=PUTIH, garis=GARIS)
    kotak(s, x, y, 3.88, 0.46, [(a, 13.5, PUTIH, True)], B, anchor=TENGAH, pad=0.2)
    kotak(s, x + 0.08, y + 0.5, 3.72, 0.68, [(b, 13.5, A, True)], anchor=TENGAH)
    kotak(s, x + 0.12, y + 1.23, 3.64, 0.5, [("Tim cek: " + c[0].lower() + c[1:], 12, T, True)], MUDA, anchor=TENGAH)
catatan(s, 5.92, "Data HMSI terjaga. ", "Kami hanya memakai alat AI yang diizinkan. Dashboard tetap berjalan di Excel tanpa AI.", 0.56)


# ---------------- 13-14. training
def hari(judul, sub, jadwal, modul2):
    s = halaman(judul, sub)
    for i, (jam, isi, kuat) in enumerate(jadwal):
        y = 1.9 + i * 0.86
        kotak(s, 0.67, y, 1.15, 0.76, [(jam, 14, PUTIH if kuat else A, True)], B if kuat else MUDA, anchor=TENGAH, align=PP_ALIGN.CENTER)
        kotak(s, 1.88, y, 2.75, 0.76, [(isi, 13, A if kuat else "555555", kuat)], "F2F8F9", anchor=TENGAH)
    for i, (no, nama, giat, hasil) in enumerate(modul2):
        x = 4.85 + i * 3.97
        kotak(s, x, 1.9, 3.85, 4.2, latar=PUTIH, garis=GARIS)
        kotak(s, x, 1.9, 3.85, 0.95, [(no, 11.5, "BDE9EF", True), (nama, 16, PUTIH, True)], B, anchor=TENGAH, pad=0.2)
        kotak(s, x + 0.08, 2.95, 3.69, 2.1, butir(giat, 14), anchor=TENGAH, pad=0.15)
        kotak(s, x + 0.15, 5.12, 3.55, 0.85, [("Hasil", 11, T, True), (hasil, 13.5, A, True)], MUDA, anchor=TENGAH)


hari("HARI 1: RAPIKAN DAN GABUNGKAN DATA", "20 peserta, 2 trainer, satu laptop per orang. Selesai pukul 17.00.",
     [("08.00", "Pembukaan", False), ("08.30", "Modul 1", True), ("12.00", "Istirahat", False), ("13.00", "Modul 2", True), ("16.30", "Kuis singkat", False)],
     [("Modul 1", "Merapikan data ERP", ["Sambungkan Excel ke folder", "Perbaiki tanggal dan kode part", "Minta saran AI, lalu uji"], "2 report ERP rapi"),
      ("Modul 2", "Menggabungkan report", ["Satukan file bulanan", "Cocokkan dengan master part", "Tambah file baru, klik Refresh"], "1 tabel yang ikut diperbarui")])
hari("HARI 2: BUAT DASHBOARD PERTAMA", "Peserta bekerja dalam empat kelompok. Selesai pukul 17.00.",
     [("08.00", "Ulasan Hari 1", False), ("08.30", "Modul 3", True), ("12.00", "Istirahat", False), ("13.00", "Modul 4", True), ("16.30", "Presentasi dan kuis", False)],
     [("Modul 3", "Menghubungkan data", ["Buat query yang bisa dipakai ulang", "Hubungkan stok, part, dan depo", "Coba kesalahan umum"], "Data model yang tersambung"),
      ("Modul 4", "Menyusun dashboard", ["Hitung KPI, dibantu AI", "AI agent membuat draf tampilan", "Bangun di Excel, cocokkan angkanya"], "1 dashboard per kelompok")])

# ---------------- 15. live project
s = halaman("LIVE PROJECT: 3 HARI DENGAN DATA HMSI", "Tim inti 4 - 6 orang membangun dashboard bersama 2 trainer.")
for i, (a, b, c, d) in enumerate([
        ("Hari 3", "Petakan", ["Buka setiap report ERP", "Tandai data yang dipakai", "Pilih rancangan dari AI agent"], "Peta data dan rancangan"),
        ("Hari 4", "Hubungkan", ["Buat query tiap sumber", "Pasang rumus KPI", "Cocokkan total dengan ERP"], "Data tersambung"),
        ("Hari 5", "Bangun", ["Susun dashboard di Excel", "Uji dengan file bulan lain", "Tunjukkan ke Project Owner"], "Prototype dashboard")]):
    x = 0.67 + i * 4.06
    kotak(s, x, 1.9, 3.88, 3.85, latar=PUTIH, garis=GARIS)
    kotak(s, x, 1.9, 3.88, 0.95, [(a, 11.5, "BDE9EF", True), (b, 18, PUTIH, True)], B, anchor=TENGAH, pad=0.2)
    kotak(s, x + 0.08, 2.93, 3.72, 1.75, butir(c, 14), anchor=TENGAH, pad=0.15)
    kotak(s, x + 0.15, 4.77, 3.58, 0.85, [("Hasil", 11, T, True), (d, 14, A, True)], MUDA, anchor=TENGAH)
    if i < 2:
        panah(s, x + 3.86, 2.24, 0.22, 0.28)
catatan(s, 5.9, "Hari 5: ", "modul yang datanya siap tampil dulu. Delapan modul lengkap di minggu ke-2 pendampingan.", 0.56)

# ---------------- 16. pendampingan
s = halaman("PENDAMPINGAN 1 BULAN", "Kami menemani tim inti sampai dashboard dipakai.")
for i, (a, b, c) in enumerate([("Perbaiki", "Query dan rumus KPI", "Data terbaru berjalan"), ("Satukan", "Semua modul", "8 modul lengkap"),
                               ("Uji", "Cocokkan dengan ERP", "Dashboard disetujui"), ("Serahkan", "Panduan dan pelatihan Key User", "Siap dipakai")]):
    x = 0.67 + i * 3.06
    kotak(s, x, 1.9, 2.82, 0.95, [(f"Minggu {i + 1}", 11.5, "BDE9EF", True), (a, 18, PUTIH, True)], B, anchor=TENGAH, pad=0.2)
    kotak(s, x, 2.93, 2.82, 0.85, [(b, 13.5, H, False)], PUTIH, GARIS, anchor=TENGAH, pad=0.2)
    kotak(s, x, 3.86, 2.82, 0.9, [("Target", 11, T, True), (c, 14, A, True)], MUDA, anchor=TENGAH, pad=0.2)
    if i < 3:
        panah(s, x + 2.83, 2.24, 0.22, 0.28)
for i, (a, b) in enumerate([("8", "sesi online, dua kali seminggu"), ("6", "hari perbaikan di antara sesi"), ("1", "sesi akhir di kantor HMSI")]):
    x = 0.67 + i * 4.06
    kotak(s, x, 5.05, 3.88, 1.1, latar="F2F8F9", garis=GARIS)
    text(s, x + 0.1, 5.17, 0.9, 0.8, a, 36, T, True, "Montserrat")
    kotak(s, x + 1.0, 5.1, 2.8, 1.0, [(b, 13.5, A, True)], "F2F8F9", anchor=TENGAH)

# ---------------- 17-18. demo
s = halaman("COBA SENDIRI DEMONYA", "Data rekaan. Bagian AI di demo masih simulasi.")
PIC = s.shapes.add_picture(os.path.join(ASSET, "demo-atas.png"), Inches(0.67), Inches(1.85), height=Inches(4.7))
gx = 0.67 + PIC.width / 914400 + 0.2
kotak(s, gx, 1.85, 12.67 - gx, 1.12, [("Buka demo di sini", 16, A, True), (DEMO.replace("https://", ""), 10.5, A, False)],
      "BDE9EF", "34BDCF", anchor=TENGAH, pad=0.18)
for i, (a, b) in enumerate([("1", "Klik Refresh All"), ("2", "Tanya asisten AI"), ("3", "Minta grafik baru")]):
    y = 3.09 + i * 1.17
    kotak(s, gx, y, 12.67 - gx, 1.12, latar="F2F8F9", garis=GARIS)
    text(s, gx + 0.1, y + 0.2, 0.8, 0.7, a, 30, T, True, "Montserrat")
    kotak(s, gx + 0.95, y + 0.06, 12.67 - gx - 1.05, 1.0, [(b, 16, A, True)], "F2F8F9", anchor=TENGAH)
s = halaman("LANGSUNG TERLIHAT DI DASHBOARD", "Baris pertama ditambahkan AI agent simulasi. Data rekaan.")
PIC = s.shapes.add_picture(os.path.join(ASSET, "demo-modul.png"), Inches(0.67), Inches(1.85), height=Inches(4.7))
gx = 0.67 + PIC.width / 914400 + 0.2
for i, b in enumerate(["Depo mana yang stoknya menumpuk?", "Part mana yang jarang bergerak?", "PO mana yang terlambat?"]):
    kotak(s, gx, 1.85 + i * 1.2, 12.67 - gx, 1.08, [(b, 16, A, True)], MUDA, anchor=TENGAH, pad=0.25)
kotak(s, gx, 5.45, 12.67 - gx, 1.1, [("Versi HMSI dibangun di Microsoft Excel dengan data dan KPI HMSI.", 13.5, H, False)],
      "F2F8F9", GARIS, anchor=TENGAH, pad=0.25)

# ---------------- 19. trainer
s = halaman("TIM YANG MENDAMPINGI HMSI", "Dua trainer hadir di training dan live project.")
for i, (f_, nama, bidang, isi, peran) in enumerate([
        ("trainer-muchson", "Muhammad Muchson Attoyibi", "Head of Academic Sanggabiz",
         ["Pengajar Excel dan AI", "20+ program, 1.500+ peserta", "Membangun AI agent untuk bisnis"], "Excel, Power Query, AI agent"),
        ("trainer-yoga", "Yoga Pratama Samsugiharja", "Konsultan data dan perbaikan proses",
         ["Lean Six Sigma di PT Pupuk Iskandar Muda", "KPI 364 program Pemkot Yogyakarta", "Eks GoTo dan AirAsia"], "KPI dan membaca dashboard")]):
    x = 0.67 + i * 6.08
    kotak(s, x, 1.85, 5.92, 2.95, latar=PUTIH, garis=GARIS)
    s.shapes.add_picture(os.path.join(ASSET, f_ + ".png"), Inches(x + 0.18), Inches(2.03), Inches(1.75))
    kotak(s, x + 2.0, 1.95, 3.85, 0.85, [(nama, 14, A, True), (bidang, 12, T, True)], pad=0.08)
    kotak(s, x + 2.0, 2.78, 3.85, 1.15, butir(isi, 12.5), pad=0.08)
    kotak(s, x + 0.18, 4.05, 5.56, 0.58, [("Mengajar: " + peran, 13, A, True)], MUDA, anchor=TENGAH, pad=0.2)
for i, (f_, nama, bidang, peran) in enumerate([
        ("trainer-amanatul", "Amanatul Amriyah", "Data Analyst Sanggabiz", "Memeriksa query dan dashboard"),
        ("trainer-dwi-andi", "Dwi Andi Rohmatika", "CEO Sanggabiz, MBA Cambridge", "Penanggung jawab mutu")]):
    x = 0.67 + i * 6.08
    kotak(s, x, 4.95, 5.92, 1.5, latar="F2F8F9", garis=GARIS)
    s.shapes.add_picture(os.path.join(ASSET, f_ + ".png"), Inches(x + 0.18), Inches(5.1), Inches(1.2))
    kotak(s, x + 1.5, 5.05, 4.3, 1.3, [(nama, 14, A, True), (bidang, 12, T, True), (peran, 12.5, H, False)], "F2F8F9", anchor=TENGAH)

# ---------------- 20. yang didapat
s = halaman("YANG DIDAPAT HMSI", "Semua berkas bisa diedit dan dikembangkan sendiri.")
for i, (a, b, c) in enumerate([("20", "peserta", ["Modul dan file latihan", "Dashboard buatan sendiri", "Contoh perintah AI", "Sertifikat elektronik"]),
                               ("8", "modul dashboard", ["Workbook Power Query", "Master Inventory Dashboard", "Data model siap pakai", "4 Key User terlatih"]),
                               ("1", "paket dokumen", ["Kamus data", "Definisi KPI", "Panduan pengguna", "Laporan uji terima"])]):
    x = 0.67 + i * 4.06
    kotak(s, x, 1.9, 3.88, 4.3, latar=PUTIH, garis=GARIS)
    kotak(s, x, 1.9, 3.88, 1.45, [(a, 40, PUTIH, True), (b, 15, "BDE9EF", True)], B, anchor=TENGAH, align=PP_ALIGN.CENTER)
    kotak(s, x + 0.1, 3.5, 3.68, 2.55, butir(c, 15), anchor=TENGAH, pad=0.25)

# ---------------- 21. ukuran keberhasilan
s = halaman("UKURAN KEBERHASILAN", "Mengikuti TNA HMSI. Target final disepakati setelah kondisi awal diukur.")
for i, (a, b, c) in enumerate([("8 dari 8", "modul tampil", "Dicek satu per satu"), ("70%", "waktu olah data berkurang", "Target minimal, sebelum dan sesudah"),
                               ("100%", "angka kontrol cocok", "Dicocokkan dengan ERP"), ("1 klik", "data diperbarui", "Diuji dengan file baru"),
                               ("4 orang", "Key User mandiri", "Lulus uji praktik"), ("Rutin", "dipakai tim", "Dipantau di siklus kerja")]):
    x, y = 0.67 + i % 3 * 4.06, 1.9 + i // 3 * 1.98
    kotak(s, x, y, 3.88, 1.85, latar="F2F8F9", garis=GARIS)
    text(s, x, y + 0.12, 3.88, 0.7, a, 30, T, True, "Montserrat")
    text(s, x, y + 0.88, 3.88, 0.35, b, 15, A, True)
    text(s, x, y + 1.3, 3.88, 0.3, c, 12, "555555")
catatan(s, 5.92, "Catatan: ", "hasil tiap modul bergantung pada kelengkapan data ERP. Kekurangannya kita bahas di Hari 3.", 0.56)

# ---------------- 22. anggaran
GRUP = [
    ("Persiapan", [("Manajer proyek: koordinasi, jadwal, dan pelaporan", 0.5, "orang-bulan", 8_000_000),
                   ("Pemeriksaan contoh data ERP dan definisi KPI", 2, "orang-hari", 2_000_000),
                   ("Penyusunan modul, file latihan, dan soal kuis", 1, "paket", 4_000_000)]),
    ("Training 2 hari", [("Dua trainer, tatap muka 8 jam per hari", 2, "hari", 9_000_000),
                         ("Modul cetak dan perlengkapan peserta", 20, "set", 75_000)]),
    ("Live project 3 hari", [("Trainer utama, pendamping project", 3, "orang-hari", 2_000_000),
                             ("Trainer kedua, pendamping project", 3, "orang-hari", 1_000_000)]),
    ("Pendampingan 1 bulan", [("Sesi konsultasi online, termasuk persiapan", 8, "sesi", 750_000),
                              ("Perbaikan query dan dashboard di antara sesi", 6, "orang-hari", 1_000_000),
                              ("Pendampingan uji terima dan pencocokan ERP", 1, "orang-hari", 1_000_000),
                              ("Sesi akhir dan serah terima tatap muka", 1, "orang-hari", 2_000_000),
                              ("Panduan pengguna, kamus data, dan dokumen teknis", 1, "paket", 2_500_000)]),
    ("Evaluasi dan pendukung", [("Asesmen awal, penilaian, survei, dan laporan akhir", 1, "paket", 2_500_000),
                                ("Transport lokal tim ke Jatake", 12, "orang-hari", 150_000),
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
fee = total * 0.10
akhir = total + fee
rows += [("s", [" ", "Jumlah biaya langsung", " ", " ", rp(total)]),
         ("f", [" ", "Fee 10 persen", " ", " ", rp(fee)]),
         ("t", [" ", "Total penawaran", " ", " ", rp(akhir)])]
s = new_slide(R_BIAYA)
header(s, "RINCIAN ANGGARAN", "Satu paket: training 20 peserta, live project, dan pendampingan 1 bulan.")
tb = find(s, "Table 16")
rebuild_table(tb, rows, {"g": 1, "i": 2, "s": 20, "f": 21, "t": 22})
for r in tb.table.rows:
    r.height = Inches(0.178)
for c in tb._element.iter(qn("a:tcPr")):
    c.set("marT", "9000")
    c.set("marB", "9000")
set_text(find(s, "TextBox 18"), ["Total penawaran", "Rp " + rp(akhir),
                                 "Tanpa tambahan PPN"])
set_text(find(s, "TextBox 20"), ["Sudah termasuk",
                                 "• Trainer, tim pendukung, manajer proyek",
                                 "• Modul dan sertifikat",
                                 "• 8 sesi online, 1 sesi akhir",
                                 "• Dashboard dan dokumen",
                                 "• Transport lokal"])
set_text(find(s, "TextBox 22"), ["Disediakan HMSI",
                                 "• Ruang, internet, konsumsi",
                                 "• Laptop, Excel, akun AI"])
set_text(find(s, "TextBox 24"), "Belum termasuk: konsumsi, perjalanan antarkota, dan penginapan trainer.")

# ---------------- 23. langkah berikutnya
s = halaman("LANGKAH BERIKUTNYA", "Data siap sebelum Hari 1, supaya live project langsung membangun.")
for i, (a, b, c) in enumerate([("H-14", "Rapat awal", "Pilih tanggal, daftar report"), ("H-10", "Kirim data", "Contoh 3 - 6 bulan, disamarkan"),
                               ("H-5", "Sepakati KPI", "Bahas hasil cek data"), ("H-1", "Cek akhir", "Folder, akses, dan laptop")]):
    x = 0.67 + i * 3.06
    kotak(s, x, 1.9, 2.82, 0.9, [(a, 24, PUTIH, True)], B, anchor=TENGAH, align=PP_ALIGN.CENTER)
    kotak(s, x, 2.88, 2.82, 1.2, [(b, 15, A, True), (c, 12.5, H, False)], PUTIH, GARIS, anchor=TENGAH, align=PP_ALIGN.CENTER)
    if i < 3:
        panah(s, x + 2.83, 2.21, 0.22, 0.28)
text(s, 0.67, 4.35, 12.0, 0.35, "Yang kami perlukan dari HMSI", 15, A, True, "Montserrat")
for i, (a, b) in enumerate([("1 Project Owner", "Pengambil keputusan"), ("4 Key User", "Calon perawat dashboard"), ("PIC tiap report", "Paham isi data ERP")]):
    kotak(s, 0.67 + i * 4.06, 4.85, 3.88, 1.2, [(a, 16, A, True), (b, 13, "555555", False)], MUDA, anchor=TENGAH, align=PP_ALIGN.CENTER)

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
