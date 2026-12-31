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
                   "v9 Proposal Inventory Data Automation - PT HMSI.pptx")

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


# ================================================================== ISI (v9, gaya visual seperti proposal Atrindo)
TEAL, BIRU, NAVY, UNGU, EMAS, ABU = "15908F", "145B78", "13314F", "6D4BB8", "B97F00", "6B7F8C"
MUDA, LEMBUT, GARIS, PUTIH = "D7ECEC", "F2F8F9", "CFE0E3", "FFFFFF"
TENGAH, PUSAT, M = MSO_ANCHOR.MIDDLE, PP_ALIGN.CENTER, "Montserrat"
KIRI, PERSEGI = PP_ALIGN.LEFT, MSO_SHAPE.RECTANGLE


def tulis(s, x, y, w, h, isi, align=KIRI, anchor=TENGAH):
    """Teks tanpa latar. isi: daftar (teks, ukuran, warna, tebal[, huruf])."""
    tf = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)).text_frame
    tf.word_wrap, tf.vertical_anchor = True, anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0.03)
    for i, b in enumerate(isi):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        r = p.add_run()
        r.text = b[0]
        r.font.size, r.font.bold, r.font.name = Pt(b[1]), b[3], b[4] if len(b) > 4 else "Inter"
        r.font.color.rgb = RGBColor.from_string(b[2])


def ikon(s, nama, x, y, d, warna=None):
    """Ikon putih, di atas bulatan bila warna diisi."""
    if warna:
        kotak(s, x, y, d, d, latar=warna, bentuk=MSO_SHAPE.OVAL)
    m = d * 0.25 if warna else 0
    s.shapes.add_picture(os.path.join(ASSET, "ikon", nama + ".png"), Inches(x + m), Inches(y + m), Inches(d - 2 * m))


def bulat(s, nama, x, y, d, warna):
    """Foto trainer berbentuk bulat dengan bingkai warna."""
    kotak(s, x - 0.06, y - 0.06, d + 0.12, d + 0.12, latar=warna, bentuk=MSO_SHAPE.OVAL)
    p = s.shapes.add_picture(os.path.join(ASSET, nama + ".png"), Inches(x), Inches(y), Inches(d), Inches(d))
    p.auto_shape_type = MSO_SHAPE.OVAL


def pita(s, y, isi, h=0.56, size=13.5):
    kotak(s, 0.67, y, 12.0, h, [(isi, size, NAVY, True)], "FBF3FE", "E2A9F1", anchor=TENGAH, align=PUSAT, sudut=0.1)


# ---------------- 7. kebutuhan
s = halaman("KEBUTUHAN TIM INVENTORY HMSI", "Berdasarkan Training Need Analysis (TNA) yang kami terima")
for k, (ic, nama, kini, target, w) in enumerate([
        ("database", "Sumber data", "Report ERP dan master list masih terpisah", "Terhubung dalam satu data model", TEAL),
        ("refresh-cw", "Pengolahan data", "Sebagian masih dikerjakan manual", "Otomatis melalui Refresh All", BIRU),
        ("layout-dashboard", "Reporting", "Belum ada satu sumber data yang konsisten", "Satu dashboard untuk seluruh depo", NAVY),
        ("users", "Kemampuan tim", "Perlu lebih banyak praktik Power Query", "Key User dapat mengelola secara mandiri", UNGU)]):
    x = 0.67 + k * 3.04
    kotak(s, x, 1.85, 2.88, 4.78, latar=w, sudut=0.1)
    ikon(s, ic, x + 1.09, 2.05, 0.7)
    tulis(s, x + 0.1, 2.85, 2.68, 0.45, [(nama, 17, PUTIH, True, M)], PUSAT)
    tulis(s, x + 0.2, 3.4, 2.48, 1.2, [("Kondisi saat ini", 11, MUDA, True), (kini, 13.5, PUTIH, False)], PUSAT, MSO_ANCHOR.TOP)
    kotak(s, x + 0.13, 4.75, 2.62, 1.73, latar=PUTIH, sudut=0.08)
    ikon(s, "circle-check", x + 1.22, 4.87, 0.44, w)
    tulis(s, x + 0.25, 5.36, 2.38, 1.05, [("Target setelah program", 11, w, True), (target, 14, NAVY, True)], PUSAT, MSO_ANCHOR.TOP)

# ---------------- 8. alur program
s = halaman("ALUR PROGRAM", "Empat tahap, mulai dari persiapan data sampai dashboard siap digunakan")
kotak(s, 2.1, 2.49, 9.1, 0.07, latar=GARIS, bentuk=PERSEGI)
for k, (ic, lama, nama, siapa, isi_, hasil, w) in enumerate([
        ("clipboard-list", "2 minggu", "Persiapan", "Peserta dan PIC data", ["Pre-assessment peserta", "Pengecekan contoh data", "Penetapan definisi KPI"], "Data dan KPI siap digunakan", TEAL),
        ("presentation", "2 hari", "Training", "20 peserta", ["Data cleaning", "Penggabungan data", "Pembuatan dashboard"], "Dashboard latihan per kelompok", BIRU),
        ("rocket", "3 hari", "Live project", "Tim inti, 4 - 6 orang", ["Pemetaan data ERP", "Integrasi data", "Pembuatan dashboard"], "Prototype dashboard HMSI", NAVY),
        ("handshake", "1 bulan", "Pendampingan", "Tim inti", ["Konsultasi online", "Penyempurnaan", "UAT dan serah terima"], "Dashboard siap digunakan", UNGU)]):
    x = 0.67 + k * 3.04
    ikon(s, ic, x + 0.89, 1.97, 1.1, w)
    tulis(s, x, 3.13, 2.88, 0.8, [(lama, 21, w, True, M), (nama, 15, NAVY, True, M)], PUSAT)
    kotak(s, x, 4.02, 2.88, 2.61, latar=LEMBUT, garis=GARIS, sudut=0.1)
    tulis(s, x + 0.1, 4.09, 2.68, 0.3, [(siapa, 11.5, w, True)], PUSAT)
    tulis(s, x + 0.1, 4.42, 2.68, 1.2, [(b, 13.5, "222222", False) for b in isi_], PUSAT)
    kotak(s, x + 0.12, 5.78, 2.64, 0.72, [(hasil, 12, PUTIH, True)], w, anchor=TENGAH, align=PUSAT, sudut=0.08)

# ---------------- 9. cara kerja dashboard
s = halaman("CARA KERJA DASHBOARD", "Simpan file ERP terbaru di folder yang ditentukan, lalu klik Refresh All")
kotak(s, 1.8, 2.44, 9.7, 0.07, latar=GARIS, bentuk=PERSEGI)
for k, (ic, a, b, w) in enumerate([("folder-open", "Folder data", "Report ERP dan master list", TEAL), ("brush-cleaning", "Power Query", "Membersihkan dan menggabungkan data", TEAL),
                                   ("network", "Data model", "Menghubungkan part, depo, dan transaksi", BIRU), ("calculator", "Perhitungan KPI", "Sesuai definisi HMSI", NAVY),
                                   ("layout-dashboard", "Dashboard", "Kondisi stok seluruh depo", UNGU)]):
    x = 0.67 + k * 2.4
    ikon(s, ic, x + 0.68, 1.95, 1.04, w)
    tulis(s, x, 3.05, 2.4, 0.36, [(a, 15, NAVY, True, M)], PUSAT)
    tulis(s, x + 0.12, 3.4, 2.16, 0.5, [(b, 12, "444444", False)], PUSAT, MSO_ANCHOR.TOP)
kotak(s, 0.67, 4.08, 12.0, 2.55, latar=LEMBUT, garis=GARIS, sudut=0.1)
tulis(s, 0.67, 4.14, 12.0, 0.4, [("Delapan modul dalam Master Inventory Dashboard", 15, NAVY, True, M)], PUSAT)
for k, (ic, a, b) in enumerate([("package", "Stock on Hand", "Jumlah dan nilai stok"), ("hourglass", "Stock Aging", "Lama penyimpanan"),
                                ("arrow-left-right", "Stock Movement", "Barang masuk dan keluar"), ("boxes", "Excess, Slow Moving", "Stok jarang bergerak"),
                                ("calendar-days", "Stock Month", "Stok untuk berapa bulan"), ("percent", "Fill Rate", "Permintaan terpenuhi"),
                                ("warehouse", "Stock Distribution", "Stok di setiap depo"), ("truck", "PO Outstanding", "PO belum diterima")]):
    x, y = 0.9 + k % 4 * 2.93, 4.63 + k // 4 * 0.98
    kotak(s, x, y, 2.75, 0.86, latar=PUTIH, garis=GARIS, sudut=0.08)
    ikon(s, ic, x + 0.12, y + 0.16, 0.54, [TEAL, BIRU, NAVY, UNGU][k % 4])
    tulis(s, x + 0.75, y + 0.08, 1.97, 0.7, [(a, 12, NAVY, True), (b, 10.5, "555555", False)])

# ---------------- 10. penggunaan AI
s = halaman("PENGGUNAAN AI DALAM PROGRAM", "AI membantu mempercepat pekerjaan. Hasilnya tetap diperiksa oleh tim HMSI.")
for k, (ic, a, b, c, w) in enumerate([
        ("database", "Persiapan data", "Membantu menyusun kamus data", "arti kolom dan kode", TEAL),
        ("brush-cleaning", "Pengolahan data", "Memberi saran langkah Power Query", "jumlah baris dan total", BIRU),
        ("calculator", "Perhitungan KPI", "Membantu menulis rumus KPI", "hasil perhitungan", NAVY),
        ("bot", "Desain dashboard", "AI agent membuat beberapa opsi desain", "kesesuaian kebutuhan", UNGU),
        ("scan-search", "Pengujian", "Membantu menemukan selisih data", "penyebab selisih di ERP", TEAL),
        ("file-text", "Dokumentasi", "Membantu menyusun panduan pengguna", "kelengkapan isi", BIRU)]):
    x, y = 0.67 + k % 3 * 4.06, 1.85 + k // 3 * 2.03
    kotak(s, x, y, 3.88, 1.9, latar=LEMBUT, garis=GARIS, sudut=0.1)
    ikon(s, ic, x + 0.18, y + 0.24, 0.86, w)
    tulis(s, x + 1.18, y + 0.14, 2.6, 1.08, [(a, 15, NAVY, True, M), (b, 12.5, "333333", False)])
    kotak(s, x + 0.15, y + 1.32, 3.58, 0.44, [("Diperiksa tim: " + c, 11.5, w, True)], PUTIH, GARIS, anchor=TENGAH, align=PUSAT, sudut=0.2)
kotak(s, 0.67, 5.95, 12.0, 0.66, latar="FBF3FE", garis="E2A9F1", sudut=0.1)
ikon(s, "shield-check", 0.87, 6.06, 0.44, UNGU)
tulis(s, 1.45, 5.98, 11.1, 0.6, [("Kami hanya menggunakan tools AI yang disetujui HMSI. Dashboard tetap dapat digunakan di Excel tanpa AI.", 13, NAVY, True)])

# ---------------- 11. jadwal training
s = halaman("JADWAL TRAINING 2 HARI", "08.00 - 17.00 WIB di kantor HMSI, Jatake. Untuk 20 peserta dan 2 trainer.")


def j(t):
    return int(t[:2]) + int(t[3:]) / 60


x0, per = 2.03, 1.18
for h in range(8, 18):
    text(s, x0 + (h - 8) * per - 0.4, 1.83, 0.8, 0.28, f"{h:02d}.00", 10.5, "777777")
    kotak(s, x0 + (h - 8) * per - 0.005, 2.14, 0.01, 3.72, latar="DDE7E9", bentuk=PERSEGI)
REHAT, SIANG = ("", None, None), ("Istirahat", None, None)
for k, (nama, tema, blok) in enumerate([
        ("Hari 1", "Dasar\nPower Query", [
            ("08.00", "08.30", ("Pembukaan", "presentation", ABU)), ("08.30", "10.00", ("Data cleaning", "brush-cleaning", TEAL)), ("10.00", "10.15", REHAT),
            ("10.15", "12.00", ("Praktik data cleaning", "laptop", TEAL)), ("12.00", "13.00", SIANG), ("13.00", "15.00", ("Penggabungan data", "combine", BIRU)),
            ("15.00", "15.15", REHAT), ("15.15", "16.30", ("Praktik Refresh All", "refresh-cw", BIRU)), ("16.30", "17.00", ("Kuis", "award", ABU))]),
        ("Hari 2", "Data model\ndan dashboard", [
            ("08.00", "08.30", ("Review", "history", ABU)), ("08.30", "10.00", ("Reusable query", "layers", NAVY)), ("10.00", "10.15", REHAT),
            ("10.15", "12.00", ("Data model", "network", NAVY)), ("12.00", "13.00", SIANG), ("13.00", "15.00", ("Perhitungan KPI", "calculator", UNGU)),
            ("15.00", "15.15", REHAT), ("15.15", "16.30", ("Dashboard dengan AI", "bot", UNGU)), ("16.30", "17.00", ("Presentasi", "award", ABU))])]):
    y, t = 2.2 + k * 1.86, 1.74
    kotak(s, 0.67, y, 1.27, t, [(nama, 17, PUTIH, True)] + [(b, 10.5, MUDA, False) for b in tema.split("\n")], NAVY, anchor=TENGAH, align=PUSAT, pad=0.03)
    for a, b, (nm, ic, w) in blok:
        x, lebar = x0 + (j(a) - 8) * per + 0.02, (j(b) - j(a)) * per - 0.04
        kotak(s, x, y, lebar, t, latar=w or "E9EFF1", sudut=0.06)
        if not w:
            if nm:
                tulis(s, x, y, lebar, t, [(nm, 11, "666666", False)], PUSAT)
        elif lebar < 0.8:  # balok 30 menit: teks tegak
            ikon(s, ic, x + lebar / 2 - 0.15, y + 0.14, 0.3)
            tb_ = s.shapes.add_textbox(Inches(x + lebar / 2 - 0.6), Inches(y + 0.5 + 0.6 - 0.17), Inches(1.2), Inches(0.34))
            tb_.rotation = 270
            tb_.text_frame.margin_top = tb_.text_frame.margin_bottom = 0
            tb_.text_frame.vertical_anchor = TENGAH
            p_ = tb_.text_frame.paragraphs[0]
            p_.alignment = PUSAT
            r_ = p_.add_run()
            r_.text = nm
            r_.font.size, r_.font.bold, r_.font.name = Pt(11), True, "Inter"
            r_.font.color.rgb = RGBColor.from_string(PUTIH)
        else:
            ikon(s, ic, x + lebar / 2 - 0.27, y + 0.27, 0.54)
            tulis(s, x + 0.05, y + 0.9, lebar - 0.1, 0.62, [(nm, 13, PUTIH, True)], PUSAT, MSO_ANCHOR.TOP)
pita(s, 6.05, "Setiap peserta praktik langsung di laptop masing-masing")


# ---------------- 12-13. silabus
def modul_besar(s, k, lab, nama, ic, w, tujuan, langkah, hasil):
    x = 0.67 + k * 6.09
    kotak(s, x, 1.85, 5.91, 4.78, latar=PUTIH, garis=GARIS, sudut=0.1)
    kotak(s, x, 1.85, 5.91, 1.45, latar=w, sudut=0.1)
    ikon(s, ic, x + 0.3, 2.15, 0.85)
    tulis(s, x + 1.4, 1.93, 4.4, 1.3, [(lab, 11.5, MUDA, True, M), (nama, 21, PUTIH, True, M), (tujuan, 12.5, PUTIH, False)])
    for m, (ik, isi_) in enumerate(langkah):
        y = 3.5 + m * 0.75
        ikon(s, ik, x + 0.3, y, 0.6, w)
        tulis(s, x + 1.07, y, 4.7, 0.6, [(isi_, 14, "222222", False)])
    kotak(s, x + 0.2, 5.82, 5.51, 0.64, [("Hasil: " + hasil, 13.5, NAVY, True)], MUDA, anchor=TENGAH, align=PUSAT, sudut=0.15)


s = halaman("SILABUS HARI 1: DASAR POWER QUERY", "Tujuan, kegiatan, dan hasil setiap modul")
modul_besar(s, 0, "MODUL 1", "Data cleaning", "brush-cleaning", TEAL, "Menyiapkan report ERP agar siap diolah",
            [("folder-open", "Menghubungkan Excel dengan folder report ERP"), ("list-checks", "Merapikan tanggal, part number, dan data ganda"), ("sparkles", "Meminta saran AI saat menemukan kendala")],
            "Dua report ERP yang siap diolah")
modul_besar(s, 1, "MODUL 2", "Penggabungan data", "combine", BIRU, "Menyatukan beberapa report menjadi satu tabel",
            [("layers", "Menggabungkan report dari beberapa bulan"), ("link", "Mencocokkan data transaksi dengan master part"), ("refresh-cw", "Memperbarui data melalui Refresh All")],
            "Satu tabel data yang bisa di-refresh")
s = halaman("SILABUS HARI 2: DATA MODEL DAN DASHBOARD", "Peserta dibagi menjadi empat kelompok")
modul_besar(s, 0, "MODUL 3", "Data model", "network", NAVY, "Menghubungkan semua data untuk dianalisis",
            [("layers", "Membuat query yang dapat digunakan berulang"), ("link", "Menghubungkan data stok, part, dan depo"), ("wrench", "Mengatasi error yang sering muncul")],
            "Data model yang siap dianalisis")
modul_besar(s, 1, "MODUL 4", "Pembuatan dashboard", "layout-dashboard", UNGU, "Menampilkan KPI inventory dalam dashboard",
            [("calculator", "Menghitung KPI inventory dengan bantuan AI"), ("bot", "Membuat opsi desain dengan AI agent"), ("chart-column", "Menyusun dashboard dan memeriksa angkanya")],
            "Satu dashboard dari setiap kelompok")

# ---------------- 14. live project
s = halaman("LIVE PROJECT HARI 3 - 5", "Tim inti HMSI (4 - 6 orang) membuat dashboard dengan data HMSI, didampingi dua trainer")
for k, (a, b, ic, w, langkah, hasil) in enumerate([
        ("HARI 3", "Pemetaan data", "map", TEAL, [("search", "Memeriksa isi setiap report ERP"), ("list-checks", "Menentukan data untuk setiap modul"), ("palette", "Memilih desain dari opsi AI agent")], "Data mapping dan desain"),
        ("HARI 4", "Integrasi data", "network", BIRU, [("database", "Membuat query setiap sumber data"), ("calculator", "Menerapkan rumus KPI"), ("circle-check", "Mencocokkan hasil dengan ERP")], "Data yang terintegrasi"),
        ("HARI 5", "Pembuatan dashboard", "layout-dashboard", UNGU, [("chart-column", "Menyusun dashboard di Excel"), ("refresh-cw", "Menguji dengan data bulan lain"), ("presentation", "Presentasi ke Project Owner")], "Prototype dashboard")]):
    x = 0.67 + k * 4.06
    kotak(s, x, 1.85, 3.88, 3.98, latar=PUTIH, garis=GARIS, sudut=0.1)
    kotak(s, x, 1.85, 3.88, 1.05, latar=w, sudut=0.1)
    ikon(s, ic, x + 0.2, 2.08, 0.6)
    tulis(s, x + 0.95, 1.9, 2.88, 0.95, [(a, 11, MUDA, True, M), (b, 16, PUTIH, True, M)])
    for m, (ik, isi_) in enumerate(langkah):
        y = 3.05 + m * 0.67
        ikon(s, ik, x + 0.18, y, 0.54, w)
        tulis(s, x + 0.83, y, 3.0, 0.54, [(isi_, 12.5, "222222", False)])
    kotak(s, x + 0.15, 5.12, 3.58, 0.57, [("Hasil: " + hasil, 12.5, NAVY, True)], MUDA, anchor=TENGAH, align=PUSAT, sudut=0.15)
pita(s, 6.02, "Prototype memuat modul yang datanya sudah lengkap. Modul lainnya diselesaikan saat pendampingan.", 0.58, 12.5)

# ---------------- 15. pendampingan
s = halaman("PENDAMPINGAN SELAMA 1 BULAN", "Kami mendampingi tim inti sampai dashboard selesai diuji dan siap digunakan")
kotak(s, 2.1, 2.49, 9.1, 0.07, latar=GARIS, bentuk=PERSEGI)
for k, (ic, a, b, c, w) in enumerate([
        ("wrench", "Penyempurnaan", "Memperbaiki query dan rumus KPI", "Refresh berjalan lancar", TEAL), ("layers", "Integrasi modul", "Menggabungkan semua modul", "Delapan modul lengkap", BIRU),
        ("circle-check", "UAT", "Menguji dan rekonsiliasi dengan ERP", "Dashboard disetujui", NAVY), ("key-round", "Serah terima", "Melatih Key User dan menyerahkan panduan", "Dashboard siap digunakan", UNGU)]):
    x = 0.67 + k * 3.04
    ikon(s, ic, x + 0.89, 1.97, 1.1, w)
    tulis(s, x, 3.13, 2.88, 0.7, [(f"Minggu {k + 1}", 12, w, True, M), (a, 16, NAVY, True, M)], PUSAT)
    tulis(s, x + 0.15, 3.83, 2.58, 0.52, [(b, 12.5, "444444", False)], PUSAT, MSO_ANCHOR.TOP)
    kotak(s, x + 0.12, 4.42, 2.64, 0.46, [(c, 12, NAVY, True)], MUDA, anchor=TENGAH, align=PUSAT, sudut=0.15)
for k, (ic, a, b, w) in enumerate([("video", "8", "sesi konsultasi online,\ndua kali seminggu", TEAL), ("laptop", "6", "hari kerja untuk\npenyempurnaan dashboard", BIRU), ("handshake", "1", "kunjungan ke HMSI\nuntuk serah terima", UNGU)]):
    x = 0.67 + k * 4.06
    kotak(s, x, 5.2, 3.88, 1.4, latar=w, sudut=0.1)
    ikon(s, ic, x + 0.25, 5.6, 0.6)
    tulis(s, x + 0.95, 5.3, 0.75, 1.2, [(a, 44, PUTIH, True, M)], PUSAT)
    tulis(s, x + 1.75, 5.3, 2.08, 1.2, [(b_, 12.5, PUTIH, True) for b_ in b.split("\n")])

# ---------------- 16-17. demo
s = halaman("DEMO DASHBOARD", "Demo ini menggunakan data dummy. Fitur AI di dalamnya masih berupa simulasi.")
PIC = s.shapes.add_picture(os.path.join(ASSET, "demo-atas.png"), Inches(0.67), Inches(1.85), height=Inches(4.78))
gx = 0.67 + PIC.width / 914400 + 0.2
gw = 12.67 - gx
kotak(s, gx, 1.85, gw, 1.2, [("Buka demo dashboard", 16, NAVY, True), (DEMO.replace("https://", ""), 10.5, NAVY, False)], "BDE9EF", "34BDCF", anchor=TENGAH, pad=0.18)
for k, (ic, a, b, w) in enumerate([("refresh-cw", "Refresh All", "Memperbarui data", TEAL), ("messages-square", "Asisten AI", "Menjawab pertanyaan tentang stok", BIRU), ("bot", "AI agent", "Membuat grafik baru", UNGU)]):
    y = 3.2 + k * 1.16
    kotak(s, gx, y, gw, 1.06 + (0.05 if k == 2 else 0), latar=LEMBUT, garis=GARIS, sudut=0.1)
    ikon(s, ic, gx + 0.2, y + 0.16, 0.74, w)
    tulis(s, gx + 1.1, y + 0.08, gw - 1.2, 0.9, [(a, 16, NAVY, True, M), (b, 12.5, "444444", False)])
s = halaman("CONTOH TAMPILAN DASHBOARD", "Tiga grafik teratas berasal dari simulasi AI agent. Semua angka adalah data dummy.")
PIC = s.shapes.add_picture(os.path.join(ASSET, "demo-modul.png"), Inches(0.67), Inches(1.85), height=Inches(4.78))
gx = 0.67 + PIC.width / 914400 + 0.2
gw = 12.67 - gx
tulis(s, gx, 1.85, gw, 0.4, [("Dashboard membantu tim menjawab:", 14, TEAL, True)])
for k, (ic, a, w) in enumerate([("warehouse", "Depo mana yang stoknya berlebih?", TEAL), ("hourglass", "Part apa saja yang jarang bergerak?", BIRU), ("truck", "PO mana yang melewati jatuh tempo?", NAVY)]):
    y = 2.35 + k * 1.06
    kotak(s, gx, y, gw, 0.96, latar=LEMBUT, garis=GARIS, sudut=0.1)
    ikon(s, ic, gx + 0.18, y + 0.15, 0.66, w)
    tulis(s, gx + 1.0, y + 0.05, gw - 1.1, 0.86, [(a, 14, NAVY, True)])
kotak(s, gx, 5.55, gw, 1.08, latar=UNGU, sudut=0.1)
ikon(s, "file-spreadsheet", gx + 0.25, 5.84, 0.52)
tulis(s, gx + 1.0, 5.6, gw - 1.15, 0.98, [("Dashboard HMSI dibuat di Microsoft Excel sesuai data dan KPI HMSI", 13.5, PUTIH, True)])

# ---------------- 18. trainer
s = halaman("TRAINER DAN TIM PENDUKUNG", "Dua trainer membawakan training dan live project, didukung oleh tim Sanggabiz")
for k, (f_, nama, bidang, isi_, materi, w) in enumerate([
        ("trainer-muchson", "Muhammad Muchson Attoyibi", "Head of Academic Sanggabiz",
         [("presentation", "Berpengalaman mengajar Excel dan AI"), ("users", "20+ pelatihan untuk 1.500+ peserta"), ("bot", "Mengembangkan AI agent untuk bisnis")], "Excel, Power Query, dan AI", TEAL),
        ("trainer-yoga", "Yoga Pratama Samsugiharja", "Konsultan data dan perbaikan proses",
         [("gauge", "Lean Six Sigma di PT Pupuk Iskandar Muda"), ("target", "Menyusun KPI program Pemkot Yogyakarta"), ("briefcase", "Pernah bekerja di GoTo dan AirAsia")], "KPI dan analisis dashboard", BIRU)]):
    x = 0.67 + k * 6.09
    kotak(s, x, 1.85, 5.91, 3.3, latar=LEMBUT, garis=GARIS, sudut=0.1)
    kotak(s, x, 1.85, 5.91, 1.0, latar=w, sudut=0.1)
    bulat(s, f_, x + 0.25, 2.05, 1.6, PUTIH)
    tulis(s, x + 2.05, 1.9, 3.8, 0.9, [(nama, 15, PUTIH, True, M), (bidang, 12, MUDA, True)])
    for m, (ik, b) in enumerate(isi_):
        ikon(s, ik, x + 2.05, 2.98 + m * 0.49, 0.4, w)
        tulis(s, x + 2.55, 2.98 + m * 0.49, 3.33, 0.4, [(b, 11.5, "222222", False)])
    kotak(s, x + 0.2, 4.56, 5.51, 0.46, [("Materi: " + materi, 12.5, NAVY, True)], MUDA, anchor=TENGAH, align=PUSAT, sudut=0.15)
for k, (f_, nama, bidang, peran, w) in enumerate([
        ("trainer-amanatul", "Amanatul Amriyah", "Data Analyst Sanggabiz", "Mendukung pemeriksaan query dan dashboard", NAVY),
        ("trainer-dwi-andi", "Dwi Andi Rohmatika", "CEO Sanggabiz, MBA University of Cambridge", "Bertanggung jawab atas kualitas program", UNGU)]):
    x = 0.67 + k * 6.09
    kotak(s, x, 5.3, 5.91, 1.33, latar=PUTIH, garis=GARIS, sudut=0.1)
    bulat(s, f_, x + 0.3, 5.42, 1.08, w)
    tulis(s, x + 1.65, 5.38, 4.2, 1.17, [(nama, 15, NAVY, True, M), (bidang, 12, w, True), (peran, 12, "333333", False)])

# ---------------- 19. hasil
s = halaman("HASIL YANG DITERIMA HMSI", "Semua file diserahkan dalam format yang dapat diedit oleh tim HMSI")
for k, (ic, a, b, w) in enumerate([
        ("layout-dashboard", "Master Dashboard", "Delapan modul untuk seluruh depo", TEAL), ("file-spreadsheet", "File Power Query", "Lengkap dengan data model inventory", BIRU),
        ("key-round", "Key User Terlatih", "Minimal 4 orang", NAVY), ("book-open", "Modul dan File Latihan", "Termasuk kumpulan contoh prompt AI", UNGU),
        ("file-text", "Dokumentasi", "Kamus data, rumus KPI, panduan, dan UAT", TEAL), ("award", "Sertifikat Elektronik", "Untuk setiap peserta", EMAS)]):
    x, y = 0.67 + k % 3 * 4.06, 1.88 + k // 3 * 2.42
    kotak(s, x, y, 3.88, 2.27, latar=LEMBUT, garis=GARIS, sudut=0.12)
    ikon(s, ic, x + 1.49, y + 0.2, 0.9, w)
    tulis(s, x + 0.08, y + 1.17, 3.72, 0.44, [(a, 16.5, NAVY, True, M)], PUSAT)
    tulis(s, x + 0.08, y + 1.61, 3.72, 0.42, [(b, 12.5, "555555", False)], PUSAT)

# ---------------- 20. target
s = halaman("TARGET KEBERHASILAN PROGRAM", "Mengacu pada TNA HMSI. Target akhir disepakati bersama setelah pengukuran awal.")
for k, (ic, a, b, c, w) in enumerate([
        ("layers", "8 dari 8", "modul tersedia di dashboard", "Diperiksa bersama saat UAT", TEAL), ("clock", "70%", "pengurangan waktu olah data", "Target minimal dari kondisi awal", BIRU),
        ("circle-check", "100%", "data kontrol sesuai dengan ERP", "Dibuktikan melalui rekonsiliasi", NAVY), ("mouse-pointer-click", "1 klik", "untuk memperbarui data", "Diuji dengan file ERP terbaru", UNGU),
        ("user-check", "4 orang", "Key User siap mengelola", "Dibuktikan melalui uji praktik", TEAL), ("chart-column", "Rutin", "digunakan untuk reporting", "Dipantau selama pendampingan", BIRU)]):
    x, y = 0.67 + k % 3 * 4.06, 1.85 + k // 3 * 2.03
    kotak(s, x, y, 3.88, 1.9, latar=w, sudut=0.1)
    ikon(s, ic, x + 3.0, y + 0.22, 0.62)
    tulis(s, x + 0.22, y + 0.12, 2.8, 0.75, [(a, 32, PUTIH, True, M)])
    tulis(s, x + 0.22, y + 0.9, 3.5, 0.4, [(b, 14, PUTIH, True)])
    tulis(s, x + 0.22, y + 1.32, 3.5, 0.36, [(c, 12, MUDA, False)])
pita(s, 6.02, "Kelengkapan setiap modul bergantung pada data ERP yang tersedia dan dibahas bersama di Hari 3", 0.58, 12.5)

# ---------------- 21-22. anggaran
GRUP = [
    ("Persiapan", [("Manajer proyek: koordinasi, jadwal, dan pelaporan", 0.5, "orang-bulan", 8_000_000),
                   ("Pemeriksaan contoh data ERP dan definisi KPI", 2, "orang-hari", 2_000_000),
                   ("Penyusunan modul, file latihan, dan soal kuis", 1, "paket", 4_000_000)]),
    ("Training 2 hari", [("Dua trainer, 8 jam per hari", 2, "hari", 9_000_000),
                         ("Modul cetak dan perlengkapan peserta", 20, "set", 75_000)]),
    ("Live project 3 hari", [("Trainer utama", 3, "orang-hari", 2_000_000),
                             ("Trainer pendamping", 3, "orang-hari", 1_000_000)]),
    ("Pendampingan 1 bulan", [("Sesi konsultasi online, termasuk persiapan", 8, "sesi", 750_000),
                              ("Penyempurnaan query dan dashboard", 6, "orang-hari", 1_000_000),
                              ("Pendampingan UAT dan rekonsiliasi dengan ERP", 1, "orang-hari", 1_000_000),
                              ("Kunjungan akhir dan serah terima", 1, "orang-hari", 2_000_000),
                              ("Panduan pengguna, kamus data, dan dokumen teknis", 1, "paket", 2_500_000)]),
    ("Evaluasi dan pendukung", [("Pre-assessment, evaluasi, survei, dan laporan akhir", 1, "paket", 2_500_000),
                                ("Transport lokal tim ke Jatake", 12, "orang-hari", 150_000),
                                ("Kesekretariatan dan sertifikat elektronik", 1, "paket", 750_000)]),
]


# ---------------- 21. investasi (ringkasan dari GRUP)
def rp(v):
    return f"{int(round(v)):,}".replace(",", ".")


jumlah = [sum(v * h for _, v, _, h in items) for _, items in GRUP]
total = sum(jumlah)
fee = total * 0.10
akhir = total + fee
s = halaman("INVESTASI PROGRAM", "Untuk 20 peserta, mencakup training, live project, dan pendampingan selama 1 bulan")
kotak(s, 0.67, 1.85, 4.6, 2.35, latar=NAVY, sudut=0.1)
tulis(s, 0.95, 1.98, 4.1, 2.1, [("Total investasi", 14, MUDA, True, M), ("Rp " + rp(akhir), 28, PUTIH, True, M), ("Tidak dikenakan PPN", 12.5, PUTIH, False), ("Rincian biaya di halaman berikutnya", 12.5, PUTIH, False)])
for k, ((g, _), n_, ic, w) in enumerate(zip(GRUP + [("Fee 10 persen", None)], jumlah + [fee],
                                            ["clipboard-list", "presentation", "rocket", "handshake", "award", "briefcase"], [TEAL, BIRU, NAVY, UNGU, TEAL, ABU])):
    x, y = 5.45 + k % 2 * 3.66, 1.85 + k // 2 * 0.8
    kotak(s, x, y, 3.56, 0.72, latar=LEMBUT, garis=GARIS, sudut=0.08)
    ikon(s, ic, x + 0.1, y + 0.12, 0.48, w)
    tulis(s, x + 0.68, y + 0.04, 2.83, 0.64, [(g, 11.5, "444444", False), ("Rp " + rp(n_), 14, NAVY, True, M)])
for x, lebar, judul_, w, isi_ in [
        (0.67, 5.91, "Sudah termasuk", TEAL, [("users", "Trainer dan tim pendukung"), ("book-open", "Modul dan sertifikat"), ("layout-dashboard", "Dashboard dan dokumentasi"), ("truck", "Transport lokal tim")]),
        (6.76, 3.6, "Disediakan HMSI", BIRU, [("monitor", "Ruang dan proyektor"), ("utensils", "Konsumsi"), ("laptop", "Laptop dan akun AI")]),
        (10.54, 2.13, "Belum termasuk", ABU, [("plane", "Tiket antarkota"), ("bed-double", "Hotel trainer")])]:
    kotak(s, x, 4.4, lebar, 2.2, latar=LEMBUT, garis=GARIS, sudut=0.1)
    tulis(s, x + 0.1, 4.48, lebar - 0.2, 0.4, [(judul_, 14, w, True, M)], PUSAT)
    sel = (lebar - 0.1) / len(isi_)
    for m, (ic, t) in enumerate(isi_):
        xx = x + 0.05 + m * sel
        ikon(s, ic, xx + sel / 2 - 0.35, 4.98, 0.7, w)
        tulis(s, xx + 0.03, 5.74, sel - 0.06, 0.75, [(t, 11.5, "222222", True)], PUSAT, MSO_ANCHOR.TOP)

# ---------------- 22. rincian anggaran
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
header(s, "RINCIAN ANGGARAN", "Rincian per komponen untuk 20 peserta")
tb = find(s, "Table 16")
for sh in list(s.shapes)[CHROME:]:  # kotak samping sudah ada di slide investasi
    if sh.name != "Table 16":
        sh._element.getparent().remove(sh._element)
rebuild_table(tb, rows, {"g": 1, "i": 2, "s": 20, "f": 21, "t": 22}, [0.6, 6.0, 1.8, 1.8, 1.8])
set_header_row(tb, ["No", "Uraian", "Volume", "Harga satuan (Rp)", "Jumlah (Rp)"])
move(tb, 0.67, 1.82, 12.0)
for r in tb.table.rows:
    r.height = Inches(0.196)
for c in tb._element.iter(qn("a:tcPr")):
    c.set("marT", "0")
    c.set("marB", "0")
for rpr in tb._element.iter(qn("a:rPr"), qn("a:endParaRPr")):
    rpr.set("sz", "1000")

# ---------------- 23. langkah selanjutnya
s = halaman("LANGKAH SELANJUTNYA", "Persiapan yang perlu diselesaikan bersama sebelum training dimulai")
kotak(s, 1.8, 2.52, 9.7, 0.07, latar=GARIS, bentuk=PERSEGI)
for k, (a, b, c, ic, w) in enumerate([
        ("H-14", "Kick-off meeting", "Menentukan jadwal dan daftar report", "message-circle", TEAL), ("H-10", "Contoh data", "Data 3 - 6 bulan yang sudah disamarkan", "database", BIRU),
        ("H-5", "Finalisasi KPI", "Membahas hasil pemeriksaan data", "target", NAVY), ("H-1", "Pengecekan akhir", "Folder, akses, dan laptop peserta", "list-checks", UNGU),
        ("Hari 1", "Training dimulai", "08.00 WIB di kantor HMSI", "flag", EMAS)]):
    x = 0.67 + k * 2.4
    ikon(s, ic, x + 0.65, 2.0, 1.1, w)
    tulis(s, x, 3.18, 2.4, 0.75, [(a, 13, w, True, M), (b, 14.5, NAVY, True, M)], PUSAT)
    tulis(s, x + 0.12, 3.93, 2.16, 0.55, [(c, 12, "444444", False)], PUSAT, MSO_ANCHOR.TOP)
kotak(s, 0.67, 4.7, 12.0, 1.93, latar=LEMBUT, garis=GARIS, sudut=0.1)
tulis(s, 0.67, 4.78, 12.0, 0.42, [("Tim yang perlu disiapkan HMSI", 15, NAVY, True, M)], PUSAT)
for k, (ic, a, b, w) in enumerate([("user-check", "Project Owner", "Mengambil keputusan project", TEAL), ("key-round", "Minimal 4 Key User", "Mengelola dashboard", BIRU), ("user-cog", "PIC data", "Menjelaskan isi report ERP", UNGU)]):
    x = 0.95 + k * 3.95
    ikon(s, ic, x, 5.4, 0.85, w)
    tulis(s, x + 1.0, 5.35, 2.85, 0.95, [(a, 14.5, NAVY, True, M), (b, 12.5, "444444", False)])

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
        "Pelatihan Power Query dan pembuatan Master Inventory Dashboard dengan dukungan AI",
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
# slide framework: empat tahap disusun ulang menjadi baris sejajar (arahan pengguna 31 Desember 2026)
fw = akhir_prs.slides[5]
for sh in list(fw.shapes):
    if sh.shape_type == 6 and any(g.has_text_frame and g.text_frame.text.startswith("the Knowledge") for g in sh.shapes):
        sh._element.getparent().remove(sh._element)
    elif sh.has_text_frame and "continuous learning" in sh.text_frame.text:
        for p in list(sh.text_frame.paragraphs)[1:]:
            p._p.getparent().remove(p._p)
        sh.height = Inches(1.5)
for i, (kata, ket) in enumerate([("Define", "the Knowledge Gap"), ("Design", "the Tailored Curriculum"),
                                 ("Deliver", "the Breakthrough Training"), ("Discuss", "the Improvement Post-Training")]):
    y = 7.05 + i * 0.92
    for x, w_, isi, warna, latar, tebal in ((0.98, 1.95, kata, "145B78", "FFFFFF", True), (3.03, 5.2, ket, "FFFFFF", "145B78", False)):
        b = fw.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w_), Inches(0.78))
        b.fill.solid()
        b.fill.fore_color.rgb = RGBColor.from_string(latar)
        b.line.fill.background()
        b.shadow.inherit = False
        tf = b.text_frame
        tf.vertical_anchor, tf.word_wrap = MSO_ANCHOR.MIDDLE, True
        tf.margin_left = Inches(0.22)
        r = tf.paragraphs[0].add_run()
        tf.paragraphs[0].alignment = PP_ALIGN.LEFT
        r.text, r.font.size, r.font.bold, r.font.name = isi, Pt(22), tebal, "Inter"
        r.font.color.rgb = RGBColor.from_string(warna)
# slide 4 (Why We Exist) dan 5 (Impact Progress) tidak dipakai di proposal ini
daftar = akhir_prs.slides._sldIdLst
for el in list(daftar)[3:5]:
    akhir_prs.part.drop_rel(el.get(qn("r:id")))
    daftar.remove(el)
n = len(daftar)
akhir_prs.save(OUT)
os.remove(ISI)
print("tersimpan:", OUT, "slide", n, "langsung", rp(total), "total", rp(akhir))
