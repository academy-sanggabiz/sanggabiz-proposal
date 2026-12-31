#!/usr/bin/env python3
"""Pembangun proposal pelatihan manajer PT Atrindo Asia Global, trainer Dwi Andi Rohmatika.

Bentuk halaman menyalin rujukan silabus Sanggabiz (Tipe 4), lalu digabung dengan slide pembuka 1-8.
Jalankan dari akar repo:
    node atrindo/_build/render_lembar.js
    node atrindo/_build/render_ikon.js
    python3 atrindo/_build/build_deck_v5.py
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
OUT = os.path.join(ROOT, "atrindo", "proposal", "v5 Proposal Pelatihan Manajer - PT Atrindo Asia Global.pptx")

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
    for i, baris in enumerate(t.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        r = p.add_run()
        r.text = baris
        f = r.font
        f.size, f.bold, f.name = Pt(size), bold, font
        f.color.rgb = RGBColor.from_string(color)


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


def ikon(s, nama, x, y, d, warna, bentuk=MSO_SHAPE.OVAL):
    """Ikon putih di atas bulatan warna."""
    if warna:
        kotak(s, x, y, d, d, warna, bentuk=bentuk)
    m = d * 0.24 if warna else 0
    s.shapes.add_picture(os.path.join(ASSET, "ikon", nama + ".png"), Inches(x + m), Inches(y + m), Inches(d - 2 * m))


def foto(s, nama, x, y, w, h):
    """Foto dipotong di tengah supaya pas di bingkai."""
    p = s.shapes.add_picture(os.path.join(ASSET, nama), Inches(x), Inches(y))
    r, t = p.width / p.height, w / h
    if r > t:
        p.crop_left = p.crop_right = (1 - t / r) / 2
    else:
        p.crop_top = p.crop_bottom = (1 - r / t) / 2
    p.left, p.top, p.width, p.height = Inches(x), Inches(y), Inches(w), Inches(h)
    return p


def pita(s, y, h, t, size=13):
    kotak(s, 0.67, y, 12.0, h, "FBF3FE", "E2A9F1", sudut=0.2)
    text(s, 0.8, y + h / 2 - 0.19, 11.74, 0.36, t, size, NAVY, True)


M = "Montserrat"
TOPIK = [("Business Knowledge", "chart-line", TEAL), ("Future Market", "telescope", TEAL),
         ("Sales Management", "target", BIRU), ("Risk Management", "shield-alert", BIRU),
         ("People Management", "users", NAVY), ("Growth Mindset", "sprout", UNGU), ("Leadership", "compass", UNGU)]

# ---------------- 9. kebutuhan
s = kosong("KEBUTUHAN PELATIHAN", "In-house training untuk level manajer PT Atrindo Asia Global")
foto(s, "da-dialog.jpg", 0.67, 1.9, 5.6, 3.95)
for k, (ic, a, b, w) in enumerate([("users", "5 - 7", "peserta level manajer", TEAL),
                                   ("book-open", "7", "topik sesuai kebutuhan Atrindo", BIRU),
                                   ("calendar-days", "2 / 3", "hari tatap muka di Wisma Pede, Tebet", UNGU)]):
    y = 1.9 + k * 1.35
    kotak(s, 6.5, y, 6.17, 1.25, "F2F8F9", "CFE0E3", sudut=0.12)
    ikon(s, ic, 6.7, y + 0.2, 0.85, w)
    text(s, 7.7, y + 0.27, 1.75, 0.7, a, 32, w, True, M)
    text(s, 9.5, y + 0.33, 3.05, 0.65, b, 14, "333333", align=KIRI)
pita(s, 6.06, 0.56, "Hasil akhir: setiap manajer memiliki action plan 90 hari untuk divisinya", 15)

# ---------------- 10. kerangka
s = kosong("KERANGKA R.E.A.L™", "Dasar setiap pelatihan yang dibawakan Dwi Andi Rohmatika")
for k, (h, nama, ic, arti, warna, tp) in enumerate([
        ("R", "Rhythm", "repeat", "Membangun pola kerja yang konsisten", TEAL, [0, 1]),
        ("E", "Execution", "rocket", "Mengubah prioritas menjadi tindakan terukur", BIRU, [2, 3]),
        ("A", "Alignment", "handshake", "Menyelaraskan orang, target, dan fungsi", NAVY, [4]),
        ("L", "Leadership", "flag", "Memimpin dengan arah yang jelas dan akuntabel", UNGU, [5, 6])]):
    x = 0.67 + k * 3.04
    kotak(s, x, 1.9, 2.88, 4.7, warna, sudut=0.05)
    text(s, x + 0.2, 1.95, 1.4, 1.3, h, 66, "FFFFFF", True, M, KIRI)
    ikon(s, ic, x + 2.0, 2.2, 0.62, None)
    text(s, x + 0.2, 3.2, 2.5, 0.45, nama, 20, "FFFFFF", True, M, KIRI)
    text(s, x + 0.2, 3.65, 2.5, 0.75, arti, 13, "FFFFFF", align=KIRI)
    kotak(s, x + 0.13, 4.5, 2.62, 1.97, "FFFFFF", sudut=0.06)
    for m, i in enumerate(tp):
        y = 4.5 + (0.28 if len(tp) == 2 else 0.7) + m * 0.86
        ikon(s, TOPIK[i][1], x + 0.24, y, 0.56, warna)
        text(s, x + 0.86, y + 0.1, 1.9, 0.36, TOPIK[i][0], 11.5, NAVY, True, align=KIRI)

# ---------------- 11. perjalanan belajar
s = kosong("ALUR MATERI", "Output setiap topik menjadi bahan penyusunan action plan")
kotak(s, 1.4, 3.42, 10.6, 0.08, "CFE0E3", bentuk=MSO_SHAPE.RECTANGLE)
HASIL = ["KPI divisi", "Peluang pasar", "Sales pipeline", "Risk register", "Peran tim", "Perbaikan", "Pengembangan diri"]
for k, (nama, ic, w) in enumerate(TOPIK + [("Action Plan 90 Hari", "route", "E0A100")]):
    x = 0.67 + k * 1.5
    ikon(s, ic, x + 0.22, 2.93, 1.06, w)
    text(s, x, 2.4, 1.5, 0.4, str(k + 1) if k < 7 else "Output", 18, w, True, M)
    text(s, x + 0.05, 4.12, 1.4, 0.6, nama, 13, NAVY, True)
    if k < 7:
        kotak(s, x + 0.08, 4.85, 1.34, 0.62, "F2F8F9", "CFE0E3", sudut=0.2)
        text(s, x + 0.08, 4.9 if len(HASIL[k]) > 14 else 4.98, 1.34, 0.5, HASIL[k], 11, "333333")
pita(s, 5.95, 0.56, "Metode: pemaparan singkat, studi kasus, diskusi, dan praktik", 14)

# ---------------- 12-13. jadwal
REHAT, SIANG = ("", "coffee", None), ("Ishoma", "utensils", None)


def j(t):
    return int(t[:2]) + int(t[3:]) / 60


def jadwal(judul, hari):
    s = kosong(judul, "09.00 - 17.00 WIB, kantor pusat Atrindo, Wisma Pede, Tebet")
    x0, per = 2.03, 1.33
    n = len(hari)
    for h in range(9, 18):
        text(s, x0 + (h - 9) * per - 0.4, 1.83, 0.8, 0.28, f"{h:02d}.00", 10.5, "777777")
        kotak(s, x0 + (h - 9) * per - 0.005, 2.12, 0.01, 4.45, "DDE7E9", bentuk=MSO_SHAPE.RECTANGLE)
    tinggi = 4.45 / n - 0.13
    for k, (nama, tema, blok) in enumerate(hari):
        y = 2.17 + k * (tinggi + 0.13)
        kotak(s, 0.67, y, 1.27, tinggi, NAVY, sudut=0.08)
        text(s, 0.67, y + tinggi / 2 - 0.42, 1.27, 0.4, nama, 17, "FFFFFF", True, M)
        text(s, 0.67, y + tinggi / 2, 1.27, 0.5, tema, 10, "D7ECEC")
        for a, b, isi in blok:
            nm, ic, w = isi
            x, lebar = x0 + (j(a) - 9) * per + 0.02, (j(b) - j(a)) * per - 0.04
            kotak(s, x, y, lebar, tinggi, w or "EEF2F3", sudut=0.06 if lebar > 0.6 else 0.12)
            if not w:
                if lebar > 0.6:
                    text(s, x - 0.05, y + tinggi / 2 - 0.15, lebar + 0.1, 0.3, nm, 10.5, "777777")
                continue
            d = 0.5 if n == 2 else 0.36
            if lebar < 0.8:
                d = 0.34
            atas = y + tinggi / 2 - (0.72 if n == 2 else 0.58)
            ikon(s, ic, x + lebar / 2 - d / 2, atas, d, None)
            text(s, x - 0.06, atas + d + 0.03, lebar + 0.12, 0.6, nm, 12 if lebar > 1 else 9.5, "FFFFFF", True)
    return s


BUKA, KUIS = ("Pre-test", "presentation", "6B7F8C"), ("Post-test", "award", "6B7F8C")
CATAT, RENC = ("Review", "pen-line", "6B7F8C"), ("Action Plan 90 Hari", "route", "C98F00")
T = TOPIK
jadwal("JADWAL PELATIHAN: 2 HARI", [
    ("Hari 1", "Rhythm\nExecution", [
        ("09.00", "09.30", BUKA), ("09.30", "10.45", T[0]), ("10.45", "11.00", REHAT), ("11.00", "12.15", T[1]), ("12.15", "13.15", SIANG),
        ("13.15", "14.45", T[2]), ("14.45", "15.00", REHAT), ("15.00", "16.30", T[3]), ("16.30", "17.00", CATAT)]),
    ("Hari 2", "Alignment\nLeadership", [
        ("09.00", "09.30", ("Review", "repeat", "6B7F8C")), ("09.30", "11.00", T[4]), ("11.00", "11.15", REHAT), ("11.15", "12.15", T[5]), ("12.15", "13.15", SIANG),
        ("13.15", "14.45", T[6]), ("14.45", "15.00", REHAT), ("15.00", "16.30", RENC), ("16.30", "17.00", KUIS)])])
jadwal("JADWAL PELATIHAN: 3 HARI", [
    ("Hari 1", "Rhythm", [
        ("09.00", "09.30", BUKA), ("09.30", "10.45", T[0]), ("10.45", "11.00", REHAT), ("11.00", "12.00", ("Studi kasus KPI", "clipboard-list", TEAL)), ("12.00", "13.00", SIANG),
        ("13.00", "14.45", T[1]), ("14.45", "15.00", REHAT), ("15.00", "16.30", ("Studi kasus pasar", "map", TEAL)), ("16.30", "17.00", CATAT)]),
    ("Hari 2", "Execution\nAlignment", [
        ("09.00", "10.30", T[2]), ("10.30", "10.45", REHAT), ("10.45", "12.00", ("Role play sales meeting", "messages-square", BIRU)), ("12.00", "13.00", SIANG),
        ("13.00", "14.45", T[3]), ("14.45", "15.00", REHAT), ("15.00", "16.30", T[4]), ("16.30", "17.00", CATAT)]),
    ("Hari 3", "Alignment\nLeadership", [
        ("09.00", "10.30", ("Role play feedback", "message-circle", NAVY)), ("10.30", "10.45", REHAT), ("10.45", "12.00", T[5]), ("12.00", "13.00", SIANG),
        ("13.00", "14.45", T[6]), ("14.45", "15.00", REHAT), ("15.00", "16.30", RENC), ("16.30", "17.00", KUIS)])])

# ---------------- 14-17. modul
MODUL = [
    ("MODUL 1", 0, "Memahami angka bisnis untuk mengambil keputusan",
     [("search", "Membaca laporan keuangan sederhana"), ("list-checks", "Menentukan KPI utama divisi"), ("calendar-clock", "Menyusun agenda rapat evaluasi rutin")],
     "KPI dan agenda rapat divisi"),
    ("MODUL 2", 1, "Membaca tren pasar dan peluang bisnis",
     [("map", "Mengidentifikasi tren dan kebutuhan pelanggan"), ("search", "Menganalisis posisi kompetitor"), ("lightbulb", "Menentukan peluang prioritas")],
     "Daftar peluang pasar prioritas"),
    ("MODUL 3", 2, "Mengelola target, pipeline, dan tim sales",
     [("route", "Memetakan sales pipeline"), ("grid-2x2", "Menurunkan target menjadi aktivitas mingguan"), ("messages-square", "Role play memimpin sales meeting")],
     "Sales pipeline dan target mingguan"),
    ("MODUL 4", 3, "Mengenali dan mengendalikan risiko bisnis",
     [("triangle-alert", "Mengidentifikasi risiko di setiap divisi"), ("grid-2x2", "Menilai kemungkinan dan dampaknya"), ("user-check", "Menetapkan mitigasi dan PIC")],
     "Risk register"),
    ("MODUL 5", 4, "Mengelola kinerja dan mengembangkan tim",
     [("pen-line", "Menyusun pembagian peran dan tanggung jawab"), ("message-circle", "Praktik memberi feedback"), ("users", "Role play coaching anggota tim")],
     "Pembagian peran dan tanggung jawab tim"),
    ("MODUL 6", 5, "Membangun budaya belajar di dalam tim",
     [("lightbulb", "Mengenali fixed mindset dan growth mindset"), ("search", "Mengevaluasi target yang belum tercapai"), ("rocket", "Menentukan langkah perbaikan")],
     "Rencana perbaikan"),
    ("MODUL 7", 6, "Mengambil keputusan dan memimpin tim",
     [("compass", "Mengenali gaya kepemimpinan masing-masing"), ("timer", "Simulasi pengambilan keputusan"), ("messages-square", "Diskusi dan feedback antarpeserta")],
     "Rencana pengembangan diri"),
    ("PENUTUP", None, "Menerapkan hasil pelatihan di divisi masing-masing",
     [("clipboard-list", "Menyusun prioritas 30, 60, dan 90 hari"), ("presentation", "Presentasi action plan setiap peserta"), ("handshake", "Masukan dari trainer dan peserta lain")],
     "Action plan 90 hari"),
]
for i, judul_ in enumerate(["SILABUS: RHYTHM", "SILABUS: EXECUTION",
                            "SILABUS: ALIGNMENT DAN LEADERSHIP", "SILABUS: LEADERSHIP DAN ACTION PLAN"]):
    s = kosong(judul_, "Tujuan, aktivitas, dan output setiap modul")
    for k, (lab, t, tanya, langkah, hasil) in enumerate(MODUL[i * 2:i * 2 + 2]):
        nama, ic, w = TOPIK[t] if t is not None else ("Action Plan 90 Hari", "route", "C98F00")
        x = 0.67 + k * 6.09
        kotak(s, x, 1.85, 5.91, 4.78, "FFFFFF", "CFE0E3", sudut=0.04)
        kotak(s, x, 1.85, 5.91, 1.5, w, sudut=0.1)
        ikon(s, ic, x + 0.28, 2.16, 0.88, None)
        text(s, x + 1.35, 1.95, 4.4, 0.3, lab, 11, "FFFFFF", True, M, KIRI)
        text(s, x + 1.35, 2.2, 4.45, 0.48, nama, 21, "FFFFFF", True, M, KIRI)
        text(s, x + 1.35, 2.72, 4.45, 0.5, tanya, 12.5, "FFFFFF", align=KIRI)
        for m, (ik, isi_) in enumerate(langkah):
            y = 3.52 + m * 0.75
            ikon(s, ik, x + 0.3, y, 0.6, w)
            text(s, x + 1.05, y + 0.12, 4.7, 0.38, isi_, 14.5, "222222", align=KIRI)
        kotak(s, x + 0.2, 5.82, 5.51, 0.64, "D7ECEC", sudut=0.25)
        text(s, x + 0.25, 5.95, 5.41, 0.38, "Output: " + hasil, 13, NAVY, True)

# ---------------- 18. trainer
s = kosong("TRAINER UTAMA", "Lead with Empathy, Innovate with Purpose")
kotak(s, 0.67, 1.85, 4.1, 4.78, TEAL, sudut=0.04)
kotak(s, 1.12, 2.3, 3.2, 3.2, "33BCCF", bentuk=MSO_SHAPE.OVAL)
pic = s.shapes.add_picture(os.path.join(ASSET, "da-berdiri.png"), Inches(0), Inches(1.98), height=Inches(8.0))
pic.crop_bottom = 1 - 4.65 / 8.0
pic.height = Inches(4.65)
pic.left = Inches(0.67 + 2.05) - pic.width // 2
text(s, 5.05, 1.85, 7.6, 0.6, "Dwi Andi Rohmatika", 30, NAVY, True, M, KIRI)
ikon(s, "graduation-cap", 5.15, 2.6, 0.5, UNGU)
text(s, 5.75, 2.68, 6.9, 0.35, "MBA, Judge Business School, University of Cambridge", 14, "333333", align=KIRI)
ikon(s, "briefcase", 5.15, 3.2, 0.5, BIRU)
text(s, 5.75, 3.28, 6.9, 0.35, "CEO Sanggabiz, konsultan dan trainer", 14, "333333", align=KIRI)
for k, (a, b, w) in enumerate([("400+", "proyek", TEAL), ("100+", "organisasi", BIRU), ("50+", "korporasi, BUMN, NGO, pemerintah", UNGU)]):
    x = 5.15 + k * 2.54
    kotak(s, x, 3.95, 2.44, 1.3, w, sudut=0.1)
    text(s, x, 3.98, 2.44, 0.7, a, 32, "FFFFFF", True, M)
    text(s, x + 0.1, 4.63, 2.24, 0.55, b, 11.5, "FFFFFF")
for k, t in enumerate(["Leadership for 1st Time Managers", "Job Description and KPI", "How to Sell and Close the Deal", "Basic Finance for Decision Making"]):
    x, y = 5.15 + (k % 2) * 3.81, 5.47 + (k // 2) * 0.6
    kotak(s, x, y, 3.71, 0.5, "F2F8F9", "CFE0E3", sudut=0.45)
    text(s, x, y + 0.08, 3.71, 0.34, t, 12, NAVY, True)

# ---------------- 19. pengalaman
s = kosong("PENGALAMAN DAN TESTIMONI", "Dokumentasi kegiatan dan testimoni peserta pelatihan leadership")
for k, (fn, a) in enumerate([("da-ojk.jpg", "Otoritas Jasa Keuangan"), ("da-indosat.jpg", "Indosat Ooredoo Hutchison"),
                             ("da-pecahtelur.jpg", "Pecah Telur"), ("pelatihan-kelas.jpg", "Dokumentasi pelatihan")]):
    x = 0.67 + k * 3.04
    foto(s, fn, x, 1.85, 2.88, 2.35)
    kotak(s, x, 4.2, 2.88, 0.42, NAVY, bentuk=MSO_SHAPE.RECTANGLE)
    text(s, x, 4.24, 2.88, 0.33, a, 11.5, "FFFFFF", True)
for k, (t, n, w) in enumerate([
        ("Pembicara sangat menguasai materi dan mampu menyampaikan dengan baik.", "Rizky, Manager, PT Ulive Education Center", TEAL),
        ("Pelatihan leadership ini sangat relevan dengan pekerjaan saya di bidang HR.", "Septi, HR Supervisor, Whocpa Asia", BIRU),
        ("Pelatihan ini memberikan manfaat nyata bagi pekerjaan saya.", "Ambar, CEO, PT VILABS", UNGU)]):
    x = 0.67 + k * 4.06
    kotak(s, x, 4.85, 3.88, 1.75, "F2F8F9", "CFE0E3", sudut=0.08)
    kotak(s, x, 4.97, 0.08, 1.51, w, bentuk=MSO_SHAPE.RECTANGLE)
    text(s, x + 0.2, 4.97, 3.55, 1.0, "\u201c" + t + "\u201d", 13.5, "222222", align=KIRI)
    text(s, x + 0.2, 6.12, 3.6, 0.32, n, 10.5, w, True, align=KIRI)

# ---------------- 20. yang didapat
s = kosong("OUTPUT PELATIHAN", "Yang diterima peserta dan perusahaan")
for k, (ic, a, b, w) in enumerate([
        ("route", "Action Plan 90 Hari", "Satu untuk setiap peserta", "C98F00"), ("chart-line", "KPI Divisi", "Lengkap dengan agenda rapat evaluasi", TEAL),
        ("target", "Sales Pipeline", "Target dan aktivitas mingguan", BIRU), ("shield-alert", "Risk Register", "Risiko, mitigasi, dan PIC", NAVY),
        ("award", "Modul dan Sertifikat", "Untuk setiap peserta", UNGU), ("file-text", "Laporan Evaluasi", "Hasil pre-test, post-test, dan rekomendasi", TEAL)]):
    x, y = 0.67 + (k % 3) * 4.06, 1.9 + (k // 3) * 2.4
    kotak(s, x, y, 3.88, 2.25, "F2F8F9", "CFE0E3", sudut=0.07)
    ikon(s, ic, x + 1.49, y + 0.2, 0.9, w)
    text(s, x, y + 1.2, 3.88, 0.42, a, 17, NAVY, True, M)
    text(s, x, y + 1.65, 3.88, 0.35, b, 12.5, "555555")

# ---------------- 21. contoh aset
s = kosong("CONTOH ACTION PLAN 90 HARI", "Disusun peserta selama pelatihan dengan kerangka R.E.A.L™")
s.shapes.add_picture(os.path.join(ASSET, "lembar-rencana-90-hari-v5.png"), Inches(2.35), Inches(1.8), width=Inches(8.63))

# ---------------- 22. investasi
HARGA = 20_000_000


def rp(v):
    return f"{int(round(v)):,}".replace(",", ".")


s = kosong("INVESTASI PELATIHAN", "Untuk 5 - 7 peserta, 8 jam per hari")
for k, (h, ket, w) in enumerate([(2, "7 topik dan studi kasus", TEAL), (3, "7 topik dan praktik lebih mendalam", NAVY)]):
    x = 0.67 + k * 6.09
    kotak(s, x, 1.85, 5.91, 1.95, w, sudut=0.07)
    text(s, x + 0.3, 1.97, 2.5, 0.4, f"Opsi {h} hari", 17, "FFFFFF", True, M, KIRI)
    text(s, x + 0.3, 2.35, 5.4, 0.8, "Rp " + rp(HARGA * h), 38, "FFFFFF", True, M, KIRI)
    text(s, x + 0.3, 3.25, 5.4, 0.35, f"Rp {rp(HARGA)} x {h} hari  |  {ket}", 12.5, "FFFFFF", align=KIRI)
for x, judul_, w, isi_ in [
        (0.67, "Sudah termasuk", TEAL, [("presentation", "Trainer utama"), ("book-open", "Modul cetak"), ("award", "Sertifikat"), ("file-text", "Laporan evaluasi")]),
        (6.76, "Belum termasuk", "6B7F8C", [("plane", "Transportasi trainer"), ("bed-double", "Akomodasi trainer"), ("utensils", "Konsumsi"), ("monitor", "Ruang dan proyektor")])]:
    kotak(s, x, 3.98, 5.91, 1.85, "F2F8F9", "CFE0E3", sudut=0.07)
    text(s, x + 0.2, 4.05, 5.5, 0.36, judul_, 14, w, True, M, KIRI)
    for m, (ic, t) in enumerate(isi_):
        xx = x + 0.12 + m * 1.42
        ikon(s, ic, xx + 0.4, 4.47, 0.62, w)
        text(s, xx, 5.13, 1.42, 0.6, t, 11.5, "222222", True)
kotak(s, 0.67, 6.0, 12.0, 0.62, "FBF3FE", "E2A9F1", sudut=0.2)
text(s, 0.8, 6.13, 11.74, 0.36, "Harga tidak dikenakan PPN (Sanggabiz non-PKP) dan sudah termasuk PPh final 0,5%.", 12.5, NAVY)

# ---------------- 23. persiapan
s = kosong("TIMELINE PERSIAPAN", "Estimasi 4 minggu sejak konfirmasi")
kotak(s, 1.5, 2.57, 10.3, 0.08, "CFE0E3", bentuk=MSO_SHAPE.RECTANGLE)
for k, (a, b, c, ic, w) in enumerate([
        ("Minggu 1", "Kick-off meeting", "Finalisasi opsi dan tanggal", "message-circle", TEAL),
        ("Minggu 2", "Penyusunan materi", "Disesuaikan dengan bisnis Atrindo", "pen-line", BIRU),
        ("Minggu 3", "Review materi", "Persetujuan dari Atrindo", "user-check", NAVY),
        ("Minggu 4", "Pelaksanaan", "2 atau 3 hari", "presentation", UNGU),
        ("Setelah pelatihan", "Laporan evaluasi", "Maksimal 7 hari kerja", "file-text", "C98F00")]):
    x = 0.67 + k * 2.4
    ikon(s, ic, x + 0.65, 2.06, 1.1, w)
    text(s, x, 3.26, 2.4, 0.32, a, 12, w, True, M)
    text(s, x, 3.55, 2.4, 0.4, b, 15, NAVY, True, M)
    text(s, x + 0.1, 3.95, 2.2, 0.55, c, 12, "444444")
kotak(s, 0.67, 4.75, 12.0, 1.85, "F2F8F9", "CFE0E3", sudut=0.08)
text(s, 0.67, 4.85, 12.0, 0.38, "Informasi yang dibutuhkan dari Atrindo", 15, NAVY, True, M)
for k, (ic, t) in enumerate([("calendar-days", "Alternatif tanggal"), ("users", "Daftar peserta dan jabatan"), ("circle-question-mark", "Tantangan utama tiap divisi")]):
    x = 1.0 + k * 3.9
    ikon(s, ic, x, 5.45, 0.75, TEAL)
    text(s, x + 0.85, 5.63, 2.95, 0.38, t, 13.5, "222222", True, align=KIRI)

# ------------------------------------------------------------------ buang halaman rujukan, lalu gabung
sld = prs.slides._sldIdLst
for el in list(sld)[:N_REF]:
    prs.part.drop_rel(el.get(qn("r:id")))
    sld.remove(el)
os.makedirs(os.path.dirname(OUT), exist_ok=True)
SAMPUL = {
    "PROPOSAL TEAM BUILDING": "PROPOSAL IN-HOUSE TRAINING",
    "Dari Hafal Menjadi Kebiasaan": "Dari Strategi Menuju Eksekusi",
    "Internalisasi Visi, Misi, dan Core Values Resinda Group di Resinda Hotel Karawang":
        "Pelatihan 7 topik manajerial bersama Dwi Andi Rohmatika",
    "26 - 27 Januari 2027   ·   Sekitar 200 peserta": "2 atau 3 hari   ·   5 - 7 peserta",
    "Untuk: Resinda Group": "Untuk: PT Atrindo Asia Global",
}
with tempfile.TemporaryDirectory() as d:
    isi = os.path.join(d, "isi.pptx")
    prs.save(isi)
    gabung(isi, OUT, 0, SAMPUL)


# ------------------------------------------------------------------ penyesuaian slide pembuka khusus Atrindo
def rapikan_kerangka(s):
    """Slide Framework: tiap kata Define, Design, Deliver, Discuss sejajar dengan keterangannya."""
    grup, kotak_teks = find(s, "Group 16"), find(s, "TextBox 15")
    ket = [sh.text_frame.text.strip() for g in [grup] for sh in semua_teks(g)]
    ket.sort(key=lambda k: ["Knowledge", "Curriculum", "Breakthrough", "Improvement"].index(
        next(w for w in ["Knowledge", "Curriculum", "Breakthrough", "Improvement"] if w in k)))
    assert len(ket) == 4, ket
    grup._element.getparent().remove(grup._element)
    for p in kotak_teks.text_frame._txBody.findall(qn("a:p"))[1:]:
        p.getparent().remove(p)
    for i, (kata, k) in enumerate(zip(["Define", "Design", "Deliver", "Discuss"], ket)):
        y = 7.2 + i * 0.85
        if i:
            kotak(s, 0.98, y - 0.1, 6.9, 0.015, "8FC1CF", bentuk=MSO_SHAPE.RECTANGLE)
        for x, w, t, tebal in ((0.98, 2.1, kata, True), (3.1, 4.95, k, False)):
            text(s, x, y, w, 0.6, t, 28 if tebal else 22, "FFFFFF", tebal, "Mont 1 Bold" if tebal else "Mont 1", KIRI)
            tf = s.shapes[-1].text_frame
            tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE


def semua_teks(g):
    for sh in g.shapes:
        if sh.shape_type == 6:
            yield from semua_teks(sh)
        elif sh.has_text_frame and sh.text_frame.text.strip():
            yield sh


akhir = Presentation(OUT)
rapikan_kerangka(akhir.slides[5])
ids = akhir.slides._sldIdLst
for el in list(ids)[3:5]:  # slide 4 Why We Exist dan slide 5 Impact Progress
    akhir.part.drop_rel(el.get(qn("r:id")))
    ids.remove(el)
akhir.save(OUT)
print("slide akhir:", len(akhir.slides))
