#!/usr/bin/env python3
"""Pembangun proposal pelatihan manajer PT Atrindo Asia Global, trainer Dwi Andi Rohmatika.

Bentuk halaman menyalin rujukan silabus Sanggabiz (Tipe 4), lalu digabung dengan slide pembuka 1-8.
Jalankan dari akar repo:
    node atrindo/_build/render_lembar.js
    node atrindo/_build/render_ikon.js
    python3 atrindo/_build/build_deck.py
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
OUT = os.path.join(ROOT, "atrindo", "proposal", "v6 Proposal Pelatihan Manajer - PT Atrindo Asia Global.pptx")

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


BODY = 16  # menjadi 24 pt setelah digabung, sama dengan body slide "Our Training Specialities"


def teks(s, x, y, w, h, t, size=BODY, color="222222", bold=False, font="Inter", align=PP_ALIGN.CENTER, putar=False):
    """Teks rata tengah vertikal tanpa jarak tepi. putar: dibaca dari bawah ke atas."""
    text(s, x, y, w, h, t, size, color, bold, font, align)
    tf = s.shapes[-1].text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    if putar:
        tf._txBody.find(qn("a:bodyPr")).set("vert", "vert270")


def kosong(judul, sub_):
    s = new_slide(R_DIDAPAT, upto=CHROME)
    header(s, judul, sub_)
    move(find(s, "TextBox 4"), y=0.96)
    move(find(s, "TextBox 5"), y=1.4, h=0.33)
    for r in find(s, "TextBox 5")._element.iter(qn("a:rPr")):
        r.set("sz", str(BODY * 100))
    return s


def ikon(s, nama, x, y, d, warna, bentuk=MSO_SHAPE.OVAL):
    """Ikon putih di atas bulatan warna."""
    if warna:
        kotak(s, x, y, d, d, warna, bentuk=bentuk)
    m = d * 0.24 if warna else 0
    s.shapes.add_picture(os.path.join(ASSET, "ikon", nama + ".png"), Inches(x + m), Inches(y + m), Inches(d - 2 * m))


def foto(s, nama, x, y, w, h, atas=0.5):
    """Foto dipotong supaya pas di bingkai. atas: bagian potongan vertikal yang diambil dari sisi atas."""
    p = s.shapes.add_picture(os.path.join(ASSET, nama), Inches(x), Inches(y))
    r, t = p.width / p.height, w / h
    if r > t:
        p.crop_left = p.crop_right = (1 - t / r) / 2
    else:
        p.crop_top, p.crop_bottom = (1 - r / t) * atas, (1 - r / t) * (1 - atas)
    p.left, p.top, p.width, p.height = Inches(x), Inches(y), Inches(w), Inches(h)
    return p


def pita(s, y, h, t, size=BODY, tebal=True):
    kotak(s, 0.67, y, 12.0, h, "FBF3FE", "E2A9F1", sudut=0.2)
    teks(s, 0.8, y, 11.74, h, t, size, NAVY, tebal)


M = "Montserrat"
TOPIK = [("Business Knowledge", "chart-line", TEAL), ("Future Market", "telescope", TEAL),
         ("Sales Management", "target", BIRU), ("Risk Management", "shield-alert", BIRU),
         ("People Management", "users", NAVY), ("Growth Mindset", "sprout", UNGU), ("Leadership", "compass", UNGU)]

# ---------------- 7. kebutuhan
s = kosong("KEBUTUHAN PELATIHAN", "In-house training untuk level manajer PT Atrindo Asia Global")
foto(s, "da-dialog.jpg", 0.67, 1.9, 5.3, 3.95)
for k, (ic, a, b, w) in enumerate([("users", "5 - 7", "peserta level manajer", TEAL),
                                   ("book-open", "7", "topik sesuai kebutuhan Atrindo", BIRU),
                                   ("calendar-days", "2 / 3", "hari tatap muka di Wisma Pede, Tebet", UNGU)]):
    y = 1.9 + k * 1.35
    kotak(s, 6.17, y, 6.5, 1.25, "F2F8F9", "CFE0E3", sudut=0.12)
    ikon(s, ic, 6.35, y + 0.2, 0.85, w)
    teks(s, 7.35, y, 1.7, 1.25, a, 34, w, True, M)
    teks(s, 9.2, y, 3.35, 1.25, b, 18, align=KIRI)
pita(s, 6.02, 0.62, "Hasil akhir: setiap manajer memiliki action plan 90 hari untuk divisinya", 18)

# ---------------- 8. kerangka
s = kosong("KERANGKA R.E.A.L™", "Dasar setiap pelatihan yang dibawakan Dwi Andi Rohmatika")
for k, (h, nama, ic, arti, warna, tp) in enumerate([
        ("R", "Rhythm", "repeat", "Membangun pola kerja yang konsisten", TEAL, [0, 1]),
        ("E", "Execution", "rocket", "Mengubah prioritas menjadi tindakan terukur", BIRU, [2, 3]),
        ("A", "Alignment", "handshake", "Menyelaraskan orang, target, dan fungsi", NAVY, [4]),
        ("L", "Leadership", "flag", "Memimpin dengan arah yang jelas dan akuntabel", UNGU, [5, 6])]):
    x = 0.67 + k * 3.04
    kotak(s, x, 1.88, 2.88, 4.78, warna, sudut=0.05)
    teks(s, x + 0.18, 1.92, 1.2, 0.95, h, 54, "FFFFFF", True, M, KIRI)
    ikon(s, ic, x + 2.0, 2.1, 0.62, None)
    teks(s, x + 0.18, 2.87, 2.6, 0.4, nama, 21, "FFFFFF", True, M, KIRI)
    teks(s, x + 0.18, 3.28, 2.62, 0.9, arti, BODY, "FFFFFF", align=KIRI)
    kotak(s, x + 0.12, 4.32, 2.64, 2.2, "FFFFFF", sudut=0.06)
    for m, i in enumerate(tp):
        y = 4.42 + (0 if len(tp) == 2 else 0.5) + m * 1.0
        ikon(s, TOPIK[i][1], x + 0.22, y + 0.2, 0.6, warna)
        teks(s, x + 0.95, y, 1.75, 1.0, TOPIK[i][0], BODY, NAVY, True, align=KIRI)

# ---------------- 9. alur materi
s = kosong("ALUR MATERI", "Output setiap topik menjadi bahan penyusunan action plan")
HASIL = ["KPI divisi", "Peluang pasar", "Sales pipeline", "Risk register", "Peran tim", "Rencana perbaikan", "Pengembangan diri", "Hasil akhir"]
for k, (nama, ic, w) in enumerate(TOPIK + [("Action Plan\n90 Hari", "route", "C98F00")]):
    x, y = 0.67 + (k % 4) * 3.04, 1.9 + (k // 4) * 2.03
    kotak(s, x, y, 2.88, 1.9, "F2F8F9", "CFE0E3", sudut=0.07)
    ikon(s, ic, x + 0.15, y + 0.2, 0.8, w)
    teks(s, x + 1.08, y + 0.1, 1.75, 1.0, (f"{k + 1}. " if k < 7 else "") + nama, 17, NAVY, True, align=KIRI)
    kotak(s, x + 0.12, y + 1.23, 2.64, 0.54, w, sudut=0.25)
    teks(s, x + 0.12, y + 1.23, 2.64, 0.54, HASIL[k], BODY, "FFFFFF", True)
pita(s, 6.06, 0.58, "Metode: pemaparan singkat, studi kasus, diskusi, dan praktik")

# ---------------- 10-11. jadwal
REHAT, SIANG = ("", "coffee", None), ("Ishoma", "utensils", None)


def j(t):
    return int(t[:2]) + int(t[3:]) / 60


def jadwal(judul, hari):
    s = kosong(judul, "Kantor pusat Atrindo, Wisma Pede, Tebet (WIB)")
    x0, per = 2.06, 1.32
    n = len(hari)
    for h in range(9, 18):
        teks(s, x0 + (h - 9) * per - 0.4, 1.8, 0.8, 0.3, f"{h:02d}.00", BODY, "555555")
        kotak(s, x0 + (h - 9) * per - 0.005, 2.12, 0.01, 4.55, "DDE7E9", bentuk=MSO_SHAPE.RECTANGLE)
    tinggi = 4.55 / n - 0.1
    for k, (nama, tema, blok) in enumerate(hari):
        y = 2.16 + k * (tinggi + 0.1)
        kotak(s, 0.67, y, 1.32, tinggi, NAVY, sudut=0.08)
        teks(s, 0.67, y + tinggi / 2 - 0.55, 1.32, 0.4, nama, 19, "FFFFFF", True, M)
        teks(s, 0.67, y + tinggi / 2 - 0.12, 1.32, 0.6, tema, BODY, "D7ECEC")
        for a, b, (nm, ic, w) in blok:
            x, lebar = x0 + (j(a) - 9) * per + 0.02, (j(b) - j(a)) * per - 0.04
            kotak(s, x, y, lebar, tinggi, w or "EEF2F3", sudut=0.06 if lebar > 0.7 else 0.1)
            if lebar < 0.7:
                if nm:
                    teks(s, x, y, lebar, tinggi, nm, BODY, "FFFFFF", True, putar=True)
                continue
            if not w:
                teks(s, x, y, lebar, tinggi, nm, BODY, "555555")
                continue
            d = 0.56 if n == 2 else 0.4
            atas = y + (tinggi - d - 0.62) / 2
            ikon(s, ic, x + lebar / 2 - d / 2, atas, d, None)
            teks(s, x, atas + d + 0.04, lebar, 0.58, nm.replace("Future Market", "Future\nMarket"), BODY, "FFFFFF", True)


ABU = "6B7F8C"
BUKA, KUIS, ULAS = ("Pre-test", "presentation", ABU), ("Post-test", "award", ABU), ("Review", "pen-line", ABU)
RENC = ("Action Plan", "route", "C98F00")
T = TOPIK
jadwal("JADWAL PELATIHAN: 2 HARI", [
    ("Hari 1", "Rhythm\nExecution", [
        ("09.00", "09.30", BUKA), ("09.30", "10.45", T[0]), ("10.45", "11.00", REHAT), ("11.00", "12.15", T[1]), ("12.15", "13.15", SIANG),
        ("13.15", "14.45", T[2]), ("14.45", "15.00", REHAT), ("15.00", "16.30", T[3]), ("16.30", "17.00", ULAS)]),
    ("Hari 2", "Alignment\nLeadership", [
        ("09.00", "09.30", ULAS), ("09.30", "11.00", T[4]), ("11.00", "11.15", REHAT), ("11.15", "12.15", T[5]), ("12.15", "13.15", SIANG),
        ("13.15", "14.45", T[6]), ("14.45", "15.00", REHAT), ("15.00", "16.30", RENC), ("16.30", "17.00", KUIS)])])
jadwal("JADWAL PELATIHAN: 3 HARI", [
    ("Hari 1", "Rhythm", [
        ("09.00", "09.30", BUKA), ("09.30", "10.30", T[0]), ("10.30", "10.45", REHAT), ("10.45", "12.00", ("Studi kasus\nKPI", "clipboard-list", TEAL)), ("12.00", "13.00", SIANG),
        ("13.00", "14.45", T[1]), ("14.45", "15.00", REHAT), ("15.00", "16.30", ("Studi kasus\npasar", "map", TEAL)), ("16.30", "17.00", ULAS)]),
    ("Hari 2", "Execution\nAlignment", [
        ("09.00", "10.30", T[2]), ("10.30", "10.45", REHAT), ("10.45", "12.00", ("Role play\nsales", "messages-square", BIRU)), ("12.00", "13.00", SIANG),
        ("13.00", "14.45", T[3]), ("14.45", "15.00", REHAT), ("15.00", "16.30", T[4]), ("16.30", "17.00", ULAS)]),
    ("Hari 3", "Alignment\nLeadership", [
        ("09.00", "10.30", ("Role play feedback", "message-circle", NAVY)), ("10.30", "10.45", REHAT), ("10.45", "12.00", T[5]), ("12.00", "13.00", SIANG),
        ("13.00", "14.45", T[6]), ("14.45", "15.00", REHAT), ("15.00", "16.30", RENC), ("16.30", "17.00", KUIS)])])

# ---------------- 12-15. silabus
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
     "Pembagian peran dan tanggung jawab"),
    ("MODUL 6", 5, "Membangun budaya belajar di dalam tim",
     [("lightbulb", "Mengenali fixed mindset dan growth mindset"), ("search", "Mengevaluasi target yang belum tercapai"), ("rocket", "Menentukan langkah perbaikan")],
     "Rencana perbaikan"),
    ("MODUL 7", 6, "Mengambil keputusan dan memimpin tim",
     [("compass", "Mengenali gaya kepemimpinan pribadi"), ("timer", "Simulasi pengambilan keputusan"), ("messages-square", "Diskusi dan feedback antarpeserta")],
     "Rencana pengembangan diri"),
    ("PENUTUP", None, "Menerapkan hasil pelatihan di divisi masing-masing",
     [("clipboard-list", "Menyusun prioritas 30, 60, dan 90 hari"), ("presentation", "Presentasi action plan setiap peserta"), ("handshake", "Masukan dari trainer dan peserta lain")],
     "Action plan 90 hari"),
]
for i, judul_ in enumerate(["SILABUS: RHYTHM", "SILABUS: EXECUTION",
                            "SILABUS: ALIGNMENT DAN LEADERSHIP", "SILABUS: LEADERSHIP DAN ACTION PLAN"]):
    s = kosong(judul_, "Tujuan, aktivitas, dan output setiap modul")
    for k, (lab, t, tujuan, langkah, hasil) in enumerate(MODUL[i * 2:i * 2 + 2]):
        nama, ic, w = TOPIK[t] if t is not None else ("Action Plan 90 Hari", "route", "C98F00")
        x = 0.67 + k * 6.09
        kotak(s, x, 1.88, 5.91, 4.78, "FFFFFF", "CFE0E3", sudut=0.04)
        kotak(s, x, 1.88, 5.91, 1.62, w, sudut=0.1)
        ikon(s, ic, x + 0.25, 2.25, 0.88, None)
        teks(s, x + 1.35, 1.95, 4.45, 0.3, lab, BODY, "FFFFFF", True, M, KIRI)
        teks(s, x + 1.35, 2.25, 4.45, 0.45, nama, 23, "FFFFFF", True, M, KIRI)
        teks(s, x + 1.35, 2.75, 4.45, 0.62, tujuan, BODY, "FFFFFF", align=KIRI)
        for m, (ik, isi_) in enumerate(langkah):
            y = 3.62 + m * 0.74
            ikon(s, ik, x + 0.25, y + 0.05, 0.62, w)
            teks(s, x + 1.05, y, 4.75, 0.72, isi_, 17, align=KIRI)
        kotak(s, x + 0.18, 5.92, 5.55, 0.62, "D7ECEC", sudut=0.25)
        teks(s, x + 0.2, 5.92, 5.51, 0.62, "Output: " + hasil, BODY, NAVY, True)

# ---------------- 16. trainer
s = kosong("TRAINER UTAMA", "Lead with Empathy, Innovate with Purpose")
kotak(s, 0.67, 1.88, 3.6, 4.78, TEAL, sudut=0.04)
kotak(s, 0.92, 2.35, 3.1, 3.1, "33BCCF", bentuk=MSO_SHAPE.OVAL)
pic = s.shapes.add_picture(os.path.join(ASSET, "da-berdiri.png"), Inches(0), Inches(2.01), height=Inches(8.0))
pic.crop_bottom = 1 - 4.65 / 8.0
pic.height = Inches(4.65)
pic.left = Inches(0.67 + 1.8) - pic.width // 2
teks(s, 4.55, 1.85, 8.1, 0.6, "Dwi Andi Rohmatika", 32, NAVY, True, M, KIRI)
ikon(s, "graduation-cap", 4.55, 2.55, 0.55, UNGU)
teks(s, 5.25, 2.55, 7.4, 0.55, "MBA, Judge Business School, University of Cambridge", 17, align=KIRI)
ikon(s, "briefcase", 4.55, 3.2, 0.55, BIRU)
teks(s, 5.25, 3.2, 7.4, 0.55, "CEO Sanggabiz, konsultan dan trainer", 17, align=KIRI)
for k, (a, b, w) in enumerate([("400+", "proyek", TEAL), ("100+", "organisasi", BIRU), ("50+", "korporasi, BUMN,\nNGO, pemerintah", UNGU)]):
    x = 4.55 + k * 2.74
    kotak(s, x, 3.92, 2.64, 1.42, w, sudut=0.1)
    teks(s, x, 3.97, 2.64, 0.68, a, 34, "FFFFFF", True, M)
    teks(s, x, 4.67, 2.64, 0.58, b, BODY, "FFFFFF")
for k, t in enumerate(["Leadership for 1st Time Managers", "Job Description and KPI", "How to Sell and Close the Deal", "Basic Finance for Decision Making"]):
    x, y = 4.55 + (k % 2) * 4.11, 5.5 + (k // 2) * 0.6
    kotak(s, x, y, 4.01, 0.54, "F2F8F9", "CFE0E3", sudut=0.45)
    teks(s, x, y, 4.01, 0.54, t, BODY, NAVY)

# ---------------- 17. pengalaman
s = kosong("PENGALAMAN DAN TESTIMONI", "Dokumentasi kegiatan dan testimoni peserta pelatihan leadership")
for k, (fn, a) in enumerate([("da-ojk.jpg", "Otoritas Jasa\nKeuangan"), ("da-indosat.jpg", "Indosat Ooredoo\nHutchison"),
                             ("da-pecahtelur.jpg", "Pecah Telur"), ("pelatihan-kelas.jpg", "Dokumentasi\npelatihan")]):
    x = 0.67 + k * 3.04
    foto(s, fn, x, 1.88, 2.88, 2.0, 0.12)
    kotak(s, x, 3.88, 2.88, 0.64, NAVY, bentuk=MSO_SHAPE.RECTANGLE)
    teks(s, x, 3.88, 2.88, 0.64, a, BODY, "FFFFFF", True)
for k, (t, n, w) in enumerate([
        ("Pembicara sangat menguasai materi dan mampu menyampaikan dengan baik.", "Rizky, Manager\nPT Ulive Education Center", TEAL),
        ("Pelatihan leadership ini sangat relevan dengan pekerjaan saya di bidang HR.", "Septi, HR Supervisor\nWhocpa Asia", BIRU),
        ("Pelatihan ini memberikan manfaat nyata bagi pekerjaan saya.", "Ambar, CEO\nPT VILABS", UNGU)]):
    x = 0.67 + k * 4.06
    kotak(s, x, 4.68, 3.88, 1.98, "F2F8F9", "CFE0E3", sudut=0.07)
    kotak(s, x, 4.8, 0.08, 1.74, w, bentuk=MSO_SHAPE.RECTANGLE)
    teks(s, x + 0.22, 4.76, 3.55, 1.1, "\u201c" + t + "\u201d", BODY, align=KIRI)
    teks(s, x + 0.22, 5.95, 3.6, 0.6, n, BODY, w, True, align=KIRI)

# ---------------- 18. output
s = kosong("OUTPUT PELATIHAN", "Yang diterima peserta dan perusahaan")
for k, (ic, a, b, w) in enumerate([
        ("route", "Action Plan 90 Hari", "Satu untuk setiap peserta", "C98F00"), ("chart-line", "KPI Divisi", "Lengkap dengan agenda rapat evaluasi", TEAL),
        ("target", "Sales Pipeline", "Target dan aktivitas mingguan", BIRU), ("shield-alert", "Risk Register", "Risiko, mitigasi, dan PIC", NAVY),
        ("award", "Modul dan Sertifikat", "Untuk setiap peserta", UNGU), ("file-text", "Laporan Evaluasi", "Hasil pre-test, post-test, dan rekomendasi", TEAL)]):
    x, y = 0.67 + (k % 3) * 4.06, 1.88 + (k // 3) * 2.43
    kotak(s, x, y, 3.88, 2.33, "F2F8F9", "CFE0E3", sudut=0.07)
    ikon(s, ic, x + 1.52, y + 0.15, 0.84, w)
    teks(s, x, y + 1.05, 3.88, 0.42, a, 20, NAVY, True, M)
    teks(s, x + 0.2, y + 1.5, 3.48, 0.65, b, BODY, "444444")

# ---------------- 19. contoh action plan
s = kosong("CONTOH ACTION PLAN 90 HARI", "Disusun peserta selama pelatihan dengan kerangka R.E.A.L™")
s.shapes.add_picture(os.path.join(ASSET, "lembar-rencana-90-hari.png"), Inches(0.67), Inches(1.84), width=Inches(12.0))

# ---------------- 20. investasi
HARGA = 20_000_000


def rp(v):
    return f"{int(round(v)):,}".replace(",", ".")


s = kosong("INVESTASI PELATIHAN", "Untuk 5 - 7 peserta, 8 jam per hari")
for k, (h, ket, w) in enumerate([(2, "7 topik dan studi kasus", TEAL), (3, "7 topik dan praktik lebih mendalam", NAVY)]):
    x = 0.67 + k * 6.09
    kotak(s, x, 1.88, 5.91, 1.9, w, sudut=0.07)
    teks(s, x + 0.25, 1.98, 2.0, 0.4, f"Opsi {h} hari", 19, "FFFFFF", True, M, KIRI)
    teks(s, x + 2.5, 1.98, 3.2, 0.4, f"Rp {rp(HARGA)} x {h} hari", BODY, "FFFFFF", align=PP_ALIGN.RIGHT)
    teks(s, x + 0.25, 2.42, 5.4, 0.78, "Rp " + rp(HARGA * h), 40, "FFFFFF", True, M, KIRI)
    teks(s, x + 0.25, 3.25, 5.4, 0.4, ket, BODY, "FFFFFF", align=KIRI)
for x, judul_, w, isi_ in [
        (0.67, "Sudah termasuk", TEAL, [("presentation", "Trainer\nutama"), ("book-open", "Modul\ncetak"), ("award", "Sertifikat"), ("file-text", "Laporan evaluasi")]),
        (6.76, "Belum termasuk", ABU, [("plane", "Transportasi trainer"), ("bed-double", "Akomodasi trainer"), ("utensils", "Konsumsi"), ("monitor", "Ruang dan proyektor")])]:
    kotak(s, x, 3.92, 5.91, 2.02, "F2F8F9", "CFE0E3", sudut=0.07)
    teks(s, x + 0.2, 3.98, 5.5, 0.4, judul_, 18, w, True, M, KIRI)
    for m, (ic, t) in enumerate(isi_):
        xx = x + 0.04 + m * 1.46
        ikon(s, ic, xx + 0.39, 4.45, 0.68, w)
        teks(s, xx, 5.2, 1.46, 0.64, t, BODY)
pita(s, 6.08, 0.58, "Harga tidak dikenakan PPN (Sanggabiz non-PKP) dan sudah termasuk PPh final 0,5%.", BODY, False)

# ---------------- 21. persiapan
s = kosong("TIMELINE PERSIAPAN", "Estimasi 4 minggu sejak konfirmasi")
kotak(s, 1.5, 2.33, 10.3, 0.08, "CFE0E3", bentuk=MSO_SHAPE.RECTANGLE)
for k, (a, b, c, ic, w) in enumerate([
        ("Minggu 1", "Kick-off meeting", "Finalisasi opsi dan tanggal", "message-circle", TEAL),
        ("Minggu 2", "Penyusunan materi", "Sesuai bisnis Atrindo", "pen-line", BIRU),
        ("Minggu 3", "Review materi", "Persetujuan dari Atrindo", "user-check", NAVY),
        ("Minggu 4", "Pelaksanaan", "2 atau 3 hari", "presentation", UNGU),
        ("Setelah pelatihan", "Laporan evaluasi", "Maksimal 7 hari kerja", "file-text", "C98F00")]):
    x = 0.67 + k * 2.4
    ikon(s, ic, x + 0.7, 1.87, 1.0, w)
    teks(s, x, 2.95, 2.4, 0.32, a, BODY, w, True, M)
    teks(s, x, 3.27, 2.4, 0.38, b, 17, NAVY, True, M)
    teks(s, x + 0.15, 3.68, 2.1, 0.62, c, BODY, "444444")
kotak(s, 0.67, 4.6, 12.0, 2.05, "F2F8F9", "CFE0E3", sudut=0.08)
teks(s, 0.67, 4.72, 12.0, 0.42, "Informasi yang dibutuhkan dari Atrindo", 19, NAVY, True, M)
for k, (ic, t) in enumerate([("calendar-days", "Alternatif tanggal pelaksanaan"), ("users", "Daftar peserta dan jabatan"), ("circle-question-mark", "Tantangan utama tiap divisi")]):
    x = 1.0 + k * 3.95
    ikon(s, ic, x, 5.4, 0.85, TEAL)
    teks(s, x + 1.0, 5.4, 2.6, 0.85, t, 17, bold=True, align=KIRI)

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
