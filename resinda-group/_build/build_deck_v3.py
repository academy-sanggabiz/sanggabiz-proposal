#!/usr/bin/env python3
"""Arsip v3. Pembangun deck proposal internalisasi Core Values Resinda Group.

Bentuk halaman menyalin berkas rujukan silabus Sanggabiz (Tipe 4).
Jalankan dari akar repo:
    node resinda-group/_build/render_kartu.js
    python3 resinda-group/_build/build_deck.py
"""
import copy
import os

from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.dml import MSO_LINE

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
TPL = os.path.join(ROOT, "reference", "format-standar", "05-silabus-satu-hari-rujukan.pptx")
ASSET = os.path.join(ROOT, "resinda-group", "_build", "assets")
OUT = os.path.join(ROOT, "resinda-group", "proposal",
                   "v3 Proposal Internalisasi Core Values - Resinda Group.pptx")

prs = Presentation(TPL)
REF = list(prs.slides)
R_RUNDOWN, R_MODUL, R_DIDAPAT, R_ASET, R_BIAYA = REF[0], REF[1], REF[4], REF[5], REF[6]
N_REF = len(REF)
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


KONTEKS = ("Suasana: team building karyawan perusahaan properti di Karawang, Indonesia (hotel, mal, perumahan), "
           "di Resinda Hotel. Peserta orang Indonesia dewasa usia 23-45, pria dan wanita, sebagian berhijab, "
           "memakai kaus polo seragam warna teal dan celana panjang. ")
GAYA = (" Gaya: foto dokumenter realistis, cahaya alami, wajah antusias, rasio 4:3 mendatar. "
        "Tanpa tulisan, logo, atau watermark.")


def permainan(judul, sub_, daftar):
    """Tiga kartu permainan: nama, cara main, dan kotak gambar berisi prompt."""
    s = new_slide(R_DIDAPAT, upto=CHROME)
    header(s, judul, sub_)
    for k, (nama, cara, makna, adegan) in enumerate(daftar):
        x = 0.67 + k * 4.06
        text(s, x, 1.82, 3.88, 0.3, nama, 14, "13314F", True, "Montserrat")
        text(s, x, 2.15, 3.88, 0.62, cara, 10.5, "222222")
        text(s, x, 2.80, 3.88, 0.42, makna, 10, "15908F", True)
        box = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(3.35), Inches(3.88), Inches(2.91))
        box.fill.solid()
        box.fill.fore_color.rgb = RGBColor(0xF2, 0xF8, 0xF9)
        box.line.color.rgb = RGBColor(0x15, 0x90, 0x8F)
        box.line.dash_style = MSO_LINE.DASH
        box.shadow.inherit = False
        tf = box.text_frame
        tf.word_wrap = True
        for i, (t, tebal) in enumerate([("[ISI TIM: tempel gambar di sini]", True),
                                        ("Prompt: " + KONTEKS + adegan + GAYA, False)]):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.alignment = PP_ALIGN.CENTER if i == 0 else PP_ALIGN.LEFT
            r = p.add_run()
            r.text = t
            r.font.size, r.font.bold, r.font.name = Pt(9.5), tebal, "Inter"
            r.font.color.rgb = RGBColor(0x33, 0x44, 0x4D)
            if i == 0:
                _split_isi_tim(p._p)


# ---------------- 1. sampul
s = prs.slides.add_slide(prs.slide_layouts[6])
for i, sh in enumerate(R_RUNDOWN.shapes):
    if i < CHROME and sh.name not in ("TextBox 4", "TextBox 5"):
        copy_shape(sh, s)
text(s, 0.67, 1.7, 12.0, 0.4, "PROPOSAL TEAM BUILDING", 16, "15908F", True, "Montserrat")
text(s, 0.67, 2.3, 12.0, 1.7, "DARI HAFAL MENJADI KEBIASAAN", 44, "13314F", True, "Montserrat")
text(s, 1.2, 3.5, 10.93, 0.9, "Internalisasi Visi, Misi, dan Core Values Resinda Group", 22)
text(s, 1.2, 4.65, 10.93, 0.4, "26 - 27 Januari 2027  |  Resinda Hotel Karawang  |  sekitar 200 peserta", 15, "555555")
text(s, 1.2, 5.5, 10.93, 0.4, "Disusun oleh Sanggabiz untuk Resinda Group", 13, "555555")

# ---------------- 2. kebutuhan
cards("YANG KAMI PAHAMI DARI KEBUTUHAN RESINDA",
      "Manajer, supervisor, dan staf dari tiga unit bisnis. Penekanan pada Core Values.",
      [("Paham", ["Seluruh karyawan mengenal visi, misi, dan Core Values perusahaan",
                  "Karyawan juga mengenal arah unit bisnisnya masing-masing",
                  "Tiap value bisa dijelaskan dengan bahasa sendiri"]),
       ("Menerapkan", ["Tiap value diterjemahkan menjadi perilaku yang terlihat",
                       "Contohnya diambil dari pekerjaan sehari-hari peserta",
                       "Peserta mencobanya lewat permainan dan simulasi"]),
       ("Berkomitmen", ["Tiap unit kerja menyepakati perilaku yang dijalankan",
                        "Tiap peserta membawa pulang satu komitmen pribadi",
                        "Komitmen dibacakan di depan pimpinan"])],
      ["Tujuan akhirnya: ",
       "karyawan menerapkan value dalam pekerjaan sehari-hari. Karena itu sebagian besar waktu dipakai untuk "
       "mencoba, berdiskusi, dan menyepakati, dengan paparan singkat di awal."])

# ---------------- 3. alur
cards("ALUR PROGRAM",
      "Persiapan, dua hari pelatihan, dan hasil yang dibawa pulang.",
      [("Sebelum acara", ["Kami mempelajari visi, misi, dan value tiap unit",
                          "Obrolan singkat dengan wakil tiap unit untuk mengumpulkan kejadian kerja nyata",
                          "Permainan dan simulasi disusun dari bahan itu",
                          "Resinda menyetujui isinya sebelum acara"]),
       ("Dua hari acara", ["Hari 1: mengenal dan memahami lewat pos permainan",
                           "Hari 2: mempraktikkan lewat simulasi kerja",
                           "Kelompok Hari 1 dicampur antar unit",
                           "Hari 2 siang peserta duduk per unit untuk membuat komitmen"]),
       ("Setelah pelatihan", ["Peserta membawa pulang modul ringkas dan kartu saku",
                              "Tiap unit punya daftar perilaku dan lembar komitmen",
                              "Resinda menerima foto dan video kegiatan",
                              "Kami menyerahkan laporan pelatihan kepada Resinda"])],
      ["Peran atasan. ",
       "Perilaku yang disepakati lebih mudah dijalankan bila atasan ikut memberi contoh."])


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


def modul(judul, baris):
    s = new_slide(R_MODUL)
    header(s, judul, "Apa yang dipelajari, apa yang dilakukan peserta, dan apa hasilnya.")
    rows = [("a" if k == 0 else "b", [
        [lab, nama, jam], ["• " + t for t in pelajari], ["• " + t for t in giat],
        [["Alat: ", alat], ["Media: ", media]], hasil])
        for k, (lab, nama, jam, pelajari, giat, alat, media, hasil) in enumerate(baris)]
    rebuild_table(find(s, "Table 16"), rows, {"a": 1, "b": 2})


# ---------------- 4-5. hari 1
rundown("SILABUS HARI 1: MENGENAL DAN MEMAHAMI",
        "Selasa, 26 Januari 2027, 09.00 - 16.00 WIB",
        "Peserta dari tiga unit bisnis dicampur ke dalam kelompok, lalu berkeliling pos permainan. Setiap pos membahas satu value.",
        [("20", "KELOMPOK", "Sekitar 10 orang per kelompok, campuran unit dan jabatan."),
         ("10", "FASILITATOR", "Satu fasilitator mendampingi dua kelompok."),
         ("1", "VALUE PER POS", "Tiap pos dibuat ganda agar antrean pendek.")],
        [("09.00 - 09.30", "Pembukaan dan kuis awal", "Sambutan pimpinan, pembagian kelompok, kuis singkat lewat ponsel."),
         ("09.30 - 10.45", "Modul 1. Mengenal arah Resinda", "Permainan pemanasan, lalu menyusun potongan visi dan misi."),
         ("10.45 - 11.00", "Rehat", ""),
         ("11.00 - 12.00", "Modul 2. Jelajah Core Values (bagian 1)", "Kelompok menyelesaikan tantangan di pos permainan."),
         ("12.00 - 13.00", "Istirahat, salat, dan makan siang", ""),
         ("13.00 - 15.00", "Modul 2. Jelajah Core Values (bagian 2)", "Berkeliling ke pos berikutnya sampai semua value dilalui."),
         ("15.00 - 15.15", "Rehat", ""),
         ("15.15 - 16.00", "Cerita dari pos", "Tiap kelompok berbagi kejadian kerja yang cocok dengan satu value.")])
modul("SILABUS PELATIHAN: MODUL 1 DAN 2", [
    ("Modul 1", "Mengenal arah Resinda", "09.30 - 10.45 WIB",
     ["Visi dan misi Resinda Group", "Arah tiap unit bisnis", "Hubungan pekerjaan sendiri dengan arah itu"],
     ["Permainan pemanasan agar peserta antar unit saling kenal.",
      "Pimpinan bercerita singkat tentang arah perusahaan.",
      "Kelompok berlomba menyusun potongan kalimat visi dan misi.",
      "Tiap orang menyebut satu bagian pekerjaannya yang mendukung visi."],
     "Kartu potongan kalimat, kertas plano, spidol", "Presentasi, cerita pimpinan",
     "Peserta bisa menceritakan arah perusahaan dengan bahasa sendiri."),
    ("Modul 2", "Jelajah Core Values", "11.00 - 15.00 WIB",
     ["Arti tiap Core Value", "Contoh perilaku yang sesuai dan yang bertentangan", "Value yang sama di unit yang berbeda"],
     ["Kelompok berpindah dari pos ke pos, satu pos satu value. Contoh pos: Pipa Estafet dan Menara Gelas.",
      "Di tiap pos ada tantangan fisik atau teka-teki yang hanya selesai bila value itu dijalankan.",
      "Sesudahnya fasilitator bertanya: kapan hal ini terjadi di tempat kerja?",
      "Kelompok menempel satu contoh perilaku di papan pos."],
     "Perlengkapan permainan, kartu kasus, stiker", "Permainan luar dan dalam ruang",
     "Kumpulan contoh perilaku untuk setiap value, dibawa ke Hari 2."),
])

permainan("GAMBARAN PERMAINAN HARI 1", "Contoh permainan. Pasangan permainan dan value ditentukan setelah value resmi kami terima.", [
    ("Susun Arah", "Potongan kalimat visi dan misi disebar. Kelompok mencari, menyusun, lalu menjelaskan artinya.",
     "Yang terasa: tiap orang memegang satu potongan arah.",
     "Adegan: sekitar 10 peserta berdiri mengelilingi meja panjang di ballroom, bersama-sama menyusun potongan "
     "karton besar berwarna seperti puzzle, satu orang menunjuk potongan yang pas, kelompok lain terlihat di latar."),
    ("Pipa Estafet", "Kelereng dialirkan lewat potongan pipa setengah lingkaran yang dipegang tiap orang sampai masuk ember.",
     "Yang terasa: satu orang lengah, hasil satu tim gagal.",
     "Adegan: di taman hotel, barisan 10 peserta masing-masing memegang potongan pipa PVC terbelah yang "
     "disambung berurutan, sebutir bola kecil menggelinding di dalamnya, ember di ujung barisan, peserta paling "
     "belakang berlari pindah ke depan."),
    ("Menara Gelas", "Gelas ditumpuk menjadi menara memakai karet bertali. Tangan tidak boleh menyentuh gelas.",
     "Yang terasa: harus saling memberi aba-aba dan sabar.",
     "Adegan: empat peserta menarik tali yang terikat pada satu karet gelang untuk mengangkat gelas plastik "
     "dan menumpuknya menjadi piramida di atas meja, rekan satu kelompok memberi semangat di sekeliling."),
])

# ---------------- 6-7. hari 2
rundown("SILABUS HARI 2: MENERAPKAN DAN BERKOMITMEN",
        "Rabu, 27 Januari 2027, 09.00 - 16.00 WIB",
        "Peserta mencoba value pada kejadian kerja yang akrab, lalu tiap unit menyepakati apa yang akan dijalankan.",
        [("Pagi", "SIMULASI", "Kejadian nyata dari pekerjaan tiap unit dimainkan ulang."),
         ("Siang", "PER UNIT", "Tim duduk bersama atasannya untuk bersepakat."),
         ("Akhir", "KOMITMEN UNIT", "Tiap unit membawa pulang kesepakatannya.")],
        [("09.00 - 09.30", "Pemanasan", "Permainan singkat yang mengulang value dari Hari 1."),
         ("09.30 - 10.30", "Modul 3. Value di meja kerja (bagian 1)", "Simulasi kejadian kerja: tamu, pengunjung, penghuni, rekan tim."),
         ("10.30 - 10.45", "Rehat", ""),
         ("10.45 - 12.00", "Modul 3. Value di meja kerja (bagian 2)", "Bertukar peran, lalu kelompok lain memberi masukan."),
         ("12.00 - 13.00", "Istirahat, salat, dan makan siang", ""),
         ("13.00 - 14.45", "Modul 4. Sepakat dan berkomitmen", "Tiap unit memilih perilaku dan menulis komitmen."),
         ("14.45 - 15.00", "Rehat", ""),
         ("15.00 - 16.00", "Deklarasi, kuis akhir, dan penutupan", "Perwakilan unit membacakan komitmen di depan pimpinan.")])
modul("SILABUS PELATIHAN: MODUL 3 DAN 4", [
    ("Modul 3", "Value di meja kerja", "09.30 - 12.00 WIB",
     ["Menerapkan value saat situasi tidak ideal", "Cara mengingatkan rekan dengan sopan", "Peran atasan sebagai contoh"],
     ["Kelompok mengambil kartu kejadian, misalnya keluhan yang belum dijawab bagian lain.",
      "Peserta bermain peran: satu pelaku, satu penerima layanan, sisanya mengamati.",
      "Pengamat menyebut value mana yang terlihat dan mana yang terlewat.",
      "Adegan diulang dengan cara yang lebih baik."],
     "Kartu kejadian, atribut peran, pengatur waktu", "Bermain peran, diskusi",
     "Peserta pernah mempraktikkan perilaku yang diharapkan."),
    ("Modul 4", "Sepakat dan berkomitmen", "13.00 - 14.45 WIB",
     ["Memilih perilaku yang paling berpengaruh di unitnya", "Menulis komitmen yang jelas", "Cara saling mengingatkan"],
     ["Peserta duduk per unit kerja bersama atasannya.",
      "Unit memilih tiga perilaku dari hasil dua hari.",
      "Tiap orang mengisi kartu komitmen pribadi.",
      "Hasil ditempel dan dikunjungi unit lain."],
     "Kertas plano, spidol, kartu komitmen", "Diskusi kelompok, pameran karya",
     "Lembar komitmen unit dan kartu komitmen tiap peserta."),
])

permainan("GAMBARAN KEGIATAN HARI 2", "Dari kejadian kerja sampai kesepakatan tiap unit.", [
    ("Layani Tamu", "Satu orang menjadi tamu atau penghuni yang mengeluh, satu melayani, sisanya mengamati.",
     "Yang terasa: value diuji saat situasinya tidak enak.",
     "Adegan: bermain peran di ruang pelatihan hotel, satu peserta berperan sebagai tamu dengan koper yang "
     "tampak kecewa, satu peserta melayani di meja resepsionis tiruan sambil mendengarkan, delapan rekan "
     "duduk setengah lingkaran mengamati dan mencatat."),
    ("Galeri Komitmen", "Tiap unit menempel perilaku pilihannya di kertas besar. Unit lain berkeliling dan memberi masukan.",
     "Yang terasa: unit lain tahu apa yang kita janjikan.",
     "Adegan: lembar kertas plano penuh catatan tempel warna-warni digantung di dinding ballroom, kelompok "
     "peserta berkeliling membaca, menunjuk, dan menempel catatan baru."),
    ("Deklarasi Unit", "Perwakilan tiap unit membacakan komitmen di depan pimpinan dan semua peserta.",
     "Yang terasa: komitmen disaksikan bersama.",
     "Adegan: tiga perwakilan peserta berdiri di panggung ballroom membacakan selembar komitmen dengan mikrofon, "
     "pimpinan perusahaan berbatik berdiri di samping, sekitar 200 peserta bertepuk tangan."),
])

# ---------------- 8. yang didapat
cards("YANG DIDAPAT RESINDA GROUP",
      "Hasil yang bisa dipakai di unit kerja sesudah acara.",
      [("Untuk peserta", ["Pengalaman mencoba tiap value lewat permainan dan simulasi",
                          "Modul ringkas dan kartu saku",
                          "Satu komitmen pribadi",
                          "Sertifikat elektronik"]),
       ("Untuk pimpinan dan atasan", ["Daftar perilaku per value untuk tiap unit",
                                      "Lembar komitmen tiap unit kerja",
                                      "Foto, video sorotan, dan 5 video pendek",
                                      "Laporan pelatihan"]),
       ("Cara kami melihat hasilnya", ["Kuis yang sama di awal dan akhir",
                                       "Fasilitator mengamati saat simulasi",
                                       "Survei kepuasan peserta",
                                       "Lembar komitmen yang disepakati tiap unit"])],
      ["Tim yang mendampingi. ",
       "Satu fasilitator utama, 10 fasilitator kelompok, dan satu pembawa acara. "
       "[ISI TIM: nama dan pengalaman fasilitator utama]"])

# ---------------- 9. contoh aset
s = new_slide(R_ASET, skip={"Picture 16", "Picture 19"})
header(s, "CONTOH BAWAAN PESERTA: KARTU SAKU",
       "Kartu dua sisi. Isi di bawah adalah contoh, karena value resmi Resinda akan kami pakai setelah diterima.")
for fn, x in (("kartu-depan.png", 1.0), ("kartu-belakang.png", 7.33)):
    s.shapes.add_picture(os.path.join(ASSET, fn), Inches(x), Inches(2.08), Inches(5.0))
for box, txt_, x, label in (("Rounded Rectangle 17", "TextBox 18", 1.0, "Sisi depan: perilaku"),
                            ("Rounded Rectangle 20", "TextBox 21", 7.33, "Sisi belakang: komitmen")):
    for n in (box, txt_):
        move(find(s, n), x=x, y=1.8, w=2.2)
    set_text(find(s, txt_), label)
for n in ("Rounded Rectangle 22", "TextBox 23", "Rounded Rectangle 24", "TextBox 25",
          "Rounded Rectangle 26", "TextBox 27"):
    sh = find(s, n)
    sh.top = sh.top + Inches(0.3)
    sh.height = sh.height - Inches(0.3)
set_text(find(s, "TextBox 23"), ["Apa ini", "Pengingat perilaku yang ringkas, bisa dibawa di saku atau ditaruh di meja."])
set_text(find(s, "TextBox 25"), ["Isinya", "Value resmi Resinda dan contoh perilaku per unit."])
set_text(find(s, "TextBox 27"), ["Dipakai di", "Modul 4, lalu dibawa pulang ke tempat kerja."])

# ---------------- 10. anggaran
GRUP = [
    ("Persiapan", [("Manajer proyek: koordinasi dan persiapan", 0.75, "orang-bulan", 8_000_000),
                   ("Pemetaan, rancangan permainan, simulasi, dan modul", 1, "paket", 6_000_000),
                   ("Pembekalan dan gladi fasilitator", 10, "orang-hari", 300_000)]),
    ("Acara dua hari", [("Fasilitator utama", 12, "jam", 1_000_000),
                        ("Fasilitator kelompok, 10 orang x 2 hari", 20, "orang-hari", 600_000),
                        ("Pembawa acara", 2, "hari", 750_000),
                        ("Modul ringkas, kartu saku, dan perlengkapan peserta", 200, "set", 75_000),
                        ("Perlengkapan permainan", 20, "kelompok", 250_000),
                        ("Spanduk", 1, "paket", 950_000),
                        ("Foto, video sorotan, dan 5 video pendek", 1, "paket", 4_500_000),
                        ("Transport tim ke Karawang", 28, "orang-hari", 150_000),
                        ("Kesekretariatan, kebersihan, dan P3K", 1, "paket", 750_000)]),
    ("Evaluasi dan laporan", [("Kuis, survei, dan laporan pelatihan", 1, "paket", 3_000_000)]),
]


def rp(v):
    return f"{int(v):,}".replace(",", ".")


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
         ("t", [" ", "Total", " ", " ", rp(akhir)])]
s = new_slide(R_BIAYA)
header(s, "RINCIAN ANGGARAN", "Perkiraan untuk 200 peserta, dua hari, di Resinda Hotel Karawang.")
rebuild_table(find(s, "Table 16"), rows, {"g": 1, "i": 2, "s": 20, "f": 21, "t": 22})
set_text(find(s, "TextBox 18"), ["Total perkiraan", "Rp " + rp(akhir),
                                 f"Sekitar Rp {rp(round(akhir / 200, -2))} per peserta. Belum termasuk PPN."])
set_text(find(s, "TextBox 20"), ["Sudah termasuk",
                                 "• Seluruh tim fasilitator dan pembawa acara",
                                 "• Modul, kartu saku, dan alat permainan",
                                 "• Dokumentasi foto dan video",
                                 "• Kuis, survei, dan laporan pelatihan"])
set_text(find(s, "TextBox 22"), ["Disediakan Resinda",
                                 "• Ruang, area luar, sound system, proyektor",
                                 "• Konsumsi dan akomodasi peserta serta tim"])
set_text(find(s, "TextBox 24"), "Status PPN: [ISI TIM: konfirmasi status PKP]. Angka final mengikuti jumlah peserta dan fasilitas yang disepakati.")

# ---------------- 11. langkah berikutnya
cards("LANGKAH BERIKUTNYA",
      "Agar persiapan selesai sebelum 26 Januari 2027.",
      [("Yang kami perlukan", ["Teks visi, misi, dan Core Values perusahaan dan tiap unit",
                               "Nama tiga unit bisnis dan jumlah peserta per unit",
                               "Kejadian kerja yang paling ingin diperbaiki",
                               "Denah ruang dan area luar yang bisa dipakai"]),
       ("Jadwal persiapan", ["4 - 8 Januari: kumpulkan bahan dan obrolan dengan unit",
                             "11 - 15 Januari: susun permainan dan simulasi",
                             "18 - 20 Januari: Resinda menyetujui isi",
                             "25 Januari: gladi di lokasi"]),
       ("Perlu dipastikan bersama", ["Apakah 200 orang hadir penuh dua hari",
                                     "Siapa pimpinan yang membuka dan menutup",
                                     "Konsumsi dan penginapan tim disiapkan Resinda",
                                     "Penanggung jawab dari pihak Resinda"])],
      ["Bila disetujui, ",
       "kami mohon konfirmasi dan bahan awal paling lambat 4 Januari 2027."])

# ------------------------------------------------------------------ buang halaman rujukan
sld = prs.slides._sldIdLst
for el in list(sld)[:N_REF]:
    prs.part.drop_rel(el.get(qn("r:id")))
    sld.remove(el)
os.makedirs(os.path.dirname(OUT), exist_ok=True)
prs.save(OUT)
print("tersimpan:", OUT, "total", rp(akhir))
