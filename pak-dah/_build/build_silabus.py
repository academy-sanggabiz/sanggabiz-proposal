"""Pembuat v1 Kurikulum dan Silabus Pak DAH (gaya slide landscape 16:9, gaya B di FORMAT-STANDAR-PROPOSAL.md).
Alat bantu tata letak disalin dari mmpp-empathy-leadership/_build/build_silabus.py.
Isi sesi ada di data_silabus.py. Jalankan build_visual.py lebih dulu.

Pemakaian (dari akar repo): python3 pak-dah/_build/build_silabus.py
"""
import sys
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT))
from data_silabus import LEVELS  # noqa: E402
LOGO = ROOT / "assets" / "logo-sanggabiz-putih.png"
OUT = ROOT.parent / "silabus" / "v1 Kurikulum dan Silabus - Pak DAH Pelatihan Optimalisasi Kerja Sama Daerah.pptx"
FOOT_RIGHT = "Sanggabiz x INSPIRA | v1, 2 Desember 2026"

INK = RGBColor(0x1D, 0x1D, 0x1F)
TEAL = RGBColor(0x0E, 0x8A, 0x8A)
TEAL_H = RGBColor(0x15, 0x90, 0x8F)
TEAL_D = RGBColor(0x0D, 0x5C, 0x5B)
TEAL_L = RGBColor(0xD7, 0xEC, 0xEC)
ROW_ALT = RGBColor(0xF2, 0xF8, 0xF9)
CYAN = RGBColor(0x33, 0xBC, 0xCF)
BLUE = RGBColor(0x00, 0x71, 0xCE)
GREY = RGBColor(0xD9, 0xD9, 0xD9)
GREY_T = RGBColor(0x55, 0x55, 0x55)
GREY_F = RGBColor(0x99, 0x99, 0x99)
PINK = RGBColor(0xE2, 0xA9, 0xF1)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BLACK = RGBColor(0x00, 0x00, 0x00)
FONT = "Arial"

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]


# ---------- alat bantu ----------
def _run(p, text, size=10, bold=False, color=INK, italic=False):
    r = p.add_run()
    r.text = text
    f = r.font
    f.name = FONT
    f.size = Pt(size)
    f.bold = bold
    f.italic = italic
    f.color.rgb = color
    return r


def text(slide, x, y, w, h, parts, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
         spacing=None):
    """parts: list paragraf. Tiap paragraf: str atau list (teks, opsi)."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    for m in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, m, Inches(0.03))
    fill_tf(tf, parts, align, spacing)
    return tb


def fill_tf(tf, parts, align=PP_ALIGN.LEFT, spacing=None, default=None):
    default = default or {}
    first = True
    for para in parts:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.alignment = align
        if spacing:
            p.space_after = Pt(spacing)
        runs = para if isinstance(para, list) else [(para, {})]
        for t, opt in runs:
            o = dict(default)
            o.update(opt)
            _run(p, t, **o)


def box(slide, x, y, w, h, fill, shape=MSO_SHAPE.RECTANGLE, line=None,
        parts=None, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, shadow=False):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None:
        s.fill.background()
    else:
        s.fill.solid()
        s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(0.75)
    if not shadow:
        s.shadow.inherit = False
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        s.adjustments[0] = 0.12
    tf = s.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    for m in ("margin_left", "margin_right"):
        setattr(tf, m, Inches(0.08))
    for m in ("margin_top", "margin_bottom"):
        setattr(tf, m, Inches(0.04))
    if parts:
        fill_tf(tf, parts, align)
    return s


def line(slide, x1, y1, x2, y2, color=BLACK, width=0.75):
    c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1),
                                   Inches(x2), Inches(y2))
    c.line.color.rgb = color
    c.line.width = Pt(width)
    return c


def page(black, teal, sub=None):
    s = prs.slides.add_slide(BLANK)
    text(s, 0.55, 0.32, 10.0, 0.6, [[(black + "  ", {"size": 24, "bold": True}),
                                    (teal, {"size": 24, "bold": True, "color": TEAL})]])
    if sub:
        text(s, 0.55, 0.9, 10.0, 0.4, [[(sub, {"size": 12, "color": GREY_T})]])
    box(s, 10.78, 0.34, 2.0, 0.5, TEAL_H, MSO_SHAPE.ROUNDED_RECTANGLE)
    s.shapes[-1].adjustments[0] = 0.5
    s.shapes.add_picture(str(LOGO), Inches(11.06), Inches(0.45), Inches(1.44), Inches(0.28))
    line(s, 0.55, 7.0, 12.78, 7.0)
    text(s, 0.55, 7.05, 12.23, 0.3, [[
        ("WhatsApp 0877-7413-4288     www.sanggabiz.com     partnership@sanggabiz.com",
         {"size": 8, "color": GREY_T}),
        ("          " + FOOT_RIGHT, {"size": 8, "color": GREY_F})]])
    return s


def table(slide, x, y, widths, header, rows, size=9, head_size=10, row_h=0.3,
          head_h=0.32, styles=None, merge_first=None):
    """rows: list baris, sel berupa str atau list paragraf (lihat fill_tf).
    styles: dict kolom -> dict opsi (bold, color, align, fill)."""
    styles = styles or {}
    nr, nc = len(rows) + 1, len(widths)
    gt = slide.shapes.add_table(nr, nc, Inches(x), Inches(y), Inches(sum(widths)),
                                Inches(head_h + row_h * len(rows)))
    t = gt.table
    tblPr = t._tbl.tblPr
    tblPr.set("firstRow", "0")
    tblPr.set("bandRow", "0")
    for i, w in enumerate(widths):
        t.columns[i].width = Inches(w)
    t.rows[0].height = Inches(head_h)
    for i in range(1, nr):
        t.rows[i].height = Inches(row_h)
    for j, h in enumerate(header):
        c = t.cell(0, j)
        c.fill.solid()
        c.fill.fore_color.rgb = TEAL_H
        c.vertical_anchor = MSO_ANCHOR.MIDDLE
        c.text_frame.word_wrap = True
        fill_tf(c.text_frame, [[(h, {"size": head_size, "bold": True, "color": WHITE})]],
                PP_ALIGN.CENTER)
    for i, r in enumerate(rows, start=1):
        for j, val in enumerate(r):
            c = t.cell(i, j)
            st = styles.get(j, {})
            c.fill.solid()
            c.fill.fore_color.rgb = st.get("fill", WHITE if i % 2 else ROW_ALT)
            c.vertical_anchor = st.get("anchor", MSO_ANCHOR.MIDDLE)
            for m in ("margin_left", "margin_right"):
                setattr(c, m, Inches(0.06))
            for m in ("margin_top", "margin_bottom"):
                setattr(c, m, Inches(0.04))
            c.text_frame.word_wrap = True
            parts = val if isinstance(val, list) else [val]
            base = {"size": st.get("size", size), "bold": st.get("bold", False),
                    "color": st.get("color", INK)}
            fill_tf(c.text_frame, [p if isinstance(p, list) else [(p, {})] for p in parts],
                    st.get("align", PP_ALIGN.LEFT), default=base)
    if merge_first:
        for a, b in merge_first:
            top = t.cell(a, 0)
            top.merge(t.cell(b, 0))
    _borders(t)
    return t


def _borders(t):
    from pptx.oxml.ns import qn
    from lxml import etree
    for row in t.rows:
        for c in row.cells:
            tcPr = c._tc.get_or_add_tcPr()
            for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
                ln = etree.SubElement(tcPr, qn(tag), w="9525")
                sf = etree.SubElement(ln, qn("a:solidFill"))
                etree.SubElement(sf, qn("a:srgbClr"), val="000000")


# ---------- visual SVG ----------
VIS = ROOT / "visual"


def vis(slide, name, x, y, w, h):
    """Sisipkan visual: PNG sebagai cadangan, SVG asli untuk PowerPoint 2016 ke atas."""
    from PIL import Image
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    from pptx.opc.package import Part
    from pptx.opc.packuri import PackURI
    from pptx.oxml.ns import qn
    from lxml import etree
    png = VIS / f"{name}.png"
    pw, ph = Image.open(png).size
    k = min(w / pw, h / ph)
    dw, dh = pw * k, ph * k
    pic = slide.shapes.add_picture(str(png), Inches(x + (w - dw) / 2), Inches(y), Inches(dw), Inches(dh))
    svg_path = VIS / f"{name}.svg"
    if svg_path.exists():
        part = Part(PackURI(f"/ppt/media/{name}.svg"), "image/svg+xml", slide.part.package,
                    svg_path.read_bytes())
        rid = slide.part.relate_to(part, RT.IMAGE)
        blip = pic._element.find(".//" + qn("a:blip"))
        ext_lst = etree.SubElement(blip, qn("a:extLst"))
        ext = etree.SubElement(ext_lst, qn("a:ext"), uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}")
        svgb = etree.SubElement(ext, "{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip",
                                nsmap={"asvg": "http://schemas.microsoft.com/office/drawing/2016/SVG/main"})
        svgb.set(qn("r:embed"), rid)
    return pic


# ---------- 1. sampul ----------
s = prs.slides.add_slide(BLANK)
box(s, 0, 0, 13.333, 7.5, TEAL_D)
box(s, 0, 0, 0.35, 7.5, CYAN)
s.shapes.add_picture(str(LOGO), Inches(0.9), Inches(0.8), Inches(2.78), Inches(0.55))
text(s, 4.0, 0.86, 4.0, 0.5, [[("bersama INSPIRA", {"size": 16, "bold": True, "color": WHITE})]])
text(s, 0.9, 2.0, 11.0, 0.5, [[("KURIKULUM DAN SILABUS", {"size": 14, "bold": True, "color": CYAN})]])
text(s, 0.9, 2.5, 11.5, 1.0, [[("Pak DAH", {"size": 44, "bold": True, "color": WHITE})]])
text(s, 0.9, 3.4, 11.5, 0.9, [[("Pelatihan Optimalisasi Kerja Sama untuk Pembangunan Daerah",
                                {"size": 28, "bold": True, "color": WHITE})]])
text(s, 0.9, 4.65, 11.3, 0.8, [[("Bimbingan teknis tiga level untuk anggota TKKSD dan OPD pelaksana kerja sama: "
                                 "mencatat kerja sama di Google Sheet, membuat dashboard di Looker Studio, "
                                 "dan menyusun laporan evaluasi yang menunjukkan dampak", {"size": 15, "color": WHITE})]])
text(s, 0.9, 5.8, 11.0, 0.9, [[("Basic 2 hari  |  Intermediate 3 hari  |  Advanced 3 hari",
                                {"size": 13, "bold": True, "color": CYAN})],
                              [("Desember 2026", {"size": 13, "color": WHITE})]])

# ---------- 2. kebutuhan ----------
s = page("Kebutuhan dan", "Hasil yang Diharapkan",
         "Masalah yang sering ditemui Pemda dalam kerja sama daerah, tiga level pelatihan, dan yang bisa dikerjakan peserta")
vis(s, "01-kebutuhan-ke-hasil", 0.55, 1.4, 12.23, 5.5)

# ---------- 3. jenjang ----------
s = page("Jenjang", "Program",
         "Tiga level berurutan. Hasil satu level menjadi bahan kerja di level berikutnya")
vis(s, "02-jenjang", 0.55, 1.4, 12.23, 5.5)

# ---------- 4. alur ----------
s = page("Alur Program", "dan Cara Belajar",
         "Dari pendaftaran sampai pendampingan setelah kelas. Bisa diselenggarakan daring, luring, atau hybrid")
vis(s, "03-alur-program", 0.55, 1.4, 12.23, 5.5)

# ---------- 5. peta hari ----------
s = page("Peta Sesi", "per Hari",
         "08.00 - 16.00 waktu setempat. 360 menit materi per hari, sisanya pembukaan, rehat, ishoma, dan penutupan")
vis(s, "04-peta-hari", 0.55, 1.35, 12.23, 5.6)

# ---------- silabus per hari ----------
HEAD = ["Sesi", "Yang dipelajari", "Kegiatan peserta", "Alat dan media", "Hasil"]
WID = [2.15, 3.05, 3.85, 1.55, 1.63]


def bl(items):
    return ["• " + i for i in items]


for lv in LEVELS:
    col = {"B": TEAL_H, "I": BLUE, "A": RGBColor(0x0B, 0x4F, 0x8A)}[lv["kode"]]
    for di, day in enumerate(lv["days"]):
        mnt = sum(x[2] for x in day)
        s = page(f"Silabus {lv['nama']}", f"Hari {di + 1} dari {lv['hari']}",
                 f"{lv['judul']}. {lv['fokus']}")
        rows = []
        for no, title, m, learn, act, tool, out in day:
            rows.append([[[(f"Sesi {no}", {"bold": True, "color": col, "size": 10})],
                          [(title, {"bold": True, "size": 11.5})],
                          [(f"{m} menit", {"size": 9.5, "color": GREY_T})]],
                         bl(learn), bl(act), tool, [[(out, {"bold": True, "color": TEAL_D})]]])
        n = len(rows)
        rh = {2: 2.4, 3: 1.6, 4: 1.2}[n]
        table(s, 0.55, 1.45, WID, HEAD, rows, size=9.5, row_h=rh,
              styles={0: {"fill": TEAL_L}})

# ---------- rundown ----------
s = page("Pola", "Satu Hari Pelatihan",
         "Sama untuk setiap hari. Contoh di bawah adalah hari pertama level Basic")
RH = ["Waktu", "Kegiatan", "Yang terjadi"]
rr = [["08.00 - 08.15", "Pembukaan", "Hari pertama: perkenalan dan kuis awal. Hari berikutnya: ulasan singkat hari sebelumnya dan kendala dari survei"],
      ["08.15 - 10.00", "Sesi 1", "Pentingnya evaluasi kerja sama, dengan cerita dari pemandu Pemkot Yogyakarta"],
      ["10.00 - 10.15", "Rehat", ""],
      ["10.15 - 12.00", "Sesi 2", "Menghitung IKU-A dan IKU-B dari kartu dokumen contoh"],
      ["12.00 - 13.00", "Ishoma", ""],
      ["13.00 - 14.45", "Sesi 2 dan 3", "Pembahasan hitungan IKU, lalu memilah output dan outcome"],
      ["14.45 - 15.00", "Rehat", ""],
      ["15.00 - 15.45", "Sesi 3", "Menulis output dan outcome untuk 3 kerja sama OPD sendiri"],
      ["15.45 - 16.00", "Penutupan", "Survei singkat di ponsel dan pesan untuk hari berikutnya"]]
t = table(s, 1.6, 1.5, [1.8, 2.0, 6.33], RH, rr, size=11, row_h=0.46,
          styles={0: {"bold": True, "color": TEAL_D, "align": PP_ALIGN.CENTER}, 1: {"bold": True}})
for i, r in enumerate(rr, start=1):
    if r[1] in ("Rehat", "Ishoma"):
        for j in range(3):
            c = t.cell(i, j)
            c.fill.solid()
            c.fill.fore_color.rgb = RGBColor(0xEE, 0xEE, 0xEE)
            for p in c.text_frame.paragraphs:
                for rn in p.runs:
                    rn.font.italic = True
                    rn.font.color.rgb = GREY_T
text(s, 1.6, 6.3, 10.1, 0.4, [[("Untuk kelas daring, satu hari bisa dipecah menjadi dua sesi pendek agar peserta tidak terlalu lama di depan layar.",
                                 {"size": 10.5, "color": GREY_T, "italic": True})]])

# ---------- contoh aset ----------
s = page("Contoh Hasil", "Peserta",
         "Database kerja sama di Google Sheet (level Basic) yang langsung terbaca di dashboard Looker Studio (level Intermediate)")
vis(s, "05-contoh-aset", 0.55, 1.35, 12.23, 5.6)

# ---------- fasilitas ----------
s = page("Fasilitas", "Bagi Peserta",
         "Templat dan bahan yang dibawa pulang dan tetap bisa dipakai setelah pelatihan")
vis(s, "06-fasilitas", 0.55, 1.45, 12.23, 4.8)
box(s, 0.55, 6.2, 12.23, 0.6, RGBColor(0xF6, 0xE5, 0xFB), MSO_SHAPE.ROUNDED_RECTANGLE, align=PP_ALIGN.LEFT, parts=[
    [("Semua templat memakai layanan Google yang gratis. ", {"size": 10.5, "bold": True}),
     ("Pemda tidak perlu membeli aplikasi atau server baru untuk memakai database dan dashboard ini.", {"size": 10.5})]])

# ---------- persiapan ----------
s = page("Persiapan", "Sebelum, Selama, dan Sesudah Kelas",
         "Pembagian tugas antara Pemda, peserta, dan Sanggabiz")
vis(s, "07-persiapan", 0.55, 1.4, 12.23, 5.5)

# ---------- evaluasi ----------
s = page("Cara Kami", "Memastikan Hasilnya",
         "Kapan kami memeriksa, apa yang kami lihat, dan tanda bahwa pelatihan berhasil")
vis(s, "08-evaluasi", 0.55, 1.5, 12.23, 5.2)

# ---------- hasil ----------
s = page("Hasil yang", "Dibawa Pulang", "Label di kiri setiap baris menunjukkan sesi tempat hasil itu dibuat")
vis(s, "09-hasil", 0.55, 1.45, 12.23, 5.0)

# ---------- pemandu ----------
s = page("Pemandu dan", "Rujukan", "Siapa yang mengajar dan sumber yang dipakai di kurikulum ini")
YEL = RGBColor(0xFF, 0xF2, 0x00)
cards = [("Praktisi kerja sama daerah", "Tim Pemkot Yogyakarta",
          "Berbagi pengalaman menyusun laporan evaluasi kerja sama dan dashboard IKU."),
         ("Konsultan digital", "Sanggabiz",
          "Memandu praktik Google Sheet, Looker Studio, dan pemakaian asisten AI."),
         ("Mitra penyelenggara", "INSPIRA",
          "Bersama Sanggabiz menyelenggarakan program Pak DAH.")]
for i, (role, org, d) in enumerate(cards):
    x = 0.55 + i * 4.13
    box(s, x, 1.45, 3.93, 0.5, RGBColor(0x14, 0x5B, 0x78), MSO_SHAPE.RECTANGLE,
        parts=[[(role, {"size": 12, "bold": True, "color": WHITE})]])
    box(s, x, 1.95, 3.93, 1.85, ROW_ALT, MSO_SHAPE.RECTANGLE, line=GREY, align=PP_ALIGN.LEFT,
        anchor=MSO_ANCHOR.TOP, parts=[[(org, {"size": 14, "bold": True, "color": TEAL_D})],
                                      [(d, {"size": 11})]])
    nm = box(s, x + 0.15, 3.2, 3.63, 0.4, YEL, MSO_SHAPE.RECTANGLE, align=PP_ALIGN.LEFT,
             parts=[[("[ISI TIM: nama dan jabatan pemandu]", {"size": 10, "bold": True})]])
refs = ["Peraturan Pemerintah Nomor 28 Tahun 2018 tentang Kerja Sama Daerah",
        "Permendagri Nomor 22 Tahun 2020 tentang Tata Cara Kerja Sama Daerah dengan Daerah Lain dan Kerja Sama Daerah dengan Pihak Ketiga",
        "Pemerintah Kota Yogyakarta. Laporan Pelaksanaan Kerja Sama Daerah Pemerintah Kota Yogyakarta: Measure What Matters",
        "Doerr, J. (2018). Measure What Matters. Portfolio/Penguin",
        "Google. Panduan Looker Studio dan Google Sheets, support.google.com"]
text(s, 0.55, 4.1, 12.23, 0.4, [[("RUJUKAN", {"size": 12, "bold": True, "color": TEAL})]])
text(s, 0.55, 4.45, 12.23, 2.4, [[(f"{k + 1}.  " + r, {"size": 11})] for k, r in enumerate(refs)], spacing=6)

OUT.parent.mkdir(parents=True, exist_ok=True)
prs.save(OUT)
print("Tersimpan:", OUT)
