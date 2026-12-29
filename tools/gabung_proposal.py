#!/usr/bin/env python3
"""Gabungkan slide pembuka standar (slide 1-8) dengan isi proposal.

Slide 1-8 diambil dari berkas rujukan dan tidak diubah. Hanya teks sampul (slide 1) yang
boleh diganti untuk klien lain. Slide isi berukuran 13,33 x 7,5 inci diperbesar ke ukuran
rujukan (20 x 11,25 inci) dan ditaruh mulai slide 9.

Pemakaian dari akar repo:
    python3 tools/gabung_proposal.py ISI.pptx KELUARAN.pptx [--lewati 1] [--sampul sampul.json]
--lewati  jumlah slide awal berkas isi yang dibuang (biasanya sampul lama).
--sampul  JSON {"teks lama di sampul": "teks baru"}.
"""
import argparse
import copy
import io
import json
import os

from pptx import Presentation
from pptx.oxml.ns import qn

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
RUJUKAN = os.path.join(ROOT, "reference", "standar-proposal-ppt",
                       "RUJUKAN Proposal PPT Sanggabiz - Resinda v5 (mentahan).pptx")
PEMBUKA = 8


def perbesar(el, f):
    """Kalikan semua ukuran di dalam satu bentuk dengan faktor f."""
    def kali(node, *attrs):
        for a in attrs:
            if node.get(a) is not None:
                node.set(a, str(int(round(int(node.get(a)) * f))))

    # posisi dan ukuran bentuk terluar (isi grup ikut lewat chOff/chExt)
    xfrm = el.find(qn("p:xfrm"))
    if xfrm is None:
        for tag in ("p:spPr", "p:grpSpPr"):
            pr = el.find(qn(tag))
            if pr is not None:
                xfrm = pr.find(qn("a:xfrm"))
    if xfrm is not None:
        kali(xfrm.find(qn("a:off")), "x", "y")
        kali(xfrm.find(qn("a:ext")), "cx", "cy")
    for n in el.iter(qn("a:rPr"), qn("a:defRPr"), qn("a:endParaRPr")):
        kali(n, "sz", "spc")
    for n in el.iter(qn("a:pPr")):
        kali(n, "marL", "marR", "indent")
    for n in el.iter(qn("a:spcPts"), qn("a:buSzPts")):
        kali(n, "val")
    for n in el.iter(qn("a:ln"), qn("a:lnL"), qn("a:lnR"), qn("a:lnT"), qn("a:lnB")):
        kali(n, "w")
    for n in el.iter(qn("a:gridCol")):
        kali(n, "w")
    for n in el.iter(qn("a:tr")):
        kali(n, "h")
    # jarak tepi teks: nilai bawaan PowerPoint ditulis eksplisit supaya ikut diperbesar
    for tag, bawaan in (("a:bodyPr", ("lIns", "rIns", "tIns", "bIns")),
                        ("a:tcPr", ("marL", "marR", "marT", "marB"))):
        for n in el.iter(qn(tag)):
            for a, v in zip(bawaan, (91440, 91440, 45720, 45720)):
                if n.get(a) is None:
                    n.set(a, str(v))
            kali(n, *bawaan)


def gabung(isi, keluaran, lewati=1, sampul=None):
    base, src = Presentation(RUJUKAN), Presentation(isi)
    ids = base.slides._sldIdLst
    for el in list(ids)[PEMBUKA:]:
        base.part.drop_rel(el.get(qn("r:id")))
        ids.remove(el)
    f = base.slide_width / src.slide_width
    blank = next(l for l in base.slide_layouts if l.name == "Blank")
    for slide in list(src.slides)[lewati:]:
        s = base.slides.add_slide(blank)
        for ph in list(s.placeholders):
            ph._element.getparent().remove(ph._element)
        for shape in slide.shapes:
            el = copy.deepcopy(shape._element)
            for blip in el.iter(qn("a:blip")):
                blob = shape.part.related_part(blip.get(qn("r:embed"))).blob
                _, rid = s.part.get_or_add_image_part(io.BytesIO(blob))
                blip.set(qn("r:embed"), rid)
            perbesar(el, f)
            s.shapes._spTree.insert_element_before(el, "p:extLst")
    if sampul:
        for lama, baru in sampul.items():
            kena = 0
            for t in base.slides[0]._element.iter(qn("a:t")):
                if t.text and lama in t.text:
                    t.text, kena = t.text.replace(lama, baru), kena + 1
            if not kena:
                raise SystemExit(f"teks sampul tidak ditemukan: {lama}")
    base.save(keluaran)
    return len(base.slides)


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("isi")
    ap.add_argument("keluaran")
    ap.add_argument("--lewati", type=int, default=1)
    ap.add_argument("--sampul")
    a = ap.parse_args()
    peta = json.load(open(a.sampul, encoding="utf8")) if a.sampul else None
    print("slide:", gabung(a.isi, a.keluaran, a.lewati, peta))
