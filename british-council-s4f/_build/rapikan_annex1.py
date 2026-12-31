"""Rapikan v2 Annex 1 menjadi v3. Desain British Council dan isi jawaban tetap.
Jalankan dari british-council-s4f/ setelah isi_annex1.py. Menimpa isian manual di v3."""
import copy, re, docx
from docx.shared import Pt, Cm
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph
NAMA=' Annex 1 - Application Form - PT Sangga Pelatihan Anda (draf).docx'
d=docx.Document('lamaran/v2'+NAMA); T=d.tables
def hapus(el): el.getparent().remove(el)

# 1. Petunjuk pengisian yang tidak lagi diperlukan
BUANG=('Read the Guidance for Applicants before','It is mandatory for all applicants','Please submit a separate budget sheet','Do not include costs paid directly','Consider recruitment, retention')
n=0
for p in list(d.paragraphs):
    if p.text.startswith(BUANG): hapus(p._p); n+=1
assert n==len(BUANG),n
for t in T:
    for r in t.rows:
        c=r.cells[0]
        for p in list(c.paragraphs):
            if re.search(r'\(Maximum \d+ words\)',p.text):
                rest=re.sub(r'\s*\(Maximum \d+ words\)\s*','',p.text)
                if rest:
                    for i,x in enumerate(p.runs): x.text=rest if i==0 else ''
                else: hapus(p._p)
c=T[5].rows[1].cells[0]; mulai=False
for p in list(c.paragraphs):
    if p.text.strip().startswith('Note'): mulai=True
    if mulai or not p.text.strip(): hapus(p._p)
for t in T[:9]:
    for r in t.rows[1:]:
        for c in r.cells:
            for p in list(c.paragraphs):
                if not p.text.strip() and len(c.paragraphs)>1: hapus(p._p)

# 2. Jalur Empowerment tidak dilamar: satu baris saja
def ringkas(t,a,b):
    rows=t.rows; keep=rows[a]
    for r in list(rows)[a+1:b+1]: hapus(r._tr)
    m=keep.cells[0].merge(keep.cells[1])
    for p in m.paragraphs[1:]: hapus(p._p)
    p=m.paragraphs[0]
    for x in list(p.runs): hapus(x._r)
    x=p.add_run('Not applicable. We are applying for Youth Connect only.'); x.font.size=Pt(10); x.font.name='Arial'; x.bold=False
ringkas(T[2],19,20)
ringkas(T[3],8,10)
for i in (6,3): hapus(T[3].rows[i]._tr)

# 3. Baris kosong di antara bagian, diganti jarak yang seragam
body=d.element.body; NOMOR=set()
for p in list(d.paragraphs):
    if not p.text.strip() and not p._p.findall('.//'+qn('w:drawing')) and not p._p.findall('.//'+qn('w:sectPr')):
        prev=p._p.getprevious(); nxt=p._p.getnext()
        if prev is not None and nxt is not None and prev.tag==nxt.tag==qn('w:tbl'): continue
        hapus(p._p)
for p in d.paragraphs:
    if p.style.name=='List Paragraph' and len(p.text)<70:
        p.paragraph_format.space_before=Pt(16); p.paragraph_format.space_after=Pt(6); p.paragraph_format.keep_with_next=True
    elif p.style.name in('Normal','List Paragraph'): p.paragraph_format.space_after=Pt(6)

# 4. Lebar kolom, kepala tabel berulang
def lebar(t,w):
    t.autofit=False
    g=t._tbl.tblGrid.findall(qn('w:gridCol'))
    for x,v in zip(g,w): x.set(qn('w:w'),str(int(v*567)))
    tw=t._tbl.tblPr.find(qn('w:tblW'))
    if tw is not None: tw.set(qn('w:w'),str(int(sum(w)*567))); tw.set(qn('w:type'),'dxa')
    for r in t.rows:
        i=0
        for tc in r._tr.tc_lst:
            k=tc.grid_span; tc.width=Cm(sum(w[i:i+k])); i+=k
def ulang(t):
    pr=t.rows[0]._tr.get_or_add_trPr(); h=OxmlElement('w:tblHeader'); pr.append(h)
for i in (0,2,3,4,5,7,8,11): lebar(T[i],(5.2,13.0))
lebar(T[1],(9.2,9.0)); lebar(T[6],(3.9,2.4,2.1,7.1,2.7)); lebar(T[9],(12,6.2))
for i in (0,1,2,3,4,6,7,8,9): ulang(T[i])
for t in T:
    for r in t.rows:
        if len(''.join(c.text for c in r.cells))<900:
            r._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))
# judul bagian di dalam tabel tidak tertinggal di bawah halaman
for t in (T[2],T[3]):
    for r in t.rows:
        if len(r._tr.tc_lst)==1:
            for p in r.cells[0].paragraphs: p.paragraph_format.keep_with_next=True

# 5. Jawaban: butir, subjudul tebal, dan kata kunci tebal
def format_jawaban(p):
    s=p.text; pf=p.paragraph_format
    if not s.strip(): return
    pf.space_after=Pt(4); pf.space_before=Pt(0); r0=p.runs[0]
    if s.startswith('- '):
        r0.text='•\t'+r0.text[2:]; pf.left_indent=Cm(.5); pf.first_line_indent=Cm(-.5); pf.tab_stops.add_tab_stop(Cm(.5)); pf.space_after=Pt(2)
        m=re.match(r'•\t[A-Z0-9][^:.\[]{2,70}:(?= )',r0.text)
        if m: split(r0,m.end())
    elif re.match(r'\d\. ',s):
        m=re.match(r'\d\. [^.(]+[.]?',r0.text); split(r0,m.end()); pf.space_before=Pt(4)
    elif len(s)<90 and not re.search(r'[.:\]?]$',s) and not re.match(r'(IDR|TOTAL|Yes|No|Y$|N,)',s) and s not in LEWAT and '[ISI TIM' not in s:
        for x in p.runs: x.bold=True
        pf.space_before=Pt(6); pf.keep_with_next=True
    else:
        m=re.match(r'[A-Z][^:.,\[]{2,45}:(?= )',r0.text)
        if m: split(r0,m.end())
def split(r,k):
    a,b=r.text[:k],r.text[k:]
    new=copy.deepcopy(r._r); r._r.addnext(new); r.text=a; r.bold=True
    docx.text.run.Run(new,r._parent).text=b
LEWAT={'Limited liability company (Perseroan Terbatas) providing training and workforce development','PT Sangga Pelatihan Anda (operating as Sanggabiz)','Dwi Andi Rohmatika, Director'}
for i in (2,3,4,7,8):
    for r in T[i].rows[1:]:
        if len(r._tr.tc_lst)==2:
            for p in r.cells[1].paragraphs: format_jawaban(p)
for r in T[0].rows[1:]:
    for p in r.cells[1].paragraphs: p.paragraph_format.space_after=Pt(2)
# pertanyaan: satu ukuran, rata kiri
for i in (0,1,2,3,4,5,7,8,9,11):
    for r in T[i].rows[(0 if i==11 else 1):]:
        if len(r._tr.tc_lst)==2:
            for p in r.cells[0].paragraphs:
                p.paragraph_format.left_indent=Cm(0); p.paragraph_format.first_line_indent=Cm(0); p.paragraph_format.space_after=Pt(4)
                for x in p.runs: x.font.size=Pt(10)
for c in T[6].rows[0].cells:
    for p in c.paragraphs:
        for x in p.runs: x.font.size=Pt(10)
for t in T[:10]:
    for c in t.rows[0].cells:
        for p in c.paragraphs: p.paragraph_format.keep_with_next=True
d.sections[0].top_margin=Cm(3.6)
d.save('lamaran/v3'+NAMA)
