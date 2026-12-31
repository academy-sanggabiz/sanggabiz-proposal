"""Templat CV dan profil fasilitator, CV tim inti, surat dukungan."""
import docx,re
from docx.shared import Pt,Cm,RGBColor
from docx.enum.text import WD_COLOR_INDEX,WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ROW_HEIGHT_RULE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
NAVY=RGBColor(0x1F,0x2A,0x44)
def new():
    d=docx.Document(); s=d.sections[0]; s.page_width=Cm(21); s.page_height=Cm(29.7)
    s.left_margin=s.right_margin=Cm(2); s.top_margin=s.bottom_margin=Cm(1.8)
    st=d.styles['Normal']; st.font.name='Arial'; st.font.size=Pt(10); st.paragraph_format.space_after=Pt(4)
    for h,z in (('Heading 1',18),('Heading 2',12)):
        x=d.styles[h]; x.font.name='Arial'; x.font.size=Pt(z); x.font.bold=True; x.font.color.rgb=NAVY
        rf=x.element.rPr.rFonts
        for a in list(rf.attrib): del rf.attrib[a]
        rf.set(qn('w:ascii'),'Arial'); rf.set(qn('w:hAnsi'),'Arial')
        x.paragraph_format.space_before=Pt(10); x.paragraph_format.space_after=Pt(4)
    return d
def w(p,t,b=False,size=None,i=False):
    for g in re.split(r'(\[ISI TIM:[^\]]*\])',t):
        if g:
            r=p.add_run(g); r.bold=b; r.italic=i
            if size: r.font.size=Pt(size)
            if g.startswith('[ISI TIM'): r.font.highlight_color=WD_COLOR_INDEX.YELLOW
    return p
def shade(c,hexa):
    e=OxmlElement('w:shd'); e.set(qn('w:val'),'clear'); e.set(qn('w:fill'),hexa); c._tc.get_or_add_tcPr().append(e)
def grid(d,rows,widths,head=False):
    t=d.add_table(len(rows),len(widths)); t.style='Table Grid'; t.autofit=False
    for k,z in enumerate(widths): t.columns[k].width=Cm(z)
    for i,r in enumerate(rows):
        for j,x in enumerate(r):
            c=t.cell(i,j); c.width=Cm(widths[j]); w(c.paragraphs[0],x,b=(j==0 or (head and i==0)))
            if (head and i==0) or (not head and j==0): shade(c,'EAEDF3')
    d.add_paragraph().paragraph_format.space_after=Pt(2)
    return t
def header(d,name,role,photo,lines):
    t=d.add_table(1,2); t.autofit=False
    t.columns[0].width=Cm(3.6); t.columns[1].width=Cm(13.4)
    a,b=t.rows[0].cells; a.width=Cm(3.6); b.width=Cm(13.4)
    x=a.add_table(1,1); x.style='Table Grid'; x.rows[0].height=Cm(4); x.rows[0].height_rule=WD_ROW_HEIGHT_RULE.EXACTLY
    c=x.cell(0,0); c.width=Cm(3); shade(c,'EAEDF3'); p=c.paragraphs[0]; p.alignment=WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.space_before=Pt(22); w(p,photo,size=8)
    a.paragraphs[0]._p.getparent().remove(a.paragraphs[0]._p) 
    p=b.paragraphs[0]; w(p,name,b=True,size=18); w(b.add_paragraph(),role,b=True,size=11)
    for l in lines: w(b.add_paragraph(),l)
# 1. Templat fasilitator
d=new()
w(d.add_paragraph(),'Petunjuk untuk fasilitator. Hapus kotak ini sebelum dikirim.',b=True)
grid(d,[('Isi dalam','Bahasa Inggris. Bila sulit, tulis dalam bahasa Indonesia dan tim Sanggabiz menerjemahkan.'),
('Foto','Ukuran 3 x 4 cm, setengah badan, wajah terlihat jelas, latar polos. Letakkan di kotak kiri atas halaman CV.'),
('Panjang','CV paling banyak 2 halaman. Jawaban profil mengikuti batas kata di tiap bagian.'),
('Jujur','Tulis hanya kegiatan yang benar-benar dilakukan. British Council dapat memeriksanya.'),
('Data pribadi','Jangan menulis NIK, alamat rumah lengkap, atau nama peserta. Informasi disabilitas boleh ditulis dan boleh dikosongkan.'),
('Kembalikan','Paling lambat Minggu, 3 Januari 2027, dalam Word dan PDF. Satu berkas untuk satu orang.')],[3,14])
d.add_page_break(); d.add_heading('Curriculum Vitae',1)
header(d,'[ISI TIM: nama lengkap dan gelar]','Community-Based Facilitator, Youth Connect: Skills for Future','[ISI TIM: tempel foto 3 x 4 di sini]',
['Location: [ISI TIM: kabupaten atau kota di DIY]','Phone and email: [ISI TIM: nomor telepon dan surel]','Languages: [ISI TIM: misalnya Indonesian, Javanese, BISINDO]','Organisation or community: [ISI TIM: nama lembaga dan peran]'])
d.add_heading('Profile',2); w(d.add_paragraph(),'[ISI TIM: 3 kalimat. Siapa Anda, berapa tahun memandu pelatihan, dan kelompok yang paling sering didampingi]')
d.add_heading('Facilitation experience',2)
grid(d,[('Dates','Training and place','Participants','Your role and result')]+[('[ISI TIM: bulan dan tahun]','[ISI TIM: nama kegiatan dan lokasi]','[ISI TIM: jumlah dan kelompok, misalnya 20 young women, 6 Deaf]','[ISI TIM: tugas Anda dan hasil yang bisa dibuktikan]')]*3,[3,4.6,4.4,5],True)
d.add_heading('Other work and community experience',2); w(d.add_paragraph(),'[ISI TIM: periode, jabatan, lembaga, dan tugas utama. Tulis yang terbaru lebih dulu]')
d.add_heading('Education and training',2); w(d.add_paragraph(),'[ISI TIM: pendidikan terakhir, serta pelatihan fasilitator, inklusi, atau safeguarding bila ada]')
d.add_heading('Relevant skills',2); w(d.add_paragraph(),'[ISI TIM: pilih yang benar dimiliki: employability, entrepreneurship, digital literacy, financial literacy, inclusive education, leadership]')
d.add_heading('References',2); w(d.add_paragraph(),'[ISI TIM: satu atau dua orang yang setuju dihubungi. Nama, jabatan, lembaga, dan kontak]')
d.add_page_break(); d.add_heading('Facilitator profile for Annex 1',1)
w(d.add_paragraph(),'Tim menyalin jawaban ini ke Annex 1 bagian 3.')
Q=[('A. Proven experience, maximum 200 words','Ceritakan satu atau dua pelatihan. Sebutkan tanggal, tempat, jumlah peserta, kelompok peserta, peran Anda, dan hasilnya. Sebutkan jumlah penyandang disabilitas atau perempuan muda bila ada.','In [month, year], I facilitated [training] in [place] for [number] participants, including [group]. My role was to [task]. As a result, [result].'),
('B. Facilitation and inclusion, maximum 200 words','Ceritakan satu kegiatan yang pernah Anda ubah agar semua orang bisa ikut. Jelaskan hambatannya, perubahan yang Anda buat, pilihan peserta, dan hasil belajarnya.','I usually use [method, such as role play or small-group work]. In one activity, [barrier] made it hard for [participant or group] to take part. I asked [question] and changed [activity]. The learning goal stayed the same: [goal]. Afterwards, [result].'),
('C. Safe learning, maximum 150 words','Draf jawaban sudah ada di Annex 1. Baca, lalu tulis perubahan atau contoh dari pengalaman Anda di sini.','Once, when [situation], I [action] and reported it to [person].'),
('D. Learning evidence, maximum 150 words','Draf jawaban sudah ada di Annex 1. Tulis cara yang biasa Anda pakai untuk memeriksa apakah peserta sudah bisa.','To check whether participants could [skill], I asked them to [task] and looked for [sign].')]
for h,g,e in Q:
    d.add_heading(h,2); w(d.add_paragraph(),g); w(d.add_paragraph(),'Contoh awal kalimat: '+e,i=True); w(d.add_paragraph(),'[ISI TIM: tulis jawaban di sini]')
d.add_heading('E. Availability',2)
grid(d,[('Activity','Yes or No')]+[(x,'[ISI TIM: Yes atau No]') for x in ('Training of Facilitators in Jakarta, 16-20 January 2027, plus travel days','Mandatory online modules, facilitation practice and readiness assessment','Cohort 1, 1-4 February 2027','Cohort 2, 22-25 March 2027','Reports, mentoring and Community of Practice, April-December 2027','Safeguarding check and signing of the code of conduct')],[12.5,4.5],True)
w(d.add_paragraph(),'Adjustments I need, optional: [ISI TIM: misalnya JBI, pendamping, kamar yang mudah diakses, atau kosongkan]')
d.add_heading('F. Consent and signature',2)
w(d.add_paragraph(),'I confirm that this information is true. I agree that PT Sangga Pelatihan Anda may share my CV and this profile with the British Council for this application.')
grid(d,[('Name','[ISI TIM: nama]'),('Date','[ISI TIM: tanggal]'),('Signature','[ISI TIM: tanda tangan]')],[4,13])
d.save('lamaran/Templat CV dan Profil Fasilitator (CBF).docx')
# 2. CV tim inti
d=new()
TEAM=[('Dwi Andi Rohmatika','Director and authorised signatory',['More than 13 years of experience leading operations, customer service and product development, including cross-functional teams.','Delivers training in leadership, communication and work readiness, including for beginners and vulnerable groups.'],['Director, PT Sangga Pelatihan Anda, since 2025'],'[ISI TIM: pendidikan terakhir]'),
('Muhammad Muchson Attoyib','Project Coordinator (proposed)',['Education programme manager with experience in training design, stakeholder coordination, learning management systems and evaluation.'],['AI Project Manager, Artificial Intelligence Talent Factory, Ministry of Communication and Digital Affairs, September 2025 to May 2026. Managed a talent programme for 150 participants.','Curriculum Developer, Digital Skola, April 2025 to May 2026. Developed modules and reviewed learning content.','Project Coordinator, Alterra Academy, July 2022 to December 2024. Coordinated education projects with Kampus Merdeka, Prakerja, UN Women, UNHCR, Tanoto Foundation and Bappenas.','[ISI TIM: jabatan di Sanggabiz dan tanggal mulai]'],'Master of Vocational Education, Universitas Negeri Malang, 2018 to 2020\nBachelor of Informatics Education, Universitas Negeri Malang, 2012 to 2017'),
("Lu'lu' Al Adhliyani",'MEL and Reporting Officer (proposed)',['Training coordinator with experience in programme development, event logistics and educational partnerships.'],['Academic Product Manager Trainee, Sanggabiz, current. Develops and manages training programmes.','Field Coordinator and Organising Committee, UGM Agrotechnology Innovation Centre. Coordinated events including AgriFest, with more than 3,000 participants.','MBKM Committee and Technical Team, Universitas Gadjah Mada. Supported 251 students from 61 universities.','[ISI TIM: tanggal tiap pekerjaan]'],'Bachelor of Agricultural Economics, Universitas Gadjah Mada'),
('[ISI TIM: nama petugas]','Safeguarding Focal Point',['[ISI TIM: 2 kalimat tentang pengalaman menangani keluhan, perlindungan peserta, atau SDM]'],['[ISI TIM: riwayat kerja, terbaru lebih dulu]'],'[ISI TIM: pendidikan dan pelatihan safeguarding bila ada]'),
('[ISI TIM: nama petugas]','Finance and Administration Officer',['[ISI TIM: 2 kalimat tentang pengalaman laporan keuangan proyek atau hibah]'],['[ISI TIM: riwayat kerja, terbaru lebih dulu]'],'[ISI TIM: pendidikan terakhir]')]
for i,(n,r,pr,ex,ed) in enumerate(TEAM):
    if i: d.add_page_break()
    d.add_heading('Curriculum Vitae',1)
    header(d,n,r,'[ISI TIM: tempel foto 3 x 4 di sini]',['Organisation: PT Sangga Pelatihan Anda','Phone and email: [ISI TIM: kontak kerja]'])
    d.add_heading('Profile',2)
    for x in pr: w(d.add_paragraph(),x)
    d.add_heading('Experience',2)
    for x in ex: w(d.add_paragraph(style='List Bullet'),x)
    d.add_heading('Education',2)
    for x in ed.split('\n'): w(d.add_paragraph(),x)
d.save('lamaran/CV Tim Inti (draf).docx')
# 3. Surat dukungan
d=new()
w(d.add_paragraph(),'[ISI TIM: kop surat organisasi penyandang disabilitas]')
w(d.add_paragraph(),'[ISI TIM: kota], [ISI TIM: tanggal] January 2027')
w(d.add_paragraph(),'British Council Indonesia\nSkills for Future grant team')
w(d.add_paragraph(),'Letter of support for PT Sangga Pelatihan Anda',b=True,size=12)
for x in ('We are [ISI TIM: nama organisasi], an organisation working with people with disabilities in D.I. Yogyakarta since [ISI TIM: tahun]. We support the application by PT Sangga Pelatihan Anda (Sanggabiz) for Youth Connect: Skills for Future in Yogyakarta.',
'If the grant is awarded, we are ready to:'): w(d.add_paragraph(),x)
for x in ('share accessible invitations with our members and networks','join the selection panel for two groups of 15 participants','check the accessibility of the training venues with people with disabilities','advise on sign language interpreters, support persons and other adjustments','join one review after the first group and one learning meeting in October 2027.'): w(d.add_paragraph(style='List Bullet'),x)
w(d.add_paragraph(),'We understand that at least eight of the 15 participants in each group must be young people with disabilities aged 18 to 35, and that training is free. Sanggabiz will cover agreed costs for our work. This letter does not commit us to recruit a fixed number of people.')
w(d.add_paragraph(),'Contact person: [ISI TIM: nama, jabatan, telepon, dan surel]')
w(d.add_paragraph(),'\nSincerely,\n\n\n[ISI TIM: tanda tangan dan cap]\n[ISI TIM: nama dan jabatan pimpinan]')
d.save('lamaran/cadangan/Surat Dukungan Organisasi Disabilitas (templat).docx')
