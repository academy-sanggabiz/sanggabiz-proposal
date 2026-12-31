"""Isi Annex 1 dari formulir asli. Teks [ISI TIM: ...] diberi stabilo kuning."""
import copy, re, docx
from docx.enum.text import WD_COLOR_INDEX
from docx.shared import Pt
SRC='sumber/Annex 1 - Application Form (asli).docx'
OUT='lamaran/v2 Annex 1 - Application Form - PT Sangga Pelatihan Anda (draf).docx'
d=docx.Document(SRC); T=d.tables

def put(cell,text,limit=None):
    clean=re.sub(r'\[ISI TIM:[^\]]*\]','',text)
    n=len(clean.split())
    if limit: 
        print(f'{n:4}/{limit}', text[:50].replace('\n',' ')); assert n<=limit
    for p in cell.paragraphs[1:]: p._p.getparent().remove(p._p)
    p=cell.paragraphs[0]
    for r in list(p.runs): r._r.getparent().remove(r._r)
    for i,par in enumerate(text.strip().split('\n')):
        if i: p=cell.add_paragraph(style=p.style)
        p.paragraph_format.space_after=Pt(4)
        for seg in re.split(r'(\[ISI TIM:[^\]]*\])',par):
            if not seg: continue
            r=p.add_run(seg); r.font.size=Pt(10); r.font.name='Arial'; r.bold=False
            if seg.startswith('[ISI TIM'): r.font.highlight_color=WD_COLOR_INDEX.YELLOW
def f(t,r,text,limit=None): put(T[t].rows[r].cells[1],text,limit)

# 1. Data lembaga
f(0,1,'PT Sangga Pelatihan Anda (operating as Sanggabiz)')
f(0,2,'Limited liability company (Perseroan Terbatas) providing training and workforce development')
f(0,3,'AHU-0008385.AH.01.01.TAHUN 2025, dated 6 February 2025\nBusiness registration number (NIB): 0702250137555')
f(0,4,'Jalan Bambu Gading 111, Sendari, Tirtoadi, Mlati, Sleman, D.I. Yogyakarta 55287\nTelephone: 0877-7413-4288\nWebsite: www.sanggabiz.com\nInstagram: @sanggabiz')
f(0,5,'Dwi Andi Rohmatika, Director\n[ISI TIM: nomor telepon dan surel direktur]')
f(0,6,'Muhammad Muchson Attoyib, Project Coordinator [ISI TIM: setujui nama ini]\n[ISI TIM: surel dan nomor telepon]')
f(0,7,'Youth Connect: D.I. Yogyakarta (Sleman, Kota Yogyakarta and Bantul).\nTarget community: young people aged 18-35 who face barriers to learning and work, prioritising young people with disabilities, young women and those from low-income households.')
f(0,8,'Youth Connect: Skills for Future')
f(0,9,'Start: 14 January 2027, or the authorised start date in the grant agreement\nEnd: 31 December 2027, including Community of Practice and final reporting')
f(0,10,'Local partner: none confirmed at the time of application. We plan to agree cooperation with an organisation of persons with disabilities in Yogyakarta before recruitment opens.\nPrevious British Council collaboration: none [ISI TIM: pastikan belum pernah]')
# 2. Kelayakan
f(1,1,'Yes. Deed, ministerial approval, NIB and bank account front page are attached.')
f(1,2,'Yes. Youth Connect: Yogyakarta. Our registered office is in Sleman.')
f(1,3,'Yes. See section 3.')
f(1,4,'Yes. The company was established in January 2025. We attach statements for 2025 and 2026. [ISI TIM: ubah jawaban ini bila laporan 2025 dan 2026 PT Sangga Pelatihan Anda belum ada]')
f(1,5,'Yes')
# 3. Kapasitas
f(2,1,'''PT Sangga Pelatihan Anda, known as Sanggabiz, is a training and workforce development company based in Sleman, Yogyakarta. Our aim is to help people gain practical skills and reach work or run a business, including people whom mainstream training often leaves out.
The company was legally established in 2025. It is led by the Director, Dwi Andi Rohmatika, and overseen by two commissioners. The Sanggabiz training and finance teams work from our Sleman office.
Our expertise covers training design, facilitation of soft skills and work readiness, digital skills, participant management, employer engagement, and monitoring and reporting. We work with a network of practitioners and trainers and select them for each assignment.
Since 2025 we have delivered two youth employment projects for Yayasan Plan International Indonesia. Together they reached more than 530 young people, including 34 with disabilities. Participants came mainly from East Java, Yogyakarta, Central Java and Jakarta. We have also managed scholarship selection and development classes for Amartha.
In Yogyakarta, 72 young people from the province joined our Futuremakers training, and we held a two-day job fair with Universitas Ahmad Dahlan in May 2026 that involved 28 companies.
For this project we will recruit through our Futuremakers alumni in Yogyakarta, campus disability services and village youth groups (karang taruna). We do not yet have a confirmed local partner. We plan to agree cooperation with an organisation of persons with disabilities before recruitment opens.''',250)
f(2,2,'''1. Futuremakers Youth Employment Programme (Yayasan Plan International Indonesia, November 2025 to September 2026)
Objective: prepare young people for work and connect them with employers. We trained 468 participants in four batches, mostly online, in social media marketing, sales and work readiness. Of these, 59.8% were women, 30 had disabilities and 72 lived in Yogyakarta. The average age was 25.
Outcomes: 250 participants completed the programme, meeting the target. 115 found work, against a target of 200. We signed 21 partnership agreements with employers and held job fairs in Semarang and Yogyakarta with 44 companies.
Evidence: participant tracking data, assessments, attendance and the final report.
Lessons learned: only 33.3% of participants with disabilities completed training, compared with 54.8% of others. Once they completed it, their job placement rate was similar (50.0% and 45.8%). The barrier was in our training, not in their potential. Interpreters, text-based materials and individual support must be ready from the first session. We designed this proposal around that lesson.
2. TechPath Bojonegoro (Yayasan Plan International Indonesia, December 2025 to February 2026)
Objective: build digital and work-readiness skills for young people in Bojonegoro. From 306 applicants, 69 joined face-to-face classes at the local vocational training centre. Of these, 47 were women and four were Deaf or hard of hearing.
Activities: 15 meetings covering digital marketing, content creation, communication and job readiness, with practical tasks and a group project for small businesses. A sign language interpreter was part of the team.
Outcomes: average attendance was 78.7%. The average soft-skills score rose from 65.0 to 72.7. Forty-three survey respondents rated the programme 4.47 out of 5.
Lessons learned: assignment completion fell from 57 participants on the first task to 33 on the last. Short tasks finished during the session, and early follow-up when someone misses a day, keep more people engaged. Fewer participants also took the post-test than the pre-test, so we will report matched results only.''',400)
f(2,3,'''Our main experience is with the two Plan Indonesia projects above. They reached 34 young people with disabilities, mainly Deaf or hard-of-hearing participants and participants with physical disabilities. Women made up 60% of Futuremakers and 68% of TechPath participants.
Experience in Yogyakarta
PT Sangga Bisnis Anda, a separate legal entity that also operates as Sanggabiz, organised the Inclusive Business Accelerator with Jogja Startup Forum in October and November 2026. It was open to people with and without disabilities. Nine of the 30 selected participants had disabilities, and 16 of the 30 lived in Yogyakarta. After seven online sessions, 21 participants pitched at a hybrid event in Yogyakarta, including six of the nine with disabilities. A sign language interpreter was engaged for two sessions.
Methods and removing barriers
- Practice: TechPath participants learned through demonstrations, practice on their own phones and group work on a real small-business problem.
- Communication: a sign language interpreter joined the TechPath team, and all four Deaf and hard-of-hearing participants learned in the same class.
- Schedule: participants who missed the morning class could join the afternoon class.
- Pace: in the last Futuremakers batch we moved to self-paced learning, two live sessions and a final project. Completion reached 86.3%.
What we will do differently
Interpreters, text-based materials and individual support will be ready from the first session. We will ask each person privately about access needs, without asking for medical proof, and check the adjustments after day one.
People with disabilities will be paid to join our team in selecting participants and checking venues. We strongly encourage facilitators with disabilities to lead sessions. Each cohort will have at least eight participants with disabilities, so that nobody is the only one in the room.''',300)
f(2,4,'''Four people will manage the project part time. Their total cost is 18.8% of the grant.
- Project Coordinator, Muhammad Muchson Attoyib (40 days): workplan, outreach, facilitators, quality and contact with the British Council. Previously coordinated education programmes at Alterra Academy, including with UN Women and UNHCR. [ISI TIM: setujui]
- Safeguarding focal point (12 days): risk assessment, briefing, reporting channel and escalation. This person is separate from the coordinator, so that concerns about project management can be raised safely. [ISI TIM: nama]
- MEL and reporting officer, Lu'lu' Al Adhliyani (20 days): participant codes, pre and post data, feedback, cohort reports, and 30-day and 90-day follow-up. [ISI TIM: setujui]
- Finance and administration officer (25 days): payments, receipts and financial reports. [ISI TIM: nama]
Quality assurance: the coordinator observes both cohorts using the British Council quality standard, holds a short debrief with facilitators each afternoon, and records changes for the next day.
Financial management: grant spending will be recorded under a separate project code. The coordinator requests a payment, the finance officer checks the evidence, and the Director approves it. Receipts are filed by budget line.
MEL: we will use British Council tools. Names and participant codes will be kept in separate files with limited access.
Operations: the team works from our Sleman office, within reach of the training locations. All delivery staff will complete the mandatory British Council training before meeting participants. CVs are attached.''',300)
# Profil CBF: gandakan baris 6-11 untuk calon kedua
rows=[copy.deepcopy(T[2].rows[i]._tr) for i in range(6,12)]
anchor=T[2].rows[11]._tr
for tr in rows: anchor.addnext(tr); anchor=tr
SAFE='''I begin by agreeing group rules with participants and explaining how to raise a concern. Anyone may pass on an activity or take a break. I do not ask participants to disclose a disability or a personal experience.
I ask each person how they prefer to communicate and speak to them directly, not to their interpreter or support person. Before each session I share the plan and key terms with the interpreters.
If someone raises a concern, I listen, avoid promising secrecy, make sure they are safe, and report to the safeguarding focal point the same day. I do not investigate it myself. If specialist help is needed, the focal point arranges it.
[ISI TIM: fasilitator membaca, mengubah sesuai caranya sendiri, dan menyetujui]'''
LEARN='''Attendance shows who came, not what they learned. I would check learning in four ways:
- the British Council pre and post measures, matched by participant code
- short practical tasks during the day, such as planning a budget or solving a team problem
- a daily reflection that participants can give by speaking, signing, writing or drawing
- each participant's own next step, checked again after 30 and 90 days.
I would note what a person can do now that they could not do on day one, and which adjustments helped. If several people struggle with the same task, I change the activity the next day.
[ISI TIM: fasilitator membaca, mengubah sesuai caranya sendiri, dan menyetujui]'''
for n,b in ((1,6),(2,12)):
    f(2,b,f'CBF {n}\n[ISI TIM: nama lengkap]\nStream and role: Youth Connect, community-based facilitator\n[ISI TIM: lembaga asal, bahasa daerah atau bahasa isyarat, domisili di DIY, komunitas yang diikuti]\nConsent to share CV: [ISI TIM: Yes, setelah fasilitator menandatangani persetujuan]')
    f(2,b+1,'[ISI TIM: salin jawaban A dari templat profil fasilitator. Paling banyak 200 kata, bahasa Inggris]')
    f(2,b+2,'[ISI TIM: salin jawaban B dari templat profil fasilitator. Paling banyak 200 kata, bahasa Inggris]')
    f(2,b+3,SAFE,150)
    f(2,b+4,'[ISI TIM: Yes atau No] ToF in Jakarta, 16-20 January 2027, plus travel days\n[ISI TIM: Yes atau No] Mandatory online modules, facilitation practice and readiness assessment\n[ISI TIM: Yes atau No] Cohort 1, 1-4 February 2027, and cohort 2, 22-25 March 2027\n[ISI TIM: Yes atau No] Reporting, mentoring and Community of Practice, April-December 2027\nReasonable adjustments requested: [ISI TIM: isi bila ada, atau None]')
    f(2,b+5,LEARN,150)
NA='Not applicable. We are applying for Youth Connect only.'
f(2,19,NA); f(2,20,NA)
# 4. Pendekatan
f(3,2,'''Needs: an estimated 70,560 people in D.I. Yogyakarta were unemployed in May 2026 (Bank Indonesia, August 2026). Nationally, about 45% of working-age people with disabilities are in work, mostly informal (Kompas, citing BPS 2023). Our own data show that young people with disabilities can find work at the same rate as others once they complete training, but fewer of them complete it. The need is accessible learning, confidence and connections.
Eligibility: aged 18-35, living in D.I. Yogyakarta, available for all four days, and facing at least one barrier linked to disability, gender, income or limited access to learning. No diploma, medical letter or digital device is required.
Targets: 30 unique participants in two cohorts of 15. Each cohort will include at least eight young people with disabilities and at least eight young women. These groups may overlap.
Outreach: we will recruit through our Futuremakers alumni in Yogyakarta, campus disability services and village youth groups (karang taruna). Before recruitment opens, we plan to agree cooperation with an organisation of persons with disabilities. Invitations will be available as text, captioned video with sign language, and audio. People can apply by form, voice note or telephone, with help if they want it.
Selection: the Sanggabiz team and paid panel members with disabilities will use published criteria. We will score barriers faced and readiness to attend, not educational achievement. We will keep up to five people per cohort on a waiting list and tell every applicant the result.
Access needs: after selection, we will hold a private conversation with each participant about communication, mobility, sensory, digital and support needs. Information will be shared only with people who must act on it.
Retention: we will cover local transport, accessible transport where needed, meals and support persons. A named contact will message participants the day before each session. If someone is absent, we will call the same day and offer a catch-up. We will not penalise anyone who leaves.''',350)
f(3,5,'''Preparation
- 14-15 January: sign agreement, confirm workplan, complete online modules, and meet organisations of persons with disabilities to seek cooperation.
- 16-20 January: both facilitators attend ToF in Jakarta. The coordinator opens recruitment through alumni, campus disability services and village youth groups.
- 21-29 January: Master Facilitator reviews the cascade plans. We select participants, hold access conversations, check the venue with paid reviewers with disabilities, test devices, brief interpreters and support persons, and complete the safeguarding risk assessment.
Cohort 1: 1-4 February 2027, Sleman or Kota Yogyakarta, 15 participants
Cohort 2: 22-25 March 2027, Bantul or Kota Yogyakarta, 15 participants
The dates avoid Ramadan and Eid. The gap gives us time to act on lessons from cohort 1.
Four-day journey, 09.00-15.30 with flexible breaks
- Ground: agree group rules, collect baseline data, and explore strengths, resilience and adaptability.
- Grow: practise communication, collaboration, digital and financial literacy, and critical thinking through group tasks based on daily life and work in Yogyakarta.
- Connect: meet employers, learning providers and alumni, write a personal action plan, and complete the post-training measure.
We will keep the approved core content and outcomes. Facilitators will adapt methods, pace and examples only, following the toolkit and Disability Inclusion Appendix. The daily split will follow the toolkit.
Roles
- Two CBFs (section 3B): co-lead every session, adapt activities and record reflections.
- Master Facilitator: mentors and observes, as allocated by the British Council.
- Two sign language interpreters: take turns during each session. If no participant needs them, we will ask the British Council to approve moving this budget to other adjustments.
- Two support persons: assist only when a participant asks.
- Paid reviewers with disabilities: participant selection and venue access check.
- Project Coordinator: logistics, quality and daily debrief.
- Safeguarding focal point: present or on call every day, and manages the reporting channel.
- MEL officer: data, feedback and reports.
After each cohort
- Within five working days: submit the cohort report, attendance and matched pre and post data.
- Within seven days: record the next step each participant has chosen.
- At 30 and 90 days: follow up with participants who consent. Cohort 1 is due in early March and early May, and cohort 2 in late April and late June.
Community of Practice, April-December 2027
Two face-to-face meetings (May and October) and two online meetings (July and November), all with interpretation.
Results we will track
- 30 participants recruited, with at least 16 with disabilities and at least 16 women.
- At least 26 participants complete all four days.
- At least 26 participants leave with a realistic next step.
- At least 21 participants reached at the 90-day follow-up.
These are our planning targets. We do not promise employment or business results.''',500)
NA3=NA
for r in (8,9,10): f(3,r,NA3)
# 5. Keberlanjutan
f(4,1,'''What will continue after the grant
1. Trained facilitators in Yogyakarta. Both CBFs live in the province. We will invite them to facilitate our later training and to mentor two alumni as co-facilitators during the Community of Practice, with British Council agreement.
2. The learning approach in our regular work. With permission under the grant agreement, we will use the Ground, Grow, Connect approach in the soft-skills part of our future youth training. We will present the results and access costs to our existing clients so that these costs enter new project budgets.
3. Continued connections. Participants who agree will join our alumni network and receive vacancies, training information and invitations to job fairs. Futuremakers gave us 21 employer partnerships. We will ask those with openings in Yogyakarta to join the Connect day.
4. Shared local use. We will offer the access checklist, outreach materials and lessons that we are allowed to share to campus disability services, village youth groups and organisations of persons with disabilities in Yogyakarta.
How our organisation will become stronger
- Access: we will turn the checks used in both cohorts into a standard checklist for every Sanggabiz training, covering venue, communication, materials and support. It will be ready by June 2027.
- Safeguarding: we will appoint a focal point, sign a code of conduct with all project staff and adapt the reporting channel for our other programmes.
- Data: we will adopt matched participant codes and 30-day and 90-day follow-up. This corrects a gap in TechPath, where fewer people took the post-test than the pre-test.
- People: at least four members of our wider training team will join a half-day learning session led by the CBFs by June 2027.
Community of Practice, April-December 2027
- May: share progress on personal action plans and solve problems together.
- July, online: digital safety and finding opportunities.
- October: meet employers and learning providers.
- November, online: alumni plan the 2028 group and choose who will run it.
Participants will choose the detailed topics.
How we will know it works
By December 2027 we expect both CBFs to remain active, the access checklist to be used in at least one other Sanggabiz training, at least 15 alumni to be active in the Community of Practice, and one alumni-led meeting to be planned for 2028. The Director will review progress in June and December.
Continuing costs will be low, because meetings can use our Sleman office or online space after an access check. If we find no funding for a new cohort, the alumni network and the use of the checklist will still continue.''')
f(5,1,'Youth Connect: Skills For Future\nIDR 138,300,000\n\nEmpowerment: English Capacity Development\nIDR 0 (not applied for)\n\nTOTAL IDR 138,300,000')
f(5,2,'Co-funder: none\nTotal co-funding: IDR 0\nIn-kind support: none claimed')
# 7. Risiko
R=[('Fewer than eight participants with disabilities in a cohort','High','High','Direct outreach through alumni, campus disability services and village youth groups. Recruitment opens during ToF. Several ways to apply and a waiting list. We review numbers seven days before each cohort.','Project Coordinator'),
('No cooperation agreed with an organisation of persons with disabilities before recruitment','Medium','High','We approach more than one organisation. Recruitment does not wait for an agreement. Paid panel members and reviewers with disabilities take part in selection and venue checks in any case.','Project Coordinator'),
 ('Short time between ToF and cohort 1','Medium','High','Venue, interpreters and candidates are identified before ToF. If readiness is not confirmed by 27 January, we ask the British Council to agree new dates.','Project Coordinator'),
('Participants leave before day four','Medium','Medium','Transport, meals, flexible breaks, same-day calls and catch-up sessions. Access adjustments are checked after day one.','CBFs'),
('A facilitator is unavailable or not assessed as ready','Low','High','We identify a reserve candidate. A replacement delivers only after British Council approval and equivalent training.','Project Coordinator'),
('Harassment, exploitation, abuse or other safeguarding concern','Low','High','Safe recruitment, code of conduct, briefing, accessible reporting channel and same-day escalation under British Council procedures.','Safeguarding focal point'),
('Venue or communication is not accessible in practice','Medium','High','Paid reviewers with disabilities check the venue before booking. Interpreters are booked early and receive materials in advance. Equipment is tested the day before.','Project Coordinator'),
('Learning quality differs between cohorts','Low','Medium','Approved toolkit, Master Facilitator feedback, daily debrief and an improvement note after cohort 1.','CBFs'),
('Personal or disability data is disclosed','Low','High','Collect only necessary data. Store names and codes separately, limit access, and delete data under the agreement.','MEL officer'),
('Unsupported spending or late payment','Medium','Medium','Two-step approval, monthly budget check and receipts by budget line. We plan cash needs with the Director before each cohort.','Finance officer'),
('Delay caused by illness, weather, eruption or public events','Low','Medium','Backup venue and dates, emergency contacts and an accessible evacuation plan.','Project Coordinator')]
t=T[6]; tmpl=copy.deepcopy(t.rows[1]._tr)
while len(t.rows)<len(R)+1: t._tbl.append(copy.deepcopy(tmpl))
for i,row in enumerate(R,1):
    for c,x in zip(t.rows[i].cells,row): put(c,x)
f(7,1,'''Before recruitment, we will agree a short communication plan with the British Council. We will submit every public material, logo use and media invitation for approval before release.
Who we will speak to, and how
- Organisations of persons with disabilities: none is confirmed yet. We plan to meet them before recruitment, and will invite them to a review after cohort 1 and a learning meeting in October.
- Local government: a letter and short briefing to the manpower and social affairs offices in the areas where we work, followed by a summary after each cohort.
- Recruitment channels: ready-to-share invitations through Futuremakers alumni, campus disability services and village youth groups.
- Employers and learning providers: direct invitations to the Connect day, with a short guide on respectful communication and reasonable adjustments.
- Public: posts on Sanggabiz channels and one final learning summary.
Accessibility
Videos will have captions and sign language. Images will have alternative text. Documents will use plain Indonesian, readable type and good contrast, and will work with screen readers. We will share important information in more than one form.
Consent
Participants will choose separately whether to agree to photographs, video, stories, group chats and follow-up contact. Consent will be explained in the participant's preferred format. Saying no will not affect access to training. People may withdraw consent, and we will stop future use and remove material from our own channels. We will not publish names, disability information or locations that identify a participant without permission.
Language and images
We will show participants as learners and contributors, in their own words. We will not use images or stories that invite pity.
Learning summary
In December we will share anonymised results, adjustments that helped, problems and costs with the groups above, subject to British Council approval.''',300)
f(8,1,'''Tax: all amounts include applicable taxes. Income tax on fees will be withheld from the gross amount and is not an extra cost. [ISI TIM: konfirmasi status PKP. Bila PKP, tanyakan perlakuan PPN atas hibah ke bagian pajak]
Value for money: the budget has no management fee or general overhead. Project staff cost is 18.8% of the request, below the 20% limit. Sign language interpretation, support persons, accessible transport, accessible formats and venue checks are separate budget lines, because our earlier work showed that they decide whether people can finish training.
Cash flow: cohort 2 ends on 25 March because Eid falls earlier in the month. We will submit its report by 31 March. We understand that the final instalment may therefore be paid after March, and we will plan our cash for this.
Company history: PT Sangga Pelatihan Anda was established in January 2025, so it has no accounts for earlier years. Futuremakers and TechPath were contracted in the name of this company. The Inclusive Business Accelerator was organised by PT Sangga Bisnis Anda, a separate legal entity that is not part of this application. The project agreements with Plan Indonesia can be provided for due diligence.''',300)
for r in range(1,8): f(9,r,'Y')
f(9,4,'Y [ISI TIM: lampirkan]');f(9,5,'Y [ISI TIM: lampirkan laporan 2025 dan 2026]');f(9,6,'Y [ISI TIM: lengkapi CV tim]');f(9,7,'Y [ISI TIM: lampirkan dua CV]');f(9,8,'N, not applicable')
put(T[10].rows[0].cells[2],'[ISI TIM: X setelah direktur membaca]')
f(11,0,'Dwi Andi Rohmatika');f(11,1,'Director');f(11,2,'PT Sangga Pelatihan Anda');f(11,3,'[ISI TIM: tanggal]');f(11,4,'[ISI TIM: tanda tangan direktur]');f(11,5,'[ISI TIM: Yes setelah direktur membaca]')
d.save(OUT)
