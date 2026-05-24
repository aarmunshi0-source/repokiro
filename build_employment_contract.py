"""Build the Branch Coordinator employment contract for Language Academy Bangladesh."""
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BLACK = RGBColor(0x00, 0x00, 0x00)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GREY = RGBColor(0x55, 0x55, 0x55)
BRAND = RGBColor(0x0B, 0x3D, 0x91)  # deep AU-style blue


def set_cell_bg(cell, color_hex):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color_hex)
    tc_pr.append(shd)


def set_cell_borders(cell, color="000000", size="6"):
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_borders = OxmlElement("w:tcBorders")
    for edge in ("top", "left", "bottom", "right"):
        b = OxmlElement(f"w:{edge}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), size)
        b.set(qn("w:color"), color)
        tc_borders.append(b)
    tc_pr.append(tc_borders)


def add_run(paragraph, text, *, bold=False, italic=False, size=11, color=BLACK,
            font="Calibri", letter_spacing=None, caps=False, underline=False):
    run = paragraph.add_run(text)
    run.font.name = font
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.underline = underline
    run.font.color.rgb = color
    if caps:
        run.font.all_caps = True
    if letter_spacing is not None:
        rpr = run._element.get_or_add_rPr()
        spc = OxmlElement("w:spacing")
        spc.set(qn("w:val"), str(letter_spacing))
        rpr.append(spc)
    return run


def add_bottom_border(paragraph, size="12", color="000000"):
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), size)
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), color)
    p_bdr.append(bottom)
    p_pr.append(p_bdr)


def section_heading(doc, number, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    add_run(p, f"{number}. ", bold=True, size=11.5, color=BRAND)
    add_run(p, text.upper(), bold=True, size=11.5, color=BRAND, letter_spacing=20)
    add_bottom_border(p, size="6", color="0B3D91")
    return p


def add_para(doc, text, *, bold=False, justify=True, size=11, space_after=4):
    p = doc.add_paragraph()
    if justify:
        p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_after = Pt(space_after)
    add_run(p, text, bold=bold, size=size)
    return p


def add_bullet(doc, text, *, size=11):
    p = doc.add_paragraph(style="List Number")
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    add_run(p, text, size=size)
    return p


def add_letter_bullet(doc, text, *, size=11):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    add_run(p, text, size=size)
    return p


# ---------------------------------------------------------------------------
doc = Document()

for section in doc.sections:
    section.top_margin = Cm(1.8)
    section.bottom_margin = Cm(1.8)
    section.left_margin = Cm(2.0)
    section.right_margin = Cm(2.0)

style = doc.styles["Normal"]
style.font.name = "Calibri"
style.font.size = Pt(11)
style.paragraph_format.space_after = Pt(4)

# =========================================================================
# HEADER / LETTERHEAD
# =========================================================================
header_tbl = doc.add_table(rows=1, cols=1)
hcell = header_tbl.rows[0].cells[0]
set_cell_bg(hcell, "0B3D91")
set_cell_borders(hcell, color="0B3D91", size="0")

p = hcell.paragraphs[0]
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_run(p, "LANGUAGE ACADEMY BANGLADESH",
        bold=True, size=18, color=WHITE, letter_spacing=80)

p = hcell.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_run(p, "AU-Branded PTE & IELTS Centre",
        italic=True, size=10.5, color=WHITE, letter_spacing=40)

p = hcell.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_run(p,
        "SEL Sufi Square, Unit 1104, Level 11, Dhanmondi R/A, Dhaka 1209",
        size=9.5, color=WHITE)

p = hcell.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_run(p,
        "Tel: 01820-006677  |  Email: info@languageacademy.com.bd  |  Web: languageacademy.com.bd",
        size=9, color=WHITE)

# Spacer + document title
doc.add_paragraph()
title = doc.add_paragraph()
title.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_run(title, "EMPLOYMENT CONTRACT", bold=True, size=16, letter_spacing=120)
sub = doc.add_paragraph()
sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_run(sub, "Position: Branch Coordinator",
        italic=True, size=11.5, color=GREY, letter_spacing=40)
add_bottom_border(sub, size="6")

# =========================================================================
# REFERENCE / DATE BAND
# =========================================================================
ref_tbl = doc.add_table(rows=1, cols=2)
ref_tbl.autofit = True
lc, rc = ref_tbl.rows[0].cells

p = lc.paragraphs[0]
add_run(p, "Reference No: ", bold=True, size=10)
add_run(p, "LAB/HR/BC/_______", size=10)
set_cell_borders(lc, color="FFFFFF", size="0")

p = rc.paragraphs[0]
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
add_run(p, "Date: ", bold=True, size=10)
add_run(p, "____ / ____ / 20____", size=10)
set_cell_borders(rc, color="FFFFFF", size="0")

# =========================================================================
# PARTIES
# =========================================================================
section_heading(doc, "1", "Parties to the Contract")

add_para(doc,
         "This Employment Contract (\u201cAgreement\u201d) is made and entered into on "
         "the date stated above, by and between:")

p = doc.add_paragraph()
p.paragraph_format.left_indent = Cm(0.6)
p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
add_run(p, "THE EMPLOYER: ", bold=True, size=11)
add_run(p,
        "Language Academy Bangladesh, an AU-branded PTE & IELTS centre, having "
        "its registered office at SEL Sufi Square, Unit 1104, Level 11, "
        "Dhanmondi R/A, Dhaka 1209 (hereinafter referred to as \u201cthe Academy\u201d "
        "or \u201cthe Employer\u201d, which expression shall, unless repugnant to the "
        "context, include its successors and assigns);",
        size=11)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_run(p, "AND", bold=True, size=11)

p = doc.add_paragraph()
p.paragraph_format.left_indent = Cm(0.6)
p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
add_run(p, "THE EMPLOYEE: ", bold=True, size=11)
add_run(p,
        "Mr./Ms. ____________________________________, "
        "S/o, D/o ____________________________________, "
        "NID No. ____________________________________, "
        "permanent address: ____________________________________________________ "
        "(hereinafter referred to as \u201cthe Employee\u201d).",
        size=11)

add_para(doc,
         "The Employer and the Employee shall hereinafter individually be referred to "
         "as a \u201cParty\u201d and collectively as the \u201cParties\u201d.")

# =========================================================================
# POSITION & REPORTING
# =========================================================================
section_heading(doc, "2", "Position, Reporting & Place of Work")

add_para(doc,
         "2.1  The Employer hereby appoints the Employee to the position of "
         "Branch Coordinator at Language Academy Bangladesh.")
add_para(doc,
         "2.2  The Employee shall report directly to the Chief Operating Officer "
         "(COO) and the Executive Director, or to any other officer as designated "
         "by the management from time to time.")
add_para(doc,
         "2.3  The Employee\u2019s primary place of work shall be the Academy\u2019s "
         "office at SEL Sufi Square, Unit 1104, Level 11, Dhanmondi R/A, Dhaka 1209. "
         "The Employee may be required to work at any other branch, seminar venue, "
         "fair, partner institution or off-site event organised by the Academy.")

# =========================================================================
# COMMENCEMENT, PROBATION & DURATION
# =========================================================================
section_heading(doc, "3", "Commencement, Probation & Duration")

add_para(doc,
         "3.1  The Employee\u2019s service shall commence on ____ / ____ / 20____ "
         "(\u201cthe Joining Date\u201d).")
add_para(doc,
         "3.2  The Employee shall serve a probationary period of six (6) months "
         "from the Joining Date, which may be extended by the management for a "
         "further period not exceeding three (3) months, in line with Section 4 "
         "of the Bangladesh Labour Act, 2006 (as amended).")
add_para(doc,
         "3.3  Upon satisfactory completion of probation, the Employee shall be "
         "confirmed in service through a written confirmation letter. Until such "
         "confirmation is issued in writing, the Employee shall be deemed to be "
         "on probation.")
add_para(doc,
         "3.4  This Agreement shall remain in force from the Joining Date and "
         "shall continue until terminated in accordance with Clause 11 herein.")

# =========================================================================
# WORKING HOURS & ATTENDANCE
# =========================================================================
section_heading(doc, "4", "Working Hours & Attendance")

add_para(doc,
         "4.1  The official working hours of the Academy are from 9:00 AM to "
         "6:00 PM, with one (1) hour for lunch and prayer break.")
add_para(doc,
         "4.2  The weekly off-day shall be Friday. The Academy reserves the "
         "right to alter the weekly off-day or to introduce roster-based "
         "working depending on operational requirements, particularly during "
         "admission seasons, seminars, mock tests, fairs and workshops.")
add_para(doc,
         "4.3  The Employee may be required to attend the office on Fridays, "
         "public holidays or beyond office hours during peak admission periods, "
         "examinations or special events. Compensatory leave or allowance, if "
         "any, shall be granted as per Academy policy.")
add_para(doc,
         "4.4  The Employee shall punctually record attendance through the "
         "designated attendance system and shall not leave the workplace during "
         "office hours without prior approval from the supervising authority.")

# =========================================================================
# REMUNERATION
# =========================================================================
section_heading(doc, "5", "Remuneration, Allowances & Deductions")

add_para(doc,
         "5.1  During probation, the Employee shall receive a consolidated "
         "monthly gross salary of BDT __________ (Taka ____________________ "
         "only).")
add_para(doc,
         "5.2  Upon confirmation, the Employee\u2019s monthly gross salary shall "
         "be revised to BDT __________ (Taka ____________________ only), "
         "structured as follows:")

salary_tbl = doc.add_table(rows=5, cols=2)
salary_tbl.autofit = True
salary_rows = [
    ("Basic Salary", "BDT __________"),
    ("House Rent Allowance", "BDT __________"),
    ("Medical Allowance", "BDT __________"),
    ("Transport / Conveyance Allowance", "BDT __________"),
    ("Gross Monthly Salary", "BDT __________"),
]
for i, (label, value) in enumerate(salary_rows):
    lc, rc = salary_tbl.rows[i].cells
    is_total = (i == len(salary_rows) - 1)
    if is_total:
        set_cell_bg(lc, "E8EEF9")
        set_cell_bg(rc, "E8EEF9")
    set_cell_borders(lc, color="BFBFBF", size="4")
    set_cell_borders(rc, color="BFBFBF", size="4")
    p = lc.paragraphs[0]
    add_run(p, label, bold=is_total, size=10.5)
    p = rc.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_run(p, value, bold=is_total, size=10.5)

add_para(doc,
         "5.3  Salary shall be paid monthly, in arrears, by the seventh (7th) "
         "working day of the following month, through bank transfer or any "
         "other lawful method adopted by the Academy.",
         space_after=4)
add_para(doc,
         "5.4  All payments to the Employee are subject to deduction of income "
         "tax at source (TDS) and any other statutory deductions as required "
         "under the laws of the People\u2019s Republic of Bangladesh.")
add_para(doc,
         "5.5  Performance-based incentives, festival bonuses (two festival "
         "bonuses per year subject to confirmation and at the rate determined "
         "by management), and admission-target incentives, if any, shall be "
         "governed by the Academy\u2019s policy as amended from time to time.")

# =========================================================================
# JOB RESPONSIBILITIES
# =========================================================================
section_heading(doc, "6", "Duties & Key Responsibilities")

add_para(doc,
         "The Employee shall, at all times, perform the duties of Branch "
         "Coordinator faithfully, diligently and to the best of his/her "
         "ability. The key responsibilities shall include, but are not limited to:")

duties = [
    "Manage and oversee day-to-day branch operations of the Academy.",
    "Receive, support and respond to enquiries from students, parents and visitors.",
    "Coordinate the admission and enrolment process, including documentation, fee collection follow-up and student onboarding.",
    "Maintain and update class schedules, student records, attendance registers and operational reports.",
    "Follow up on leads generated through marketing channels, walk-ins, telephone, email, social media and partner referrals.",
    "Provide academic and career counselling to prospective students regarding IELTS, PTE and other programmes offered by the Academy.",
    "Coordinate effectively with teachers, trainers and management to ensure smooth class delivery and student satisfaction.",
    "Assist in marketing, branding and promotional activities, including social media support, fairs, school visits and outreach programmes.",
    "Ensure consistently excellent customer service and a professional environment at the front desk and across the branch.",
    "Achieve the monthly admission and enrolment targets set by management.",
    "Plan, organise and execute seminars, workshops, mock tests, IELTS/PTE info sessions and student events.",
    "Supervise front desk staff and administrative activities, including office discipline, hygiene and resource use.",
    "Report regularly to the COO and Executive Director on operations, admissions, performance and any issues requiring management attention.",
    "Perform any other duties reasonably assigned by the management consistent with the role of Branch Coordinator.",
]
for d in duties:
    add_bullet(doc, d)

# =========================================================================
# ELIGIBILITY & STANDARDS
# =========================================================================
section_heading(doc, "7", "Eligibility & Professional Standards")

add_para(doc,
         "The Employee confirms and warrants that he/she meets, and shall "
         "continue to meet, the following standards throughout the tenure of "
         "this Agreement:")

eligibility = [
    "A minimum IELTS score of 6.5 (or equivalent PTE score), with no individual band less than 6.0; supporting score reports shall be furnished to the HR department.",
    "Strong communication skills in both Bangla and English (verbal and written).",
    "Sound computer literacy, including MS Office, email handling, basic CRM usage and digital record keeping.",
    "A professional attitude with a customer-service mindset suitable for a reputed AU-branded PTE & IELTS centre.",
    "Ability to work under pressure, manage multiple tasks, and meet admission targets and deadlines.",
    "Strict adherence to office discipline, dress code, punctuality and the Academy\u2019s code of conduct.",
]
for e in eligibility:
    add_letter_bullet(doc, e)

# =========================================================================
# LEAVE & HOLIDAYS
# =========================================================================
section_heading(doc, "8", "Leave & Public Holidays")

add_para(doc,
         "8.1  The Employee shall be entitled to leave in accordance with the "
         "Bangladesh Labour Act, 2006 (as amended) and the Academy\u2019s leave policy:")

leave_items = [
    "Casual Leave \u2013 up to ten (10) days per calendar year, on full pay (non-cumulative).",
    "Sick Leave \u2013 up to fourteen (14) days per calendar year, on full pay, supported by a medical certificate where required.",
    "Annual / Earned Leave \u2013 as per the Bangladesh Labour Act, accruable after one (1) year of continuous service.",
    "Maternity Leave \u2013 for eligible female employees, in accordance with Sections 45\u201346 of the Bangladesh Labour Act, 2006.",
    "Public Holidays \u2013 as per the official list declared by the Government of Bangladesh and approved by the Academy management.",
]
for l in leave_items:
    add_letter_bullet(doc, l)

add_para(doc,
         "8.2  All leave (other than emergency sick leave) must be applied for "
         "in writing and approved in advance by the supervising authority. "
         "Unauthorised absence may be treated as misconduct and may attract "
         "disciplinary action including loss of pay.")

# =========================================================================
# CONFIDENTIALITY
# =========================================================================
section_heading(doc, "9", "Confidentiality & Intellectual Property")

add_para(doc,
         "9.1  The Employee acknowledges that during the course of employment "
         "he/she may have access to confidential information including, but "
         "not limited to, student data, lead lists, admission records, fee "
         "structures, partner agreements, marketing strategies, training "
         "materials, internal manuals and financial information of the Academy.")
add_para(doc,
         "9.2  The Employee shall maintain strict confidentiality of all such "
         "information, both during and after the term of this Agreement, and "
         "shall not disclose, copy, share or use it for any purpose other than "
         "the legitimate business of the Academy.")
add_para(doc,
         "9.3  All curriculum content, study materials, presentations, "
         "promotional designs, databases and other works created by the "
         "Employee in the course of employment shall be the sole intellectual "
         "property of Language Academy Bangladesh.")

# =========================================================================
# CODE OF CONDUCT
# =========================================================================
section_heading(doc, "10", "Code of Conduct & Non-Compete")

add_para(doc,
         "10.1  The Employee shall conduct himself/herself with integrity, "
         "courtesy and professionalism while dealing with students, parents, "
         "guests, colleagues, teachers and partners of the Academy.")
add_para(doc,
         "10.2  The Employee shall not, during the term of this Agreement, "
         "engage in any other employment, business, tuition, coaching, "
         "consultancy or freelance activity that competes with or is similar "
         "to the business of Language Academy Bangladesh, without the prior "
         "written consent of the Executive Director.")
add_para(doc,
         "10.3  The Employee shall not, for a period of twelve (12) months "
         "following the cessation of employment, directly or indirectly "
         "solicit students, leads, employees, teachers or partners of the "
         "Academy on behalf of any competing institution.")
add_para(doc,
         "10.4  Any act of misconduct, financial irregularity, harassment, "
         "leakage of confidential information, manipulation of admissions, "
         "misuse of Academy property or social-media activity damaging to the "
         "Academy\u2019s reputation shall be treated as serious misconduct and "
         "may result in immediate termination without notice or compensation.")

# =========================================================================
# TERMINATION
# =========================================================================
section_heading(doc, "11", "Termination & Notice")

add_para(doc,
         "11.1  During probation, either Party may terminate this Agreement by "
         "giving the other Party seven (7) days\u2019 written notice or seven (7) "
         "days\u2019 salary in lieu of notice.")
add_para(doc,
         "11.2  After confirmation, either Party may terminate this Agreement "
         "by giving the other Party thirty (30) days\u2019 written notice or "
         "thirty (30) days\u2019 salary in lieu of notice, in accordance with "
         "Section 26 of the Bangladesh Labour Act, 2006.")
add_para(doc,
         "11.3  The Employer may terminate this Agreement without notice or "
         "compensation in the event of misconduct, dishonesty, breach of any "
         "term of this Agreement, prolonged unauthorised absence, financial "
         "irregularity or any conduct prejudicial to the interest, image or "
         "reputation of the Academy.")
add_para(doc,
         "11.4  On termination, the Employee shall return to the Academy all "
         "documents, books, files, ID card, keys, devices, login credentials "
         "and any other property of the Academy in his/her possession, and "
         "shall complete a proper handover within the notice period.")
add_para(doc,
         "11.5  Final settlement, including any pending salary and statutory "
         "dues, shall be made after the Employee has completed all handover "
         "formalities and obtained clearance from the relevant departments.")

# =========================================================================
# GOVERNING LAW & DISPUTE RESOLUTION
# =========================================================================
section_heading(doc, "12", "Governing Law & Dispute Resolution")

add_para(doc,
         "12.1  This Agreement shall be governed by and construed in "
         "accordance with the laws of the People\u2019s Republic of Bangladesh, "
         "including the Bangladesh Labour Act, 2006 (as amended).")
add_para(doc,
         "12.2  The Parties shall first endeavour to resolve any dispute "
         "arising out of or in connection with this Agreement amicably "
         "through mutual discussion. Failing such resolution, the dispute "
         "shall be referred to the appropriate courts and labour authorities "
         "of Dhaka, Bangladesh, which shall have exclusive jurisdiction.")

# =========================================================================
# GENERAL
# =========================================================================
section_heading(doc, "13", "General Provisions")

add_para(doc,
         "13.1  This Agreement, together with the Academy\u2019s service rules, "
         "HR policies and any written addendum issued from time to time, "
         "constitutes the entire understanding between the Parties and "
         "supersedes all prior discussions and communications.")
add_para(doc,
         "13.2  Any amendment to this Agreement shall be valid only if made "
         "in writing and signed by both Parties.")
add_para(doc,
         "13.3  If any provision of this Agreement is held to be invalid or "
         "unenforceable, the remaining provisions shall continue in full "
         "force and effect.")
add_para(doc,
         "13.4  The Employee declares that all information and documents "
         "submitted to the Academy at the time of recruitment are true and "
         "correct. Any false information shall render this Agreement liable "
         "to immediate termination.")

# =========================================================================
# SIGN-OFF
# =========================================================================
p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(10)
p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
add_run(p,
        "IN WITNESS WHEREOF, the Parties hereto have read, understood and "
        "voluntarily executed this Employment Contract on the day, month and "
        "year first written above.",
        bold=True, size=11)

doc.add_paragraph()  # spacer

sig_tbl = doc.add_table(rows=6, cols=2)
sig_tbl.autofit = True

# Row 0: signature lines
for i in range(2):
    cell = sig_tbl.rows[0].cells[i]
    set_cell_borders(cell, color="FFFFFF", size="0")
    p = cell.paragraphs[0]
    add_run(p, "\n\n_________________________________", size=11)

# Row 1: party labels
labels = ["For the EMPLOYER", "The EMPLOYEE"]
for i, lab in enumerate(labels):
    cell = sig_tbl.rows[1].cells[i]
    set_cell_borders(cell, color="FFFFFF", size="0")
    p = cell.paragraphs[0]
    add_run(p, lab, bold=True, size=11)

# Row 2: name
emp_left = [
    ("Name: ", "____________________________"),
    ("Designation: ", "Executive Director / COO"),
    ("Language Academy Bangladesh", ""),
    ("Date: ", "____ / ____ / 20____"),
]
emp_right = [
    ("Name: ", "____________________________"),
    ("NID No: ", "____________________________"),
    ("Contact: ", "____________________________"),
    ("Date: ", "____ / ____ / 20____"),
]
for r in range(4):
    lc = sig_tbl.rows[r + 2].cells[0]
    rc = sig_tbl.rows[r + 2].cells[1]
    set_cell_borders(lc, color="FFFFFF", size="0")
    set_cell_borders(rc, color="FFFFFF", size="0")
    pl = lc.paragraphs[0]
    add_run(pl, emp_left[r][0], bold=True, size=10.5)
    add_run(pl, emp_left[r][1], size=10.5)
    pr = rc.paragraphs[0]
    add_run(pr, emp_right[r][0], bold=True, size=10.5)
    add_run(pr, emp_right[r][1], size=10.5)

# Witnesses
doc.add_paragraph()
p = doc.add_paragraph()
add_run(p, "WITNESSES:", bold=True, size=11, letter_spacing=40)
add_bottom_border(p, size="6")

wit_tbl = doc.add_table(rows=4, cols=2)
wit_left = [
    ("Witness 1 \u2013 Name: ", "____________________________"),
    ("Designation: ", "____________________________"),
    ("Signature: ", "____________________________"),
    ("Date: ", "____ / ____ / 20____"),
]
wit_right = [
    ("Witness 2 \u2013 Name: ", "____________________________"),
    ("Designation: ", "____________________________"),
    ("Signature: ", "____________________________"),
    ("Date: ", "____ / ____ / 20____"),
]
for r in range(4):
    lc = wit_tbl.rows[r].cells[0]
    rc = wit_tbl.rows[r].cells[1]
    set_cell_borders(lc, color="FFFFFF", size="0")
    set_cell_borders(rc, color="FFFFFF", size="0")
    pl = lc.paragraphs[0]
    add_run(pl, wit_left[r][0], bold=True, size=10.5)
    add_run(pl, wit_left[r][1], size=10.5)
    pr = rc.paragraphs[0]
    add_run(pr, wit_right[r][0], bold=True, size=10.5)
    add_run(pr, wit_right[r][1], size=10.5)

# Footer
footer_p = doc.add_paragraph()
footer_p.paragraph_format.space_before = Pt(14)
add_bottom_border(footer_p, size="6", color="0B3D91")

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_run(p,
        "LANGUAGE ACADEMY BANGLADESH  |  AU-Branded PTE & IELTS Centre  |  "
        "Dhanmondi, Dhaka  |  www.languageacademy.com.bd",
        size=8.5, color=GREY, letter_spacing=30)

out_path = "/projects/sandbox/repokiro/Employment-Contract-Branch-Coordinator.docx"
doc.save(out_path)
print(f"Saved: {out_path}")
