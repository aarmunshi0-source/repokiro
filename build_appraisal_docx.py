"""Build a one-page black & white rental appraisal Word document."""
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

BLACK = RGBColor(0x00, 0x00, 0x00)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GREY = RGBColor(0x55, 0x55, 0x55)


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


def add_run(paragraph, text, *, bold=False, size=10.5, color=BLACK,
            font="Calibri", letter_spacing=None, caps=False):
    run = paragraph.add_run(text)
    run.font.name = font
    run.font.size = Pt(size)
    run.bold = bold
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


def add_box_border(paragraph, size="18", color="000000"):
    p_pr = paragraph._p.get_or_add_pPr()
    p_bdr = OxmlElement("w:pBdr")
    for edge in ("top", "left", "bottom", "right"):
        b = OxmlElement(f"w:{edge}")
        b.set(qn("w:val"), "single")
        b.set(qn("w:sz"), size)
        b.set(qn("w:space"), "4")
        b.set(qn("w:color"), color)
        p_bdr.append(b)
    p_pr.append(p_bdr)


def section_heading(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(2)
    add_run(p, text.upper(), bold=True, size=10, letter_spacing=40)
    add_bottom_border(p)
    return p


# ---------------------------------------------------------------------------
doc = Document()

# Tight page margins for one-page layout
for section in doc.sections:
    section.top_margin = Cm(1.4)
    section.bottom_margin = Cm(1.4)
    section.left_margin = Cm(1.6)
    section.right_margin = Cm(1.6)

style = doc.styles["Normal"]
style.font.name = "Calibri"
style.font.size = Pt(10.5)
style.paragraph_format.space_after = Pt(3)

# ---- HEADER (brand + doc title) ----
header_tbl = doc.add_table(rows=1, cols=2)
header_tbl.autofit = True
hl, hr = header_tbl.rows[0].cells

p = hl.paragraphs[0]
add_run(p, "EMPOWER", bold=True, size=22, letter_spacing=60)
p2 = hl.add_paragraph()
add_run(p2, "ESTATE AGENT", size=8, color=GREY, letter_spacing=80)

p = hr.paragraphs[0]
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
add_run(p, "RENTAL APPRAISAL", bold=True, size=12, letter_spacing=80)
p2 = hr.add_paragraph()
p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
add_run(p2, "Market Opinion Report", size=9, color=GREY, letter_spacing=60)

for c in (hl, hr):
    set_cell_borders(c, color="FFFFFF", size="0")

# Black underline beneath header
divider = doc.add_paragraph()
divider.paragraph_format.space_before = Pt(0)
divider.paragraph_format.space_after = Pt(8)
add_bottom_border(divider, size="18")

# ---- META ROW (Prepared For / Property / Date) ----
meta_tbl = doc.add_table(rows=2, cols=3)
labels = ["PREPARED FOR", "PROPERTY APPRAISED", "DATE"]
values = [
    "[Owner / Client Name]\n[Address Line]",
    "[Subject Property Address]\n[Suburb, State, Postcode]",
    "[DD / MM / YYYY]\nRef: [APP-0000]",
]
for i, label in enumerate(labels):
    cell = meta_tbl.rows[0].cells[i]
    p = cell.paragraphs[0]
    add_run(p, label, bold=True, size=8, color=GREY, letter_spacing=30)
    set_cell_borders(cell, color="FFFFFF", size="0")
for i, val in enumerate(values):
    cell = meta_tbl.rows[1].cells[i]
    p = cell.paragraphs[0]
    add_run(p, val, size=9.5)
    set_cell_borders(cell, color="FFFFFF", size="0")

# ---- INTRO ----
doc.add_paragraph()  # spacer
p = doc.add_paragraph()
add_run(p, "Dear [Owner Name],", size=10.5)

p = doc.add_paragraph()
add_run(
    p,
    "Thank you for the opportunity to provide a rental market appraisal of the above "
    "property. The following opinion has been prepared after a physical inspection and "
    "a review of current local rental activity, including properties recently leased "
    "that share comparable attributes with the subject property.",
    size=10.5,
)
p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

# ---- COMPARABLES ----
section_heading(doc, "Comparable Properties Currently Leased at Market")

cmp_tbl = doc.add_table(rows=5, cols=5)
cmp_tbl.autofit = True
headers = ["Address", "Configuration", "Leased Date", "Weekly Rent", "Comments"]
for i, h in enumerate(headers):
    cell = cmp_tbl.rows[0].cells[i]
    set_cell_bg(cell, "000000")
    set_cell_borders(cell, color="000000", size="6")
    p = cell.paragraphs[0]
    add_run(p, h.upper(), bold=True, size=8.5, color=WHITE, letter_spacing=30)

rows = [
    ["[Comparable Property 1]", "[Beds / Bath / Car]", "[DD/MM/YYYY]", "$[000] p/w", "[Brief note]"],
    ["[Comparable Property 2]", "[Beds / Bath / Car]", "[DD/MM/YYYY]", "$[000] p/w", "[Brief note]"],
    ["[Comparable Property 3]", "[Beds / Bath / Car]", "[DD/MM/YYYY]", "$[000] p/w", "[Brief note]"],
    ["[Comparable Property 4]", "[Beds / Bath / Car]", "[DD/MM/YYYY]", "$[000] p/w", "[Brief note]"],
]
for r_idx, row_data in enumerate(rows, start=1):
    for c_idx, val in enumerate(row_data):
        cell = cmp_tbl.rows[r_idx].cells[c_idx]
        set_cell_borders(cell, color="000000", size="4")
        if r_idx % 2 == 0:
            set_cell_bg(cell, "F2F2F2")
        p = cell.paragraphs[0]
        add_run(p, val, size=9)

# ---- OPINION SECTION ----
section_heading(doc, "Our Appraisal Opinion")

p = doc.add_paragraph()
add_run(
    p,
    "Based on the comparable evidence above and the prevailing rental conditions in "
    "the area, it is our considered opinion that the subject property would achieve "
    "the following weekly rental in the current market:",
    size=10.5,
)
p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

# Bordered opinion box (single-cell table for reliable border rendering)
opinion_tbl = doc.add_table(rows=1, cols=1)
op_cell = opinion_tbl.rows[0].cells[0]
set_cell_borders(op_cell, color="000000", size="18")

p = op_cell.paragraphs[0]
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_run(p, "POTENTIAL MARKET RENT", bold=True, size=9, letter_spacing=80)

p = op_cell.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_run(p, "$900 per week", bold=True, size=22)

p = op_cell.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_run(
    p,
    "Indicative range subject to presentation, timing and market demand",
    size=8.5, color=GREY,
)

# ---- DISCLAIMER ----
p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(6)
add_run(
    p,
    "Whilst every care has been taken in arriving at the figure above, this letter "
    "represents an opinion of a reasonable asking rent only and is not a formal "
    "valuation. The opinion is based on current market conditions and may change with "
    "movements in the wider rental market. We thank you for the opportunity and "
    "assure you of our best attention.",
    size=8.5, color=GREY,
)
p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

# ---- SIGN-OFF ----
p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(8)
add_run(p, "Yours sincerely,", size=10)

p = doc.add_paragraph()
p.paragraph_format.space_before = Pt(18)
add_run(p, "Sana Ullah", bold=True, size=11)

p = doc.add_paragraph()
add_run(p, "Licensed Real Estate Agent  |  Empower Estate Agent", size=9, color=GREY)

# ---- FOOTER ----
footer_p = doc.add_paragraph()
footer_p.paragraph_format.space_before = Pt(10)
add_bottom_border(footer_p, size="6")

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
add_run(
    p,
    "EMPOWER ESTATE AGENT  |  ABN 43 604 348 254  |  [Phone]  |  [Email]  |  [Website]",
    size=8, color=GREY, letter_spacing=30,
)

doc.save("/projects/sandbox/repokiro/Rental-Appraisal.docx")
print("Saved Rental-Appraisal.docx")
