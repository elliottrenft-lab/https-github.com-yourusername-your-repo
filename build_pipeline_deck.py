#!/usr/bin/env python3
"""Generate a phase-based pipeline overview PowerPoint."""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR

# ---- palette ----
NAVY   = RGBColor(0x1F, 0x3A, 0x5F)
BLUE   = RGBColor(0x2E, 0x6D, 0xB4)
TEAL   = RGBColor(0x1B, 0x7A, 0x6E)
GREEN  = RGBColor(0x2E, 0x7D, 0x32)
ORANGE = RGBColor(0xE0, 0x7B, 0x1A)
GREY   = RGBColor(0x5A, 0x5A, 0x5A)
LGREY  = RGBColor(0xEF, 0xF2, 0xF6)
WHITE  = RGBColor(0xFF, 0xFF, 0xFF)
DARK   = RGBColor(0x22, 0x22, 0x22)

prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)
SW, SH = prs.slide_width, prs.slide_height
blank = prs.slide_layouts[6]


def add_box(slide, l, t, w, h, fill=None, line=None):
    from pptx.enum.shapes import MSO_SHAPE
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, l, t, w, h)
    shp.shadow.inherit = False
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid(); shp.fill.fore_color.rgb = fill
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line; shp.line.width = Pt(0.75)
    return shp


def set_text(shape, text, size=18, color=DARK, bold=False, align=PP_ALIGN.LEFT,
             anchor=MSO_ANCHOR.TOP, font="Calibri"):
    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Pt(6); tf.margin_right = Pt(6)
    tf.margin_top = Pt(3); tf.margin_bottom = Pt(3)
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run(); r.text = text
    f = r.font
    f.size = Pt(size); f.bold = bold; f.color.rgb = color; f.name = font
    return tf


def header(slide, title, accent, count_label=None):
    add_box(slide, 0, 0, SW, Inches(0.95), fill=NAVY)
    add_box(slide, 0, Inches(0.95), SW, Inches(0.08), fill=accent)
    tb = add_box(slide, Inches(0.5), 0, Inches(10), Inches(0.95))
    set_text(tb, title, size=30, color=WHITE, bold=True, anchor=MSO_ANCHOR.MIDDLE)
    if count_label:
        cb = add_box(slide, Inches(10.6), Inches(0.16), Inches(2.2), Inches(0.62),
                     fill=accent)
        set_text(cb, count_label, size=16, color=WHITE, bold=True,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def detail_table(slide, rows, accent, top=Inches(1.35),
                 col_w=(2.7, 1.8, 8.33), fsize=12):
    """rows: list of (company, asset, description). First row = header."""
    left = Inches(0.4)
    width = sum(Inches(c) for c in col_w)
    ncols = 3
    nrows = len(rows)
    tbl_h = SH - top - Inches(0.3)
    gf = slide.shapes.add_table(nrows, ncols, left, top, width, tbl_h)
    table = gf.table
    table.first_row = True
    for j, w in enumerate(col_w):
        table.columns[j].width = Inches(w)
    headers = ("Company", "Asset", "Description")
    for j, h in enumerate(headers):
        c = table.cell(0, j)
        c.fill.solid(); c.fill.fore_color.rgb = accent
        c.vertical_anchor = MSO_ANCHOR.MIDDLE
        c.margin_left = Pt(6); c.margin_right = Pt(6)
        c.margin_top = Pt(2); c.margin_bottom = Pt(2)
        p = c.text_frame.paragraphs[0]
        rn = p.add_run(); rn.text = h
        rn.font.size = Pt(fsize+1); rn.font.bold = True
        rn.font.color.rgb = WHITE; rn.font.name = "Calibri"
    for i, row in enumerate(rows[1:], start=1):
        shade = LGREY if i % 2 else WHITE
        for j, val in enumerate(row):
            c = table.cell(i, j)
            c.fill.solid(); c.fill.fore_color.rgb = shade
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            c.margin_left = Pt(6); c.margin_right = Pt(6)
            c.margin_top = Pt(1); c.margin_bottom = Pt(1)
            p = c.text_frame.paragraphs[0]
            rn = p.add_run(); rn.text = val
            rn.font.size = Pt(fsize)
            rn.font.bold = (j <= 1)
            rn.font.color.rgb = NAVY if j == 0 else DARK
            rn.font.name = "Calibri"
    return table


# ============ SLIDE 1 : TITLE ============
s = prs.slides.add_slide(blank)
add_box(s, 0, 0, SW, SH, fill=NAVY)
add_box(s, 0, Inches(4.55), SW, Inches(0.07), fill=ORANGE)
tb = add_box(s, Inches(1), Inches(2.4), Inches(11.3), Inches(1.6))
set_text(tb, "Portfolio Pipeline Overview", size=46, color=WHITE, bold=True)
sb = add_box(s, Inches(1.02), Inches(3.7), Inches(11.3), Inches(0.8))
set_text(sb, "Asset Development Status by Stage", size=24, color=RGBColor(0xCB,0xDB,0xEE))
db = add_box(s, Inches(1.02), Inches(4.75), Inches(11.3), Inches(0.6))
set_text(db, "Team Review  •  June 2026", size=16, color=RGBColor(0x9F,0xB6,0xD4))


# ============ SLIDE 2 : OVERVIEW ============
s = prs.slides.add_slide(blank)
header(s, "Pipeline at a Glance", ORANGE, "28 Assets")
stages = [
    ("Pre-Clinical", "6", BLUE),
    ("Phase I", "11", BLUE),
    ("Phase II", "1", BLUE),
    ("Phase III", "1", BLUE),
    ("Commercial\nPre-Mkt", "1", ORANGE),
    ("Commercial\nOn-Market", "4", ORANGE),
    ("Device\nPre-Mkt", "2", GREEN),
    ("Device\nOn-Market", "3", GREEN),
]
n = len(stages)
gap = Inches(0.18)
total_w = SW - Inches(0.8)
card_w = Emu(int((total_w - gap*(n-1)) / n))
x = Inches(0.4)
top = Inches(1.7)
card_h = Inches(2.35)
for label, cnt, color in stages:
    add_box(s, x, top, card_w, Inches(0.55), fill=color)
    lb = add_box(s, x, top, card_w, Inches(0.55))
    set_text(lb, label, size=11.5, color=WHITE, bold=True,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    add_box(s, x, top+Inches(0.55), card_w, card_h-Inches(0.55),
            fill=LGREY, line=color)
    nb = add_box(s, x, top+Inches(0.6), card_w, card_h-Inches(0.6))
    set_text(nb, cnt, size=42, color=color, bold=True,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    x = Emu(x + card_w + gap)

# narrative band
nb = add_box(s, Inches(0.4), Inches(4.45), total_w, Inches(1.05),
             fill=NAVY)
set_text(nb, "Portfolio is front-loaded in early development — 17 of 28 assets sit in "
             "Pre-Clinical / Phase I — with a mature commercial & device tail (10 assets) "
             "generating revenue or near market today.",
         size=16, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)

# legend
leg = [("Therapeutics / Biologics", BLUE),
       ("Commercial Products", ORANGE),
       ("Medical Devices / Tissue", GREEN)]
lx = Inches(0.4)
ly = Inches(5.75)
for txt, col in leg:
    add_box(s, lx, ly+Inches(0.05), Inches(0.3), Inches(0.3), fill=col)
    t = add_box(s, lx+Inches(0.38), ly, Inches(3.6), Inches(0.4))
    set_text(t, txt, size=13, color=DARK, anchor=MSO_ANCHOR.MIDDLE)
    lx = Emu(lx + Inches(4.0))
note = add_box(s, Inches(0.4), Inches(6.35), total_w, Inches(0.9))
set_text(note, "Therapeutic clinical leaders: Celularity PAD-001 (Ph II) and DiscGenics IDCT (Ph III). "
               "Items flagged ⚠ require internal confirmation.",
         size=12, color=GREY)


# ============ SLIDE 3 : PRE-CLINICAL ============
s = prs.slides.add_slide(blank)
header(s, "Pre-Clinical", BLUE, "6 Assets")
rows = [
    ("hdr",),
    ("Vertex", "VX-880",
     "Allogeneic stem cell–derived, fully differentiated pancreatic islet cell therapy aiming to restore insulin production in Type 1 diabetes."),
    ("Octane Orthobiologics", "Novocart",
     "Matrix-associated autologous chondrocyte implant (cell-seeded 3D scaffold) to repair articular cartilage defects in the knee."),
    ("CiRC Biosciences", "CBS-103",
     "Cell therapy using small-molecule chemical reprogramming of fibroblasts into functional neurons; targeted at Parkinson's disease. ⚠"),
    ("Vitro Biopharma", "AlloRx",
     "Allogeneic, clinical-grade umbilical cord–derived mesenchymal stem cells for regenerative and anti-inflammatory applications."),
    ("FioCruz", "Influenza Vaccine",
     "Seasonal influenza vaccine produced by Brazil's Oswaldo Cruz Foundation, a government public-health vaccine manufacturer."),
    ("Allo Biotechnologies", "—",
     "Allogeneic ('off-the-shelf') cell therapy developer. Limited public detail — program specifics to confirm. ⚠"),
]
detail_table(s, [r if len(r) == 3 else ("Company","Asset","Description") for r in rows],
             BLUE, fsize=12.5)


# ============ SLIDE 4 : PHASE I ============
s = prs.slides.add_slide(blank)
header(s, "Phase I", BLUE, "11 Programs")
rows = [
    ("Company","Asset","Description"),
    ("Calidi BioTherapeutics", "CLD-201",
     "First-in-class allogeneic adipose MSCs loaded with oncolytic vaccinia virus, dosed intratumorally. FDA Fast Track in soft-tissue sarcoma. (Glioblastoma per internal data)"),
    ("Calidi BioTherapeutics", "CLD-401",
     "Stem cell–based oncolytic virus delivery platform for solid tumors — Head & Neck cancer and NSCLC."),
    ("AstraZeneca", "AZD0754",
     "Autologous STEAP2-targeted CAR-T armored with dominant-negative TGF-βRII for metastatic prostate cancer (Ph I/II 'APOLLO')."),
    ("Modulation Therapeutics", "MTI-201",
     "Targeted alpha-particle radioligand (Actinium-225) directed at MC1R for metastatic uveal melanoma."),
    ("Stellular Bio", "STLR-201",
     "Allogeneic, scalable platelet-derived regenerative biologic (PRB) for Sjögren's-related dry eye / ocular surface disease."),
    ("Precise Bio", "PB-001",
     "3D / 4D-bioprinted corneal tissue for corneal replacement and vision restoration."),
    ("Neuvogen", "NGEN-143",
     "Off-the-shelf whole-tumor-cell vaccine (6 allogeneic cell lines + proprietary activation tech) for non-small cell lung cancer."),
    ("Shattuck Labs", "SL-325",
     "Potentially first-in-class fully human DR3-blocking antibody (TL1A/DR3 pathway) for IBD and immune-mediated disease."),
    ("FluGen", "M2SR",
     "Intranasal, single-replication (M2-deficient) live influenza vaccine designed for broad, durable protection."),
    ("EpiBone", "—",
     "Engineered living bone & cartilage grafts grown from a patient's own stem cells for reconstructive surgery."),
    ("VetStem Biopharma", "—",
     "Regenerative stem cell therapies for veterinary medicine (equine / canine joint, tendon & ligament injuries)."),
]
detail_table(s, rows, BLUE, top=Inches(1.25), fsize=10.5)


# ============ SLIDE 5 : PHASE II & III ============
s = prs.slides.add_slide(blank)
header(s, "Phase II & Phase III", BLUE, "Clinical Leaders")
# Phase II band
add_box(s, Inches(0.4), Inches(1.5), Inches(12.5), Inches(0.5), fill=BLUE)
set_text(add_box(s, Inches(0.4), Inches(1.5), Inches(12.5), Inches(0.5)),
         "PHASE II", size=16, color=WHITE, bold=True, anchor=MSO_ANCHOR.MIDDLE)
b = add_box(s, Inches(0.4), Inches(2.05), Inches(12.5), Inches(1.35), fill=LGREY, line=BLUE)
tf = b.text_frame; tf.word_wrap=True
tf.margin_left=Pt(10); tf.margin_top=Pt(8)
p=tf.paragraphs[0]; r=p.add_run(); r.text="Celularity  —  PAD-001"
r.font.bold=True; r.font.size=Pt(18); r.font.color.rgb=NAVY
p2=tf.add_paragraph(); r2=p2.add_run()
r2.text=("Placental-derived allogeneic cell therapy developed for critical limb ischemia / "
         "peripheral artery disease (PAD), leveraging Celularity's placental biomaterials & cell platform.")
r2.font.size=Pt(13); r2.font.color.rgb=DARK

# Phase III band
add_box(s, Inches(0.4), Inches(3.7), Inches(12.5), Inches(0.5), fill=NAVY)
set_text(add_box(s, Inches(0.4), Inches(3.7), Inches(12.5), Inches(0.5)),
         "PHASE III", size=16, color=WHITE, bold=True, anchor=MSO_ANCHOR.MIDDLE)
b = add_box(s, Inches(0.4), Inches(4.25), Inches(12.5), Inches(1.35), fill=LGREY, line=NAVY)
tf = b.text_frame; tf.word_wrap=True
tf.margin_left=Pt(10); tf.margin_top=Pt(8)
p=tf.paragraphs[0]; r=p.add_run(); r.text="DiscGenics  —  IDCT (rebonuputemcel)  —  Lumbar Disc Degeneration"
r.font.bold=True; r.font.size=Pt(18); r.font.color.rgb=NAVY
p2=tf.add_paragraph(); r2=p2.add_run()
r2.text=("Injectable allogeneic discogenic progenitor cell therapy for symptomatic lumbar "
         "degenerative disc disease — a single intradiscal injection intended to restore disc tissue.")
r2.font.size=Pt(13); r2.font.color.rgb=DARK

note = add_box(s, Inches(0.4), Inches(5.9), Inches(12.5), Inches(0.8))
set_text(note, "These two represent the portfolio's nearest-term clinical catalysts and the most "
               "de-risked therapeutic programs.", size=13, color=GREY)


# ============ SLIDE 6 : COMMERCIAL ============
s = prs.slides.add_slide(blank)
header(s, "Commercial Products", ORANGE, "5 Assets")
# Pre-market label
add_box(s, Inches(0.4), Inches(1.25), Inches(12.5), Inches(0.45), fill=GREY)
set_text(add_box(s, Inches(0.4), Inches(1.25), Inches(12.5), Inches(0.45)),
         "PRE-MARKET", size=14, color=WHITE, bold=True, anchor=MSO_ANCHOR.MIDDLE)
rows = [
    ("Company","Asset","Description"),
    ("Leading Biology", "—",
     "Pre-market commercial product. Limited public detail — indication & status to confirm. ⚠"),
]
detail_table(s, rows, GREY, top=Inches(1.72), fsize=12.5)
# reposition by drawing on-market below; simpler: second table lower
add_box(s, Inches(0.4), Inches(2.75), Inches(12.5), Inches(0.45), fill=ORANGE)
set_text(add_box(s, Inches(0.4), Inches(2.75), Inches(12.5), Inches(0.45)),
         "ON-MARKET", size=14, color=WHITE, bold=True, anchor=MSO_ANCHOR.MIDDLE)
rows = [
    ("Company","Asset","Description"),
    ("Gilead", "Trodelvy",
     "Trop-2–directed antibody-drug conjugate (sacituzumab govitecan); approved for metastatic triple-negative & HR+/HER2– breast cancer and urothelial cancer."),
    ("Merck", "ERVEBO",
     "FDA-approved live recombinant vaccine for prevention of Ebola virus disease (Zaire ebolavirus)."),
    ("AbbVie (Allergan Aesthetics)", "SkinMedica TNS",
     "Tissue Nutrient Solution growth-factor topical skincare line for anti-aging / skin rejuvenation."),
    ("UTAK Laboratories", "Utak",
     "Clinical & diagnostic reference standards and quality-control materials for laboratories. ⚠"),
]
detail_table(s, rows, ORANGE, top=Inches(3.22), fsize=11.5)


# ============ SLIDE 7 : MEDICAL DEVICES ============
s = prs.slides.add_slide(blank)
header(s, "Medical Devices & Tissue", GREEN, "5 Assets")
add_box(s, Inches(0.4), Inches(1.25), Inches(12.5), Inches(0.45), fill=GREY)
set_text(add_box(s, Inches(0.4), Inches(1.25), Inches(12.5), Inches(0.45)),
         "PRE-MARKET", size=14, color=WHITE, bold=True, anchor=MSO_ANCHOR.MIDDLE)
rows = [
    ("Company","Asset","Description"),
    ("Allotex", "TransForm Corneal Allograft",
     "Acellular, laser-shaped donor-cornea inlay implanted to correct presbyopia (additive — no tissue removed). FDA IDE submitted 2025."),
    ("San Diego Eye Bank", "—",
     "Eye / corneal tissue bank supplying transplant-grade corneal tissue to surgeons."),
]
detail_table(s, rows, GREY, top=Inches(1.72), fsize=12)
add_box(s, Inches(0.4), Inches(3.55), Inches(12.5), Inches(0.45), fill=GREEN)
set_text(add_box(s, Inches(0.4), Inches(3.55), Inches(12.5), Inches(0.45)),
         "ON-MARKET", size=14, color=WHITE, bold=True, anchor=MSO_ANCHOR.MIDDLE)
rows = [
    ("Company","Asset","Description"),
    ("Lions VisionGift", "Halo 2",
     "E-beam-sterilized, shelf-stable, ready-to-use corneal / scleral / pericardium tissue grafts (no rehydration required)."),
    ("DefenAge", "DefenAge (x6)",
     "Defensin-based anti-aging skincare line (six products) built on proprietary Age-Repair Defensin technology."),
    ("Organogenesis", "Affinity",
     "Fresh, hypothermically stored amniotic membrane allograft for advanced & chronic wound care."),
]
detail_table(s, rows, GREEN, top=Inches(4.02), fsize=11.5)


# ============ SLIDE 8 : TO CONFIRM ============
s = prs.slides.add_slide(blank)
header(s, "Open Items / To Confirm", ORANGE)
items = [
    "Shattuck Labs – SL-325: asset code confirmed; included as Phase I per public data.",
    "Calidi CLD-201 vs CLD-401: public indications (sarcoma/TNBC/H&N) differ slightly from internal labels (glioblastoma / H&N+NSCLC) — align before sharing externally.",
    "Leading Biology: phase, indication and product details not publicly verifiable.",
    "Utak: assumed to be UTAK Laboratories (lab QC standards) — confirm this is the intended entity.",
    "CiRC Biosciences CBS-103: company's public lead programs are retinal; Parkinson's indication is per internal data.",
    "Missing asset names / indications: Allo Biotechnologies, EpiBone, VetStem, Vitro AlloRx indication.",
]
y = Inches(1.45)
for it in items:
    add_box(s, Inches(0.5), y+Inches(0.07), Inches(0.18), Inches(0.18), fill=ORANGE)
    tb = add_box(s, Inches(0.85), y, Inches(11.9), Inches(0.75))
    set_text(tb, it, size=14, color=DARK)
    y = Emu(y + Inches(0.82))

prs.save("Pipeline_Overview.pptx")
print("saved Pipeline_Overview.pptx")
