#!/usr/bin/env python3
"""Generate a phase-based pipeline overview PowerPoint.

Styled per InVitria Brand Guidelines:
  - InVitria Blue #174A7C  (headers, high-emphasis, primary chart)
  - InVitria Green #74B943 (accents, CTAs, callouts, chart segments)
  - InVitria Gray  #E9E6ED (backgrounds, card fills, table rows)
  - Bright Coral   #FF6F61 / Deep Purple #6A1B9A (data-viz accents)
  - Montserrat (titles) + Arial (body); title slide = blue bg/white text/green accent;
    content slides = white bg, blue headings; logo wordmark top-right on every slide.
"""
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# ---- InVitria brand palette ----
INV_BLUE  = RGBColor(0x17, 0x4A, 0x7C)
INV_GREEN = RGBColor(0x74, 0xB9, 0x43)
INV_GRAY  = RGBColor(0xE9, 0xE6, 0xED)
CORAL     = RGBColor(0xFF, 0x6F, 0x61)
PURPLE    = RGBColor(0x6A, 0x1B, 0x9A)
WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
BODY      = RGBColor(0x33, 0x33, 0x33)   # body text
CAPTION   = RGBColor(0x66, 0x66, 0x66)   # captions / labels
FOOTNOTE  = RGBColor(0x88, 0x88, 0x88)   # footnotes

TITLE_FONT = "Montserrat"
BODY_FONT  = "Arial"

prs = Presentation()
prs.slide_width  = Inches(13.333)
prs.slide_height = Inches(7.5)
SW, SH = prs.slide_width, prs.slide_height
blank = prs.slide_layouts[6]


def add_box(slide, l, t, w, h, fill=None, line=None, line_w=0.75):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, l, t, w, h)
    shp.shadow.inherit = False
    if fill is None:
        shp.fill.background()
    else:
        shp.fill.solid(); shp.fill.fore_color.rgb = fill
    if line is None:
        shp.line.fill.background()
    else:
        shp.line.color.rgb = line; shp.line.width = Pt(line_w)
    return shp


def set_text(shape, text, size=18, color=BODY, bold=False, italic=False,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP, font=BODY_FONT):
    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Pt(6); tf.margin_right = Pt(6)
    tf.margin_top = Pt(3); tf.margin_bottom = Pt(3)
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run(); r.text = text
    f = r.font
    f.size = Pt(size); f.bold = bold; f.italic = italic
    f.color.rgb = color; f.name = font
    return tf


def logo(slide, on_blue=True):
    """InVitria wordmark stand-in, top-right per brand layout."""
    lb = add_box(slide, Inches(10.93), Inches(0.12), Inches(2.2), Inches(0.55))
    set_text(lb, "InVitria®", size=18, bold=True,
             color=(WHITE if on_blue else INV_BLUE),
             align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE, font=TITLE_FONT)


def header(slide, title, accent=INV_GREEN, count_label=None):
    """Content-slide header: InVitria Blue fill, white Montserrat title,
    green accent rule, wordmark top-right."""
    add_box(slide, 0, 0, SW, Inches(0.92), fill=INV_BLUE)
    add_box(slide, 0, Inches(0.92), SW, Inches(0.07), fill=INV_GREEN)
    tb = add_box(slide, Inches(0.5), 0, Inches(9.5), Inches(0.92))
    set_text(tb, title, size=30, color=WHITE, bold=True,
             anchor=MSO_ANCHOR.MIDDLE, font=TITLE_FONT)
    logo(slide, on_blue=True)
    if count_label:
        cb = add_box(slide, Inches(10.93), Inches(1.08), Inches(2.0), Inches(0.46),
                     fill=INV_GREEN)
        set_text(cb, count_label, size=14, color=WHITE, bold=True,
                 align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, font=BODY_FONT)


def subhead(slide, text, left, top, width, fill=INV_BLUE):
    """Section header band: InVitria Blue fill, white text, green underline rule."""
    add_box(slide, left, top, width, Inches(0.45), fill=fill)
    set_text(add_box(slide, left, top, width, Inches(0.45)), text,
             size=14, color=WHITE, bold=True, anchor=MSO_ANCHOR.MIDDLE,
             font=TITLE_FONT)
    add_box(slide, left, top + Inches(0.45), width, Inches(0.04), fill=INV_GREEN)


def detail_table(slide, rows, top=Inches(1.55), col_w=(2.7, 1.85, 8.28), fsize=12):
    """rows[0] is the header row. Brand: Arial Bold white on InVitria Blue header,
    alternating InVitria Gray / white body rows."""
    left = Inches(0.4)
    width = sum(Inches(c) for c in col_w)
    nrows = len(rows)
    tbl_h = SH - top - Inches(0.35)
    gf = slide.shapes.add_table(nrows, 3, left, top, width, tbl_h)
    table = gf.table
    table.first_row = True
    for j, w in enumerate(col_w):
        table.columns[j].width = Inches(w)
    for j, h in enumerate(rows[0]):
        c = table.cell(0, j)
        c.fill.solid(); c.fill.fore_color.rgb = INV_BLUE
        c.vertical_anchor = MSO_ANCHOR.MIDDLE
        c.margin_left = Pt(6); c.margin_right = Pt(6)
        c.margin_top = Pt(2); c.margin_bottom = Pt(2)
        p = c.text_frame.paragraphs[0]
        rn = p.add_run(); rn.text = h
        rn.font.size = Pt(fsize); rn.font.bold = True
        rn.font.color.rgb = WHITE; rn.font.name = BODY_FONT
    for i, row in enumerate(rows[1:], start=1):
        shade = INV_GRAY if i % 2 else WHITE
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
            rn.font.color.rgb = INV_BLUE if j == 0 else BODY
            rn.font.name = BODY_FONT
    return table


# ============ SLIDE 1 : TITLE (blue bg, white text, green accent) ============
s = prs.slides.add_slide(blank)
add_box(s, 0, 0, SW, SH, fill=INV_BLUE)
add_box(s, Inches(1.0), Inches(4.5), Inches(3.4), Inches(0.08), fill=INV_GREEN)
logo(s, on_blue=True)
tb = add_box(s, Inches(0.97), Inches(2.3), Inches(11.3), Inches(1.6))
set_text(tb, "Portfolio Pipeline Overview", size=44, color=WHITE, bold=True,
         font=TITLE_FONT)
sb = add_box(s, Inches(1.0), Inches(3.65), Inches(11.3), Inches(0.8))
set_text(sb, "Asset Development Status by Stage", size=22, color=INV_GRAY,
         font=TITLE_FONT)
tag = add_box(s, Inches(1.0), Inches(4.7), Inches(11.3), Inches(0.6))
set_text(tag, "Performance. Defined.", size=18, color=INV_GREEN, italic=True,
         bold=True, font=TITLE_FONT)
db = add_box(s, Inches(1.0), Inches(6.4), Inches(11.3), Inches(0.5))
set_text(db, "Team Review  |  June 2026", size=14,
         color=RGBColor(0x9F, 0xB6, 0xD4), font=BODY_FONT)


# ============ SLIDE 2 : OVERVIEW ============
s = prs.slides.add_slide(blank)
header(s, "Pipeline at a Glance", count_label="28 Assets")
stages = [
    ("Pre-Clinical", "6", INV_BLUE),
    ("Phase I", "11", INV_BLUE),
    ("Phase II", "1", INV_BLUE),
    ("Phase III", "1", INV_BLUE),
    ("Commercial\nPre-Mkt", "1", INV_GREEN),
    ("Commercial\nOn-Market", "4", INV_GREEN),
    ("Device\nPre-Mkt", "2", PURPLE),
    ("Device\nOn-Market", "3", PURPLE),
]
n = len(stages)
gap = Inches(0.18)
total_w = SW - Inches(0.8)
card_w = Emu(int((total_w - gap * (n - 1)) / n))
x = Inches(0.4)
top = Inches(1.75)
card_h = Inches(2.3)
for label, cnt, color in stages:
    add_box(s, x, top, card_w, Inches(0.55), fill=color)
    lb = add_box(s, x, top, card_w, Inches(0.55))
    set_text(lb, label, size=11, color=WHITE, bold=True,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, font=TITLE_FONT)
    add_box(s, x, top + Inches(0.55), card_w, card_h - Inches(0.55),
            fill=INV_GRAY, line=color)
    nb = add_box(s, x, top + Inches(0.6), card_w, card_h - Inches(0.6))
    set_text(nb, cnt, size=42, color=color, bold=True,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, font=TITLE_FONT)
    x = Emu(x + card_w + gap)

# narrative band (high-emphasis -> InVitria Blue)
nb = add_box(s, Inches(0.4), Inches(4.5), total_w, Inches(1.0), fill=INV_BLUE)
set_text(nb, "The portfolio is front-loaded in early development — 17 of 28 assets sit in "
             "pre-clinical / Phase I — with a mature commercial and device tail (10 assets) "
             "generating revenue or near market today.",
         size=15, color=WHITE, anchor=MSO_ANCHOR.MIDDLE, font=BODY_FONT)

# legend (brand palette)
leg = [("Therapeutics / Biologics", INV_BLUE),
       ("Commercial Products", INV_GREEN),
       ("Medical Devices / Tissue", PURPLE)]
lx = Inches(0.4)
ly = Inches(5.8)
for txt, col in leg:
    add_box(s, lx, ly + Inches(0.04), Inches(0.3), Inches(0.3), fill=col)
    t = add_box(s, lx + Inches(0.38), ly, Inches(3.6), Inches(0.4))
    set_text(t, txt, size=12, color=BODY, anchor=MSO_ANCHOR.MIDDLE, font=BODY_FONT)
    lx = Emu(lx + Inches(4.0))

note = add_box(s, Inches(0.4), Inches(6.35), total_w, Inches(0.9))
set_text(note, "Therapeutic clinical leaders: Celularity PAD-001 (Phase II) and DiscGenics "
               "IDCT (Phase III). Items flagged ⚠ require internal confirmation.",
         size=11, color=CAPTION, font=BODY_FONT)


# ============ SLIDE 3 : PRE-CLINICAL ============
s = prs.slides.add_slide(blank)
header(s, "Pre-Clinical", count_label="6 Assets")
rows = [
    ("Company", "Asset", "Description"),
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
detail_table(s, rows, fsize=12.5)


# ============ SLIDE 4 : PHASE I ============
s = prs.slides.add_slide(blank)
header(s, "Phase I", count_label="11 Programs")
rows = [
    ("Company", "Asset", "Description"),
    ("Calidi BioTherapeutics", "CLD-201",
     "First-in-class allogeneic adipose MSCs loaded with oncolytic vaccinia virus, dosed intratumorally. FDA Fast Track in soft-tissue sarcoma. (Glioblastoma per internal data)"),
    ("Calidi BioTherapeutics", "CLD-401",
     "Stem cell–based oncolytic virus delivery platform for solid tumors — Head & Neck cancer and NSCLC."),
    ("AstraZeneca", "AZD0754",
     "Autologous STEAP2-targeted CAR-T armored with dominant-negative TGF-βRII for metastatic prostate cancer (Phase I/II 'APOLLO')."),
    ("Modulation Therapeutics", "MTI-201",
     "Targeted alpha-particle radioligand (Actinium-225) directed at MC1R for metastatic uveal melanoma."),
    ("Stellular Bio", "STLR-201",
     "Allogeneic, scalable platelet-derived regenerative biologic (PRB) for Sjogren's-related dry eye / ocular surface disease."),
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
detail_table(s, rows, top=Inches(1.5), fsize=10.5)


# ============ SLIDE 5 : PHASE II & III ============
s = prs.slides.add_slide(blank)
header(s, "Phase II & Phase III", count_label="Clinical Leaders")

subhead(s, "PHASE II", Inches(0.4), Inches(1.55), Inches(12.5))
b = add_box(s, Inches(0.4), Inches(2.1), Inches(12.5), Inches(1.3), fill=INV_GRAY, line=INV_BLUE)
tf = b.text_frame; tf.word_wrap = True
tf.margin_left = Pt(10); tf.margin_top = Pt(8)
p = tf.paragraphs[0]; r = p.add_run(); r.text = "Celularity  —  PAD-001"
r.font.bold = True; r.font.size = Pt(18); r.font.color.rgb = INV_BLUE; r.font.name = TITLE_FONT
p2 = tf.add_paragraph(); r2 = p2.add_run()
r2.text = ("Placental-derived allogeneic cell therapy developed for critical limb ischemia / "
           "peripheral artery disease (PAD), leveraging Celularity's placental biomaterials and cell platform.")
r2.font.size = Pt(13); r2.font.color.rgb = BODY; r2.font.name = BODY_FONT

subhead(s, "PHASE III", Inches(0.4), Inches(3.7), Inches(12.5))
b = add_box(s, Inches(0.4), Inches(4.25), Inches(12.5), Inches(1.3), fill=INV_GRAY, line=INV_BLUE)
tf = b.text_frame; tf.word_wrap = True
tf.margin_left = Pt(10); tf.margin_top = Pt(8)
p = tf.paragraphs[0]; r = p.add_run()
r.text = "DiscGenics  —  IDCT (rebonuputemcel)  —  Lumbar Disc Degeneration"
r.font.bold = True; r.font.size = Pt(18); r.font.color.rgb = INV_BLUE; r.font.name = TITLE_FONT
p2 = tf.add_paragraph(); r2 = p2.add_run()
r2.text = ("Injectable allogeneic discogenic progenitor cell therapy for symptomatic lumbar "
           "degenerative disc disease — a single intradiscal injection intended to restore disc tissue.")
r2.font.size = Pt(13); r2.font.color.rgb = BODY; r2.font.name = BODY_FONT

# pull-quote callout (Montserrat Bold Italic, InVitria Green)
note = add_box(s, Inches(0.4), Inches(5.85), Inches(12.5), Inches(0.9))
set_text(note, "These two represent the portfolio's nearest-term clinical catalysts and most "
               "de-risked therapeutic programs.",
         size=16, color=INV_GREEN, bold=True, italic=True, font=TITLE_FONT)


# ============ SLIDE 6 : COMMERCIAL ============
s = prs.slides.add_slide(blank)
header(s, "Commercial Products", count_label="5 Assets")
subhead(s, "PRE-MARKET", Inches(0.4), Inches(1.5), Inches(12.5), fill=CAPTION)
detail_table(s, [
    ("Company", "Asset", "Description"),
    ("Leading Biology", "—",
     "Pre-market commercial product. Limited public detail — indication & status to confirm. ⚠"),
], top=Inches(2.05), fsize=12.5)
subhead(s, "ON-MARKET", Inches(0.4), Inches(3.0), Inches(12.5), fill=INV_GREEN)
detail_table(s, [
    ("Company", "Asset", "Description"),
    ("Gilead", "Trodelvy",
     "Trop-2–directed antibody-drug conjugate (sacituzumab govitecan); approved for metastatic triple-negative & HR+/HER2– breast cancer and urothelial cancer."),
    ("Merck", "ERVEBO",
     "FDA-approved live recombinant vaccine for prevention of Ebola virus disease (Zaire ebolavirus)."),
    ("AbbVie (Allergan Aesthetics)", "SkinMedica TNS",
     "Tissue Nutrient Solution growth-factor topical skincare line for anti-aging / skin rejuvenation."),
    ("UTAK Laboratories", "Utak",
     "Clinical & diagnostic reference standards and quality-control materials for laboratories. ⚠"),
], top=Inches(3.55), fsize=11.5)


# ============ SLIDE 7 : MEDICAL DEVICES ============
s = prs.slides.add_slide(blank)
header(s, "Medical Devices & Tissue", count_label="5 Assets")
subhead(s, "PRE-MARKET", Inches(0.4), Inches(1.5), Inches(12.5), fill=CAPTION)
detail_table(s, [
    ("Company", "Asset", "Description"),
    ("Allotex", "TransForm Corneal Allograft",
     "Acellular, laser-shaped donor-cornea inlay implanted to correct presbyopia (additive — no tissue removed). FDA IDE submitted 2025."),
    ("San Diego Eye Bank", "—",
     "Eye / corneal tissue bank supplying transplant-grade corneal tissue to surgeons."),
], top=Inches(2.05), fsize=12)
subhead(s, "ON-MARKET", Inches(0.4), Inches(3.8), Inches(12.5), fill=PURPLE)
detail_table(s, [
    ("Company", "Asset", "Description"),
    ("Lions VisionGift", "Halo 2",
     "E-beam-sterilized, shelf-stable, ready-to-use corneal / scleral / pericardium tissue grafts (no rehydration required)."),
    ("DefenAge", "DefenAge (x6)",
     "Defensin-based anti-aging skincare line (six products) built on proprietary Age-Repair Defensin technology."),
    ("Organogenesis", "Affinity",
     "Fresh, hypothermically stored amniotic membrane allograft for advanced & chronic wound care."),
], top=Inches(4.35), fsize=11.5)


# ============ SLIDE 8 : TO CONFIRM ============
s = prs.slides.add_slide(blank)
header(s, "Open Items / To Confirm")
items = [
    "Shattuck Labs – SL-325: asset code confirmed; included as Phase I per public data.",
    "Calidi CLD-201 vs CLD-401: public indications (sarcoma / TNBC / H&N) differ slightly from internal labels (glioblastoma / H&N + NSCLC) — align before sharing externally.",
    "Leading Biology: phase, indication and product details not publicly verifiable.",
    "Utak: assumed to be UTAK Laboratories (lab QC standards) — confirm this is the intended entity.",
    "CiRC Biosciences CBS-103: company's public lead programs are retinal; Parkinson's indication is per internal data.",
    "Missing asset names / indications: Allo Biotechnologies, EpiBone, VetStem, Vitro AlloRx indication.",
]
y = Inches(1.55)
for it in items:
    add_box(s, Inches(0.5), y + Inches(0.07), Inches(0.18), Inches(0.18), fill=INV_GREEN)
    tb = add_box(s, Inches(0.85), y, Inches(11.9), Inches(0.75))
    set_text(tb, it, size=14, color=BODY, font=BODY_FONT)
    y = Emu(y + Inches(0.82))

prs.save("Pipeline_Overview.pptx")
print("saved Pipeline_Overview.pptx (InVitria-branded)")
