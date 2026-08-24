# -*- coding: utf-8 -*-
"""Genereaza prezentarea PowerPoint pentru disertatia
„Terapia biologica in astmul sever" — Andra Nicolosu, UMF „Carol Davila", 2026.

Ruleaza mai intai genereaza_grafice.py, apoi acest script.
"""
import os
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

HERE = os.path.dirname(os.path.abspath(__file__))
GRAFICE = os.path.join(HERE, "grafice")
OUT_PPTX = os.path.join(HERE, "Nicolosu_Andra_Prezentare_Disertatie.pptx")

NAVY = RGBColor(0x1F, 0x38, 0x64)
TEAL = RGBColor(0x17, 0x70, 0x6E)
DARK = RGBColor(0x26, 0x2B, 0x35)
GRAY = RGBColor(0x5B, 0x63, 0x6F)
LIGHT = RGBColor(0xEF, 0xF3, 0xF8)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
ROSE = RGBColor(0xB4, 0x53, 0x6B)

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
FONT = "Calibri"

prs = Presentation()
prs.slide_width = SLIDE_W
prs.slide_height = SLIDE_H
BLANK = prs.slide_layouts[6]

slide_counter = {"n": 0}
TOTAL_PLACEHOLDER = "{TOTAL}"


def new_slide():
    slide_counter["n"] += 1
    return prs.slides.add_slide(BLANK)


def solid(shape, color):
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    shape.shadow.inherit = False
    return shape


def rect(slide, x, y, w, h, color):
    return solid(slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h), color)


def textbox(slide, x, y, w, h):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tb.text_frame.word_wrap = True
    return tb


def set_run(run, text, size, color=DARK, bold=False, italic=False, font=FONT):
    run.text = text
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.font.bold = bold
    run.font.italic = italic
    run.font.name = font


def para(tf, text, size, color=DARK, bold=False, italic=False, align=PP_ALIGN.LEFT,
         space_before=0, space_after=0, first=False, level=0, line_spacing=1.0):
    p = tf.paragraphs[0] if first else tf.add_paragraph()
    p.alignment = align
    p.level = level
    p.space_before = Pt(space_before)
    p.space_after = Pt(space_after)
    p.line_spacing = line_spacing
    set_run(p.add_run(), text, size, color, bold, italic)
    return p


def add_footer(slide, section):
    n = slide_counter["n"]
    if n == 1:
        return
    tb = textbox(slide, Inches(0.55), Inches(7.06), Inches(9.0), Inches(0.35))
    para(tb.text_frame, section, 10.5, GRAY, first=True)
    tb2 = textbox(slide, Inches(12.15), Inches(7.06), Inches(0.75), Inches(0.35))
    para(tb2.text_frame, f"{n} / {TOTAL_PLACEHOLDER}", 10.5, GRAY,
         align=PP_ALIGN.RIGHT, first=True)


def content_slide(title, section, kicker=None):
    slide = new_slide()
    rect(slide, 0, 0, Inches(0.18), SLIDE_H, NAVY)
    tb = textbox(slide, Inches(0.55), Inches(0.32), Inches(12.3), Inches(0.95))
    tf = tb.text_frame
    if kicker:
        para(tf, kicker, 13, TEAL, bold=True, first=True, space_after=2)
        para(tf, title, 28, NAVY, bold=True)
    else:
        para(tf, title, 28, NAVY, bold=True, first=True)
    rect(slide, Inches(0.57), Inches(1.32), Inches(1.55), Pt(3.2), TEAL)
    add_footer(slide, section)
    return slide


def bullets(slide, items, x=Inches(0.62), y=Inches(1.65), w=Inches(12.1),
            h=Inches(5.2), size=18, gap=10):
    tb = textbox(slide, x, y, w, h)
    tf = tb.text_frame
    first = True
    for item in items:
        if isinstance(item, tuple):
            level, text = item
        else:
            level, text = 0, item
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.space_after = Pt(gap if level == 0 else max(gap - 4, 2))
        p.space_before = Pt(0)
        p.line_spacing = 1.06
        marker = "\u25AA  " if level == 0 else "\u2013  "
        set_run(p.add_run(), marker, size if level == 0 else size - 2,
                TEAL if level == 0 else GRAY, bold=True)
        set_run(p.add_run(), text, size if level == 0 else size - 2,
                DARK if level == 0 else RGBColor(0x3A, 0x42, 0x4E))
    return tb


def picture(slide, name, x, y, w=None, h=None):
    return slide.shapes.add_picture(os.path.join(GRAFICE, name), x, y, w, h)


def caption(slide, text, x, y, w, size=12):
    tb = textbox(slide, x, y, w, Inches(0.4))
    para(tb.text_frame, text, size, GRAY, italic=True, align=PP_ALIGN.CENTER, first=True)


def style_table(table, col_widths, header_fill=NAVY, font_size=13):
    tbl = table._tbl
    # dezactiveaza banding-ul implicit
    tblPr = tbl.tblPr
    tblPr.set("bandRow", "0")
    tblPr.set("firstRow", "1")
    for i, wdt in enumerate(col_widths):
        table.columns[i].width = wdt
    for r_idx, row in enumerate(table.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.03)
            cell.margin_bottom = Inches(0.03)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            if r_idx == 0:
                cell.fill.fore_color.rgb = header_fill
            else:
                cell.fill.fore_color.rgb = WHITE if r_idx % 2 else LIGHT
            for p in cell.text_frame.paragraphs:
                p.alignment = PP_ALIGN.CENTER if c_idx > 0 else PP_ALIGN.LEFT
                for run in p.runs:
                    run.font.size = Pt(font_size)
                    run.font.name = FONT
                    run.font.color.rgb = WHITE if r_idx == 0 else DARK
                    if r_idx == 0:
                        run.font.bold = True


# ============================================================ 1. TITLU
slide = new_slide()
rect(slide, 0, 0, SLIDE_W, SLIDE_H, NAVY)
rect(slide, 0, Inches(1.62), SLIDE_W, Pt(2.2), TEAL)
rect(slide, 0, Inches(5.62), SLIDE_W, Pt(2.2), TEAL)

tb = textbox(slide, Inches(0.8), Inches(0.42), Inches(11.73), Inches(1.1))
tf = tb.text_frame
para(tf, "UNIVERSITATEA DE MEDICIN\u0102 \u0218I FARMACIE \u201eCAROL DAVILA\u201d DIN BUCURE\u0218TI",
     19, WHITE, bold=True, align=PP_ALIGN.CENTER, first=True, space_after=4)
para(tf, "FACULTATEA DE MEDICIN\u0102", 15, RGBColor(0xC9, 0xD6, 0xEA),
     align=PP_ALIGN.CENTER)

tb = textbox(slide, Inches(0.8), Inches(2.15), Inches(11.73), Inches(2.6))
tf = tb.text_frame
para(tf, "LUCRARE DE DISERTA\u021aIE", 17, RGBColor(0xC9, 0xD6, 0xEA),
     align=PP_ALIGN.CENTER, first=True, space_after=16)
para(tf, "TERAPIA BIOLOGIC\u0102 \u00CEN ASTMUL SEVER", 40, WHITE, bold=True,
     align=PP_ALIGN.CENTER)

tb = textbox(slide, Inches(0.9), Inches(5.85), Inches(6.6), Inches(1.35))
tf = tb.text_frame
para(tf, "Coordonator \u0219tiin\u021bific:  Prof. Dr. Claudia Toma", 15,
     WHITE, first=True, space_after=6)
para(tf, "\u00CEndrum\u0103tor \u0219tiin\u021bific:  \u0218. L. Dr. \u0218tefan Dumitrache-Rujinski",
     15, WHITE)

tb = textbox(slide, Inches(7.9), Inches(5.85), Inches(4.5), Inches(1.35))
tf = tb.text_frame
para(tf, "Absolvent:  Andra Nicolosu", 15, WHITE, bold=True,
     align=PP_ALIGN.RIGHT, first=True, space_after=6)
para(tf, "Bucure\u0219ti, 2026", 15, RGBColor(0xC9, 0xD6, 0xEA), align=PP_ALIGN.RIGHT)

# ============================================================ 2. PARTE GENERALA (1)
slide = content_slide("Astmul sever \u2013 o nevoie terapeutic\u0103 neacoperit\u0103",
                      "Terapia biologic\u0103 \u00een astmul sever", kicker="PARTEA GENERAL\u0102 (1)")
bullets(slide, [
    "Astmul bron\u0219ic \u2013 boal\u0103 inflamatorie cronic\u0103 a c\u0103ilor aeriene: "
    "~300 de milioane de persoane afectate global, ~1.000 de decese/zi, majoritatea evitabile",
    "Astmul sever \u2013 5\u201310% dintre pacien\u021bi, dar o pondere dispropor\u021bionat\u0103 "
    "a morbidit\u0103\u021bii, mortalit\u0103\u021bii \u0219i costurilor",
    (1, "exacerb\u0103ri frecvente, spitaliz\u0103ri repetate, sc\u0103derea calit\u0103\u021bii vie\u021bii"),
    "Necontrolat \u00een pofida dozelor mari de CSI-LABA corect administrate, "
    "dup\u0103 excluderea astmului \u201edificil de tratat\u201d (aderen\u021b\u0103, tehnic\u0103 inhalatorie, comorbidit\u0103\u021bi)",
    "Corticosteroizii orali \u2013 \u00eenc\u0103 frecvent utiliza\u021bi, cu efecte adverse "
    "importante la expunere cumulativ\u0103 (metabolice, cardiovasculare, osoase, psihiatrice)",
    "Direc\u021bie actual\u0103: medicin\u0103 de precizie \u2013 terapii \u021bintite care limiteaz\u0103 "
    "corticoterapia sistemic\u0103 (GINA 2025)",
], size=19)

# ============================================================ 3. PARTE GENERALA (2)
slide = content_slide("Inflama\u021bia de tip 2 \u0219i terapia biologic\u0103",
                      "Terapia biologic\u0103 \u00een astmul sever", kicker="PARTEA GENERAL\u0102 (2)")
bullets(slide, [
    "Endotipul T2-\u00eenalt (eozinofilic/alergic) \u2013 dominant \u00een astmul sever: "
    "citokinele IL-4, IL-5 \u0219i IL-13 produc eozinofilie, sintez\u0103 de IgE, "
    "hipersecre\u021bie de mucus \u0219i remodelare bron\u0219ic\u0103",
    "Biomarkeri care ghideaz\u0103 selec\u021bia terapiei biologice:",
    (1, "eozinofile sanguine \u2265150\u2013300 celule/\u03bcL \u2013 inflama\u021bie eozinofilic\u0103 activ\u0103"),
    (1, "FeNO >25\u201350 ppb \u2013 inflama\u021bie T2 activ\u0103 pe calea IL-13"),
    (1, "IgE total \u0219i specific \u2013 mecanism alergic, mediat de IgE"),
    (1, "polipoza nazal\u0103 (CRSwNP) \u2013 marker clinic al bolii T2 severe"),
    "Terapiile biologice (treapta 5 GINA): anti-IgE, anti-IL-5/IL-5R, "
    "anti-IL-4R\u03b1, anti-TSLP",
    "Beneficii demonstrate: reducerea exacerb\u0103rilor \u0219i a necesarului de "
    "corticosteroizi orali, ameliorarea func\u021biei pulmonare",
], size=19)

# ============================================================ 4. SCOP SI OBIECTIVE
slide = content_slide("Scopul \u0219i obiectivele lucr\u0103rii",
                      "Terapia biologic\u0103 \u00een astmul sever", kicker="PARTEA SPECIAL\u0102")
box = rect(slide, Inches(0.62), Inches(1.6), Inches(12.1), Inches(1.5), LIGHT)
tf = box.text_frame
box.text_frame.word_wrap = True
box.text_frame.margin_left = Inches(0.25)
box.text_frame.margin_right = Inches(0.25)
para(tf, "SCOP", 15, TEAL, bold=True, first=True, space_after=4)
para(tf, "Evaluarea eficacit\u0103\u021bii terapiei biologice la pacien\u021bii cu astm "
         "bron\u0219ic sever eozinofilic de tip 2 \u2013 impactul asupra func\u021biei "
         "respiratorii \u0219i a profilului inflamator, la 6 luni de tratament.",
     18, DARK, line_spacing=1.1)
bullets(slide, [
    "Analiza caracteristicilor demografice ale lotului studiat (sex, grupe de v\u00e2rst\u0103, mediu de provenien\u021b\u0103)",
    "Evaluarea evolu\u021biei parametrilor spirometrici (FEV\u2081, FVC, indicele Tiffeneau) dup\u0103 6 luni de tratament",
    "Evaluarea modific\u0103rilor biomarkerilor inflamatori (FeNO, eozinofilia periferic\u0103)",
    "Corelarea evolu\u021biei func\u021bionale cu r\u0103spunsul inflamator",
    "Analiza comparativ\u0103 a r\u0103spunsului terapeutic \u00een func\u021bie de sex",
], y=Inches(3.35), h=Inches(3.4), size=18, gap=9)

# ============================================================ 5. MATERIAL SI METODA (1)
slide = content_slide("Material \u0219i metod\u0103 (1) \u2013 designul studiului",
                      "Terapia biologic\u0103 \u00een astmul sever", kicker="PARTEA SPECIAL\u0102")
cards = [
    ("TIP DE STUDIU", "Observa\u021bional, retrospectiv, desf\u0103\u0219urat pe o perioad\u0103 de 12 luni"),
    ("LOT DE STUDIU", "19 pacien\u021bi cu astm bron\u0219ic sever eozinofilic de tip 2, "
                      "afla\u021bi \u00een tratament biologic; v\u00e2rsta medie 48,47 \u00b1 3,77 ani"),
    ("CENTRU", "Spitalul de Boli Infec\u021bioase \u0219i Pneumoftiziologie "
               "\u201eVictor Babe\u0219\u201d Craiova"),
    ("EVALU\u0102RI", "La momentul ini\u021bial \u0219i dup\u0103 6 luni de terapie biologic\u0103"),
]
y = Inches(1.65)
for title_c, body in cards:
    card = rect(slide, Inches(0.62), y, Inches(12.1), Inches(1.18), LIGHT)
    tf = card.text_frame
    tf.word_wrap = True
    tf.margin_left = Inches(0.25)
    tf.margin_right = Inches(0.25)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    para(tf, title_c, 13, TEAL, bold=True, first=True, space_after=3)
    para(tf, body, 17, DARK)
    y += Inches(1.34)

# ============================================================ 6. MATERIAL SI METODA (2)
slide = content_slide("Material \u0219i metod\u0103 (2) \u2013 date analizate \u0219i statistic\u0103",
                      "Terapia biologic\u0103 \u00een astmul sever", kicker="PARTEA SPECIAL\u0102")
bullets(slide, [
    "Date demografice: v\u00e2rst\u0103, sex, mediu de provenien\u021b\u0103",
    "Date clinice: simptomatologie respiratorie, frecven\u021ba exacerb\u0103rilor, severitatea astmului",
    "Date func\u021bionale respiratorii: spirometrie \u2013 FEV\u2081, FVC, indice Tiffeneau",
    "Markeri ai inflama\u021biei c\u0103ilor aeriene: FeNO",
    "Date biologice: hemoleucogram\u0103 (eozinofile, leucocite, trombocite, hemoglobin\u0103), PCR",
    "Date privind tratamentul antiasmatic \u0219i modific\u0103rile terapeutice pe parcursul urm\u0103ririi",
    "Analiz\u0103 statistic\u0103: SPSS \u0219i Microsoft Excel \u2013 statistic\u0103 descriptiv\u0103 "
    "(medie \u00b1 devia\u021bie standard), regresie liniar\u0103 multipl\u0103, matrice de corela\u021bie; "
    "prag de semnifica\u021bie p < 0,05",
], size=19)

# ============================================================ 7. REZULTATE (1) demografie
slide = content_slide("Rezultate (1) \u2013 caracteristicile lotului",
                      "Terapia biologic\u0103 \u00een astmul sever", kicker="PARTEA SPECIAL\u0102")
picture(slide, "demografie.png", Inches(0.55), Inches(1.75), w=Inches(7.0))
caption(slide, "Distribu\u021bia pacien\u021bilor \u00een func\u021bie de grupa de v\u00e2rst\u0103 \u0219i sex",
        Inches(0.55), Inches(6.35), Inches(7.0))
bullets(slide, [
    "Predominan\u021ba sexului feminin: 12 femei vs. 7 b\u0103rba\u021bi",
    "Concentrarea cazurilor \u00een intervalul 40\u201359 de ani, la ambele sexe",
    "Femeile \u2013 predominant din mediul urban (poluare atmosferic\u0103, trafic, alergeni de interior)",
    "B\u0103rba\u021bii \u2013 majoritar din mediul rural (praf organic, alergeni agricoli, expuneri ocupa\u021bionale)",
], x=Inches(7.85), y=Inches(2.0), w=Inches(5.0), h=Inches(4.6), size=17, gap=12)

# ============================================================ 8. REZULTATE (2) hematologie
slide = content_slide("Rezultate (2) \u2013 parametrii hematologici \u0219i inflama\u021bia sistemic\u0103",
                      "Terapia biologic\u0103 \u00een astmul sever", kicker="PARTEA SPECIAL\u0102")
rows = [
    ("Parametru", "Ini\u021bial", "La 6 luni", "p"),
    ("Hemoglobin\u0103 (g/dL)", "12,09 \u00b1 1,43", "12,89 \u00b1 1,15", "0,990"),
    ("Leucocite (\u00d710\u00b3/mL)", "8,56 \u00b1 1,43", "7,56 \u00b1 0,40", "0,007"),
    ("Trombocite (\u00d710\u00b3/mL)", "423,16 \u00b1 29,45", "335,00 \u00b1 20,68", "< 0,05"),
    ("Eozinofile (\u00d710\u00b3/mL)", "837,50 \u00b1 107,15", "39,47 \u00b1 40,29", "< 0,05"),
]
tbl_shape = slide.shapes.add_table(len(rows), 4, Inches(0.62), Inches(1.75),
                                   Inches(7.6), Inches(2.6))
table = tbl_shape.table
for r, row in enumerate(rows):
    for c, val in enumerate(row):
        table.cell(r, c).text = val
style_table(table, [Inches(2.7), Inches(1.75), Inches(1.75), Inches(1.4)], font_size=14)
caption(slide, "Parametrii hematologici la momentul ini\u021bial \u0219i la 6 luni",
        Inches(0.62), Inches(4.55), Inches(7.6))
bullets(slide, [
    "PCR \u2013 reducere semnificativ\u0103 la 6 luni, cu sc\u0103derea dispersiei \u2192 "
    "control mai bun al inflama\u021biei sistemice",
    "Sc\u0103derea semnificativ\u0103 a leucocitelor \u0219i trombocitelor \u2013 atenuarea statusului inflamator general",
    "Hemoglobina stabil\u0103 \u2013 f\u0103r\u0103 impact hematologic negativ al terapiei",
], x=Inches(8.5), y=Inches(2.0), w=Inches(4.4), h=Inches(4.5), size=16, gap=12)

# ============================================================ 9. REZULTATE (3) eozinofile
slide = content_slide("Rezultate (3) \u2013 eozinofilia periferic\u0103",
                      "Terapia biologic\u0103 \u00een astmul sever", kicker="PARTEA SPECIAL\u0102")
picture(slide, "eozinofile.png", Inches(0.8), Inches(1.7), h=Inches(4.6))
caption(slide, "Eozinofilele periferice la momentul ini\u021bial \u0219i la 6 luni",
        Inches(0.8), Inches(6.4), Inches(6.2))
bullets(slide, [
    "Reducere marcat\u0103: 837,50 \u2192 39,47 \u00d710\u00b3/mL (p < 0,05) \u2013 "
    "cea mai important\u0103 modificare biologic\u0103 din studiu",
    "Concordant\u0103 cu mecanismul de ac\u021biune al biologicelor \u2013 blocarea "
    "c\u0103ilor IL-5 / IL-4 / IL-13",
    "Sc\u0103derea aproape complet\u0103 a eozinofiliei \u2013 r\u0103spuns biologic robust, "
    "control eficient al inflama\u021biei de tip 2",
], x=Inches(7.5), y=Inches(2.1), w=Inches(5.3), h=Inches(4.4), size=17, gap=14)

# ============================================================ 10. REZULTATE (4) FeNO
slide = content_slide("Rezultate (4) \u2013 FeNO (inflama\u021bia bron\u0219ic\u0103 de tip 2)",
                      "Terapia biologic\u0103 \u00een astmul sever", kicker="PARTEA SPECIAL\u0102")
picture(slide, "feno.png", Inches(0.8), Inches(1.7), h=Inches(4.6))
caption(slide, "FeNO la momentul ini\u021bial \u0219i la 6 luni",
        Inches(0.8), Inches(6.4), Inches(6.2))
bullets(slide, [
    "Sc\u0103dere semnificativ\u0103: 40,53 \u2192 19,63 ppb (p < 0,05), "
    "sub pragul de 25 ppb al inflama\u021biei T2 active",
    "Reflect\u0103 diminuarea inflama\u021biei eozinofilice locale, la nivelul c\u0103ilor aeriene",
    "Evolu\u021bie concordant\u0103 cu sc\u0103derea eozinofilelor periferice \u2013 "
    "inhibarea eficient\u0103 a cascadei T2, at\u00e2t sistemic, c\u00e2t \u0219i bron\u0219ic",
], x=Inches(7.5), y=Inches(2.1), w=Inches(5.3), h=Inches(4.4), size=17, gap=14)

# ============================================================ 11. REZULTATE (5) spirometrie
slide = content_slide("Rezultate (5) \u2013 evolu\u021bia parametrilor spirometrici",
                      "Terapia biologic\u0103 \u00een astmul sever", kicker="PARTEA SPECIAL\u0102")
picture(slide, "spirometrie.png", Inches(0.62), Inches(1.75), w=Inches(7.4))
caption(slide, "Parametrii spirometrici la momentul ini\u021bial \u0219i la 6 luni",
        Inches(0.62), Inches(6.35), Inches(7.4))
bullets(slide, [
    "FEV\u2081: 68,42 \u2192 80,53% (p < 0,05) \u2013 reducerea obstruc\u021biei bron\u0219ice, "
    "ameliorare relevant\u0103 clinic",
    "Indice Tiffeneau: 63,17 \u2192 72,87% (p < 0,05) \u2013 confirm\u0103 ameliorarea "
    "componentei obstructive",
    "FVC stabil\u0103 (p = 0,242) \u2013 efect predominant asupra inflama\u021biei \u0219i "
    "obstruc\u021biei, nu asupra volumelor pulmonare globale",
], x=Inches(8.25), y=Inches(2.0), w=Inches(4.65), h=Inches(4.6), size=16, gap=14)

# ============================================================ 12. REZULTATE (6) regresie
slide = content_slide("Rezultate (6) \u2013 predictori ai evolu\u021biei la 6 luni",
                      "Terapia biologic\u0103 \u00een astmul sever", kicker="PARTEA SPECIAL\u0102")
rows = [
    ("Model (variabila dependent\u0103)", "Predictor principal", "\u03b2 (ES)", "R\u00b2", "Semnifica\u021bie"),
    ("FEV\u2081 la 6 luni", "FEV\u2081 ini\u021bial", "1,064 (0,201)", "0,800", "p < 0,001"),
    ("FVC la 6 luni", "\u2013 (niciun predictor semnificativ)", "\u2013", "0,502", "NS"),
    ("FeNO la 6 luni", "FeNO ini\u021bial (tendin\u021b\u0103)", "0,305 (0,149)", "0,389", "p < 0,10"),
]
tbl_shape = slide.shapes.add_table(len(rows), 5, Inches(0.62), Inches(1.8),
                                   Inches(12.1), Inches(2.1))
table = tbl_shape.table
for r, row in enumerate(rows):
    for c, val in enumerate(row):
        table.cell(r, c).text = val
style_table(table, [Inches(3.1), Inches(3.6), Inches(1.9), Inches(1.3), Inches(2.2)],
            font_size=14)
caption(slide, "Regresie liniar\u0103 multipl\u0103 \u2013 predic\u021bia parametrilor la 6 luni (N = 19)",
        Inches(0.62), Inches(4.1), Inches(12.1))
bullets(slide, [
    "FEV\u2081 ini\u021bial \u2013 predictor puternic \u0219i independent al FEV\u2081 la 6 luni: "
    "pacien\u021bii cu func\u021bie pulmonar\u0103 ini\u021bial\u0103 mai bun\u0103 men\u021bin valori superioare sub tratament",
    "Factorii demografici (sex, v\u00e2rst\u0103, mediu) \u2013 impact limitat, nesemnificativ statistic",
    "Argument pentru interven\u021bia precoce, \u00eenaintea instal\u0103rii limit\u0103rii fixe a fluxului aerian",
], y=Inches(4.7), h=Inches(2.2), size=17, gap=10)

# ============================================================ 13. REZULTATE (7) corelatii
slide = content_slide("Rezultate (7) \u2013 corela\u021bii \u00eentre inflama\u021bie \u0219i func\u021bia pulmonar\u0103",
                      "Terapia biologic\u0103 \u00een astmul sever", kicker="PARTEA SPECIAL\u0102")
picture(slide, "corelatii.png", Inches(0.62), Inches(1.8), w=Inches(7.8))
caption(slide, "Matricea de corela\u021bie \u2013 coeficien\u021bii r semnificativi",
        Inches(0.62), Inches(6.3), Inches(7.8))
bullets(slide, [
    "Eozinofilia ini\u021bial\u0103 crescut\u0103 se asociaz\u0103 cu func\u021bie pulmonar\u0103 "
    "mai redus\u0103 (r = \u22120,48) \u2013 inflama\u021bia eozinofilic\u0103 contribuie la obstruc\u021bie",
    "FEV\u2081 ini\u021bial \u2013 FEV\u2081 la 6 luni (r = 0,86): stabilitatea ierarhiei "
    "func\u021bionale \u00een timp",
    "FeNO \u2013 eozinofile la 6 luni (r = 0,55): coeren\u021b\u0103 biologic\u0103 \u00eentre "
    "inflama\u021bia sistemic\u0103 \u0219i cea bron\u0219ic\u0103",
], x=Inches(8.65), y=Inches(2.0), w=Inches(4.25), h=Inches(4.6), size=16, gap=14)

# ============================================================ 14. CONCLUZII (1)
slide = content_slide("Concluzii (1)", "Terapia biologic\u0103 \u00een astmul sever",
                      kicker="PARTEA SPECIAL\u0102")
concl1 = [
    ("1", "Terapia biologic\u0103 a determinat o ameliorare semnificativ\u0103 a func\u021biei "
          "respiratorii la 6 luni \u2013 cre\u0219terea FEV\u2081 \u0219i a indicelui Tiffeneau, "
          "cu FVC stabil\u0103."),
    ("2", "Inflama\u021bia de tip 2 s-a redus marcat \u2013 sc\u0103derea semnificativ\u0103 a FeNO "
          "\u0219i a eozinofilelor periferice confirm\u0103 eficacitatea terapiei asupra "
          "mecanismelor inflamatorii."),
    ("3", "Evolu\u021bia favorabil\u0103 a parametrilor func\u021bionali s-a corelat cu reducerea "
          "biomarkerilor inflamatori \u2013 rela\u021bie str\u00e2ns\u0103 \u00eentre controlul "
          "inflama\u021biei de tip 2 \u0219i ameliorarea func\u021biei pulmonare."),
]
y = Inches(1.75)
for num, text in concl1:
    circ = solid(slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.72), y + Inches(0.12),
                                        Inches(0.55), Inches(0.55)), TEAL)
    tf = circ.text_frame
    para(tf, num, 20, WHITE, bold=True, align=PP_ALIGN.CENTER, first=True)
    tb = textbox(slide, Inches(1.55), y, Inches(11.2), Inches(1.55))
    para(tb.text_frame, text, 19, DARK, first=True, line_spacing=1.12)
    y += Inches(1.65)

# ============================================================ 15. CONCLUZII (2)
slide = content_slide("Concluzii (2)", "Terapia biologic\u0103 \u00een astmul sever",
                      kicker="PARTEA SPECIAL\u0102")
concl2 = [
    ("4", "R\u0103spunsul terapeutic a fost comparabil la femei \u0219i b\u0103rba\u021bi \u2013 "
          "f\u0103r\u0103 diferen\u021be semnificative statistic \u00eentre sexe, la ini\u021biere "
          "sau \u00een evolu\u021bie."),
    ("5", "Monitorizarea integrat\u0103 \u2013 spirometrie \u0219i biomarkeri inflamatori \u2013 "
          "este esen\u021bial\u0103 pentru evaluarea r\u0103spunsului la terapia biologic\u0103 "
          "\u0219i managementul personalizat al astmului sever de tip 2."),
    ("6", "\u00CEn pofida limit\u0103rilor metodologice, terapia biologic\u0103 se confirm\u0103 "
          "ca op\u021biune eficient\u0103 pentru reducerea inflama\u021biei de tip 2 \u0219i "
          "\u00eembun\u0103t\u0103\u021birea func\u021biei respiratorii."),
]
y = Inches(1.75)
for num, text in concl2:
    circ = solid(slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.72), y + Inches(0.12),
                                        Inches(0.55), Inches(0.55)), TEAL)
    tf = circ.text_frame
    para(tf, num, 20, WHITE, bold=True, align=PP_ALIGN.CENTER, first=True)
    tb = textbox(slide, Inches(1.55), y, Inches(11.2), Inches(1.55))
    para(tb.text_frame, text, 19, DARK, first=True, line_spacing=1.12)
    y += Inches(1.65)

# ============================================================ 16. LIMITE / PERSPECTIVE
slide = content_slide("Limite \u0219i perspective", "Terapia biologic\u0103 \u00een astmul sever",
                      kicker="PARTEA SPECIAL\u0102")
box = rect(slide, Inches(0.62), Inches(1.7), Inches(5.9), Inches(4.9), LIGHT)
tf = box.text_frame
tf.word_wrap = True
tf.margin_left = Inches(0.28)
tf.margin_right = Inches(0.28)
tf.margin_top = Inches(0.22)
tf.vertical_anchor = MSO_ANCHOR.TOP
para(tf, "LIMITE", 16, ROSE, bold=True, first=True, space_after=10)
for t in [
    "Dimensiunea redus\u0103 a lotului (N = 19) \u2013 putere statistic\u0103 limitat\u0103",
    "Caracterul retrospectiv al studiului",
    "Perioada de urm\u0103rire de doar 6 luni",
    "Generalizarea rezultatelor \u2013 limitat\u0103 (un singur centru)",
]:
    p = tf.add_paragraph()
    p.space_after = Pt(10)
    p.line_spacing = 1.1
    set_run(p.add_run(), "\u25AA  ", 17, ROSE, bold=True)
    set_run(p.add_run(), t, 17, DARK)
box = rect(slide, Inches(6.82), Inches(1.7), Inches(5.9), Inches(4.9), LIGHT)
tf = box.text_frame
tf.word_wrap = True
tf.margin_left = Inches(0.28)
tf.margin_right = Inches(0.28)
tf.margin_top = Inches(0.22)
tf.vertical_anchor = MSO_ANCHOR.TOP
para(tf, "PERSPECTIVE / RECOMAND\u0102RI", 16, TEAL, bold=True, first=True, space_after=10)
for t in [
    "Studii prospective, multicentrice, pe loturi extinse",
    "Urm\u0103rire pe termen lung (\u226512 luni) \u2013 durabilitatea r\u0103spunsului",
    "Identificarea predictorilor de r\u0103spuns \u2013 ini\u021bierea precoce a terapiei",
    "Monitorizare integrat\u0103 de rutin\u0103: spirometrie + FeNO + eozinofile",
]:
    p = tf.add_paragraph()
    p.space_after = Pt(10)
    p.line_spacing = 1.1
    set_run(p.add_run(), "\u25AA  ", 17, TEAL, bold=True)
    set_run(p.add_run(), t, 17, DARK)

# ============================================================ 17. BIBLIOGRAFIE
slide = content_slide("Bibliografie selectiv\u0103", "Terapia biologic\u0103 \u00een astmul sever")
refs = [
    "Global Initiative for Asthma. 2025 GINA Strategy Report. ginasthma.org, 2025.",
    "Gyawali B, Georas SN, Khurana S. Biologics in severe asthma: a state-of-the-art review. "
    "Eur Respir Rev 2025;34.",
    "Xiao Q, Huang Y, Xue B, Wang M. The efficacy and safety of biologics for patients with severe "
    "asthma: an umbrella review of systematic reviews and meta-analyses. Front Med 2025;12.",
    "Sun B, Shen K, Zhao R, et al. Precision medicine for severe asthma \u2013 biological targeted "
    "therapy. Int Immunopharmacol 2024;134.",
    "Rogers L, Jesenak M, Bjermer L, et al. Biologics in severe asthma: a pragmatic approach for "
    "choosing the right treatment for the right patient. Respir Med 2023;218.",
    "Song P, Adeloye D, Salim H, et al. Global, regional, and national prevalence of asthma in 2019: "
    "a systematic analysis and modelling study. J Glob Health 2022;12.",
    "Holguin F, Cardet JC, Chung KF, et al. Management of severe asthma: a European Respiratory "
    "Society/American Thoracic Society guideline. Eur Respir J 2020;55.",
    "C\u00f4t\u00e9 A, Godbout K, Boulet LP. The management of severe asthma in 2020. "
    "Biochem Pharmacol 2020;179.",
]
tb = textbox(slide, Inches(0.62), Inches(1.65), Inches(12.1), Inches(5.2))
tf = tb.text_frame
for i, ref in enumerate(refs):
    p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
    p.space_after = Pt(10)
    p.line_spacing = 1.08
    set_run(p.add_run(), f"{i + 1}. ", 15, TEAL, bold=True)
    set_run(p.add_run(), ref, 15, DARK)

# ============================================================ 18. MULTUMIRI
slide = new_slide()
rect(slide, 0, 0, SLIDE_W, SLIDE_H, NAVY)
rect(slide, 0, Inches(3.05), SLIDE_W, Pt(2.2), TEAL)
tb = textbox(slide, Inches(0.8), Inches(3.3), Inches(11.73), Inches(1.4))
para(tb.text_frame, "V\u0103 mul\u021bumesc pentru aten\u021bie!", 44, WHITE, bold=True,
     align=PP_ALIGN.CENTER, first=True)
rect(slide, 0, Inches(4.62), SLIDE_W, Pt(2.2), TEAL)

# ---- completeaza numarul total de slide-uri in footere
total = str(slide_counter["n"])
for slide in prs.slides:
    for shape in slide.shapes:
        if shape.has_text_frame:
            for p in shape.text_frame.paragraphs:
                for run in p.runs:
                    if TOTAL_PLACEHOLDER in run.text:
                        run.text = run.text.replace(TOTAL_PLACEHOLDER, total)

prs.save(OUT_PPTX)
print(f"Prezentare salvata: {OUT_PPTX} ({slide_counter['n']} slide-uri)")
