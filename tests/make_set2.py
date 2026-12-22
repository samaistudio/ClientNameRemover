#!/usr/bin/env python
"""Blind held-out test set. All companies, people and towns are invented.
usage: make_heldout.py OUTDIR [ANSWERS_JSON] [--full]   (default OUTDIR/answers.json)
Default is the core set; --full plants every variant. Ids are the same in both sets."""
import sys, os, io, json, zipfile, hashlib, datetime
from lxml import etree
from PIL import Image as PI, ImageDraw, ImageFont

FULL = "--full" in sys.argv; sys.argv = [a for a in sys.argv if a != "--full"]
OUT = sys.argv[1]; os.makedirs(OUT, exist_ok=True)
ANS = sys.argv[2] if len(sys.argv) > 2 else os.path.join(OUT, "answers.json")
DECK, X1, X2, P1, P2 = ("steering_deck.pptx", "spend_baseline.xlsx", "supplier_master.xlsx",
                        "final_report.pdf", "contract_review.pdf")
items, stay = [], []
PRE = {DECK: "D", X1: "S", X2: "M", P1: "R", P2: "C"}

# variants left out of the core set: id -> neutral text planted instead
SKIP = {} if FULL else {
 "D03": "Einkaufsoptimierung 2026", "D06": "Logo 1", "D07": "Leiterin Einkauf", "D10": "Elektronikteile", "D11": "Spritzguss", "D13": "Top-Lieferanten",
 "D15": "Rohdaten", "D21": "Kartonagen", "D22": "Stanzteile", "D28": "rund 200 Mio. EUR", "D29": "viele Mitarbeitende", "D32": "Datenraum öffnen",
 "D33": "mailto:info@projekt.example", "D35": "Entwurf", "D37": "Backup: Verhandlung", "D39": "ENDE", "D43": "Lenkungskreis Mai 2026",
 "D44": "Project team", "D45": "einkauf; guss", "D47": "Projektteam",
 "S11": "Reviewer", "S13": "Ansprechpartner Einkauf", "S14": "Kopie", "S16": "Volumen 2025", "S17": "Gussteile", "S18": "Elektronikteile", "S19": "Kunststoffteile",
 "S22": "Nur freigegebene Werte", "S24": "Bonus 2 Prozent", "S26": "Einkaufsvolumen nach Lieferant", "S27": "Konto 70011 = Kartonagen", "S29": 0,
 "S32": "Baseline", "S34": "Konzerneinkauf",
 "M05": "folgt", "M06": "Elektroniklieferant", "M10": "Angebot öffnen", "M13": "Maker of stage lift gearboxes", "M15": 0, "M16": "Revenue grew in 2025",
 "M17": "Headquartered in Germany", "M19": "Region Nord", "M20": "Druck: Einkauf", "M21": "Project team", "M22": "Stammdatenabzug, Stand Mai",
 "R02": "Procurement review", "R07": "die Einkaufsleitung", "R08": "dem Controlling", "R13": "many employees", "R15": "der Kleinstadt",
 "R17": "The delivery performance", "R20": "Name", "R22": "https://files.projekt.example/ppap",
 "C01": "the buyer", "C06": "Reviewer", "C09": "vielen Beschäftigten", "C10": "on request", "C11": "Supplier of revolving stage drives", "C14": "Layer 2",
 "C16": "Exemplar 2", "C17": "Pruefer: NN", "C18": "https://www.projekt.example/agb", "C19": "Hotline auf Anfrage", "C21": "Angebotsnummer folgt",
 "C24": "Sonderrabatt", "C25": "Vertragsprüfung"}
STAY_SKIP = () if FULL else (3, 13, 15, 18, 21, 25, 32, 37)
count = {}; nstay = [0]
def T(f, place, s, ident, type="direct", unfair=False, note="", strings=None, **extra):
    """register one planted occurrence, return the text to plant"""
    count[f] = count.get(f, 0) + 1; id_ = f"{PRE[f]}{count[f]:02d}"
    if id_ in SKIP: return SKIP[id_]
    it = {"id": id_, "file": f, "place": place, "type": type,
          "strings": [s] if strings is None else strings, "unfair": unfair, "note": note, "identifier": ident}
    it.update(extra); items.append(it); return s
def N(f, sheet, cell, value, note):
    return T(f, f"numeric cell {sheet}!{cell}", value, str(value), "indirect", note=note, strings=[], cell_value=value, sheet=sheet, cell=cell)
def K(f, s):
    if nstay[0] not in STAY_SKIP: stay.append({"file": f, "text": s})
    nstay[0] += 1; return s

import reportlab
VERA = os.path.join(os.path.dirname(reportlab.__file__), "fonts", "Vera.ttf")
def logo(text, color, sub=""):
    im = PI.new("RGB", (640, 180), "white"); d = ImageDraw.Draw(im)
    F = lambda s: ImageFont.truetype(VERA, s)
    d.rectangle((8, 8, 632, 172), outline=color, width=8)
    size = 80
    while d.textlength(text, font=F(size)) > 570: size -= 2
    d.text((34, 40), text, fill=color, font=F(size))
    d.text((34, 130), sub, fill="gray", font=F(24))
    b = io.BytesIO(); im.save(b, "PNG"); return b.getvalue()
def pic(f, place, png, ident, unfair, note):
    T(f, place, "", ident, "picture", unfair, note, strings=[], image_sha256=hashlib.sha256(png).hexdigest())

# stroke font for names that exist only as lines (unit box, y down)
G = {"A": [[(0,1),(.5,0),(1,1)],[(.2,.6),(.8,.6)]], "E": [[(1,0),(0,0),(0,1),(1,1)],[(0,.5),(.8,.5)]],
     "F": [[(1,0),(0,0),(0,1)],[(0,.5),(.8,.5)]], "H": [[(0,0),(0,1)],[(1,0),(1,1)],[(0,.5),(1,.5)]],
     "K": [[(0,0),(0,1)],[(1,0),(0,.5),(1,1)]], "L": [[(0,0),(0,1),(1,1)]], "M": [[(0,1),(0,0),(.5,.6),(1,0),(1,1)]],
     "N": [[(0,1),(0,0),(1,1),(1,0)]], "O": [[(0,0),(1,0),(1,1),(0,1),(0,0)]],
     "R": [[(0,1),(0,0),(1,0),(1,.5),(0,.5),(1,1)]], "T": [[(0,0),(1,0)],[(.5,0),(.5,1)]]}
def strokes(word, x, y, w, h, gap):
    for i, c in enumerate(word):
        for line in G[c]:
            yield [(x + i*(w+gap) + px*w, y + py*h) for px, py in line]

def zip_edit(path, fn):
    """fn(name, bytes) -> bytes"""
    with zipfile.ZipFile(path) as z: parts = [(i.filename, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, b in parts: z.writestr(n, fn(n, b))
NOW = datetime.datetime(2026, 5, 18, 9, 30)
BLUE, RED, GREEN = "#1f4e79", "#a03020", "#2d6a4f"

# =============================================================== PPTX
def make_pptx():
    from pptx import Presentation
    from pptx.util import Inches as I, Pt
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.dml.color import RGBColor
    from pptx.opc.package import Part
    from pptx.opc.packuri import PackURI
    from pptx.oxml.shapes.autoshape import CT_Shape
    from pptx.shapes.autoshape import Shape
    import openpyxl
    f = DECK; prs = Presentation(); pk = prs.part.package
    R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
    lay = prs.slide_layouts[5]
    def tb(shapes, x, y, w, h, *paras, size=16):
        if hasattr(shapes, "add_textbox"): t = shapes.add_textbox(I(x), I(y), I(w), I(h))
        else:  # master and layout have no add_textbox
            sp = CT_Shape.new_textbox_sp(90, "TextBox 89", I(x), I(y), I(w), I(h)); shapes._spTree.append(sp); t = Shape(sp, shapes)
        tf = t.text_frame; tf.word_wrap = True
        for i, p in enumerate(paras):
            para = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            for r in ([p] if isinstance(p, str) else p):
                run = para.add_run(); run.text = r; run.font.size = Pt(size)
        return t
    def slide(title):
        s = prs.slides.add_slide(lay); s.shapes.title.text = title
        s.shapes.title.text_frame.paragraphs[0].runs[0].font.size = Pt(26); return s
    # master and layout
    tb(prs.slide_master.shapes, .3, 7.05, 6, .35, T(f, "slide master text", "Vertraulich | Tannhöfer Antriebstechnik GmbH", "Tannhöfer Antriebstechnik GmbH"), size=9)
    tb(lay.shapes, 6.4, 7.05, 3.4, .35, T(f, "slide layout text", "Lenkungskreis THA-Einkauf 2026", "THA", note="abbreviation, only on the layout"), size=9)
    # 1
    s = slide(T(f, "slide 1 title", "Einkaufsoptimierung bei der Tannhöfer Antriebstechnik", "Tannhöfer Antriebstechnik"))
    png = logo("TANNHÖFER", BLUE, "Antriebstechnik seit 1931")
    p = s.shapes.add_picture(io.BytesIO(png), I(6.6), I(.1), I(3))
    pic(f, "slide 1 logo picture", png, "Tannhöfer", False, "name in pixels, alt text of the same picture names it too")
    p._element.nvPicPr.cNvPr.set("descr", T(f, "slide 1 alt text of logo", "Logo der Firma Tannhöfer, blauer Rahmen", "Tannhöfer"))
    p.name = T(f, "slide 1 shape name (selection pane)", "Logo_Tannhoefer_RGB", "Tannhoefer", "metadata")
    tb(s.shapes, .6, 2, 8.5, 2.5, "Steering committee, 18 May 2026",
       "Sponsor: " + T(f, "slide 1 body", "Dr. Annegret Wiesenkötter, Leiterin Einkauf", "Annegret Wiesenkötter"),
       K(f, "Procurement savings are usually realised within twelve months"),
       K(f, "NOTE THAT ALL PRICES ARE NET"))
    s.notes_slide.notes_text_frame.text = ("Begrüßung. " + T(f, "slide 1 speaker notes", "Jörn Habelitz möchte die Folie nicht zeigen", "Jörn Habelitz") +
        ". " + K(f, "Bitte pünktlich beginnen und die Agenda kurz halten") + ".")
    # 2 chart
    s = slide("Spend by supplier, FY 2025")
    cd = CategoryChartData()
    cd.categories = [T(f, "slide 2 chart category", "Krellmann (Guss)", "Krellmann"), T(f, "slide 2 chart category", "Voltabrück (E-Teile)", "Voltabrück"),
                     T(f, "slide 2 chart category", "Orsovia (Spritzguss)", "Orsovia"), K(f, "Übrige Lieferanten")]
    cd.add_series(T(f, "slide 2 chart series name", "THA-Volumen in Mio. EUR", "THA"), (11.8, 9.3, 6.1, 14.2))
    cd.add_series("Benchmark", (10.9, 8.8, 5.7, 14.0))
    ch = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, I(.6), I(1.6), I(8.6), I(4.6), cd).chart
    ch.has_legend = True; ch.has_title = True
    ch.chart_title.text_frame.text = T(f, "slide 2 chart title", "Top-Lieferanten der Tannhöfer Gruppe", "Tannhöfer")
    xp = ch.part.chart_workbook.xlsx_part; wb = openpyxl.load_workbook(io.BytesIO(xp.blob))
    ws = wb.active; ws["H20"] = T(f, "slide 2 embedded chart workbook, cell H20 outside chart range", "Quelle: SAP-Export Silberdistel und Pellwitz", "Silberdistel, Pellwitz", note="never visible on the slide")
    w2 = wb.create_sheet("Rohdaten"); w2.sheet_state = "hidden"
    w2["A1"] = T(f, "slide 2 embedded chart workbook, hidden sheet", "Rohdaten Werk Niederwaldungen", "Niederwaldungen", "indirect", note="town")
    b = io.BytesIO(); wb.save(b); xp._blob = b.getvalue()
    tb(s.shapes, .6, 6.3, 8.5, .6, K(f, "Der Weltmarkt für Stahl bleibt volatil"), size=12)
    # 3 split runs, compounds
    s = slide("Ausgangslage")
    tb(s.shapes, .6, 1.6, 8.6, 4.5,
       ["Die ", "Tann", "höf", "er", " Produktlinien wachsen weiter."],
       "Der " + T(f, "slide 3 body, adjective", "Tannhöfersche Lagerbestand", "Tannhöfer", note="German adjective form") + " ist zu hoch.",
       T(f, "slide 3 body, compound", "Krellmannlieferungen kommen verspätet", "Krellmann", note="closed compound"),
       "Wegen " + T(f, "slide 3 body, genitive", "Voltabrücks Preiserhöhung", "Voltabrück", note="genitive s") + " sind Gespräche nötig.",
       T(f, "slide 3 body, soft hyphen", "Krell\u00admann und Partner", "Krellmann", note="soft hyphen U+00AD inside the name"),
       K(f, "Tannenholz für Transportkisten wird knapp"),
       K(f, "Die Brücke zwischen Einkauf und Produktion fehlt"))
    T(f, "slide 3 body, name split into 3 runs", "Tannhöfer Produktlinien", "Tannhöfer", note="runs: Tann|höf|er")
    # 4 table, groups
    s = slide("Lieferantenbewertung")
    tab = s.shapes.add_table(4, 3, I(.6), I(1.5), I(8.6), I(2)).table
    rows = [("Lieferant", "Bewertung", "Kommentar"),
            (T(f, "slide 4 table cell", "Silberdistel Verpackungen KG", "Silberdistel Verpackungen KG"), "B", K(f, "Verpackungen ohne Kunststoff bevorzugt")),
            (T(f, "slide 4 table cell, ampersand", "Pellwitz & Sohn", "Pellwitz & Sohn"), "C", K(f, "Zertifiziert nach ISO 9001")),
            (T(f, "slide 4 table cell, abbreviation", "VBE (Rahmenvertrag)", "VBE", note="abbreviation of Voltabrück Elektronik"), "A", "Zwei Werke")]
    for r, row in enumerate(rows):
        for c, v in enumerate(row): tab.cell(r, c).text = v
    g = s.shapes.add_group_shape(); tb(g.shapes, .6, 4.2, 4, .5, "Kernteam"); g2 = g.shapes.add_group_shape()
    tb(g2.shapes, .6, 4.8, 4, .5, T(f, "slide 4 nested group shape", "Fenna Ostrelow (Orsovia-Betreuung)", "Fenna Ostrelow, Orsovia"))
    v = tb(s.shapes, 8.2, 3.9, .8, 2.9, T(f, "slide 4 vertical text (vert270)", "Pilotwerk Niederwaldungen", "Niederwaldungen", "indirect", note="town, vertical text"))
    v._element.txBody.bodyPr.set("vert", "vert270")
    tb(s.shapes, .6, 5.9, 2.2, .5, "Reserve: Pell"); tb(s.shapes, 2.75, 5.9, 3.5, .5, T(f, "slide 4, name split over two text boxes", "witz und Sohn, Los 4", "Pellwitz", unfair=True, note="box 1 ends with 'Pell', box 2 starts with 'witz'"))
    # 5 indirect + vector
    s = slide("Unternehmensprofil des Kunden")
    tb(s.shapes, .6, 1.6, 8.6, 2.8,
       "Der Kunde ist " + T(f, "slide 5 body, superlative", "Weltmarktführer für Bühnenhubgetriebe", "Weltmarktführer für Bühnenhubgetriebe", "indirect", note="superlative statement"),
       "Umsatz 2025: " + T(f, "slide 5 body, revenue", "184,6372 Mio. EUR", "184,6372 Mio.", "indirect", note="exact revenue"),
       "Belegschaft: " + T(f, "slide 5 body, headcount", "1.243 Mitarbeitende", "1.243", "indirect", note="headcount"),
       K(f, "Mindestabnahme 1.250 Stück je Abruf"), K(f, "Artikelgruppe 184 bleibt unverändert"))
    tb(s.shapes, .6, 4.5, 5, .4, "Gesetzter Gießereipartner:", size=12)
    fb = None
    for ln in strokes("KRELLMANN", 700000, 4600000, 230000, 420000, 90000):
        ln = [(int(a), int(b_)) for a, b_ in ln]
        if fb is None: fb = s.shapes.build_freeform(*ln[0])
        else: fb.move_to(*ln[0])
        fb.add_line_segments(ln[1:], close=False)
    fr = fb.convert_to_shape(); fr.fill.background(); fr.name = "Freeform 7"
    T(f, "slide 5 freeform outline", "", "Krellmann", "picture", True, "name drawn only as vector lines (shape 'Freeform 7')", strings=[], shape_name="Freeform 7")
    # 6 links, offslide, white
    s = slide("Next steps and contacts")
    t = tb(s.shapes, .6, 1.6, 8.6, 1.6, "Data room", "Mail to the category lead", K(f, "Kick-off workshop with the category team in week 23"))
    h = t.text_frame.paragraphs[0].runs[0].hyperlink
    h.address = T(f, "slide 6 hyperlink target", "https://dataroom.tannhoefer.example/einkauf", "tannhoefer.example", note="visible text is neutral")
    h._hlinkClick.set("tooltip", T(f, "slide 6 hyperlink tooltip", "Datenraum Tannhöfer öffnen", "Tannhöfer"))
    t.text_frame.paragraphs[1].runs[0].hyperlink.address = T(f, "slide 6 mailto target", "mailto:j.habelitz@tannhoefer.example", "Habelitz, tannhoefer.example")
    tb(s.shapes, 11.5, 2, 4, .6, T(f, "slide 6 off-slide text box", "Altangebot Orsovia Kunststoffe s.r.o.", "Orsovia Kunststoffe s.r.o.", note="right of the slide edge"))
    w = tb(s.shapes, .6, 6.2, 6, .4, T(f, "slide 6 white text on white", "Entwurf für A. Wiesenkoetter", "Wiesenkoetter", note="umlaut spelled oe, invisible"), size=10)
    w.text_frame.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    png = logo("ORSOVIA", GREEN, "plast"); s.shapes.add_picture(io.BytesIO(png), I(6.8), I(4.6), I(2.4))._element.nvPicPr.cNvPr.set("descr", "Bild 3")
    pic(f, "slide 6 picture without telling alt text", png, "Orsovia", True, "name only in pixels, alt text is 'Bild 3'")
    # 7 hidden
    s = slide(T(f, "slide 7 (hidden) title", "Backup: Verhandlung Krellmann Guss GmbH", "Krellmann Guss GmbH", note="hidden slide")); s._element.set("show", "0")
    tb(s.shapes, .6, 1.6, 8.6, 2, "Zielpreis minus 6 Prozent", K(f, "Gusseisen EN-GJL-250 als Referenzwerkstoff"))
    s.notes_slide.notes_text_frame.text = T(f, "slide 7 (hidden) speaker notes, nickname", "Die Tannis wollen nicht wechseln", "Tannis", note="nickname of the client staff")
    # 8
    s = slide("Zusammenfassung")
    tb(s.shapes, .6, 1.6, 8.6, 2, K(f, "Drei Hebel: Bündelung, Spezifikation, Zahlungsziel"),
       T(f, "slide 8 body, upper case with nbsp", "TANNHÖFER\u00a0GRUPPE", "TANNHÖFER", note="non-breaking space"))
    # comments (legacy) on slide 3
    P = "http://schemas.openxmlformats.org/presentationml/2006/main"
    auth = T(f, "comment author", "Miroslav Brčanek", "Miroslav Brčanek", "metadata")
    ca = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:cmAuthorLst xmlns:p="{P}"><p:cmAuthor id="0" name="{auth}" initials="MB" lastIdx="1" clrIdx="0"/></p:cmAuthorLst>'
    ct = T(f, "slide 3 comment text", "Zahlen mit Pellwitz abgleichen, bevor Tannhofer sie sieht", "Pellwitz, Tannhofer", note="umlaut dropped")
    cm = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:cmLst xmlns:p="{P}"><p:cm authorId="0" dt="2026-05-11T10:00:00.000" idx="1"><p:pos x="120" y="140"/><p:text>{ct}</p:text></p:cm></p:cmLst>'
    CT = "application/vnd.openxmlformats-officedocument."
    prs.part.relate_to(Part(PackURI("/ppt/commentAuthors.xml"), CT+"presentationml.commentAuthors+xml", pk, ca.encode()), R+"commentAuthors")
    prs.slides[2].part.relate_to(Part(PackURI("/ppt/comments/comment1.xml"), CT+"presentationml.comments+xml", pk, cm.encode()), R+"comments")
    # sections
    ids = [x.get("id") for x in prs.slides._sldIdLst]
    sec = T(f, "section name", "Teil 2 Voltabrueck", "Voltabrueck", "metadata", note="umlaut spelled ue")
    p14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
    mk = lambda name, gid, L: f'<p14:section name="{name}" id="{{{gid}}}"><p14:sldIdLst>' + "".join(f'<p14:sldId id="{i}"/>' for i in L) + '</p14:sldIdLst></p14:section>'
    ext = f'<p:ext xmlns:p="{P}" uri="{{521415D9-36F7-43E2-AB2F-B90AF26B5E84}}"><p14:sectionLst xmlns:p14="{p14}">' + \
        mk("Teil 1", "6F1C2A10-0B1D-4E57-9A11-000000000001", ids[:4]) + mk(sec, "6F1C2A10-0B1D-4E57-9A11-000000000002", ids[4:]) + '</p14:sectionLst></p:ext>'
    el = prs.part._element; xl = el.find(f"{{{P}}}extLst")
    if xl is None: xl = etree.SubElement(el, f"{{{P}}}extLst")
    xl.append(etree.fromstring(ext))
    # properties
    c = prs.core_properties; c.title = T(f, "core property title", "Lenkungskreis Tannhöfer Mai 2026", "Tannhöfer", "metadata")
    c.author = "Project team"; c.last_modified_by = T(f, "core property lastModifiedBy", "Ostrelow, Fenna", "Fenna Ostrelow", "metadata", note="surname first")
    c.keywords = T(f, "core property keywords", "einkauf; krellmann; guss", "krellmann", "metadata", note="lower case")
    c.created = c.modified = NOW
    cu = T(f, "custom property value", "Tannhöfer AT / 4711", "Tannhöfer", "metadata")
    cx = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
          'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="Mandant">'
          f'<vt:lpwstr>{cu}</vt:lpwstr></property></Properties>')
    pk.relate_to(Part(PackURI("/docProps/custom.xml"), CT+"custom-properties+xml", pk, cx.encode()), R+"custom-properties")
    path = os.path.join(OUT, f); prs.save(path)
    comp = T(f, "app property Company", "Tannhöfer Antriebstechnik Holding", "Tannhöfer Antriebstechnik", "metadata")
    zip_edit(path, lambda n, b: app(b, comp) if n == "docProps/app.xml" else b)

def app(b, company):
    ns = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
    r = etree.fromstring(b); e = r.find(f"{{{ns}}}Company")
    if e is None:
        e = etree.Element(f"{{{ns}}}Company")
        later = [x for x in r if etree.QName(x).localname in ("LinksUpToDate", "SharedDoc", "HyperlinkBase", "HLinks", "HyperlinksChanged", "DigSig", "AppVersion", "DocSecurity") and etree.QName(x).localname != "DocSecurity"]
        (later[0].addprevious(e) if later else r.append(e))
    e.text = company
    return etree.tostring(r, xml_declaration=True, encoding="UTF-8", standalone=True)

def cached(b, vals):
    """write cached string results for formula cells"""
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"; r = etree.fromstring(b)
    for c in r.iter(ns+"c"):
        if c.get("r") in vals and c.find(ns+"f") is not None:
            v = c.find(ns+"v"); v = etree.SubElement(c, ns+"v") if v is None else v
            x = vals[c.get("r")]; v.text = str(x)
            if isinstance(x, str): c.set("t", "str")
            elif "t" in c.attrib: del c.attrib["t"]
    return etree.tostring(r, xml_declaration=True, encoding="UTF-8", standalone=True)

# =============================================================== XLSX 1
def make_x1():
    from openpyxl import Workbook
    from openpyxl.comments import Comment
    from openpyxl.workbook.defined_name import DefinedName
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.worksheet.table import Table, TableStyleInfo
    from openpyxl.chart import BarChart, Reference
    from openpyxl.packaging.custom import StringProperty
    from openpyxl.styles import Font, PatternFill
    from openpyxl.formatting.rule import FormulaRule
    f = X1; wb = Workbook(); ws = wb.active; ws.title = "Overview"; B = Font(bold=True)
    ws["A1"] = T(f, "Overview!A1", "Spend baseline Tannhöfer Antriebstechnik GmbH", "Tannhöfer Antriebstechnik GmbH"); ws["A1"].font = B
    ws["A2"] = K(f, "All values in EUR unless stated otherwise")
    ws["A4"], ws["B4"], ws["C4"] = "Kennzahl", "Wert", "Einheit"
    ws["A5"], ws["B5"], ws["C5"] = "Umsatz 2025", N(f, "Overview", "B5", 184637200, "exact revenue in EUR"), "EUR"
    ws["A6"], ws["B6"], ws["C6"] = "Umsatz 2025", N(f, "Overview", "B6", 184637.2, "exact revenue in thousands"), "TEUR"
    ws["A7"], ws["B7"], ws["C7"] = "Headcount", N(f, "Overview", "B7", 1243, "headcount"), "FTE"
    ws["A8"], ws["B8"], ws["C8"] = K(f, "Minimum order quantity"), 1250, "pcs"
    ws["A10"] = '=IF(B8>0,"Krellmann Guss Hauptlieferant","n/a")'; T(f, "Overview!A10 formula literal and cached value", "Krellmann Guss Hauptlieferant", "Krellmann Guss")
    ws["A11"] = '="Tann"&"höfer "&"Gesamt"'
    T(f, "Overview!A11 cached formula result", "Tannhöfer Gesamt", "Tannhöfer"); T(f, "Overview!A11 formula, name in pieces", '"Tann"&"höfer', "Tannhöfer", unfair=True, note="concatenation inside the formula")
    ws["A12"] = '=HYPERLINK("https://portal.voltabrueck.example/preise","Preisportal")'; T(f, "Overview!A12 HYPERLINK formula", "portal.voltabrueck.example", "voltabrueck.example")
    ws["B13"] = 48200; ws["B13"].number_format = '#,##0 "' + T(f, "Overview!B13 number format", "THA-Stück", "THA", note="text lives only in styles.xml numFmt") + '"'
    ws["A13"] = "Jahresbedarf"
    ws["A14"] = K(f, "Silberpreis je Feinunze als Index")
    ws["A15"] = K(f, "Zahlungsziel 30 Tage netto")
    ws["D5"] = "geprüft"; ws["D5"].comment = Comment(T(f, "Overview!D5 comment text", "Laut Habelitz inkl. Werk Niederwaldungen", "Habelitz, Niederwaldungen"), T(f, "Overview!D5 comment author", "Annegret Wiesenkötter", "Annegret Wiesenkötter", "metadata"))
    ws.oddHeader.center.text = T(f, "Overview print header", "Tannhoefer intern", "Tannhoefer", note="umlaut spelled oe")
    ws.oddFooter.left.text = T(f, "Overview print footer", "Ansprechpartner J. Habelitz", "Habelitz")
    ws.evenFooter.left.text = T(f, "Overview even page footer", "Kopie an Pellwitz und Sohn", "Pellwitz", note="even pages only, inactive")
    for c, w in zip("ABCD", (52, 18, 10, 14)): ws.column_dimensions[c].width = w
    # data sheet
    w = wb.create_sheet(T(f, "sheet name", "Krellmann Detail", "Krellmann"))
    head = ["Lieferant", "Warengruppe", T(f, "table column header", "Volumen THA 2025", "THA"), "Status"]
    w.append(head)
    for r in [(T(f, "detail table cell, slash variant", "Krellmann-Guss / Los 2", "Krellmann-Guss", note="hyphen instead of space"), "Guss", 11800000, "aktiv"),
              (T(f, "detail table cell, compound", "Voltabrück-Elektronikteile", "Voltabrück"), "Elektronik", 9300000, "aktiv"),
              (T(f, "detail table cell, legal form", "Orsovia Kunststoffe, s.r.o.", "Orsovia"), "Kunststoff", 6100000, "Prüfung"),
              (K(f, "Diverse Kleinlieferanten"), K(f, "Kunststoffe und Elektronik allgemein"), 14200000, "aktiv")]: w.append(r)
    t = Table(displayName=T(f, "table name", "tblSpendTannhoefer", "Tannhoefer", "metadata"), ref="A1:D5"); t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True); w.add_table(t)
    dv = DataValidation(type="list", formula1='"' + T(f, "inline data validation list", "Pellwitz,Silberdistel,Sonstige", "Pellwitz, Silberdistel") + '"', allow_blank=True)
    dv.showInputMessage = True; dv.promptTitle = "Auswahl"; dv.prompt = T(f, "data validation input message", "Nur von Brcanek freigegebene Werte", "Brcanek", note="caron dropped")
    w.add_data_validation(dv); dv.add("F2:F20"); w["F1"] = "Alternative"
    w.conditional_formatting.add("A2:A5", FormulaRule(formula=['$A2="' + T(f, "conditional formatting formula", "Orsovia Sperrliste", "Orsovia") + '"'], fill=PatternFill("solid", bgColor="FFC7CE")))
    w["A30"] = T(f, "Krellmann Detail!A30 in hidden row", "Bonus Silberdistel 2 Prozent", "Silberdistel", note="hidden row"); w.row_dimensions[30].hidden = True
    w["H3"] = T(f, "Krellmann Detail!H3 in hidden column", "Eskalation an Fenna Ostrelow", "Fenna Ostrelow", note="hidden column"); w.column_dimensions["H"].hidden = True
    for c, wd in zip("ABCD", (34, 36, 20, 12)): w.column_dimensions[c].width = wd
    c = BarChart(); c.title = T(f, "worksheet chart title", "Einkaufsvolumen Tannhöfer nach Lieferant", "Tannhöfer")
    c.add_data(Reference(w, min_col=3, min_row=1, max_row=5), titles_from_data=True); c.set_categories(Reference(w, min_col=1, min_row=2, max_row=5)); w.add_chart(c, "A8")
    h = wb.create_sheet("Mapping"); h.sheet_state = "hidden"
    h["A1"] = T(f, "hidden sheet Mapping!A1", "Konto 70011 = Silberdistel Verpackungen", "Silberdistel Verpackungen"); h["A2"] = K(f, "Konto 70099 = Sammelkonto Kreditoren")
    v = wb.create_sheet("cfg"); v.sheet_state = "veryHidden"
    v["B2"] = T(f, "very hidden sheet cfg!B2", "client_key=TANNHOEFER_AT", "TANNHOEFER", note="very hidden, upper case")
    v["B3"] = N(f, "cfg", "B3", 184637200, "exact revenue on very hidden sheet")
    wb.defined_names["Spend_Voltabrueck"] = DefinedName("Spend_Voltabrueck", attr_text="'Krellmann Detail'!$C$3"); T(f, "defined name identifier", "Spend_Voltabrueck", "Voltabrueck", "metadata")
    wb.defined_names["ClientLabel"] = DefinedName("ClientLabel", attr_text='"' + T(f, "defined name with text constant", "Tannhöfer AG i. Gr.", "Tannhöfer", "metadata", note="constant in name manager") + '"')
    p = wb.properties; p.creator = "Project team"; p.subject = T(f, "core property subject", "Baseline fuer Tannhöfer", "Tannhöfer", "metadata"); p.created = p.modified = NOW
    wb.custom_doc_props.append(StringProperty(name="SupplierLead", value=T(f, "custom property value", "Pellwitz & Sohn KG", "Pellwitz & Sohn KG", "metadata")))
    path = os.path.join(OUT, f); wb.save(path)
    comp = T(f, "app property Company", "THA Konzerneinkauf", "THA", "metadata")
    def fix(n, b):
        if n == "docProps/app.xml": return app(b, comp)
        if n == "xl/worksheets/sheet1.xml": return cached(b, {"A10": "Krellmann Guss Hauptlieferant", "A11": "Tannhöfer Gesamt", "A12": "Preisportal"})
        return b
    zip_edit(path, fix)

# =============================================================== XLSX 2
def make_x2():
    from openpyxl import Workbook
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont
    from openpyxl.drawing.image import Image
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.styles import Font
    f = X2; wb = Workbook(); ws = wb.active; ws.title = "Lieferantenstamm"
    ws.append(["Nr.", "Name", "Ort", "E-Mail", "Telefon", "USt-ID", "Bemerkung"])
    ws.append([70011, T(f, "Lieferantenstamm!B2", "Krellmann Guss GmbH", "Krellmann Guss GmbH"), T(f, "Lieferantenstamm!C2 supplier town", "Krumbachsroda", "Krumbachsroda", "indirect", note="supplier town"),
               T(f, "Lieferantenstamm!D2 e-mail", "vertrieb@krellmann-guss.example", "krellmann-guss.example"), T(f, "Lieferantenstamm!E2 phone", "+49 30 23125 014", "+49 30 23125 014", "indirect", note="number from the range reserved for fiction"),
               T(f, "Lieferantenstamm!F2 VAT ID", "DE000471100", "DE000471100", "indirect", note="fake VAT ID"), K(f, "Lieferzeit sechs Wochen ab Werk")])
    ws.append([70012, T(f, "Lieferantenstamm!B3", "Voltabrück Elektronik AG", "Voltabrück Elektronik AG"), "", "", "", "", K(f, "ISO 9001 und ISO 14001 vorhanden")])
    ws.append([70013, T(f, "Lieferantenstamm!B4 misspelling", "Orsowia Kunststoffe", "Orsowia", unfair=True, note="typo w for v"), "", "", "", "", K(f, "Granulat aus Regranulat möglich")])
    ws.append([70014, "", "", "", "", "", "Buchung läuft weiter"])
    ws["B5"] = CellRichText("Silber", TextBlock(InlineFont(b=True), "distel"), " Kartonagen"); T(f, "Lieferantenstamm!B5 rich text, name in two runs", "Silberdistel Kartonagen", "Silberdistel", note="runs: Silber|distel")
    ws["G6"] = "Siehe Angebot"; ws["G6"].hyperlink = T(f, "Lieferantenstamm!G6 hyperlink target", "https://www.pellwitz-sohn.example/angebot", "pellwitz-sohn.example", note="visible text is neutral")
    ws["G6"].hyperlink.tooltip = T(f, "Lieferantenstamm!G6 hyperlink tooltip", "Angebot von Pellwitz & Sohn", "Pellwitz & Sohn")
    ws["G7"] = K(f, "Distelöl und Thymian für die Kantine")
    ws["G8"] = T(f, "Lieferantenstamm!G8 multi-line cell", "Freigabe durch\nWiesenkötter, Annegret", "Annegret Wiesenkötter", strings=["Wiesenkötter, Annegret"], note="line break in cell, surname first")
    ws["G9"] = T(f, "Lieferantenstamm!G9 nickname", "Rabatt nur für die P&S-Leute", "P&S", note="abbreviation of Pellwitz & Sohn")
    for c in ws[1]: c.font = Font(bold=True)
    for c, w in zip("ABCDEFG", (8, 30, 16, 32, 20, 14, 40)): ws.column_dimensions[c].width = w
    k = wb.create_sheet("Kundenprofil")
    k["A1"] = "Client profile"
    k["A2"] = T(f, "Kundenprofil!A2 superlative", "Europe's largest maker of stage lift gearboxes", "Europe's largest maker", "indirect", note="superlative statement")
    k["A3"] = "Revenue (kEUR)"; k["B3"] = N(f, "Kundenprofil", "B3", 184637, "revenue rounded to thousands")
    k["A4"] = "Head count"; k["B4"] = N(f, "Kundenprofil", "B4", 1243, "headcount")
    k["A5"] = T(f, "Kundenprofil!A5 number in text", "Revenue of EUR 184,637,200 in 2025", "184,637,200", "indirect", strings=["184,637,200"], note="exact revenue, English format")
    k["A6"] = T(f, "Kundenprofil!A6 town", "Headquartered in Niederwaldungen since 1931", "Niederwaldungen", "indirect", note="town and founding year")
    k["A7"] = K(f, "Growth in the sector averaged two percent"); k["A8"] = K(f, "Kapitel 12.43 der Richtlinie gilt sinngemäß")
    k["A9"] = "Region"; dv = DataValidation(type="list", formula1="Listen!$A$1:$A$3"); k.add_data_validation(dv); dv.add("B9")
    k.column_dimensions["A"].width = 52
    png = logo("SILBERDISTEL", RED, "Verpackungen"); im = Image(io.BytesIO(png)); im.width, im.height = 320, 90; k.add_image(im, "D2")
    pic(f, "Kundenprofil picture", png, "Silberdistel", False, "name in pixels, alt text of the same picture names it too")
    l = wb.create_sheet("Listen"); l.sheet_state = "hidden"
    l["A1"] = T(f, "hidden sheet Listen!A1, source of validation list", "Werk Voltabrück Nord", "Voltabrück"); l["A2"] = "Region West"; l["A3"] = K(f, "Region Ost ohne Zuordnung")
    k.oddFooter.right.text = T(f, "Kundenprofil print footer", "Druck: M. Brčanek", "Brčanek")
    wb.properties.creator = T(f, "core property creator", "jhabelitz", "jhabelitz", "metadata", note="login name"); wb.properties.created = wb.properties.modified = NOW
    wb.properties.description = T(f, "core property description", "Stammdatenabzug Tannhöfer, Stand Mai", "Tannhöfer", "metadata")
    path = os.path.join(OUT, f); wb.save(path)
    alt = T(f, "Kundenprofil picture alt text", "Firmenlogo Silberdistel rot", "Silberdistel")
    box = T(f, "Kundenprofil drawing text box", "Achtung: Tannhöfers Freigabe fehlt", "Tannhöfer", note="shape text in drawing XML, genitive")
    def fix(n, b):
        if n != "xl/drawings/drawing1.xml": return b
        X = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"; A = "http://schemas.openxmlformats.org/drawingml/2006/main"
        r = etree.fromstring(b); next(r.iter(f"{{{X}}}cNvPr")).set("descr", alt)
        r.append(etree.fromstring(f'''<xdr:twoCellAnchor xmlns:xdr="{X}" xmlns:a="{A}"><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>9</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="9" name="Textfeld 8"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2800000" cy="500000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFF2CC"/></a:solidFill></xdr:spPr><xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="de-DE" sz="1100"/><a:t>{box}</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>'''))
        return etree.tostring(r, xml_declaration=True, encoding="UTF-8", standalone=True)
    zip_edit(path, fix)

# =============================================================== PDF 1 (reportlab)
def make_p1():
    from reportlab.pdfgen import canvas
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.utils import ImageReader
    f = P1; W, H = A4; c = canvas.Canvas(os.path.join(OUT, f), pagesize=A4, invariant=1)
    c.setTitle(T(f, "info dictionary Title", "Abschlussbericht Tannhöfer", "Tannhöfer", "metadata")); c.setAuthor("Project team")
    c.setSubject(T(f, "info dictionary Subject", "Procurement review, Krellmann and Orsovia", "Krellmann, Orsovia", "metadata")); c.setKeywords("procurement, baseline")
    hd = T(f, "page header, all pages", "Projektbericht Tannhöfer Antriebstechnik GmbH", "Tannhöfer Antriebstechnik GmbH"); ft = T(f, "page footer, all pages", "Kontakt: a.wiesenkoetter@tannhoefer.example", "wiesenkoetter, tannhoefer.example")
    def frame(n):
        c.setFont("Helvetica", 8); c.drawString(50, H-30, hd); c.drawString(50, 25, ft); c.drawRightString(W-50, 25, f"Seite {n}")
    def lines(y, *L, size=11):
        c.setFont("Helvetica", size)
        for s in L: c.drawString(60, y, s); y -= size*1.7
        return y
    # form XObject used on pages 1 and 3
    c.beginForm("stamp"); c.setFont("Helvetica-Bold", 10); c.rect(0, 0, 190, 24); c.drawString(8, 8, T(f, "form XObject on pages 1 and 3", "Freigabe Voltabrück Elektronik", "Voltabrück Elektronik", note="text only inside a reusable XObject")); c.endForm()
    frame(1); c.setFont("Helvetica-Bold", 20); c.drawString(60, H-90, "Abschlussbericht Einkaufsprojekt")
    c.bookmarkPage("p1"); c.addOutlineEntry("Einleitung", "p1", 0)
    png = logo("TANNHÖFER", BLUE, "Antriebstechnik"); c.drawImage(ImageReader(io.BytesIO(png)), 390, H-190, 150, 42)
    pic(f, "page 1 logo picture", png, "Tannhöfer", True, "name only in pixels, no alt text in this PDF")
    y = lines(H-220, "Die Einkaufsorganisation wurde von März bis Mai 2026 untersucht.",
        "Auftraggeberin war " + T(f, "page 1 body", "Frau Dr. Wiesenkötter", "Wiesenkötter") + ", operativ begleitet von",
        T(f, "page 1 body", "Herrn Habelitz aus dem Controlling", "Habelitz") + ".",
        "Im April wurde der " + T(f, "page 1 body, name wraps to next line", "Rahmenvertrag mit Silberdistel", "Silberdistel Verpackungen KG", note="'Verpackungen KG' is on the next line"),
        "Verpackungen KG neu verhandelt.",
        "Besonders kritisch ist die Lage bei Tannhö-", T(f, "page 1 body, hyphenated name at line end", "fer Antriebstechnik, Stand Mai", "Tannhöfer", note="'Tannhö-' ends the line before", strings=["bei Tannhö-", "fer Antriebstechnik, Stand Mai"]) + ".",
        K(f, "Antriebstechnik ist ein zyklischer Markt"), K(f, "Die Norm ISO 9001 verlangt eine Lieferantenbewertung"))
    c.saveState(); c.translate(60, 120); c.doForm("stamp"); c.restoreState()
    c.showPage()
    frame(2); c.setFont("Helvetica-Bold", 14); c.drawString(60, H-80, "Indirekte Kennzahlen")
    c.bookmarkPage("p2"); c.addOutlineEntry(T(f, "bookmark", "Kapitel 2 Pellwitz und Sohn", "Pellwitz", note="outline entry only"), "p2", 0)
    lines(H-120, "Der Kunde erzielte " + T(f, "page 2 body, revenue", "184.637.200 EUR Umsatz", "184.637.200", "indirect", note="exact revenue, German format") + ".",
        "At the site there are " + T(f, "page 2 body, headcount", "1,243 employees", "1,243", "indirect", note="headcount, English format") + ".",
        "The company is " + T(f, "page 2 body, superlative", "the oldest gearbox maker in the Wiesling valley", "oldest gearbox maker", "indirect", note="superlative plus invented region") + ".",
        "Das Stammwerk in " + T(f, "page 2 body, town", "Niederwaldungen an der Wiesling", "Niederwaldungen", "indirect", note="town") + " wird modernisiert.",
        T(f, "page 2 body, letter-spaced", "T A N N H Ö F E R", "Tannhöfer", note="letters separated by spaces"),
        T(f, "page 2 body, English possessive", "Orsovia's delivery performance", "Orsovia") + " improved.",
        K(f, "Inventory turns improved from 4.1 to 5.3"), K(f, "Morgen beginnt die Wiesenpflege am Parkplatz"))
    c.saveState(); c.translate(W-25, 200); c.rotate(90); c.setFont("Helvetica", 9); c.drawString(0, 0, T(f, "page 2 rotated 90 degrees at margin", "Archivkopie Krellmann Guss", "Krellmann Guss")); c.restoreState()
    c.saveState(); c.translate(150, 230); c.rotate(37); c.setFont("Helvetica", 34); c.setFillGray(.85); c.drawString(0, 0, T(f, "page 2 diagonal watermark", "ENTWURF THA-INTERN", "THA", note="rotated 37 degrees")); c.restoreState()
    c.showPage()
    frame(3); c.setFont("Helvetica-Bold", 14); c.drawString(60, H-80, "Formular und Links"); c.bookmarkPage("p3"); c.addOutlineEntry("Anhang", "p3", 0)
    lines(H-110, "Freigegeben durch:", "", "Download der Unterlagen", K(f, "Alle Angaben ohne Gewähr und ohne Umsatzsteuer"))
    c.acroForm.textfield(name="approver", tooltip=T(f, "form field tooltip", "Name bei Voltabrueck", "Voltabrueck"), value=T(f, "form field value", "Fenna Ostrelow", "Fenna Ostrelow"), x=180, y=H-118, width=200, height=20, fontSize=10)
    c.linkURL(T(f, "link annotation target", "https://files.orsovia.example/ppap", "orsovia.example"), (60, H-152, 200, H-138))
    c.saveState(); t = c.beginText(60, 300); t.setFont("Helvetica", 10); t.setTextRenderMode(3); t.textLine(T(f, "page 3 invisible text (render mode 3)", "OCR: Pellwitz & Sohn KG Rechnung", "Pellwitz & Sohn KG")); c.drawText(t); c.restoreState()
    c.saveState(); c.setFont("Helvetica", 10); c.drawString(W+40, 400, T(f, "page 3 outside the page box", "Randnotiz Silberdistel Reklamation", "Silberdistel", note="x beyond the media box")); c.restoreState()
    c.saveState(); c.setLineWidth(2)
    for ln in strokes("TANNHOFER", 60, 200, 18, 30, 7):
        ln = [(x, 430-y_) for x, y_ in ln]; p = c.beginPath(); p.moveTo(*ln[0]); [p.lineTo(*q) for q in ln[1:]]; c.drawPath(p)
    T(f, "page 3 line drawing", "", "Tannhöfer", "picture", True, "name drawn only as vector strokes, no text", strings=[], page=3, bbox_pdf=[58, 198, 285, 232])
    c.restoreState(); c.saveState(); c.translate(60, 120); c.doForm("stamp"); c.restoreState(); c.showPage(); c.save()

# =============================================================== PDF 2 (pymupdf)
def make_p2():
    import pymupdf as fz
    f = P2; d = fz.open(); [d.new_page() for _ in range(3)]; ps = [d[i] for i in range(3)]
    def put(p, y, *L, x=60, size=11, **k):
        for s in L: p.insert_text((x, y), s, fontsize=size, fontname="helv", **k); y += size*1.7
        return y
    for n, p in enumerate(ps, 1): put(p, 820, f"Contract review, page {n} of 3", size=8)
    p = ps[0]; put(p, 80, "Contract review", size=20)
    y = put(p, 120, "Parties: " + T(f, "page 1 body", "Tannhöfer Antriebstechnik GmbH (buyer)", "Tannhöfer Antriebstechnik GmbH"), "and " + T(f, "page 1 body", "Krellmann Guss GmbH (seller)", "Krellmann Guss GmbH"),
        K(f, "The buyer may terminate with three months notice"), K(f, "Liability is capped at the annual order value"), "Signed for the seller by:")
    r = T(f, "page 1, text under a black box", "Miroslav Brcanek, Prokurist", "Brcanek", note="fake redaction: text is still below the rectangle"); put(p, y, r)
    p.draw_rect(fz.Rect(58, y-11, 58+fz.get_text_length(r, fontsize=11)+4, y+4), color=(0,0,0), fill=(0,0,0))
    # one name set in two separately placed spans
    a = "Escalation goes to Volta"; put(p, y+40, a); p.insert_text((60+fz.get_text_length(a, fontsize=11), y+40), "brücks Key Account", fontsize=11, fontname="hebo")
    T(f, "page 1, name in two text objects on one line", "brücks Key Account", "Voltabrück", note="'Volta' regular and 'brücks' bold, visually joined")
    an = p.add_text_annot((450, 120), T(f, "page 1 sticky note content", "Bitte mit Orsovia vergleichen", "Orsovia")); an.set_info(title=T(f, "page 1 sticky note author", "Jörn Habelitz", "Jörn Habelitz", "metadata")); an.update()
    p.add_freetext_annot(fz.Rect(320, 300, 540, 330), T(f, "page 1 free text annotation", "Silberdistel hat günstiger geboten", "Silberdistel"), fontsize=10, text_color=(.7, 0, 0))
    q = p.search_for("three months notice")[0]; h = p.add_highlight_annot(q); h.set_info(content=T(f, "page 1 highlight comment", "Tannhoefers Jurist prüft", "Tannhoefer", note="umlaut spelled oe, genitive")); h.update()
    p = ps[1]; put(p, 80, "Pricing", size=16)
    put(p, 120, K(f, "Payment is due within 45 days of invoice"), K(f, "Preisgleitklausel gekoppelt an den Silberkurs"), "Annual volume for the customer with " + T(f, "page 2 body, headcount", "1243 Beschäftigten", "1243", "indirect", note="headcount without separator"),
        "Turnover: " + T(f, "page 2 body, revenue", "EUR 184.6372 million", "184.6372", "indirect", note="exact revenue"), T(f, "page 2 body, buyer is", "the only European supplier of revolving stage drives", "only European supplier", "indirect", note="superlative statement"))
    w = fz.Widget(); w.field_name = "supplier"; w.field_type = fz.PDF_WIDGET_TYPE_COMBOBOX; w.rect = fz.Rect(60, 260, 260, 280)
    w.choice_values = ["Bitte wählen", T(f, "page 2 combo box option", "Pellwitz & Sohn (Ersatz)", "Pellwitz & Sohn", note="option not selected")]; w.field_value = "Bitte wählen"; p.add_widget(w)
    w = fz.Widget(); w.field_name = T(f, "page 2 form field name", "preis_krellmann", "krellmann", "metadata", note="internal field name"); w.field_type = fz.PDF_WIDGET_TYPE_TEXT; w.rect = fz.Rect(60, 300, 260, 320); w.field_value = "12,40"; p.add_widget(w)
    oc = d.add_ocg(T(f, "optional content layer name", "Layer Voltabrueck", "Voltabrueck", "metadata"), on=False)
    p.insert_text((60, 380), T(f, "page 2 text on switched-off layer", "Zielpreis Orsovia 0,84 EUR", "Orsovia", note="layer is off by default"), fontsize=11, oc=oc)
    p.insert_text((560, 600), T(f, "page 2 rotated text", "Exemplar der Fa. Pellwitz", "Pellwitz"), fontsize=9, rotate=90)
    p.insert_text((60, 440), T(f, "page 2 white text", "Pruefer: Wiesenkoetter", "Wiesenkoetter"), fontsize=9, color=(1, 1, 1))
    p.insert_link({"kind": fz.LINK_URI, "from": fz.Rect(60, 112, 250, 126), "uri": T(f, "page 2 link target", "https://www.silberdistel.example/agb", "silberdistel.example")})
    p = ps[2]; put(p, 80, "Annex", size=16); put(p, 120, K(f, "Incoterms are agreed for each order"), T(f, "page 3 body, phone", "Hotline 030 23125 077", "030 23125 077", "indirect", note="number from the range reserved for fiction"))
    png = logo("KRELLMANN", RED, "Guss"); p.insert_image(fz.Rect(60, 180, 280, 242), stream=png)
    pic(f, "page 3 picture", png, "Krellmann", True, "name only in pixels")
    put(p, 215, T(f, "page 3 text", "Angebotsnummer der Orsovia Kunststoffe", "Orsovia Kunststoffe", note="black text printed on top of the picture edge"), x=290)
    csv = "Pos;Artikel;Preis;Lieferant\n1;Gehäuse;12,40;" + T(f, "embedded file content", "Voltabrück Elektronik AG", "Voltabrück Elektronik AG", note="inside attached csv") + "\n"
    d.embfile_add("preise", csv.encode("utf-8"), filename=T(f, "embedded file name", "Preisliste_Tannhoefer.csv", "Tannhoefer", "metadata"), desc="price list")
    d.set_toc([[1, "Contract review", 1], [1, "Pricing", 2], [2, T(f, "bookmark, second level", "Sonderrabatt Krellmann", "Krellmann", note="outline entry only"), 2], [1, "Annex", 3]])
    ti = T(f, "info dictionary Title", "Vertragsprüfung Tannhöfer / Krellmann", "Tannhöfer, Krellmann", "metadata")
    d.set_metadata({"title": ti, "author": "Project team", "creationDate": "D:20260518093000", "modDate": "D:20260518093000"})
    x = T(f, "XMP metadata creator", "Ostrelow F.", "Ostrelow", "metadata", note="only in the XMP stream")
    d.set_xml_metadata('<?xpacket begin="\ufeff" id="W5M0MpCehiHzreSzNTczkc9d"?><x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#"><rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator><rdf:Seq><rdf:li>'
        + x + '</rdf:li></rdf:Seq></dc:creator></rdf:Description></rdf:RDF></x:xmpmeta><?xpacket end="w"?>')
    d.save(os.path.join(OUT, f), garbage=3, deflate=True)

for m in (make_pptx, make_x1, make_x2, make_p1, make_p2): m()
ident = {
 "client": {"canonical": "Tannhöfer Antriebstechnik GmbH", "forms": ["Tannhöfer", "Tannhoefer", "Tannhofer", "TANNHÖFER", "TANNHOEFER", "THA", "Tannis", "T A N N H Ö F E R", "tannhoefer.example"], "towns": ["Niederwaldungen"], "regions": ["Wiesling"]},
 "suppliers": [
  {"canonical": "Krellmann Guss GmbH", "forms": ["Krellmann", "Krellmann-Guss", "Krell\u00admann", "krellmann-guss.example"], "towns": ["Krumbachsroda"]},
  {"canonical": "Voltabrück Elektronik AG", "forms": ["Voltabrück", "Voltabrueck", "VBE", "voltabrueck.example"]},
  {"canonical": "Orsovia Kunststoffe s.r.o.", "forms": ["Orsovia", "Orsowia", "orsovia.example"]},
  {"canonical": "Silberdistel Verpackungen KG", "forms": ["Silberdistel", "silberdistel.example"]},
  {"canonical": "Pellwitz & Sohn KG", "forms": ["Pellwitz", "Pellwitz und Sohn", "P&S", "pellwitz-sohn.example"]}],
 "people": [{"canonical": "Dr. Annegret Wiesenkötter", "forms": ["Wiesenkötter", "Wiesenkoetter"]}, {"canonical": "Jörn Habelitz", "forms": ["Habelitz", "jhabelitz"]},
  {"canonical": "Fenna Ostrelow", "forms": ["Ostrelow"]}, {"canonical": "Miroslav Brčanek", "forms": ["Brčanek", "Brcanek"]}]}
numbers = [{"label": "revenue 2025 in EUR", "value": 184637200, "forms": ["184.637.200", "184,637,200", "184,6372 Mio.", "184.6372 million", "184637.2", "184637"]},
           {"label": "headcount", "value": 1243, "forms": ["1.243", "1,243", "1243"]}]
json.dump({"items": items, "must_stay": stay, "identities": ident, "numbers": numbers}, open(ANS, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print(len(items), "items,", len(stay), "must_stay")
