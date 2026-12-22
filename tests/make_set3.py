"""Builds the procurement files in demo/before. Usage: make_set3.py OUTPUT_FOLDER
The answer list goes to answers.json next to this script. tests/set3_answers.json is that list plus the logo fingerprints."""
import sys, os, io, re, json, zipfile, datetime as dt
from PIL import Image, ImageDraw, ImageFont
OUT = os.path.abspath(sys.argv[1]); HERE = os.path.dirname(os.path.abspath(__file__))
os.makedirs(OUT, exist_ok=True)
ARIAL = "/System/Library/Fonts/Supplemental/Arial.ttf"; ARIALB = "/System/Library/Fonts/Supplemental/Arial Bold.ttf"
P, X, C, S = "negotiation_strategy.pptx", "rfq_bid_comparison.xlsx", "framework_agreement_summary.pdf", "savings_report.pdf"
NAVY, TEAL, GREY, LIGHT = "1F3A4D", "2F7F86", "5B6770", "EAF1F2"
items = []
def it(f, loc, place, typ, strings, note="", unfair=False, cell=None):
    d = dict(id=f"{len(items)+1:03d}", file=f, place=place, type=typ, strings=strings)
    if cell is not None: d["cell_value"] = cell
    d.update(unfair=unfair, note=note, _loc=loc); items.append(d)

SUP = ["Prompt Kartonagen GmbH", "Silver Harrow Ltd", "Nordische Faltkisten Kontor GmbH", "Boxilio", "Margin Paperworks Ltd"]
LOTS = [("A", "Folding box, E flute", 2400, 228, [212, 205, 221, 198, 226]),
        ("B", "Shipping carton, BC flute", 950, 662, [618, 640, 597, 655, 604]),
        ("C", "Transport tray", 310, 1085, [1040, 985, 1015, 1060, 970]),
        ("D", "Corrugated insert", 3100, 81, [74, 79, 71, 77, 76]),
        ("E", "Printed display box", 180, 1985, [1890, 1815, 1960, 1740, 1925])]
BASE = sum(l[2]*l[3] for l in LOTS)/1000
TOT = [sum(l[2]*l[4][i] for l in LOTS)/1000 for i in range(5)]
BEST = sum(l[2]*min(l[4]) for l in LOTS)/1000
k = lambda v: f"{v:,.1f}"

# ---------- pictures
def logo():
    im = Image.new("RGB", (900, 260), "white"); d = ImageDraw.Draw(im)
    d.ellipse((20, 40, 200, 220), fill="#"+NAVY); d.ellipse((65, 85, 155, 175), fill="white")
    d.rectangle((102, 20, 118, 130), fill="#"+TEAL)
    d.text((235, 62), "OSTRAVELL", font=ImageFont.truetype(ARIALB, 96), fill="#"+NAVY)
    d.text((240, 168), "Armaturen seit 1887", font=ImageFont.truetype(ARIAL, 40), fill="#"+GREY)
    b = io.BytesIO(); im.save(b, "PNG"); return b.getvalue()
def neutral():
    im = Image.new("RGB", (900, 700), "#"+LIGHT); d = ImageDraw.Draw(im)
    def box(x, y, w, h, t):
        d.polygon([(x, y), (x+t, y-t), (x+w+t, y-t), (x+w, y)], fill="#D9CDB8")
        d.polygon([(x+w, y), (x+w+t, y-t), (x+w+t, y+h-t), (x+w, y+h)], fill="#A99A80")
        d.rectangle((x, y, x+w, y+h), fill="#C6B698"); d.rectangle((x+w*0.44, y, x+w*0.56, y+h), fill="#B7A685")
    d.rectangle((0, 600, 900, 700), fill="#CFDCDE")
    box(110, 400, 270, 200, 50); box(470, 400, 270, 200, 50); box(290, 190, 270, 200, 50)
    b = io.BytesIO(); im.save(b, "PNG"); return b.getvalue()
LOGO, NEUTRAL = logo(), neutral()

# ---------- pptx
def make_pptx():
    from pptx import Presentation
    from pptx.util import Inches as I, Pt
    from pptx.dml.color import RGBColor as R
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
    from pptx.enum.text import MSO_ANCHOR
    pr = Presentation(); pr.slide_width, pr.slide_height = I(13.333), I(7.5)
    for rel in pr.slide_master.part.rels.values():
        if rel.reltype.endswith("/theme"):
            t = rel.target_part; b = t.blob
            for a, c in zip(range(1, 7), (NAVY, TEAL, "7FA8AD", GREY, "A7B4BB", "3E6E8E")):
                b = re.sub(rb'(<a:accent%d><a:srgbClr val=")[0-9A-F]{6}' % a, lambda m: m[1]+c.encode(), b)
            t._blob = b.replace(b'typeface="Calibri"', b'typeface="Arial"')
    col = lambda h: R.from_string(h)
    def text(s, x, y, w, h, paras, size=16, color=NAVY, bold=False, bullet=False, fill=None):
        tb = s.shapes.add_textbox(I(x), I(y), I(w), I(h)); tf = tb.text_frame; tf.word_wrap = True
        if fill: tb.fill.solid(); tb.fill.fore_color.rgb = col(fill)
        for i, p in enumerate(paras):
            q = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            sz, bd, cl = size, bold, color
            if isinstance(p, tuple): p, sz, bd, cl = p
            r = q.add_run(); r.text = p; r.font.size = Pt(sz); r.font.bold = bd; r.font.color.rgb = col(cl)
            q.space_after = Pt(9 if bullet else 4)
            if bullet:
                pp = q._p.get_or_add_pPr(); pp.set("marL", "228600"); pp.set("indent", "-228600")
                from lxml import etree
                e = etree.SubElement(pp, "{http://schemas.openxmlformats.org/drawingml/2006/main}buChar"); e.set("char", "\u2022")
        return tb
    n = [0]
    def slide(title, notes=None):
        s = pr.slides.add_slide(pr.slide_layouts[5]); n[0] += 1; t = s.shapes.title
        t.left, t.top, t.width, t.height = I(.6), I(.4), I(12.1), I(.9)
        t.text = title; p = t.text_frame.paragraphs[0]; p.alignment = 1
        t.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        p.runs[0].font.size = Pt(28); p.runs[0].font.bold = True; p.runs[0].font.color.rgb = col(NAVY)
        ln = s.shapes.add_shape(1, I(.7), I(1.32), I(11.9), I(.03)); ln.fill.solid(); ln.fill.fore_color.rgb = col(TEAL); ln.line.fill.background()
        if n[0] > 1: text(s, .6, 6.95, 9, .35, [f"Strategic sourcing, March 2026, confidential, page {n[0]}"], 10, GREY)
        if notes: s.notes_slide.notes_text_frame.text = notes
        return s
    def table(s, x, y, w, rows, widths, size=14, rh=.5):
        g = s.shapes.add_table(len(rows), len(rows[0]), I(x), I(y), I(w), I(rh*len(rows))); tb = g.table
        for j, wd in enumerate(widths): tb.columns[j].width = I(wd)
        for i, row in enumerate(rows):
            for j, v in enumerate(row):
                c = tb.cell(i, j); c.text = v; c.vertical_anchor = MSO_ANCHOR.MIDDLE; c.fill.solid()
                c.fill.fore_color.rgb = col(NAVY if i == 0 else (LIGHT if i % 2 == 0 else "FFFFFF"))
                f = c.text_frame.paragraphs[0].runs[0].font; f.size = Pt(size); f.bold = i == 0; f.color.rgb = col("FFFFFF" if i == 0 else NAVY)
    # 1
    s = slide("Negotiation strategy: corrugated packaging")
    text(s, .6, 2.2, 8, 2, [("Ostravell Armaturen AG", 26, True, TEAL), ("Category review and bidder negotiation plan", 18, False, NAVY),
        ("Prepared for Annika Drosselbrink, Head of Procurement", 16, False, GREY), ("March 2026", 16, False, GREY)])
    pic = s.shapes.add_picture(io.BytesIO(LOGO), I(9.1), I(5.6), I(3.5)); pic.name = "Picture 5"
    pic._element.nvPicPr.cNvPr.set("descr", "Company logo of Ostravell")
    it(P, "s1", "slide 1, subtitle", "direct", ["Ostravell Armaturen AG"], "client, full name")
    it(P, "s1", "slide 1, subtitle", "direct", ["Annika Drosselbrink, Head"], "person")
    it(P, "pic", "slide 1, logo picture", "picture", [], "client logo as pixels, reads OSTRAVELL and Armaturen seit 1887")
    it(P, "alt", "slide 1, alt text of the logo", "metadata", ["logo of Ostravell"], "client in alt text")
    # 2
    s = slide("Category overview: five lots, five bidders", "Start with the demand split by lot.\nThe company was founded in 1887 as a bell foundry, which the board likes to mention in every negotiation.")
    text(s, .6, 1.6, 7.4, 4, ["Ostravell buys 6.9 million packaging units per year",
        "The main plant in Brackenried takes 58% of the volume", "Revenue of EUR 847.3 million in the last financial year",
        "Workforce of 4,218 people across three plants", "Packaging for the Aquilento shower range drives the printed lots",
        "Europe's second largest maker of thermostatic shower valves", "All bidders hold ISO 9001 certification"], 17, bullet=True)
    p2 = s.shapes.add_picture(io.BytesIO(NEUTRAL), I(8.6), I(1.65), I(4), I(3.11)); p2.name = "Picture 7"; p2._element.nvPicPr.cNvPr.set("descr", "Stacked cardboard boxes")
    for i, (a, b) in enumerate([("EUR 2.12 million", "annual category spend"), ("5 lots", "in scope of the RFQ"), ("24 months", "target contract term")]):
        text(s, .7+i*4.05, 5.45, 3.8, 1.1, [(a, 22, True, TEAL), (b, 13, False, GREY)], fill=LIGHT)
    for st, ty, no in [("Ostravell buys", "direct", "client, short name"), ("Brackenried", "direct", "plant town"), ("847.3", "indirect", "exact annual revenue"),
        ("4,218", "indirect", "exact headcount"), ("Aquilento", "direct", "product brand"), ("second largest maker of thermostatic shower valves", "indirect", "superlative")]:
        it(P, "s2", "slide 2, body", ty, [st], no)
    it(P, "n2", "slide 2, notes", "indirect", ["founded in 1887", "bell foundry"], "founding year and unusual origin")
    # 3
    s = slide("Spend is concentrated on two suppliers", "Boxilio is the online brand of Tessmoor Holding SE, so volume talks belong at group level.\nCheck whether the spend figures include freight.")
    cats = ["Prompt Kartonagen", "NFK", "Silver Harrow", "Boxilio", "Margin Paperworks"]
    cd = CategoryChartData(number_format="0.00"); cd.categories = cats; cd.add_series("Spend 2025 in EUR million", (.74, .52, .41, .27, .18))
    ch = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, I(.6), I(1.6), I(7.8), I(5), cd).chart
    ch.has_legend = False; ch.has_title = True; ch.chart_title.text_frame.text = "Spend 2025 in EUR million"; ch.chart_title.text_frame.paragraphs[0].runs[0].font.size = Pt(14)
    pl = ch.plots[0]; pl.gap_width = 60; pl.has_data_labels = True; pl.data_labels.font.size = Pt(13); pl.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    pl.series[0].format.fill.solid(); pl.series[0].format.fill.fore_color.rgb = col(TEAL)
    ch.category_axis.reverse_order = True; ch.category_axis.tick_labels.font.size = Pt(13); ch.value_axis.visible = False; ch.value_axis.has_major_gridlines = False
    text(s, 8.8, 1.9, 3.9, 4, ["Prompt holds 35% of spend and is the incumbent on three lots", "The top two suppliers cover 59% of spend", "No supplier serves all five lots today"], 17, bullet=True)
    it(P, "chart", "slide 3, chart categories", "direct", cats, "five supplier names in the chart labels")
    it(P, "emb", "slide 3, workbook embedded in the chart", "metadata", cats, "same names in the embedded data sheet")
    it(P, "s3", "slide 3, body", "direct", ["Prompt holds"], "supplier name that is also an ordinary word")
    it(P, "n3", "slide 3, notes", "direct", ["Boxilio is the online"], "brand name of a supplier")
    it(P, "n3", "slide 3, notes", "direct", ["Tessmoor Holding SE"], "parent company of the brand")
    # 4
    s = slide("Bid comparison: all bids are below baseline", "The lowest total leads the next bid by only about EUR 1,000.\nCompare lead times before ranking.")
    names = ["Prompt Kartonagen GmbH", "Silver Harrow Ltd", "Nordische Faltkisten Kontor (NFK)", "Boxilio (Tessmoor)", "Margin Paperworks Ltd"]
    rows = [["Supplier", "Total bid in EUR k", "Against baseline", "Payment terms", "Lead time"]]
    for i, a in enumerate(names):
        rows.append([a, k(TOT[i]), f"{(TOT[i]/BASE-1)*100:.1f}%", ["30 days net", "45 days net", "30 days net", "14 days, 2% discount", "60 days net"][i], ["8 days", "15 days", "10 days", "6 days", "12 days"][i]])
    table(s, .7, 1.7, 11.9, rows, [4.3, 2.1, 1.9, 2.1, 1.5], 15, .62)
    text(s, .6, 5.8, 11.9, .8, [f"Baseline: EUR {k(BASE)} k at current prices and current volumes. Prices exclude VAT."], 14, GREY)
    for a, no in zip(names, ["supplier", "two-word supplier", "supplier with abbreviation", "brand with parent", "supplier that is also an ordinary word"]):
        it(P, "s4", "slide 4, bid table", "direct", [a], no)
    # 5
    s = slide("Negotiation levers", "Tobias Wendelhorst signalled 3% more for a longer term.\nOne of the bidders is owned by a monastery foundation, so expect slow approvals there.")
    for i, (a, b, c) in enumerate([("Volume bundling (Mengenbündelung)", "Combine lots B and D to reach the next price tier", "Commit to a minimum volume of 80%"),
        ("Competitive tension", "Use the lot A price as anchor against Margin", "Keep two bidders per lot until the final round"),
        ("Payment terms", "Offer prompt payment in return for a 2% discount", "Align all suppliers on 30 days net"),
        ("Specification", "Reduce 14 board grades to 6", "Ask for open-book costing to see the supplier margin")]):
        text(s, .7+(i % 2)*6.05, 1.65+(i//2)*2.6, 5.85, 2.35, [(a, 18, True, TEAL), (b, 15, False, NAVY), (c, 15, False, NAVY)], fill=LIGHT)
    it(P, "s5", "slide 5, body", "direct", ["against Margin"], "supplier name that is also an ordinary word")
    it(P, "n5", "slide 5, notes", "direct", ["Tobias Wendelhorst"], "person at a supplier")
    it(P, "n5", "slide 5, notes", "indirect", ["monastery foundation"], "unusual ownership of a supplier")
    # 6
    s = slide(f"Savings potential of EUR {k(BASE-BEST)} k per year", "The savings are run rate, before one-off tooling costs.\nReference order: the client fitted the taps in the athletes' village of the Paris 2024 Games, which makes printed packaging a prestige topic.")
    rows = [["Lot", "Baseline in EUR k", "Best bid in EUR k", "Saving in EUR k"]]+[[f"{l[0]}  {l[1]}", k(l[2]*l[3]/1000), k(l[2]*min(l[4])/1000), k(l[2]*(l[3]-min(l[4]))/1000)] for l in LOTS]+[["Total", k(BASE), k(BEST), k(BASE-BEST)]]
    table(s, .7, 1.65, 11.9, rows, [5, 2.3, 2.3, 2.3], 14, .47)
    text(s, .6, 5.2, 11.9, 1.5, ["Plant manager Priya Falkenrath asks for four weeks of safety stock", "Reason: the flood of July 2021 stopped production for eleven weeks", "Tooling costs of EUR 38,000 are not deducted"], 15, bullet=True)
    it(P, "s6", "slide 6, body", "direct", ["Priya Falkenrath"], "person")
    it(P, "s6", "slide 6, body", "indirect", ["flood of July 2021"], "public event that hit the plant")
    it(P, "n6", "slide 6, notes", "indirect", ["athletes' village", "Paris 2024"], "reference to a public event")
    # 7
    s = slide("Next steps")
    table(s, .7, 1.7, 11.9, [["Step", "Owner", "Due"], ["Send feedback letters to all bidders", "Category team", "20 March 2026"], ["Final round with Prompt and NFK", "A. Drosselbrink", "2 April 2026"],
        ["Quality audit and sample approval", "Quality, PF", "24 April 2026"], ["Award decision in the steering committee", "Steering committee", "8 May 2026"], ["Sign framework agreement (Rahmenvertrag)", "Legal", "29 May 2026"]], [6.7, 3, 2.2], 15, .66)
    it(P, "s7", "slide 7, table", "direct", ["with Prompt and NFK"], "two suppliers")
    it(P, "s7", "slide 7, table", "direct", ["A. Drosselbrink"], "person, initial and surname")
    it(P, "s7", "slide 7, table", "direct", ["Quality, PF"], "initials of the plant manager", unfair=True)
    # 8 hidden
    s = slide("Backup: background on bidders and contracts")
    text(s, .6, 1.7, 11.9, 4.5, ["Current contract FA-2023-70418 ends on 30 June 2026 with three months notice", "Incumbent had a warehouse fire on 14 February 2022 that was on the national news",
        "Two bidders can add a night shift at short notice", "Price index clause: adjustment twice a year, capped at 4%"], 17, bullet=True)
    s._element.set("show", "0")
    it(P, "s8", "slide 8 (hidden), body", "direct", ["FA-2023-70418"], "contract number")
    it(P, "s8", "slide 8 (hidden), body", "indirect", ["fire on 14 February 2022"], "dated event in the news")
    cp = pr.core_properties; cp.title = "Ostravell packaging negotiation"; cp.author = "Category team"; cp.last_modified_by = "Category team"
    cp.subject = "Corrugated packaging"; cp.keywords = "sourcing, packaging"; cp.created = cp.modified = dt.datetime(2026, 3, 12, 9, 30)
    it(P, "core", "document properties, title", "metadata", ["Ostravell packaging"], "client in title property")
    pr.save(f"{OUT}/{P}")

# ---------- xlsx
def make_xlsx():
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.comments import Comment
    from openpyxl.chart import BarChart, Reference
    from openpyxl.chart.data_source import StrData, StrVal, NumData, NumVal
    from openpyxl.utils import get_column_letter as L
    wb = Workbook(); a = wb.active; a.title = "Bid comparison"; b = wb.create_sheet("Scorecard"); h = wb.create_sheet("Assumptions")
    cache = {}
    def put(ws, ref, v, val=None, fmt=None, bold=False, head=False, fill=None):
        c = ws[ref]; c.value = v; c.font = Font(name="Arial", size=10, bold=bold or head, color="FFFFFF" if head else NAVY)
        if head: c.fill = PatternFill("solid", fgColor=NAVY); c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        if fill: c.fill = PatternFill("solid", fgColor=fill)
        if fmt: c.number_format = fmt
        if ws is not h and c.row > 4: c.border = Border(bottom=Side(style="thin", color="D5DDE0"))
        if val is not None: cache[(ws.title, ref)] = val
    BC = "Bid comparison"
    put(a, "A1", "RFQ bid comparison: corrugated packaging", bold=True); a["A1"].font = Font(name="Arial", size=15, bold=True, color=NAVY)
    put(a, "A2", "Client: Ostravell Armaturen AG, delivery to the Brackenried plant")
    put(a, "A3", "Prices in EUR per 1,000 units, excluding VAT")
    for j, v in enumerate(["Lot", "Description", "Volume in 1,000 units", "Current price"]+SUP+["Best price"]): put(a, f"{L(j+1)}5", v, head=True)
    a.row_dimensions[5].height = 48
    for i, l in enumerate(LOTS):
        r = 6+i
        for j, v in enumerate([l[0], l[1], l[2], l[3]]+l[4]): put(a, f"{L(j+1)}{r}", v, fmt="#,##0" if j > 1 else None)
        put(a, f"J{r}", f"=MIN(E{r}:I{r})", min(l[4]), "#,##0", True)
    put(a, "B12", "Total in EUR k", bold=True); put(a, "B13", "Saving against current price", bold=True); put(a, "B14", "Rank", bold=True)
    tots = [BASE]+TOT+[BEST]
    for j, t in zip("DEFGHIJ", tots):
        put(a, f"{j}12", f"=SUMPRODUCT($C$6:$C$10,{j}6:{j}10)/1000", t, "#,##0.0", True, fill=LIGHT)
        put(a, f"{j}13", f"=1-{j}12/$D$12", 1-t/BASE, "0.0%")
    for i, j in enumerate("EFGHI"): put(a, f"{j}14", f"=RANK({j}12,$E$12:$I$12,1)", sorted(TOT).index(TOT[i])+1, "0")
    put(a, "B16", "Payment terms"); put(a, "B17", "Lead time in days")
    for j, x, y in zip("EFGHI", ["30 days net", "45 days net", "30 days net", "14 days, 2% discount", "60 days net"], [8, 15, 10, 6, 12]): put(a, f"{j}16", x); put(a, f"{j}17", y)
    for c, w in zip("ABCDEFGHIJ", [8, 30, 14, 12, 19, 19, 21, 19, 19, 12]): a.column_dimensions[c].width = w
    a.freeze_panes = "C6"
    def note(ref, t, who):
        c = Comment(t, who); c.width, c.height = 260, 90; a[ref].comment = c
    note("G7", "Tobias Wendelhorst confirmed this price by phone.", "Category team")
    note("I8", "Margin gave this price orally, written offer pending.", "Priya Falkenrath")
    note("C9", "Volume based on the last 12 months.", "Category team")
    it(X, BC+"!A2", "sheet Bid comparison, A2", "direct", ["Ostravell Armaturen AG"], "client")
    it(X, BC+"!A2", "sheet Bid comparison, A2", "direct", ["Brackenried"], "plant town")
    for j, n in zip("EFGHI", SUP): it(X, f"{BC}!{j}5", f"sheet Bid comparison, {j}5", "direct", [n], "supplier, column header")
    it(X, BC+"!G7#", "sheet Bid comparison, comment on G7", "direct", ["Tobias Wendelhorst"], "person")
    it(X, BC+"!I8#", "sheet Bid comparison, comment on I8", "direct", ["Margin gave"], "supplier name that is also an ordinary word")
    it(X, BC+"!I8#", "sheet Bid comparison, comment author on I8", "metadata", ["Priya Falkenrath"], "person as comment author")
    # scorecard
    put(b, "A1", "Supplier scorecard", bold=True); b["A1"].font = Font(name="Arial", size=15, bold=True, color=NAVY)
    put(b, "A2", "Scale 1 (weak) to 5 (strong), weights in row 5")
    for j, v in enumerate(["Supplier", "Price", "Quality", "Delivery reliability", "Sustainability", "Weighted score"]): put(b, f"{L(j+1)}4", v, head=True)
    W = [.4, .25, .2, .15]; put(b, "A5", "Weight", bold=True)
    for j, w in zip("BCDE", W): put(b, f"{j}5", w, fmt="0%")
    put(b, "F5", "=SUM(B5:E5)", 1, "0%")
    SC = [[4, 4, 3, 3], [5, 3, 3, 4], [4, 5, 4, 4], [5, 3, 5, 2], [3, 4, 4, 5]]; WS = []
    for i, sc in enumerate(SC):
        r = 6+i; put(b, f"A{r}", f"='Bid comparison'!{'EFGHI'[i]}5", SUP[i])
        for j, v in zip("BCDE", sc): put(b, f"{j}{r}", v)
        WS.append(sum(x*y for x, y in zip(sc, W))); put(b, f"F{r}", f"=SUMPRODUCT(B{r}:E{r},$B$5:$E$5)", round(WS[-1], 4), "0.00", True, fill=LIGHT)
    put(b, "A12", "Minimum score for the final round: 3.5")
    b.column_dimensions["A"].width = 36
    for c in "BCDEF": b.column_dimensions[c].width = 15
    b.row_dimensions[4].height = 32
    it(X, "cached", "sheet Scorecard, A6:A10 (stored formula results)", "direct", SUP, "names shown through formulas that point to the first sheet")
    c = BarChart(); c.type = "bar"; c.title = "Weighted score by supplier"; c.legend = None; c.height, c.width = 8.5, 18; c.gapWidth = 60
    c.add_data(Reference(b, min_col=6, min_row=6, max_row=10)); c.set_categories(Reference(b, min_col=1, min_row=6, max_row=10))
    se = c.series[0]; se.graphicalProperties.solidFill = TEAL
    from openpyxl.chart.data_source import AxDataSource, StrRef
    se.cat = AxDataSource(strRef=StrRef(f="'Scorecard'!$A$6:$A$10", strCache=StrData(ptCount=5, pt=[StrVal(idx=i, v=n) for i, n in enumerate(SUP)])))
    se.val.numRef.numCache = NumData(formatCode="0.00", ptCount=5, pt=[NumVal(idx=i, v=f"{v:.2f}") for i, v in enumerate(WS)])
    c.x_axis.delete = c.y_axis.delete = False; c.x_axis.scaling.orientation = "maxMin"; c.y_axis.scaling.min = 0; c.y_axis.scaling.max = 5; c.y_axis.majorGridlines = None
    b.add_chart(c, "A14")
    it(X, "chart", "sheet Scorecard, chart labels (cached)", "direct", SUP, "names stored in the chart")
    # hidden
    rows = [("Assumption", "Value"), ("Annual revenue of the client in EUR", 847300000), ("Number of employees", 4218), ("Contract to be replaced", "FA-2023-70418"),
        ("Inflation assumption for paper", 0.03), ("Client background", "Only manufacturer in its sector that runs its own museum of water taps"), ("Exchange rate GBP to EUR", 1.17), ("Bid validity", "90 days from submission")]
    for i, (x, y) in enumerate(rows): put(h, f"A{i+1}", x, head=i == 0); put(h, f"B{i+1}", y, head=i == 0, fmt="#,##0" if isinstance(y, int) else None)
    h.column_dimensions["A"].width = 40; h.column_dimensions["B"].width = 72; h.sheet_state = "hidden"
    it(X, "Assumptions!B2", "sheet Assumptions (hidden), B2", "indirect", [], "exact annual revenue as a number", cell=847300000)
    it(X, "Assumptions!B3", "sheet Assumptions (hidden), B3", "indirect", [], "exact headcount as a number", cell=4218)
    it(X, "Assumptions!B4", "sheet Assumptions (hidden), B4", "direct", ["FA-2023-70418"], "contract number")
    it(X, "Assumptions!B6", "sheet Assumptions (hidden), B6", "indirect", ["museum of water taps"], "unusual fact")
    for ws in (a, b):
        ws.oddHeader.left.text = "Ostravell purchasing" if ws is a else "Supplier scorecard"; ws.oddFooter.left.text = "Confidential"; ws.oddFooter.right.text = "Page &P of &N"
        ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True; ws.sheet_view.showGridLines = False
    it(X, "hf", "sheet Bid comparison, print header", "metadata", ["Ostravell purchasing"], "client in header")
    wb.properties.title = "Bid comparison Ostravell"; wb.properties.creator = "Category team"; wb.properties.created = wb.properties.modified = dt.datetime(2026, 3, 9, 14, 5)
    it(X, "core", "document properties, title", "metadata", ["comparison Ostravell"], "client in title property")
    path = f"{OUT}/{X}"; wb.save(path)
    # store formula results, as Excel would
    from xml.sax.saxutils import escape
    zi = zipfile.ZipFile(path); data = {i: zi.read(i) for i in zi.namelist()}; zi.close()
    for si, ws in enumerate(wb.worksheets, 1):
        fn = f"xl/worksheets/sheet{si}.xml"; x = data[fn].decode()
        for (t, ref), v in cache.items():
            if t != ws.title: continue
            def rep(m):
                attr = re.sub(r' t="\w+"', "", m[1]) + (' t="str"' if isinstance(v, str) else "")
                return f'<c r="{ref}"{attr}>{m[2]}<v>{escape(str(v))}</v></c>'
            x, cnt = re.subn(rf'<c r="{ref}"([^>]*)>(<f>.*?</f>)<v\s*/?>(?:</v>)?</c>', rep, x); assert cnt == 1, ref
        data[fn] = x.encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zo:
        for fn, d in data.items(): zo.writestr(fn, d)

# ---------- pdf
import pymupdf as fitz
class Pdf:
    def __init__(s, footer): s.d = fitz.open(); s.footer = footer; s.F = {"helv": fitz.Font("helv"), "hebo": fitz.Font("hebo")}; s.new()
    def rgb(s, h): return tuple(int(h[i:i+2], 16)/255 for i in (0, 2, 4))
    def new(s):
        s.p = s.d.new_page(width=595, height=842); s.y = 64
        s.p.draw_line((56, 795), (539, 795), color=s.rgb(TEAL), width=.7); s.put(56, 810, s.footer, 8, GREY); s.put(505, 810, f"Page {len(s.d)}", 8, GREY)
    def put(s, x, y, t, size=10, color=NAVY, f="helv"): s.p.insert_text((x, y), t, fontsize=size, fontname=f, color=s.rgb(color))
    def h(s, t, size=13): s.y += 12; s.put(56, s.y, t, size, NAVY if size > 13 else TEAL, "hebo"); s.y += size+7
    def para(s, t, size=10):
        line = ""
        for w in t.split()+[None]:
            if w is None or s.F["helv"].text_length(line+" "+w, size) > 483: s.put(56, s.y, line, size); s.y += size*1.45; line = w or ""
            else: line = (line+" "+w).strip()
        s.y += 5
    def table(s, rows, xs, right=()):
        for i, r in enumerate(rows):
            if i == 0 or i % 2 == 0: s.p.draw_rect((56, s.y-13, 539, s.y+7), color=None, fill=s.rgb(NAVY if i == 0 else LIGHT))
            for j, v in enumerate(r):
                f = "hebo" if i == 0 else "helv"; x = xs[j]
                if j in right: x = xs[j]-s.F[f].text_length(v, 9)
                s.put(x, s.y, v, 9, "FFFFFF" if i == 0 else NAVY, f)
            s.y += 20
        s.y += 6
    def save(s, name, meta, toc):
        s.d.set_metadata(dict(meta, creator="Writer", producer="PDF export", creationDate="D:20261005090000+02'00'", modDate="D:20261005090000+02'00'"))
        if toc: s.d.set_toc(toc)
        s.d.save(f"{OUT}/{name}", garbage=4, deflate=True); s.d.close()

def make_contract():
    p = Pdf("Framework agreement summary, Ostravell and NFK, confidential"); mm = p.put
    p.p.insert_image((409, 40, 539, 78), stream=LOGO)
    p.h("Framework agreement summary", 19); mm(56, p.y, "Rahmenvertrag for corrugated packaging, lots B and D", 11, GREY); p.y += 22
    p.h("1. Parties and term")
    p.table([["Item", "Content"], ["Buyer", "Ostravell Armaturen AG"], ["Supplier", "Nordische Faltkisten Kontor GmbH"], ["Contract number", "FA-2026-81935"], ["Term", "1 July 2026 to 30 June 2028"], ["Extension", "One option of 12 months"]], [64, 210])
    p.h("2. Scope")
    p.para("The agreement covers shipping cartons and corrugated inserts. NFK delivers on call-off within ten working days. The buyer commits to 80% of the forecast volume.")
    p.para("The supplier operates the oldest corrugator still running in northern Germany and keeps a second line as backup capacity.")
    p.h("3. Commercial terms")
    p.para("Payment is due within 30 days net after receipt of invoice (Zahlungsziel 30 Tage netto). A 2% discount applies for prompt payment within 14 days.")
    p.para("Prices are fixed for the first 12 months. After that, prices follow a paper index twice a year, capped at 4% per adjustment.")
    p.para("A volume bonus of 1.5% is paid when annual purchases exceed EUR 750,000.")
    p.new(); p.h("4. Prices")
    p.table([["Lot", "Article", "Volume per year", "EUR per 1,000"], ["B", "Shipping carton, BC flute", "950,000", "597.00"], ["D", "Corrugated insert", "3,100,000", "71.00"], ["D2", "Insert for Aquilento gift set", "on request", "84.50"]], [64, 110, 390, 531], (2, 3))
    p.para("Prices include delivery (DAP) to the main plant in Brackenried and exclude VAT. Pallets are exchanged one for one.")
    p.h("5. Quality and compliance")
    p.para("The supplier maintains ISO 9001 and FSC certification. The defect rate must stay below 0.5% per delivery.")
    p.para("Late deliveries carry a penalty of 0.5% of the order value per working day, limited to 5% in total.")
    p.h("6. Liability and termination")
    p.para("Either party may terminate for good cause without notice. Ordinary termination is possible with three months notice to the end of a quarter.")
    p.para("Force majeure clauses were extended after the buyer made headlines with the record burst pipe test at the Hanover trade fair in 2023.")
    p.new(); p.h("7. Contacts")
    p.table([["Role", "Name", "E-mail", "Phone"], ["Buyer", "Annika Drosselbrink", "a.drosselbrink@ostravell.example", "+49 221 4710 318"], ["Supplier", "Tobias Wendelhorst", "wendelhorst@faltkisten-kontor.example", "+49 40 66969 215"]], [64, 120, 230, 430])
    for r, u in [((228, 104, 420, 124), "a.drosselbrink@ostravell.example")]:
        q = p.p.search_for(u)[0]; p.p.insert_link({"kind": fitz.LINK_URI, "from": q, "uri": "mailto:"+u})
    p.h("8. Escalation")
    p.para("Issues are first discussed at working level. If no solution is found within five working days, both management teams meet.")
    p.para("Performance reviews take place once per quarter. The review covers delivery reliability, quality and open claims.")
    p.save(C, {"title": "Framework agreement Ostravell", "author": "Category team", "subject": "Corrugated packaging", "keywords": "packaging, Rahmenvertrag"},
        [[1, "Parties: Ostravell and Nordische Faltkisten Kontor", 1], [1, "Commercial terms", 1], [1, "Prices", 2], [1, "Quality and compliance", 2], [1, "Contacts", 3], [1, "Escalation", 3]])
    A = lambda pg, pl, ty, st, no, **kw: it(C, pg, pl, ty, st, no, **kw)
    A("pic", "page 1, logo", "picture", [], "client logo as pixels")
    A("p1", "page 1, parties table", "direct", ["Ostravell Armaturen AG"], "client")
    A("p1", "page 1, parties table", "direct", ["Nordische Faltkisten Kontor GmbH"], "supplier, full name")
    A("p1", "page 1, parties table", "direct", ["FA-2026-81935"], "contract number")
    A("p1", "page 1, scope", "direct", ["NFK delivers"], "supplier abbreviation")
    A("p1", "page 1, scope", "indirect", ["oldest corrugator"], "superlative about the supplier")
    A("p2", "page 2, price table", "direct", ["Aquilento"], "product brand")
    A("p2", "page 2, prices", "direct", ["Brackenried"], "plant town")
    A("p2", "page 2, liability", "indirect", ["record burst pipe test"], "public event at a trade fair")
    A("p3", "page 3, contacts", "direct", ["Annika Drosselbrink"], "person")
    A("p3", "page 3, contacts", "direct", ["a.drosselbrink@ostravell.example"], "e-mail (also the link target)")
    A("p3", "page 3, contacts", "direct", ["+49 221 4710 318"], "phone number (fictional range)")
    A("p3", "page 3, contacts", "direct", ["Tobias Wendelhorst"], "person")
    A("p3", "page 3, contacts", "direct", ["wendelhorst@faltkisten-kontor.example"], "e-mail")
    A("p3", "page 3, contacts", "direct", ["+49 40 66969 215"], "phone number (fictional range)")
    A("link", "page 3, link target behind the e-mail", "metadata", ["mailto:a.drosselbrink@ostravell.example"], "hidden link target")
    A("p1 p2 p3", "footer on pages 1 to 3", "direct", ["Ostravell and NFK, confidential"], "client and supplier in footer")
    A("meta", "document properties, title", "metadata", ["agreement Ostravell"], "client in title property")
    A("toc", "bookmark 1", "metadata", ["Parties: Ostravell and Nordische"], "names in bookmark")

def make_savings():
    p = Pdf("Savings report Q3 2026, Ostravell, internal use only")
    p.h("Savings report, third quarter 2026", 19); p.put(56, p.y, "Corrugated packaging, status 5 October 2026", 11, GREY); p.y += 22
    p.h("1. Summary")
    p.para("Realised savings reached EUR 57.4 k in the third quarter, which is 94% of the plan. The full-year run rate stays at EUR 244.5 k.")
    p.para("For Ostravell this equals a cost reduction of 11.5% against the baseline.")
    p.para("The group has been listed in the MDAX since March 2019, so the result will also appear in the investor update.")
    p.h("2. Savings by lot")
    plan = [("A", "Boxilio", 18.0, 17.2), ("B", "Nordische Faltkisten Kontor", 15.4, 14.6), ("C", "Margin Paperworks", 8.9, 8.1), ("D", "Nordische Faltkisten Kontor", 7.8, 7.6), ("E", "Boxilio", 11.0, 9.9)]
    p.table([["Lot", "Supplier", "Plan in EUR k", "Actual in EUR k", "Fulfilment"]]+[[a, b, f"{c:.1f}", f"{d:.1f}", f"{d/c*100:.0f}%"] for a, b, c, d in plan]+[["Sum", "All suppliers", "61.1", "57.4", "94%"]], [64, 100, 350, 440, 531], (2, 3, 4))
    p.para("Lot E is below plan because the new print plates arrived three weeks late.")
    base = p.y+150; p.h("Plan and actual by lot in EUR k")
    for i, (a, b, c, d) in enumerate(plan):
        x = 80+i*92
        for q, (v, cl) in enumerate([(c, "A7B4BB"), (d, TEAL)]):
            p.p.draw_rect((x+q*28, base-v*5.5, x+q*28+25, base), color=None, fill=p.rgb(cl)); p.put(x+q*28+3, base-v*5.5-4, f"{v:.1f}", 8, GREY)
        p.put(x+12, base+13, f"Lot {a}", 9)
    p.put(80, base+32, "Grey: plan, teal: actual", 8, GREY)
    p.new(); p.h("3. Deviations and measures")
    p.table([["Topic", "Effect in EUR k", "Measure"], ["Late print plates", "1.1", "New schedule agreed for November"], ["Extra freight", "0.9", "Bundle call-offs per week"], ["Old stock at old prices", "1.7", "Used up by end of October"]], [64, 290, 320], (1,))
    p.h("4. Outlook")
    p.para("The switch from the former incumbent is complete. Prompt keeps a small emergency volume until December.")
    p.para("Savings are confirmed by Controlling. Priya Falkenrath reports no quality complaints since August.")
    p.para("The team saves about 14 tonnes of cardboard per year through thinner board grades.")
    p.para("The category cost share is small compared with annual sales of EUR 847.3 million.")
    p.h("5. Method")
    p.para("Savings compare the new price with the baseline price, multiplied by the delivered volume. Freight is included, VAT is not.")
    p.save(S, {"title": "Savings report Q3 2026", "author": "Priya Falkenrath", "subject": "Corrugated packaging", "keywords": "savings, packaging"}, None)
    A = lambda pg, pl, ty, st, no, **kw: it(S, pg, pl, ty, st, no, **kw)
    A("p1", "page 1, summary", "direct", ["For Ostravell"], "client")
    A("p1", "page 1, summary", "indirect", ["MDAX since March 2019"], "stock index and listing date")
    A("p1", "page 1, savings table, lots A and E", "direct", ["Boxilio"], "supplier brand")
    A("p1", "page 1, savings table, lots B and D", "direct", ["Nordische Faltkisten Kontor"], "supplier")
    A("p1", "page 1, savings table, lot C", "direct", ["Margin Paperworks"], "supplier")
    A("p1 p2", "footer on pages 1 and 2", "direct", ["2026, Ostravell, internal"], "client in footer")
    A("p2", "page 2, outlook", "direct", ["Prompt keeps"], "supplier name that is also an ordinary word")
    A("p2", "page 2, outlook", "direct", ["Priya Falkenrath reports"], "person")
    A("p2", "page 2, outlook", "indirect", ["847.3"], "exact annual revenue")
    A("meta", "document properties, author", "metadata", ["Priya Falkenrath"], "person as author")

STAY = [(P, t) for t in ["Combine lots B and D to reach the next price tier", "Offer prompt payment in return for a 2% discount", "Ask for open-book costing to see the supplier margin", "All bidders hold ISO 9001 certification",
        "Reduce 14 board grades to 6", "Volume bundling (Mengenbündelung)", "Check whether the spend figures include freight.", "capped at 4%", "244.5"]] + \
       [(X, t) for t in ["Prices in EUR per 1,000 units, excluding VAT", "14 days, 2% discount", "Delivery reliability", "Volume based on the last 12 months.", "Minimum score for the final round: 3.5", "90 days from submission"]] + \
       [(C, t) for t in ["Zahlungsziel 30 Tage netto", "ISO 9001", "for prompt payment within 14 days", "597.00", "One option of 12 months", "Force majeure"]] + \
       [(S, t) for t in ["Late print plates", "Savings are confirmed by Controlling.", "57.4", "Bundle call-offs per week"]]
IDENT = {"client": ["Ostravell Armaturen AG", "Ostravell"], "suppliers": [["Prompt Kartonagen GmbH", "Prompt"], ["Silver Harrow Ltd", "Silver Harrow"], ["Nordische Faltkisten Kontor GmbH", "Nordische Faltkisten Kontor", "NFK"],
    ["Boxilio", "Tessmoor Holding SE", "Tessmoor"], ["Margin Paperworks Ltd", "Margin Paperworks", "Margin"]], "supplier_parent": {"Boxilio": "Tessmoor Holding SE"},
    "people": ["Annika Drosselbrink", "Tobias Wendelhorst", "Priya Falkenrath"], "initials": {"PF": "Priya Falkenrath"}, "product_brand": "Aquilento", "plant_town": "Brackenried", "annual_revenue_eur": 847300000, "headcount": 4218,
    "contract_numbers": ["FA-2023-70418", "FA-2026-81935"], "domains": ["ostravell.example", "faltkisten-kontor.example"], "phones": ["+49 221 4710 318", "+49 40 66969 215"], "founding_year": 1887}

# ---------- reopen and verify
def extract():
    from pptx import Presentation
    import openpyxl, pikepdf
    T = {f: {} for f in (P, X, C, S)}
    pr = Presentation(f"{OUT}/{P}"); t = T[P]; t["alt"] = ""
    for i, s in enumerate(pr.slides, 1):
        o = []
        for sh in s.shapes:
            if sh.has_text_frame: o.append(sh.text_frame.text)
            if getattr(sh, "has_table", False) and sh.has_table: o += [c.text for r in sh.table.rows for c in r.cells]
            if sh.shape_type == 13: t["alt"] += sh._element.nvPicPr.cNvPr.get("descr")+"\n"; t["pic"] = "x"
            if getattr(sh, "has_chart", False) and sh.has_chart:
                t["chart"] = "\n".join(sh.chart.plots[0].categories)
                w = openpyxl.load_workbook(io.BytesIO(sh.chart.part.chart_workbook.xlsx_part.blob)); t["emb"] = "\n".join(str(c) for r in w.active.values for c in r)
        t[f"s{i}"] = "\n".join(o)
        if s.has_notes_slide: t[f"n{i}"] = s.notes_slide.notes_text_frame.text
    assert pr.slides[7]._element.get("show") == "0"
    c = pr.core_properties; t["core"] = "\n".join([c.title, c.author, c.subject, c.keywords, c.last_modified_by])
    t = T[X]; w = openpyxl.load_workbook(f"{OUT}/{X}"); v = openpyxl.load_workbook(f"{OUT}/{X}", data_only=True); vals = {}
    assert w["Assumptions"].sheet_state == "hidden"
    for ws in w:
        for r in ws.iter_rows():
            for q in r:
                if q.value is not None: t[f"{ws.title}!{q.coordinate}"] = str(q.value); vals[f"{ws.title}!{q.coordinate}"] = q.value
                if q.comment: t[f"{ws.title}!{q.coordinate}#"] = q.comment.text+"\n"+q.comment.author
                if isinstance(q.value, str) and q.value.startswith("="): assert v[ws.title][q.coordinate].value is not None, q.coordinate
    t["cached"] = "\n".join(str(v["Scorecard"][f"A{r}"].value) for r in range(6, 11)); t["hf"] = "\n".join(x.oddHeader.left.text or "" for x in w)
    t["core"] = f"{w.properties.title}\n{w.properties.creator}"; z = zipfile.ZipFile(f"{OUT}/{X}"); t["chart"] = z.read("xl/charts/chart1.xml").decode()
    for f in (C, S):
        t = T[f]; d = fitz.open(f"{OUT}/{f}")
        for i, pg in enumerate(d, 1):
            t[f"p{i}"] = pg.get_text()
            if pg.get_images(): t["pic"] = "x"
            for l in pg.get_links(): t["link"] = l["uri"]
        t["toc"] = "\n".join(e[1] for e in d.get_toc())
        with pikepdf.open(f"{OUT}/{f}") as pk: t["meta"] = "\n".join(str(q) for q in pk.docinfo.values())
    return T, vals

def verify():
    T, vals = extract(); bad = []
    for i in items:
        for loc in ([i["_loc"]] if "!" in i["_loc"] else i["_loc"].split()):
            if loc not in T[i["file"]]: bad.append((i["id"], "no place", loc)); continue
            for s in i["strings"]:
                if s not in T[i["file"]][loc]: bad.append((i["id"], "absent", s))
        if "cell_value" in i and vals.get(i["_loc"]) != i["cell_value"]: bad.append((i["id"], "cell"))
        if not i["strings"] and "cell_value" not in i and i["type"] != "picture": bad.append((i["id"], "empty"))
    toks = r"Ostrav|OSTRAV|Brackenr|Aquilen|Drossel|Wendelh|Falkenr|\bPrompt\b|Silver H|NFK|Nordische|Boxilio|Tessmoor|\bMargin\b|847|4,218|4218|FA-20|1887|66969|4710|\.example"
    for f, t in T.items():
        ss = sorted({s for i in items if i["file"] == f for s in i["strings"]}, key=len, reverse=True)
        whole = "\n".join(t.values())
        for loc, x in t.items():
            if any(i.get("cell_value") is not None and i["_loc"] == loc for i in items): continue
            for s in ss: x = x.replace(s, " ")
            for m in re.finditer(toks, x): bad.append((f, loc, "uncovered", x[max(0, m.start()-25):m.end()+25]))
        for m in re.finditer("[\u2010-\u2015]", whole): bad.append((f, "dash"))
        for sf, st in STAY:
            if sf != f: continue
            if st not in whole: bad.append((f, "stay absent", st))
            for s in ss:
                if s.lower() in st.lower() or st.lower() in s.lower(): bad.append((f, "collision", s, st))
    if len(STAY) != 25: bad.append(("stay", len(STAY)))
    return bad

make_pptx(); make_xlsx(); make_contract(); make_savings()
bad = verify()
from collections import Counter
print(len(items), Counter(i["type"] for i in items), Counter(i["file"] for i in items), "unfair", sum(i["unfair"] for i in items), "stay", len(STAY))
for b in bad: print("PROBLEM", b)
json.dump({"items": [{a: b for a, b in i.items() if a != "_loc"} for i in items], "must_stay": [{"file": f, "text": t} for f, t in STAY], "identities": IDENT}, open(f"{HERE}/answers.json", "w"), ensure_ascii=False, indent=1)
sys.exit(bool(bad))
