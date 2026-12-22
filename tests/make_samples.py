"""Build the sample files. Every company, person and number here is invented."""
import io
import sys
from pathlib import Path

import openpyxl
import pikepdf
import pymupdf
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.table import Table
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches, Pt

LINK = "https://nordwall-dataroom.example/project"


def logo(text, size=(420, 120)):
    im = Image.new("RGB", size, (20, 70, 60))
    ImageDraw.Draw(im).text((30, 45), text, fill="white")
    out = io.BytesIO()
    im.save(out, "PNG")
    out.seek(0)
    return out


def deck(path):
    p = Presentation()
    s = p.slides.add_slide(p.slide_layouts[0])
    s.shapes.title.text = "Procurement review for Nordwall Küchen GmbH"
    s.placeholders[1].text = "Steering committee, prepared for the client\nContact: Katrin Vossberg"
    pic = s.shapes.add_picture(logo("NORDWALL"), Inches(.3), Inches(.2), Inches(2))
    pic._element.nvPicPr.cNvPr.set("descr", "Logo of Nordwall Küchen")
    s = p.slides.add_slide(p.slide_layouts[1])
    s.shapes.title.text = "Where the spend goes"
    body = s.placeholders[1].text_frame
    par = body.paragraphs[0]
    for part, bold in (("Nord", True), ("wall", False), (" buys worktops for EUR 48.37 million a year", False)):
        r = par.add_run()
        r.text, r.font.bold = part, bold
    body.add_paragraph().text = "Supplier Tarnholz AG holds 62% of the volume, supplier Brevik Beslag AS holds 21%"
    body.add_paragraph().text = "NWK is the only kitchen maker with its own sawmill in Hintersee"
    body.add_paragraph().text = "A new wall unit and better north side storage are not part of this project"
    s.notes_slide.notes_text_frame.text = "Katrin Vossberg said that Tarnholz raised prices twice. Do not share with Brevik."
    s = p.slides.add_slide(p.slide_layouts[5])
    s.shapes.title.text = "Spend by supplier"
    data = CategoryChartData()
    data.categories = ["Tarnholz", "Brevik Beslag", "Others"]
    data.add_series("Nordwall spend 2025", (29.99, 10.16, 8.22))
    s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1.6), Inches(7), Inches(4.5), data)
    s = p.slides.add_slide(p.slide_layouts[5])
    s.shapes.title.text = "Next steps"
    s._element.set("show", "0")
    t = s.shapes.add_table(3, 2, Inches(1), Inches(1.8), Inches(7), Inches(1.5)).table
    for r, row in enumerate((("Step", "Owner"), ("Tender for worktops", "K. Vossberg"), ("Talk to Tarn-Holz", "Team"))):
        for c, v in enumerate(row):
            t.cell(r, c).text = v
    box = s.shapes.add_textbox(Inches(1), Inches(5), Inches(6), Inches(.6))
    run = box.text_frame.paragraphs[0].add_run()
    run.text, run.font.size = "Data room", Pt(14)
    run.hyperlink.address = LINK
    c = p.core_properties
    c.author, c.last_modified_by, c.title, c.subject = "Jonas Petermann", "Katrin Vossberg", "Nordwall steering deck", "Project Birch"
    p.save(path)


def book(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Nordwall spend"
    rows = [("Supplier", "Category", "Spend 2025 (EUR)"), ("Tarnholz AG", "Worktops", 29990000), ("Brevik Beslag AS", "Fittings", 10160000),
            ("Lumeno S.r.l.", "Lighting", 8220000)]
    for r in rows:
        ws.append(r)
    ws["B5"], ws["C5"] = "Total", "=SUM(C2:C4)"
    ws["A7"] = "Contact: k.vossberg@nordwall-kuechen.example, +49 30 5550 1234"
    ws["C2"].comment = Comment("Tarnholz sent the wrong invoice in March", "Jonas Petermann")
    ws.oddHeader.center.text = "Nordwall Küchen GmbH, confidential"
    ws.add_table(Table(displayName="Tarnholz_prices", ref="A1:C4"))
    s2 = wb.create_sheet("Summary")
    s2["A1"], s2["B1"] = "Total from Nordwall sheet", "='Nordwall spend'!C5"
    s2["A2"], s2["B2"] = "Label", '=IF(B1>0,"Nordwall is above plan","below plan")'
    s2["A3"], s2["B3"] = "Annual revenue in EUR million", 387.4
    s2["A4"], s2["B4"] = "Employees", 1912
    ch = BarChart()
    ch.title = "Nordwall suppliers"
    ch.add_data(Reference(ws, min_col=3, min_row=1, max_row=4), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=2, max_row=4))
    s2.add_chart(ch, "D2")
    h = wb.create_sheet("Old")
    h["A1"], h["A2"] = "Lumeno rebate, agreed by phone", "NORDWALL KUECHEN"
    h.sheet_state = "veryHidden"
    wb.defined_names["Nordwall_total"] = DefinedName("Nordwall_total", attr_text="'Nordwall spend'!$C$5")
    s2["B5"] = "=Nordwall_total"
    wb.properties.creator, wb.properties.title = "Jonas Petermann", "Nordwall spend cube"
    wb.save(path)


def report(path):
    d = pymupdf.open()
    p = d.new_page()
    y = 90
    p.insert_image(pymupdf.Rect(400, 30, 560, 75), stream=logo("NORDWALL").getvalue())
    p.insert_text((60, y), "Final report for Nordwall Küchen GmbH", fontsize=18, fontname="hebo")
    lines = ["Nordwall Küchen makes fitted kitchens at its plant in Hintersee.", "Revenue was EUR 387.4 million with 1,912 employees.",
             "The largest contract is with Tarnholz AG, followed by Brevik", "Beslag AS and Lumeno S.r.l. from Italy.",
             "We suggest a second source for worktops, which saves about 6%.", "Katrin Vossberg will own the tender. Phone +49 30 5550 1234."]
    for i, t in enumerate(lines):
        p.insert_text((60, y + 40 + i * 14), t, fontsize=11)
    p.insert_text((60, 400), "Internal: Nordwall may close Hintersee in 2027", fontsize=9, color=(1, 1, 1))
    p.insert_text((560, 500), "Source: Nordwall controlling", fontsize=9, rotate=90)
    p.add_text_annot((300, 300), "Check with Jonas Petermann", icon="Note")
    p.insert_link({"kind": pymupdf.LINK_URI, "from": pymupdf.Rect(60, 380, 200, 395), "uri": LINK})
    p = d.new_page()
    p.insert_text((60, 80), "Prices offered by Tarnholz and Lumeno", fontsize=14)
    for i, t in enumerate(["Tarnholz        41.20 per piece", "Lumeno          12.75 per piece", "Market average  38.90 per piece"]):
        p.insert_text((60, 110 + i * 13), t, fontsize=10, fontname="cour")
    d.set_toc([[1, "Report for Nordwall", 1], [1, "Offer from Tarnholz", 2]])
    d.set_metadata({"author": "Jonas Petermann", "title": "Nordwall final report"})
    d.embfile_add("nordwall_raw.txt", b"Raw data Nordwall Kuechen GmbH")
    raw = io.BytesIO(d.tobytes())
    with pikepdf.open(raw) as pdf:
        with pdf.open_metadata() as m:
            m["dc:description"] = "Nordwall Kuechen"
        pdf.save(path)


def main(folder):
    folder = Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    deck(folder / "Nordwall steering deck.pptx")
    book(folder / "Nordwall spend.xlsx")
    report(folder / "Nordwall final report.pdf")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "samples/set1")
