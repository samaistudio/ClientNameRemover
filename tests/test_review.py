"""One test for each problem an outside review of the first version found."""
import io
import re
import zipfile

import openpyxl
import pikepdf
import pymupdf
import pytest
from openpyxl.worksheet.table import Table
from PIL import Image
from pptx import Presentation

from test_cnr import cli, office, one_page, pdf, plan, text_of
from cnr.check import check
from cnr.plan import Plan, PlanError


def names(*forms, **extra):
    return Plan({"names": [{"placeholder": "Client A", "forms": list(forms)}], **extra})


def book(fill, change=None):
    wb = openpyxl.Workbook()
    fill(wb)
    out = io.BytesIO()
    wb.save(out)
    if change is None:
        return out.getvalue()
    new = io.BytesIO()
    with zipfile.ZipFile(out) as a, zipfile.ZipFile(new, "w") as b:
        for n in a.namelist():
            b.writestr(n, change(n, a.read(n)))
    return new.getvalue()


def cleaned_book(data, p):
    out = office.clean(data, p, [])
    assert not [x for x in check(out, p) if x[0] == "leak"]
    return openpyxl.load_workbook(io.BytesIO(out)), out


@pytest.mark.parametrize("form, text, after", [
    ("Velmo", "Velmogruppe", "Client A-gruppe"), ("Velmo", "V E L M O", "Client A"), ("Vexo", "vexo.png", "Client A.png"),
    ("Škarn", "Skarn, S\u030ckarn, Škarn", "Client A, Client A, Client A"), ("K&R", "K & R and K&&R", "Client A and Client A"),
    ("Fibra", "ﬁbra", "Client A"), ("Mürlin", "https://x.example/M%C3%BCrlin/x", "[link]"),
])
def test_spellings(form, text, after):
    assert names(form).replace(text)[0] == after


def test_checker_points_at_loose_short_matches():
    d = one_page(lambda p: p.insert_text((50, 100), "Vexogruppe"))
    assert [x[0] for x in check(d, names("Vexo"))][:1] == ["look"]


def test_numbers_do_not_touch_cell_addresses():
    def fill(wb):
        ws = wb.active
        ws["A400"], ws["A407"], ws["A1250"] = "keep", 407, 1250
        ws["B1"], ws["B2"], ws["B3"] = "=SUM(A400:A1250)", "=A407/1250", "=A407*2"
    p = names("Nordwall", numbers=[{"value": "407", "replace": "400"}, {"value": "1250", "replace": "1300"}])
    ws = cleaned_book(book(fill), p)[0].active
    assert (ws["A400"].value, ws["A407"].value, ws["A1250"].value) == ("keep", 400, 1300)
    assert (ws["B1"].value, ws["B2"].value, ws["B3"].value) == ("=SUM(A400:A1250)", "=A407/1300", "=A407*2")


def test_names_do_not_touch_structure():
    def fill(wb):
        wb.active["BQ12"], wb.active["A1"], wb.active["A2"] = "BQ plans", "=BQ12", "=SUM(BQ:BQ)"
    ws = cleaned_book(book(fill), names("BQ"))[0].active
    assert (ws["BQ12"].value, ws["A1"].value, ws["A2"].value) == ("Client A plans", "=BQ12", "=SUM(BQ:BQ)")
    p = Presentation()
    p.slides.add_slide(p.slide_layouts[6]).shapes.add_shape(52, 0, 0, 100, 100).text = "Chevron"
    buf = io.BytesIO()
    p.save(buf)
    out = office.clean(buf.getvalue(), names("Chevron", "Accent"), [])
    shape = Presentation(io.BytesIO(out)).slides[0].shapes[0]
    assert shape.auto_shape_type == 52 and shape.text == "Client A"
    assert b'val="accent1"' in b"".join(zipfile.ZipFile(io.BytesIO(out)).read(n) for n in zipfile.ZipFile(io.BytesIO(out)).namelist())


def test_table_headers_and_names_stay_different():
    def fill(wb):
        ws = wb.active
        ws.append(["Nordwall", "NWK", "Other"])
        ws.append([1, 2, 3])
        ws.add_table(Table(displayName="Prices", ref="A1:C2"))
        ws["E1"] = "=SUM(Prices[NWK])"
        from openpyxl.workbook.defined_name import DefinedName
        for n, c in (("Nordwall_Total", "A"), ("NWK_Total", "B")):
            wb.defined_names[n] = DefinedName(n, attr_text=f"Sheet!${c}$2")
        ws["E2"] = "=NWK_Total+Nordwall_Total"
    wb, _ = cleaned_book(book(fill), plan())
    ws = wb.active
    headers = [c.value for c in ws[1]][:3]
    assert headers == ["Client A", "Client A 2", "Other"] == [c.name for c in ws.tables["Prices"].tableColumns]
    assert ws["E1"].value == "=SUM(Prices[Client A 2])"
    assert len(wb.defined_names) == 2 and set(re.findall(r"\w+", ws["E2"].value)) == set(wb.defined_names)


def test_rounded_total_does_not_come_back():
    def fill(wb):
        wb.active["A1"], wb.active["A2"], wb.active["A3"] = 200.1, 187.3, "=SUM(A1:A2)"
    data = book(fill, lambda n, b: re.sub(rb"(<f>SUM\(A1:A2\)</f>)<v ?/?>(</v>)?", rb"\1<v>387.4</v>", b))
    ws = cleaned_book(data, plan(numbers=[{"value": "387.4", "replace": "400"}]))[0].active
    assert ws["A3"].value == 400


def test_page_setup_survives():
    def fill(wb):
        wb.active.page_setup.orientation = "landscape"
    assert cleaned_book(book(fill), plan())[0].active.page_setup.orientation == "landscape"


def test_strict_format_is_refused():
    data = book(lambda wb: None, lambda n, b: b.replace(b"http://schemas.openxmlformats.org/spreadsheetml/2006/main", b"http://purl.oclc.org/ooxml/spreadsheetml/main"))
    with pytest.raises(office.Blocked):
        office.clean(data, plan(), [])


def with_pdf(change, text="Quote"):
    doc = pikepdf.open(io.BytesIO(one_page(lambda p: p.insert_text((50, 100), text))))
    change(doc)
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()


def test_text_in_pattern_or_mask_is_refused():
    def pattern(doc):
        s = doc.make_stream(b"BT /F1 9 Tf (Nordwall) Tj ET", Type=pikepdf.Name.Pattern, PatternType=1, PaintType=1, TilingType=1, BBox=[0, 0, 9, 9], XStep=9, YStep=9)
        doc.pages[0].Resources.Pattern = pikepdf.Dictionary(P1=doc.make_indirect(s))

    def mask(doc):
        g = doc.make_indirect(doc.make_stream(b"BT /F1 9 Tf (Nordwall) Tj ET", Type=pikepdf.Name.XObject, Subtype=pikepdf.Name.Form, BBox=[0, 0, 9, 9]))
        state = pikepdf.Dictionary(Type=pikepdf.Name.ExtGState, SMask=pikepdf.Dictionary(S=pikepdf.Name.Luminosity, G=g))
        doc.pages[0].Resources.ExtGState = pikepdf.Dictionary(G1=doc.make_indirect(state))
    for change in (pattern, mask):
        with pytest.raises(office.Blocked):
            pdf.clean(with_pdf(change), plan(), [])


def test_font_names_are_cleaned():
    def change(doc):
        for o in doc.objects:
            if isinstance(o, pikepdf.Dictionary) and o.get("/Type") == "/Font":
                o.BaseFont = pikepdf.Name("/ABCDEF+NordwallSans-Bold")
    assert any("Nordwall" in x[2] for x in check(with_pdf(change), plan()))
    assert not check(pdf.clean(with_pdf(change), plan(), []), plan())


def test_kept_pdf_photo_loses_its_camera_data():
    im, buf = Image.new("RGB", (80, 60), (90, 20, 20)), io.BytesIO()
    exif = Image.Exif()
    exif[0x010E] = "Nordwall plant"
    im.save(buf, "JPEG", exif=exif)
    data = one_page(lambda p: p.insert_image(pymupdf.Rect(50, 50, 130, 110), stream=buf.getvalue()))
    raw = pdf.read(data)[1][0][2]
    out = pdf.clean(data, plan(keep_pictures=[office.digest(raw)]), [])
    assert b"Nordwall plant" in raw and b"Nordwall plant" not in out
    page = pymupdf.open(stream=out)[0]
    assert page.get_pixmap().pixel(90, 80)[0] < 110


def test_slanted_text_keeps_its_neighbours():
    def draw(p):
        p.insert_text((100, 300), "Alpha Nordwall omega", fontsize=14, morph=(pymupdf.Point(100, 300), pymupdf.Matrix(45)))
    text = "".join(c for c in text_of(pdf.clean(one_page(draw), plan(), [])) if c.isalnum())
    assert "Nordwall" not in text and "Alpha" in text and "omega" in text


def test_crop_and_page_turn_stay():
    def change(doc):
        doc.pages[0].obj.CropBox = pikepdf.Array([0, 300, 400, 842])
        doc.pages[0].obj.Rotate = 90
    out = pikepdf.open(io.BytesIO(pdf.clean(with_pdf(change, "Nordwall offer"), plan(), [])))
    assert [float(x) for x in out.pages[0].obj.CropBox] == [0, 300, 400, 842] and out.pages[0].obj.Rotate == 90


def test_release_is_tied_to_the_plan(tmp_path):
    (tmp_path / "a.pdf").write_bytes(one_page(lambda p: p.insert_text((50, 100), "Nordwall")))
    p = tmp_path / "plan.json"
    p.write_text('{"names": [{"placeholder": "Client A", "forms": ["Nordwall"]}]}')
    cli.main(["clean", str(tmp_path / "a.pdf"), "--plan", str(p), "--out", str(tmp_path / "o")])
    p.write_text('{"names": [{"placeholder": "Client A", "forms": ["Otherco"]}]}')
    with pytest.raises(PlanError):
        cli.release([tmp_path / "o/a.pdf"], tmp_path, tmp_path / "f", "Test Person")
    with pytest.raises(PlanError):
        Plan({"names": []})


def test_slanted_name_goes_completely_and_label_follows_the_slant():
    def draw(p):
        p.insert_text((100, 400), "DRAFT NWK-INTERN", fontsize=30, morph=(pymupdf.Point(100, 400), pymupdf.Matrix(38)))
    out = pdf.clean(one_page(draw), plan(), [])
    spans = [(s["text"], line["dir"]) for b in pymupdf.open(stream=out)[0].get_text("dict")["blocks"] for line in b["lines"] for s in line["spans"]]
    text = "".join(t for t, _ in spans)
    assert "N-" not in text and "W" not in text and "DRAFT" in text and "INTERN" in text
    assert all(abs(d[0] - .788) < .02 and d[1] < 0 for _, d in spans)


def test_name_in_pieces_inside_a_formula():
    def fill(wb):
        wb.active["A1"], wb.active["A2"] = '="Nord"&"wall "&B1', '="a"&"b"'
    ws = cleaned_book(book(fill), plan())[0].active
    assert (ws["A1"].value, ws["A2"].value) == ('="Client A "&B1', '="a"&"b"')


def test_drawn_names_are_reported_and_can_be_removed():
    data = one_page(lambda p: [p.draw_line((50, 50), (70, 90)), p.draw_line((70, 90), (90, 50)), p.draw_line((50, 200), (300, 200))])
    notes = pdf.read(data)[2]
    assert any("[49, 49, 91, 91]" in n for n in notes)
    p = plan(remove_drawings=[{"file": "a.pdf", "page": 1, "box": [49, 49, 91, 91]}])
    out = pdf.clean(data, p, [], "a.pdf")
    assert not any("drawn lines" in n for n in pdf.read(out)[2])
    assert any(d["items"][0][0] == "l" for d in pymupdf.open(stream=out)[0].get_drawings())


def test_drawn_shape_on_a_slide():
    p = Presentation()
    s = p.slides.add_slide(p.slide_layouts[6])
    s.shapes.build_freeform(0, 0).add_line_segments([(9, 9), (5, 20)]).convert_to_shape().name = "Freeform 7"
    buf = io.BytesIO()
    p.save(buf)
    assert any("Freeform 7" in n for n in office.read(buf.getvalue())[2])
    out = office.clean(buf.getvalue(), plan(remove_drawings=[{"file": "a.pptx", "slide": 1, "shape": "Freeform 7"}]), [], file="a.pptx")
    assert len(Presentation(io.BytesIO(out)).slides[0].shapes) == 0


def test_hint_inside_a_longer_word_is_not_a_leak():
    p = names("Nordwall", hints=[{"find": "Tann", "replace": "tree"}])
    assert [x[0] for x in check(one_page(lambda q: q.insert_text((50, 100), "Tannenholz")), p)][:1] == ["look"]


def test_file_properties_are_empty_but_not_missing():
    """macOS Quick Look hangs on a workbook whose properties part has no elements."""
    out = office.clean(book(lambda wb: None), plan(), [])
    core = zipfile.ZipFile(io.BytesIO(out)).read("docProps/core.xml")
    assert b"creator></" in core or b"creator/>" in core
    assert not openpyxl.load_workbook(io.BytesIO(out)).properties.creator


def test_the_rest_of_a_pdf_line_does_not_move():
    """PyMuPDF 2.0 to 2.3 moves it by one letter, so requirements.txt stays below 2."""
    data = one_page(lambda p: p.insert_text((60, 100), "Paid to Nordwall for lamps", fontsize=11))
    where = [next(w[0] for w in pymupdf.open(stream=d)[0].get_text("words") if w[4] == "lamps") for d in (data, pdf.clean(data, plan(), []))]
    assert abs(where[0] - where[1]) < 0.2


def test_label_uses_the_free_space_next_to_a_short_name():
    data = one_page(lambda p: [p.insert_text((50, 100), "NWK", fontsize=10), p.insert_text((200, 100), "17.2", fontsize=10),
                               p.insert_text((50, 130), "NWK sells", fontsize=10)])
    page = pymupdf.open(stream=pdf.clean(data, plan(), []))[0]
    sizes = [s["size"] for b in page.get_text("dict")["blocks"] for line in b["lines"] for s in line["spans"] if "Client" in s["text"]]
    assert sorted(round(s, 1) for s in sizes)[1] == 10 and min(sizes) < 10
