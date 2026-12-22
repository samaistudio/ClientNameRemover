import hashlib
import io
import json
import sys
import zipfile
from pathlib import Path

import openpyxl
import pikepdf
import pymupdf
import pypdf
import pytest
from pptx import Presentation

HERE = Path(__file__).parent
sys.path[:0] = [str(HERE.parent / "skill/client-name-remover/scripts"), str(HERE)]

import make_samples  # noqa: E402
import score  # noqa: E402
import set1_answers  # noqa: E402
from cnr import cli, office, pdf  # noqa: E402
from cnr.check import check  # noqa: E402
from cnr.plan import Plan, PlanError  # noqa: E402

NAMES = [{"placeholder": "Client A", "forms": ["Nordwall Küchen GmbH", "Nordwall", "NWK"]},
         {"placeholder": "Supplier 1", "forms": ["Lumeno S.r.l.", "Lumeno"]}]


def plan(**extra):
    return Plan({"names": NAMES, **extra})


def deck_with(parts):
    """A small deck with extra raw parts."""
    out = io.BytesIO()
    p = Presentation()
    p.slides.add_slide(p.slide_layouts[6])
    p.save(out)
    with zipfile.ZipFile(out, "a") as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return out.getvalue()


def one_page(draw):
    d = pymupdf.open()
    draw(d.new_page())
    return d.tobytes()


def text_of(data):
    return "\n".join(p.extract_text() for p in pypdf.PdfReader(io.BytesIO(data)).pages)


@pytest.mark.parametrize("before, after", [
    ("NORDWALL KUECHEN GMBH", "Client A"),
    ("nordwall-küchen gmbh", "Client A"),
    ("Nord\u00adwall", "Client A"),
    ("die Nordwallgruppe", "die Client A-gruppe"),
    ("Nordwalls Einkauf", "Client A Einkauf"),
    ("Nordwall's team", "Client A's team"),
    ("NWK and nwk", "Client A and nwk"),
    ("Lumeno S.r.l., Italy", "Supplier 1, Italy"),
    ("see www.nordwall.example/a for more", "see [link] for more"),
    ("mail a.b@other.example now", "mail [email] now"),
    ("a.b@other\u00adfirm.example", "[email]"),
    ("on 01.02.2026 we paid 12,500", "on 01.02.2026 we paid 12,500"),
    ("ISO 9001, 2024-2025, 10.5%", "ISO 9001, 2024-2025, 10.5%"),
    ("a north wall", "a north wall"),
])
def test_text(before, after):
    assert plan().replace(before)[0] == after


@pytest.mark.parametrize("before, after", [
    ("EUR 387.4 million", "EUR 400 million"), ("387,4 Mio.", "400 Mio."), ("387,400 thousand", "400,000 thousand"),
    ("EUR 387.400.000", "EUR 400,000,000"), ("1387.4", "1387.4"), ("387.45", "387.45"),
])
def test_figure_in_text(before, after):
    assert plan(numbers=[{"value": "387.4", "replace": "400"}]).replace(before)[0] == after


def test_figure_in_cells():
    p = plan(numbers=[{"value": "387.4", "replace": "400"}])
    assert [p.number(v) for v in ("387.4", "387.4126", "387400", "387400000", "-387.4", "388")] == ["400", "400", "400000", "400000000", "-400", None]


@pytest.mark.parametrize("bad", [
    {"names": [{"placeholder": "Client A", "forms": ["X"]}]},
    {"names": [{"placeholder": "Nordwall 1", "forms": ["Nordwall"]}]},
    {"names": [{"placeholder": "A 1", "forms": ["Same"]}, {"placeholder": "A 2", "forms": ["same"]}]},
    {"names": [], "numbers": [{"value": "12", "replace": "10"}]},
    {"names": [], "patterns": ["everything"]},
])
def test_unsafe_plans_are_refused(bad):
    with pytest.raises(PlanError):
        Plan(bad)


@pytest.mark.parametrize("name", ["ppt/vbaProject.bin", "ppt/embeddings/oleObject1.bin", "ppt/media/movie.mp4", "xl/model/item.data"])
def test_unreadable_parts_stop_the_file(name):
    with pytest.raises(office.Blocked):
        office.clean(deck_with({name: b"Nordwall"}), plan(), [])


@pytest.mark.parametrize("name", ["customXml/item1.xml", "ppt/changesInfos/changesInfo1.xml", "ppt/tags/tag1.xml", "docProps/custom.xml"])
def test_history_and_custom_parts_are_removed(name):
    out = office.clean(deck_with({name: b"<x>Nordwall</x>"}), plan(), [])
    assert name not in zipfile.ZipFile(io.BytesIO(out)).namelist()


def test_part_named_after_client_is_renamed():
    out = office.clean(deck_with({"ppt/media/nordwall_logo.png": make_samples.logo("x").getvalue()}), plan(), [])
    assert not any("nordwall" in n for n in zipfile.ZipFile(io.BytesIO(out)).namelist())
    assert Presentation(io.BytesIO(out))


def test_two_sheets_can_not_get_the_same_name():
    wb = openpyxl.Workbook()
    wb.active.title = "Nordwall"
    wb.create_sheet("NWK")["A1"] = "=Nordwall!A1"
    out = io.BytesIO()
    wb.save(out)
    new = openpyxl.load_workbook(io.BytesIO(office.clean(out.getvalue(), plan(), [])))
    assert new.sheetnames == ["Client A", "Client A 2"]
    assert new["Client A 2"]["A1"].value == "='Client A'!A1"


def test_kept_picture_stays_and_others_go_grey():
    p = Presentation()
    s = p.slides.add_slide(p.slide_layouts[6])
    keep, lose = make_samples.logo("map", (50, 50)).getvalue(), make_samples.logo("Nordwall", (60, 40)).getvalue()
    for data in (keep, lose):
        s.shapes.add_picture(io.BytesIO(data), 0, 0)
    out = io.BytesIO()
    p.save(out)
    new = Presentation(io.BytesIO(office.clean(out.getvalue(), plan(keep_pictures=[office.digest(keep)]), [])))
    from PIL import Image
    colours = [Image.open(io.BytesIO(x.image.blob)).convert("RGB").getpixel((0, 0)) for x in new.slides[0].shapes]
    assert colours == [(20, 70, 60), (222, 225, 223)]


def test_pdf_text_is_deleted_and_neighbours_stay():
    def draw(p):
        for i, t in enumerate(["Line above stays whole", "Offer from Lumeno S.r.l. for lamps", "Line below stays whole"]):
            p.insert_text((50, 100 + i * 10), t, fontsize=10)
    out = pdf.clean(one_page(draw), plan(), [])
    text = text_of(out)
    assert "Lumeno" not in text and "Line above stays whole" in text and "Line below stays whole" in text
    assert "Offer from" in text and "for lamps" in text and "Supplier 1" in text
    with pikepdf.open(io.BytesIO(out)) as doc:
        assert not any(b"Lumeno" in o.read_bytes() or b"4c756d656e6f" in o.read_bytes().lower()
                       for o in doc.objects if isinstance(o, pikepdf.Stream) and o.get("/Subtype") != "/Image")


def test_pdf_hidden_copy_of_the_text_is_removed():
    data = one_page(lambda p: p.insert_text((50, 100), "Quote", fontsize=10))
    with pikepdf.open(io.BytesIO(data)) as doc:
        page = doc.pages[0]
        page.Contents = doc.make_stream(b"/Span <</ActualText (Lumeno)>> BDC\n" + b"\n".join(c.read_bytes() for c in page.Contents) + b"\nEMC")
        page.CropBox = [0, 0, 200, 200]
        doc.Root.StructTreeRoot = pikepdf.Dictionary(Type=pikepdf.Name.StructTreeRoot, Alt="Lumeno")
        buf = io.BytesIO()
        doc.save(buf)
    out = pdf.clean(buf.getvalue(), plan(), [])
    assert not check(out, plan())
    assert "Quote" in text_of(out)


def test_locked_pdf_is_refused():
    d = pymupdf.open()
    d.new_page()
    with pytest.raises(office.Blocked):
        pdf.clean(d.tobytes(encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw="a", owner_pw="b"), plan(), [])


def test_checker_finds_what_was_not_cleaned(tmp_path):
    make_samples.main(tmp_path)
    p = Plan(json.loads((HERE / "set1_plan.json").read_text(encoding="utf-8")))
    for f in tmp_path.iterdir():
        assert sum(x[0] == "leak" for x in check(f.read_bytes(), p)) > 5, f.name


@pytest.fixture
def cleaned(tmp_path):
    originals, work, out = tmp_path / "in", tmp_path / "work", tmp_path / "out"
    make_samples.main(originals)
    before = {f.name: hashlib.sha256(f.read_bytes()).hexdigest() for f in originals.iterdir()}
    work.mkdir()
    (work / "plan.json").write_text((HERE / "set1_plan.json").read_text(encoding="utf-8"), encoding="utf-8")
    files = [str(f) for f in sorted(originals.iterdir())]
    code = cli.main(["clean", *files, "--plan", str(work / "plan.json"), "--out", str(out)])
    assert before == {f.name: hashlib.sha256(f.read_bytes()).hexdigest() for f in originals.iterdir()}
    return code, originals, work, out, files


def test_sample_set(cleaned):
    code, originals, work, out, _ = cleaned
    result = score.score(originals, out, set1_answers.answers(), json.loads((work / "pairs.json").read_text(encoding="utf-8")))
    assert code == 0 and result["files_open"] == 3
    assert not result["missed"] and not result["lost"] and not result["not_measured"]


def test_nothing_is_written_over(cleaned):
    _, _, work, out, files = cleaned
    assert cli.main(["clean", *files, "--plan", str(work / "plan.json"), "--out", str(out)]) == 2


def test_release_needs_a_person_and_an_unchanged_file(cleaned, tmp_path):
    _, _, work, out, _ = cleaned
    files = sorted(out.iterdir())
    assert cli.main(["release", *map(str, files), "--work", str(work), "--to", str(tmp_path / "final")]) == 2
    cli.release(files, work, tmp_path / "final", "Test Person")
    assert len(list((tmp_path / "final").iterdir())) == 3
    files[0].write_bytes(files[0].read_bytes() + b" ")
    with pytest.raises(PlanError):
        cli.release(files[:1], work, tmp_path / "final2", "Test Person")


def test_second_sample_set(tmp_path):
    """Files and answers written by someone who had not seen the tool."""
    originals = HERE.parent / "samples/set2"
    (tmp_path / "plan.json").write_text((HERE / "set2_plan.json").read_text(encoding="utf-8"), encoding="utf-8")
    files = [str(f) for f in sorted(originals.iterdir()) if f.suffix in (".pptx", ".xlsx", ".pdf")]
    assert cli.main(["clean", *files, "--plan", str(tmp_path / "plan.json"), "--out", str(tmp_path / "out")]) == 0
    answers = json.loads((HERE / "set2_answers.json").read_text(encoding="utf-8"))
    result = score.score(originals, tmp_path / "out", answers, json.loads((tmp_path / "pairs.json").read_text(encoding="utf-8")))
    assert result["files_open"] == 5 and not result["missed"] and not result["lost"] and not result["not_measured"]


def test_procurement_demo(tmp_path):
    """The demo files. All planted hints go. One harmless text is lost, because it sits in an Excel comment."""
    demo = HERE.parent / "demo"
    (tmp_path / "plan.json").write_text((demo / "plan.json").read_text(encoding="utf-8"), encoding="utf-8")
    files = [str(f) for f in sorted((demo / "before").iterdir()) if f.suffix in (".pptx", ".xlsx", ".pdf")]
    assert cli.main(["clean", *files, "--plan", str(tmp_path / "plan.json"), "--out", str(tmp_path / "out")]) == 0
    answers = json.loads((HERE / "set3_answers.json").read_text(encoding="utf-8"))
    pairs = json.loads((tmp_path / "pairs.json").read_text(encoding="utf-8"))
    for folder in (tmp_path / "out", demo / "after"):
        result = score.score(demo / "before", folder, answers, pairs)
        assert result["files_open"] == 4 and not result["missed"] and len(result["lost"]) == 1, result["lost"]
