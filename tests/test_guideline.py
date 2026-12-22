"""The guideline file, the completeness check and the report."""
import io
import json

import openpyxl
import pytest

from test_cnr import cli, make_samples, plan
from cnr import report
from cnr.guideline import DEFAULT, Guideline
from cnr.plan import Plan, PlanError

RULES = DEFAULT.read_text(encoding="utf-8")


def book(path, *rows, hidden=False):
    wb = openpyxl.Workbook()
    for r in rows:
        wb.active.append(r)
    if hidden:
        wb.create_sheet("Backup").sheet_state = "hidden"
    wb.save(path)
    return path


def run(folder, files, rules, plan_data):
    work = folder / "work"
    work.mkdir()
    (work / "plan.json").write_text(json.dumps(plan_data), encoding="utf-8")
    (work / "guideline.toml").write_text(rules, encoding="utf-8")
    code = cli.main(["clean", *map(str, files), "--plan", str(work / "plan.json"), "--out", str(folder / "out")])
    return code, (work / "check_report.md").read_text(encoding="utf-8") if (work / "check_report.md").exists() else ""


NAMES = {"names": [{"placeholder": "Client A", "forms": ["Nordwall"]}, {"placeholder": "Supplier 1", "forms": ["Tarnholz"]}]}


def test_team_labels_are_used(tmp_path):
    f = book(tmp_path / "a.xlsx", ["Offer from supplier Tarnholz GmbH"], ["Tarnholz"])
    g = tmp_path / "g.toml"
    g.write_text(RULES.replace('supplier = "Supplier"', 'supplier = "Vendor"'), encoding="utf-8")
    assert cli.main(["find", str(f), "--work", str(tmp_path / "w"), "--guideline", str(g)]) == 0
    assert json.loads((tmp_path / "w/plan.json").read_text(encoding="utf-8"))["names"][0]["placeholder"] == "Vendor 1"
    assert "Vendor" in (tmp_path / "w/guideline.toml").read_text(encoding="utf-8")


def test_rules_for_every_project_are_applied(tmp_path):
    rules = RULES + '\n[[always_replace]]\nfind = "Team Birch"\nreplace = "the project team"\n'
    f = book(tmp_path / "a.xlsx", ["Nordwall, prepared by Team Birch"], ["a@b.example"])
    rules = rules.replace('contact_data = ["email", ', 'contact_data = [')
    code, _ = run(tmp_path, [f], rules, NAMES)
    ws = openpyxl.load_workbook(tmp_path / "out/a.xlsx").active
    assert code == 0 and ws["A1"].value == "Client A, prepared by the project team" and ws["A2"].value == "a@b.example"


def test_hidden_content_can_stop_a_file(tmp_path):
    f = book(tmp_path / "a.xlsx", ["Nordwall"], hidden=True)
    code, text = run(tmp_path, [f], RULES.replace('hidden_content = "report"', 'hidden_content = "stop"'), NAMES)
    assert code == 1 and "FAILED" in text


@pytest.mark.parametrize("change", [
    ("[labels]", "[lables]"), ('speaker_notes = "clean"', 'speaker_notes = "maybe"'), ('"iban"', '"passport"'), ("[labels]", "[labels"),
    ('words = ["ISO 9001"', 'words = ["ISO 9001", 5'), ('client = "Client"', 'clients = "Client"'),
])
def test_mistakes_in_the_guideline_are_explained(change):
    with pytest.raises(PlanError):
        Guideline(RULES.replace(*change, 1))


def test_plan_can_not_remove_what_the_guideline_keeps():
    with pytest.raises(PlanError):
        Guideline(RULES).apply({"names": [{"placeholder": "Company 1", "forms": ["ISO 9001"]}]})


def test_report_points_at_what_a_person_must_judge(tmp_path):
    f = book(tmp_path / "a.xlsx", ["Nordwall is the oldest maker in the region"], ["Annual revenue", 48.37], ["Price per piece", 41.25], ["Scope: TBD"], ["certified by ISO 9001"])
    _, text = run(tmp_path, [f], RULES, NAMES)
    todo = text.split("What a person must look at")[1]
    assert "48.37 near revenue" in todo and "oldest maker" in todo and "41.25" not in todo and "9001" not in todo
    assert "Not finished?" in text and "TBD" in text
    assert "| Client A | 1 |" in text and "Same as the original" in text
    assert "I opened every cleaned file" in text


def test_completeness_notices_a_lost_slide_and_cell(tmp_path):
    make_samples.deck(tmp_path / "d.pptx")
    before = report.measure((tmp_path / "d.pptx").read_bytes())
    assert before["slides"] == 4 and before["charts"] == 1 and before["tables"] == 1
    assert report.compare(before, {**before, "slides": 3}) == ["slides: 4 before, 3 after"]
    a, b = book(tmp_path / "a.xlsx", [1, 2, 3]), book(tmp_path / "b.xlsx", [1, 2])
    assert report.compare(report.measure(a.read_bytes()), report.measure(b.read_bytes())) == ["filled cells: 3 before, 2 after"]


def test_label_is_not_doubled():
    p = Plan({"names": NAMES["names"]})
    assert p.replace("Supplier Tarnholz and client Nordwall, Tarnholz")[0] == "Supplier 1 and client A, Supplier 1"


def test_changed_guideline_blocks_the_release(tmp_path):
    f = book(tmp_path / "a.xlsx", ["Nordwall"])
    run(tmp_path, [f], RULES, NAMES)
    (tmp_path / "work/guideline.toml").write_text(RULES + "\n# changed\n", encoding="utf-8")
    with pytest.raises(PlanError):
        cli.release([tmp_path / "out/a.xlsx"], tmp_path / "work", tmp_path / "final", "Test Person")


def test_names_that_are_ordinary_words(tmp_path):
    p = Plan({"names": [{"placeholder": "Supplier 1", "forms": ["Margin Paperworks Ltd"], "exact_case": ["Margin"]}]})
    text = "Margin Paperworks Ltd wants a margin of 5%. We asked Margin, MARGIN and margins."
    assert p.replace(text)[0] == "Supplier 1 wants a margin of 5%. We asked Supplier 1, Supplier 1 and margins."
    f = book(tmp_path / "a.xlsx", ["Offer by Margin Paperworks Ltd"], ["the margin is low"], ["Margin"])
    cli.main(["find", str(f), "--work", str(tmp_path / "w")])
    assert json.loads((tmp_path / "w/plan.json").read_text(encoding="utf-8"))["names"][0]["exact_case"] == ["Margin"]


def test_phone_rule_stays_on_its_line():
    assert plan().replace("+49 40 66969 215\n8. Escalation")[0] == "[phone]\n8. Escalation"


def test_removed_comments_are_reported(tmp_path):
    make_samples.book(tmp_path / "a.xlsx")
    _, text = run(tmp_path, [tmp_path / "a.xlsx"], RULES, NAMES)
    assert "Comments removed: 1" in text
    assert "sent the wrong invoice" in (tmp_path / "work/changes.csv").read_text(encoding="utf-8-sig")
