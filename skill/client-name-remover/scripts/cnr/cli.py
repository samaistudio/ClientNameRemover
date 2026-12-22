"""Command line: find, clean, check, release."""
import argparse
import csv
import hashlib
import json
import re
import sys
from datetime import date
from pathlib import Path

from . import find, office, pdf, report
from .check import check
from .guideline import DEFAULT, Guideline
from .plan import Plan, PlanError

KINDS = {".pptx": office, ".xlsx": office, ".pdf": pdf}


def reader(path):
    kind = KINDS.get(path.suffix.lower())
    if kind is None:
        raise office.Blocked(f"{path.suffix or 'this type'} is not supported. Use pptx, xlsx or pdf.")
    return kind


def cmd_find(files, work, guideline=None):
    rules = rules_for(work, guideline)
    work.mkdir(parents=True, exist_ok=True)
    if (work / "plan.json").exists():
        raise PlanError(f"{work / 'plan.json'} already exists. Use another work folder, so that your edits are not lost.")
    everything, pictures, notices = [], {}, []
    for path in files:
        try:
            texts, pics, notes = reader(path).read(path.read_bytes())
        except office.Blocked as err:
            notices.append(f"{path.name}: NOT READ. {err}")
            continue
        everything.append(("file name", path.stem))
        everything += [(f"{path.name}, {place}", text) for place, text in texts]
        notices += [f"{path.name}: {n}" for n in notes]
        for place, ext, raw in pics:
            key = office.digest(raw)
            if key not in pictures:
                (work / "pictures").mkdir(exist_ok=True)
                (work / "pictures" / f"{key}{ext}").write_bytes(raw)
            pictures.setdefault(key, []).append(f"{path.name}, {place}")
        if path.suffix.lower() == ".pdf":
            pdf.save_pages(path.read_bytes(), work / "pages", path.stem)
    result = find.suggest(everything, rules)
    plan = {"names": result["names"], "hints": [], "numbers": [], "keep_pictures": [], "remove_drawings": []}
    write_json(work / "plan.json", plan)
    (work / "guideline.toml").write_text(rules.text, encoding="utf-8")
    write_json(work / "look_at.json", {**result["look_at"], "pictures": pictures, "notices": notices})
    (work / "text.txt").write_text("\n".join(f"[{place}] {text}" for place, text in everything), encoding="utf-8")
    print(f"Read {len(files)} files. {len(plan['names'])} names suggested, {len(pictures)} pictures found.")
    for n in notices:
        print("  Note:", n)
    print(f"Now edit {work / 'plan.json'}. Things to look at are in look_at.json, text.txt, pictures and pages.")


def load_plan(path, rules):
    try:
        return Plan(rules.apply(json.loads(path.read_text(encoding="utf-8"))))
    except json.JSONDecodeError as err:
        raise PlanError(f"The plan is not valid JSON: {err}") from err


def cmd_clean(files, plan_path, out, guideline=None):
    work = plan_path.parent
    rules = rules_for(work, guideline)
    plan = load_plan(plan_path, rules)
    out.mkdir(parents=True, exist_ok=True)
    unknown = {r["file"] for r in plan.drawings} - {f.name for f in files}
    if unknown:
        raise PlanError(f"remove_drawings names files that are not in this run: {', '.join(sorted(unknown))}")
    log, blocked, made, used, pairs = [], 0, [], set(), {}
    for path in files:
        entries = []
        try:
            data = reader(path).clean(path.read_bytes(), plan, entries, path.name)
        except office.Blocked as err:
            print(f"NOT CLEANED {path.name}: {err}")
            blocked += 1
            continue
        stem = plan.replace(path.stem)[0].replace("/", "-")
        target, n = out / f"{stem}{path.suffix.lower()}", 2
        while target.name.casefold() in used:
            target, n = out / f"{stem} {n}{path.suffix.lower()}", n + 1
        used.add(target.name.casefold())
        if target.exists():
            raise PlanError(f"{target} already exists. Nothing is written over. Choose an empty folder.")
        target.write_bytes(data)
        made.append(target)
        pairs[path.name] = target.name
        log += [{"file": path.name, **e} for e in entries]
        print(f"Cleaned {path.name} to {target.name}, {len(entries)} changes")
    with open(work / "changes.csv", "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.DictWriter(fh, ["file", "place", "old", "new", "rule"])
        w.writeheader()
        for row in log:   # a leading apostrophe stops a spreadsheet from running old text as a formula
            w.writerow({k: ("'" + v if v[:1] in "=+-@" and v else v) for k, v in row.items()})
    write_json(work / "pairs.json", pairs)
    write_json(work / "cleaned_with.json", {"plan": fingerprint(work, rules), "files": sorted(pairs.values()), "pairs": pairs,
                                            "before": {pairs[f.name]: report.measure(f.read_bytes()) for f in files if f.name in pairs}})
    (work / "guideline.toml").write_text(rules.text, encoding="utf-8")
    failed = run_check(made, plan, work, rules, {hashlib.sha256(p).hexdigest() for f in files for p in original_pictures(f, plan)}) if made else False
    return 1 if blocked or failed else 0


def original_pictures(path, plan):
    try:
        return [raw for _, _, raw in reader(path).read(path.read_bytes())[1] if office.digest(raw) not in plan.keep_pictures]
    except office.Blocked:
        return []


def rules_for(work, given=None):
    """The guideline of this project: the one given, else the copy in the work folder, else the team default."""
    if given:
        return Guideline.load(given)
    own = work / "guideline.toml"
    return Guideline.load(own if own.exists() else DEFAULT)


def fingerprint(work, rules):
    """Ties a check to the plan and the guideline that were used."""
    return hashlib.sha256((work / "plan.json").read_bytes() + rules.text.encode()).hexdigest() if (work / "plan.json").exists() else ""


def run_check(files, plan, work, rules, originals=()):
    parts, record, failed = [], {"plan": fingerprint(work, rules)}, False
    made = json.loads((work / "cleaned_with.json").read_text(encoding="utf-8")) if (work / "cleaned_with.json").exists() else {}
    changes = {}
    if made and (work / "changes.csv").exists():
        with open(work / "changes.csv", newline="", encoding="utf-8-sig") as fh:
            for row in csv.DictReader(fh):
                changes.setdefault(made["pairs"].get(row["file"]), []).append(row)
    overview = ["| File | Automatic check | Changes | To look at |", "|---|---|---|---|"]
    for path in files:
        data = path.read_bytes()
        items = check(data, plan, originals)
        items += [("leak", "file name", "the file name holds a name")] if plan.spans(path.stem) else []
        texts, _, notices = reader(path).read(data)
        if rules.remove["hidden_content"] == "stop":
            items += [("leak", "hidden content", n) for n in notices if "is hidden" in n]
        leaks = [i for i in items if i[0] == "leak"]
        looks = [i for i in items if i[0] == "look"]
        failed |= bool(leaks)
        record[path.name] = {"sha256": hashlib.sha256(data).hexdigest(), "leaks": len(leaks)}
        if path.suffix == ".pdf":
            pdf.save_pages(data, work / "pages_cleaned", path.stem)
        rest = find.suggest(texts, rules)
        label = re.compile(rf"({'|'.join(map(re.escape, rules.labels.values()))})\b")
        left = {"names": [n for n in ((e["forms"] + e.get("exact_case", []))[0] for e in rest["names"]) if not label.match(n)],
                "places": [x["text"] for x in rest["look_at"]["places"] if not label.match(x["text"])]}
        own = changes.get(path.name, [])
        section = report.file_section(path.name, plan, leaks, looks, notices, own, made.get("before", {}).get(path.name), report.measure(data),
                                      report.judge(texts, rules), left)
        todo = sum(line.startswith("- [ ]") for line in section)
        overview.append(f"| {path.name} | {'FAILED' if leaks else 'Passed'} | {len(own)} | {todo} |")
        parts += section
        print(f"{'FAILED' if leaks else 'Passed'} {path.name}: {len(leaks)} leaks, {todo} points for a person")
    write_json(work / "check.json", record)
    lines = ["# Check report", "", "Private. This report can name the client. The exact list of changes is in changes.csv.", "",
             "Passed means that nothing from the plan was found. It does not mean that the file is anonymous.", "", *overview, "", *parts,
             "## Before you release", "", *[f"- [ ] {c}" for c in rules.review["checklist"]], ""]
    (work / "check_report.md").write_text("\n".join(lines), encoding="utf-8")
    print(f"Read {work / 'check_report.md'} before you release anything. Passing does not mean anonymous.")
    return failed


def release(files, work, target, person):
    record = json.loads((work / "check.json").read_text(encoding="utf-8"))
    source = json.loads((work / "cleaned_with.json").read_text(encoding="utf-8"))
    if source["plan"] != fingerprint(work, rules_for(work)) or source["plan"] != record.get("plan"):
        raise PlanError("The plan or the guideline changed after the files were cleaned. Clean and check them again.")
    for path in files:
        if path.name not in source["files"]:
            raise PlanError(f"{path.name} was not made by the last cleaning run")
        entry = record.get(path.name)
        if entry is None:
            raise PlanError(f"{path.name} was never checked")
        if entry["sha256"] != hashlib.sha256(path.read_bytes()).hexdigest():
            raise PlanError(f"{path.name} changed after the check. Check it again.")
        if entry["leaks"]:
            raise PlanError(f"{path.name} did not pass the check")
        if (target / path.name).exists():
            raise PlanError(f"{target / path.name} already exists. Nothing is written over.")
    target.mkdir(parents=True, exist_ok=True)
    for path in files:
        (target / path.name).write_bytes(path.read_bytes())
    with open(work / "released.csv", "a", newline="", encoding="utf-8") as fh:
        for path in files:
            csv.writer(fh).writerow([date.today().isoformat(), person, path.name, record[path.name]["sha256"]])


def cmd_release(files, work, target):
    if not sys.stdin.isatty():
        raise PlanError("Only a person at the keyboard can release files.")
    print("You are about to release:", *[f"  {p.name}" for p in files], sep="\n")
    print("Can you say yes to all of this?", *[f"  {c}" for c in rules_for(work).review["checklist"]], sep="\n")
    person = input("Type your full name to release, or press Enter to stop: ").strip()
    if len(person) < 3:
        print("Stopped. Nothing was released.")
        return 1
    release(files, work, target, person)
    print(f"Released to {target}")
    return 0


def write_json(path, data):
    path.write_text(json.dumps(data, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")


def main(argv=None):
    ap = argparse.ArgumentParser(prog="run.py", description="Remove client and supplier names from pptx, xlsx and pdf files. Runs locally.")
    sub = ap.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("find", help="suggest names and list what to look at")
    p.add_argument("files", nargs="+", type=Path)
    p.add_argument("--work", type=Path, required=True, help="private folder for the plan and reports")
    p.add_argument("--guideline", type=Path, help="your team's guideline.toml, if it is not the one in this skill")
    p = sub.add_parser("clean", help="write cleaned copies and check them")
    p.add_argument("files", nargs="+", type=Path)
    p.add_argument("--plan", type=Path, required=True)
    p.add_argument("--out", type=Path, required=True)
    p.add_argument("--guideline", type=Path, help="use other rules than the copy in the private folder")
    p = sub.add_parser("check", help="check cleaned files again")
    p.add_argument("files", nargs="+", type=Path)
    p.add_argument("--plan", type=Path, required=True)
    p = sub.add_parser("release", help="copy reviewed files to their final folder, needs a person")
    p.add_argument("files", nargs="+", type=Path)
    p.add_argument("--work", type=Path, required=True)
    p.add_argument("--to", type=Path, required=True)
    a = ap.parse_args(argv)
    try:
        for f in [*a.files, *([a.guideline] if getattr(a, "guideline", None) else [])]:
            if not f.is_file():
                raise PlanError(f"{f} does not exist")
        if a.cmd == "find":
            cmd_find(a.files, a.work, a.guideline)
            return 0
        if a.cmd == "clean":
            return cmd_clean(a.files, a.plan, a.out, a.guideline)
        if a.cmd == "check":
            rules = rules_for(a.plan.parent)
            return 1 if run_check(a.files, load_plan(a.plan, rules), a.plan.parent, rules) else 0
        return cmd_release(a.files, a.work, a.to)
    except (PlanError, KeyError) as err:
        print(f"Stopped: {err}", file=sys.stderr)
        return 2
