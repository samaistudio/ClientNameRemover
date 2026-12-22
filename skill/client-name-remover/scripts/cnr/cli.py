"""Command line: find, clean, check, release."""
import argparse
import csv
import hashlib
import json
import re
import sys
from datetime import date
from pathlib import Path

from . import find, office, pdf
from .check import check
from .plan import Plan, PlanError

KINDS = {".pptx": office, ".xlsx": office, ".pdf": pdf}


def reader(path):
    kind = KINDS.get(path.suffix.lower())
    if kind is None:
        raise office.Blocked(f"{path.suffix or 'this type'} is not supported. Use pptx, xlsx or pdf.")
    return kind


def cmd_find(files, work):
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
    result = find.suggest(everything)
    plan = {"names": result["names"], "hints": [], "numbers": [], "keep_pictures": [], "remove_drawings": [], "speaker_notes": "clean"}
    write_json(work / "plan.json", plan)
    write_json(work / "look_at.json", {**result["look_at"], "pictures": pictures, "notices": notices})
    (work / "text.txt").write_text("\n".join(f"[{place}] {text}" for place, text in everything), encoding="utf-8")
    print(f"Read {len(files)} files. {len(plan['names'])} names suggested, {len(pictures)} pictures found.")
    for n in notices:
        print("  Note:", n)
    print(f"Now edit {work / 'plan.json'}. Things to look at are in look_at.json, text.txt, pictures and pages.")


def cmd_clean(files, plan_path, out):
    plan = Plan.load(plan_path)
    work = plan_path.parent
    stamp = hashlib.sha256(plan_path.read_bytes()).hexdigest()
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
    write_json(work / "cleaned_with.json", {"plan": stamp, "files": sorted(pairs.values())})
    failed = run_check(made, plan, work, {hashlib.sha256(p).hexdigest() for f in files for p in original_pictures(f, plan)}) if made else False
    return 1 if blocked or failed else 0


def original_pictures(path, plan):
    try:
        return [raw for _, _, raw in reader(path).read(path.read_bytes())[1] if office.digest(raw) not in plan.keep_pictures]
    except office.Blocked:
        return []


def run_check(files, plan, work, originals=()):
    lines, record, failed = ["# Check report", "", "This report names the client. Do not publish it.", ""], {}, False
    record["plan"] = hashlib.sha256((work / "plan.json").read_bytes()).hexdigest() if (work / "plan.json").exists() else ""
    for path in files:
        data = path.read_bytes()
        items = check(data, plan, originals)
        items += [("leak", "file name", "the file name holds a name")] if plan.spans(path.stem) else []
        leaks = [i for i in items if i[0] == "leak"]
        looks = [i for i in items if i[0] == "look"]
        failed |= bool(leaks)
        record[path.name] = {"sha256": hashlib.sha256(data).hexdigest(), "leaks": len(leaks)}
        texts, _, notices = reader(path).read(data)
        if path.suffix == ".pdf":
            pdf.save_pages(data, work / "pages_cleaned", path.stem)
        rest = find.suggest(texts)
        lines += [f"## {path.name}", "", "FAILED" if leaks else "Passed the automatic check", ""]
        lines += [f"- LEAK, {place}: {msg}" for _, place, msg in leaks]
        lines += [f"- Look, {place}: {msg}" for _, place, msg in looks]
        lines += [f"- Note: {n}" for n in notices]
        for title, values in (("Company or person names that may be left", [f for n in rest["names"] for f in n["forms"][:1]]),
                              ("Exact figures that are still in the file", [x["text"] for x in rest["look_at"]["figures"]]),
                              ("Statements that may give the client away", [x["text"].strip() for x in rest["look_at"]["standout_statements"]]),
                              ("Places", [x["text"] for x in rest["look_at"]["places"] if not re.match(r"(Client|Supplier|Company|Person)\b", x["text"])])):
            if values:
                lines += ["", f"{title}:", ""] + [f"- {v}" for v in dict.fromkeys(values)]
        lines.append("")
        print(f"{'FAILED' if leaks else 'Passed'} {path.name}: {len(leaks)} leaks, {len(looks)} places to look at")
    write_json(work / "check.json", record)
    (work / "check_report.md").write_text("\n".join(lines), encoding="utf-8")
    print(f"Read {work / 'check_report.md'} before you release anything. Passing does not mean anonymous.")
    return failed


def release(files, work, target, person):
    record = json.loads((work / "check.json").read_text(encoding="utf-8"))
    source = json.loads((work / "cleaned_with.json").read_text(encoding="utf-8"))
    if source["plan"] != hashlib.sha256((work / "plan.json").read_bytes()).hexdigest() or source["plan"] != record.get("plan"):
        raise PlanError("The plan changed after the files were cleaned. Clean and check them again.")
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
    print("Have you opened every file, looked at every page, and read check_report.md?")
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
    p = sub.add_parser("clean", help="write cleaned copies and check them")
    p.add_argument("files", nargs="+", type=Path)
    p.add_argument("--plan", type=Path, required=True)
    p.add_argument("--out", type=Path, required=True)
    p = sub.add_parser("check", help="check cleaned files again")
    p.add_argument("files", nargs="+", type=Path)
    p.add_argument("--plan", type=Path, required=True)
    p = sub.add_parser("release", help="copy reviewed files to their final folder, needs a person")
    p.add_argument("files", nargs="+", type=Path)
    p.add_argument("--work", type=Path, required=True)
    p.add_argument("--to", type=Path, required=True)
    a = ap.parse_args(argv)
    try:
        for f in a.files:
            if not f.is_file():
                raise PlanError(f"{f} does not exist")
        if a.cmd == "find":
            cmd_find(a.files, a.work)
            return 0
        if a.cmd == "clean":
            return cmd_clean(a.files, a.plan, a.out)
        if a.cmd == "check":
            return 1 if run_check(a.files, Plan.load(a.plan), a.plan.parent) else 0
        return cmd_release(a.files, a.work, a.to)
    except (PlanError, KeyError) as err:
        print(f"Stopped: {err}", file=sys.stderr)
        return 2
