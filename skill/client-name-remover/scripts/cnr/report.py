"""The check report: what was removed, is the file complete, and what a person still has to judge."""
import io
import re
import zipfile
from collections import Counter

RULES = {"name": "names", "email": "contact data", "phone": "contact data", "iban": "contact data", "vat": "contact data", "register": "contact data",
         "link": "links", "hint": "telling facts", "number": "exact figures", "picture": "pictures", "drawing": "drawings", "hidden data": "file properties and hidden parts", "comment": "comments"}
SENTENCE = re.compile(r"[^\n]{0,90}")
FIGURE = re.compile(r"(?<![\w.,])\d{1,3}(?:[.,\s]\d{3})+(?:[.,]\d+)?(?![\w])|(?<![\w.,])\d+(?:[.,]\d+)?(?![\w%])")


def measure(data):
    """Counts that should be the same before and after cleaning."""
    if data[:5] == b"%PDF-":
        import pypdf
        pages = pypdf.PdfReader(io.BytesIO(data)).pages
        return {"pages": len(pages)}
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = z.namelist()
        count = {"slides": sum(bool(re.fullmatch(r"ppt/slides/[^/]+\.xml", n)) for n in names),
                 "speaker notes": sum(bool(re.fullmatch(r"ppt/notesSlides/[^/]+\.xml", n)) for n in names),
                 "sheets": sum(bool(re.fullmatch(r"xl/worksheets/[^/]+\.xml", n)) for n in names),
                 "charts": sum(bool(re.fullmatch(r"(ppt|xl)/charts/(chart)?[^/]*\d+\.xml", n)) and b":chartSpace" in z.read(n)[:3000] for n in names),
                 "pictures": sum(n.startswith(("ppt/media/", "xl/media/")) for n in names)}
        sheets = [z.read(n) for n in names if re.fullmatch(r"xl/worksheets/[^/]+\.xml", n)]
        count["filled cells"] = sum(len(re.findall(rb"<(?:\w+:)?(?:v|is)\b[^>]*>", s)) for s in sheets)
        count["formulas"] = sum(len(re.findall(rb"<(?:\w+:)?f\b", s)) for s in sheets)
        slides = [z.read(n) for n in names if re.fullmatch(r"ppt/slides/[^/]+\.xml", n)]
        count["tables"] = sum(s.count(b"<a:tbl>") for s in slides) + sum(n.startswith("xl/tables/") for n in names)
    return {k: v for k, v in count.items() if v}


def compare(before, after):
    return [f"{k}: {n} before, {after.get(k, 0)} after" for k, n in before.items() if after.get(k, 0) != n]


def around(text, start, end, width=70):
    left, right = text.rfind("\n", 0, start) + 1, text.find("\n", end)
    right = len(text) if right < 0 else right
    return " ".join(text[max(left, start - width):min(right, end + width)].split())


def judge(texts, guideline):
    """Things the script can point at but not decide."""
    figures, telling, unfinished = {}, {}, {}
    near, tell, open_ends = (guideline.words(k) for k in ("sensitive_figures", "telling_words", "unfinished"))
    joined = {}
    for place, text in texts:
        if ", name" in place or ", typeface" in place or place.startswith(("ppt/slideLayouts", "ppt/theme", "ppt/slideMasters", "ppt/notesMasters", "xl/styles", "xl/theme")):
            continue
        for word in guideline.keep["words"]:
            text = re.sub(re.escape(word), " ", text, flags=re.I)
        joined.setdefault(place, []).append(text)
    for place, parts in joined.items():
        for text in parts:
            for m in tell.finditer(text):
                telling.setdefault(around(text, m.start(), m.end()), place)
            for m in open_ends.finditer(text):
                unfinished.setdefault(around(text, m.start(), m.end(), 30), place)
        whole = "\n".join(parts)
        for m in near.finditer(whole):
            left, right = max(0, m.start() - 60), m.end() + 60
            for n in FIGURE.finditer(whole[left:right]):
                digits = re.sub(r"\D", "", n.group())
                if len(digits.strip("0")) >= 3 and not re.fullmatch(r"(19|20)\d\d", n.group()):
                    figures.setdefault(f"{n.group()} near {m.group()}", place)
    return figures, telling, unfinished


def file_section(name, plan, leaks, looks, notices, changes, before, after, found, rest):
    figures, telling, unfinished = found
    out = [f"## {name}", "", "**FAILED. Do not release.**" if leaks else "**Passed the automatic check. A person still has to look.**", ""]
    out += [f"- LEAK, {place}: {msg}" for _, place, msg in leaks] + ([""] if leaks else [])
    kinds = Counter(RULES.get(c["rule"], c["rule"]) for c in changes)
    out += ["### What was removed", ""]
    if changes:
        out += ["| Kind | Times |", "|---|---|"] + [f"| {k} | {n} |" for k, n in kinds.most_common()] + [""]
        labels = Counter(s.new.strip("-").removesuffix("'s") for c in changes if c["rule"] == "name" for s in plan.spans(c["old"].lstrip("'"))[:1])
        if labels:
            out += ["| Names replaced by | Times |", "|---|---|"] + [f"| {k} | {n} |" for k, n in sorted(labels.items())] + [""]
    else:
        out += ["No list of changes for this file.", ""]
    out += ["### Is it complete", ""]
    if before:
        lost = compare(before, after)
        gone = kinds.get("comments", 0)
        same = f"Same as the original, apart from removed comments: {gone}." if gone else "Same as the original."
        out += ([f"- Look, {x}" for x in lost] if lost else [same + " " + ", ".join(f"{k}: {n}" for k, n in after.items()).capitalize() + "."]) + [""]
    else:
        out += ["No original to compare with.", ""]
    out += [f"- Not finished? {place}: {text}" for text, place in unfinished.items()] + ([""] if unfinished else [])
    out += ["### What a person must look at", ""]
    todo = [f"{place}: {msg}" for _, place, msg in looks] + notices
    grey = kinds.get("pictures", 0)
    if grey:
        todo.append(f"Pictures turned into grey boxes: {grey}. Is one of them needed and free of names?")
    if kinds.get("comments"):
        todo.append(f"Comments removed: {kinds['comments']}. Did one of them hold something the next team needs? The old text is in changes.csv")
    todo += [f"Name that may be left: {n}" for n in rest["names"]]
    todo += [f"Exact figure, {place}: {text}" for text, place in figures.items()]
    todo += [f"Telling statement, {place}: {text}" for text, place in telling.items()]
    todo += [f"Place name: {p}" for p in rest["places"]]
    out += [f"- [ ] {t}" for t in dict.fromkeys(todo)] or ["Nothing found by the script. Go through the list at the end anyway."]
    return out + [""]
