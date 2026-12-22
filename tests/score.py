"""Compare cleaned files with a known answer list. Uses its own reading code, not the tool's.

python tests/score.py ORIGINALS CLEANED answers.json pairs.json
The tool writes pairs.json (old name, new name) into the private work folder.
"""
import hashlib
import html
import io
import json
import re
import sys
import unicodedata
import zipfile
from pathlib import Path

import openpyxl
import pikepdf
import pypdf
from pptx import Presentation


TIGHT = re.compile(r"[\s\u00a0\u00ad\u2010-\u2015\-]")


def norm(text):
    text = unicodedata.normalize("NFC", text)
    return re.sub(r"[\s\u00a0\u00ad\u200b]+", " ", text).casefold()


def office_text(data):
    """All text and attributes of all parts, once with runs glued together and once kept apart."""
    out, numbers, pictures = [], [], set()
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        for name in z.namelist():
            body = z.read(name)
            out.append(name)
            if name.lower().endswith((".xlsx", ".pptx", ".docx")):
                t, n, p = office_text(body)
                out.append(t)
                numbers += n
                pictures |= p
            elif name.lower().endswith((".xml", ".rels", ".vml")):
                raw = body.decode("utf-8")
                paragraphs = re.sub(r"</(?:a:p|si|is|c|text|c:pt)>", "\n", raw)
                out.append(html.unescape(re.sub(r"<[^>]+>", "", paragraphs)))
                out.append(html.unescape(re.sub(r"<[^>]+>", " ", raw)))
                out.append(html.unescape("\n".join(re.findall(r'="([^"]*)"', raw))))
                for v in re.findall(r"<(?:c:)?v>([^<]+)</", raw):
                    try:
                        numbers.append(float(v))
                    except ValueError:
                        pass
            else:
                pictures.add(hashlib.sha256(body).hexdigest())
                out.append(body.decode("latin-1"))
    return "\n".join(out), numbers, pictures


def pdf_text(data):
    out, pictures = [], set()
    for page in pypdf.PdfReader(io.BytesIO(data)).pages:
        out.append(page.extract_text())
    with pikepdf.open(io.BytesIO(data)) as pdf:
        for obj in pdf.objects:
            if isinstance(obj, pikepdf.Stream):
                try:
                    body = obj.read_bytes()
                except pikepdf.PdfError:
                    body = obj.read_raw_bytes()
                if obj.get("/Subtype") == "/Image":
                    pictures.add(hashlib.sha256(obj.read_raw_bytes()).hexdigest())
                out.append(body.decode("latin-1"))
                out.append(body.decode("utf-8", "ignore"))
            out += strings(obj, 0)
        out += [str(v) for v in dict(pdf.docinfo).values()]
    return "\n".join(out), [], pictures


def strings(obj, depth):
    if depth > 8:
        return []
    if isinstance(obj, pikepdf.String):
        return [str(obj)]
    if isinstance(obj, pikepdf.Array):
        return [s for x in obj for s in strings(x, depth + 1) if not getattr(x, "is_indirect", False)]
    if isinstance(obj, (pikepdf.Dictionary, pikepdf.Stream)):
        return [s for _, x in obj.items() if not getattr(x, "is_indirect", False) for s in strings(x, depth + 1)]
    return []


def load(path):
    data = path.read_bytes()
    text, numbers, pictures = pdf_text(data) if path.suffix == ".pdf" else office_text(data)
    return norm(text), numbers, pictures, TIGHT.sub("", unicodedata.normalize("NFC", text).casefold()) if path.suffix == ".pdf" else ""


def drawings(path):
    """How many names could be drawn as lines: slanted lines in a PDF, free shapes on slides."""
    if path.suffix == ".pdf":
        import pymupdf
        return sum(1 for p in pymupdf.open(path) for d in p.get_drawings() for i in d["items"]
                   if i[0] == "l" and abs(i[1].x - i[2].x) > .5 and abs(i[1].y - i[2].y) > .5)
    with zipfile.ZipFile(path) as z:
        return sum(z.read(n).count(b"<a:custGeom") for n in z.namelist() if n.startswith("ppt/slides/"))


def opens(path):
    try:
        if path.suffix == ".pdf":
            return len(pypdf.PdfReader(path).pages) > 0
        if path.suffix == ".pptx":
            return len(Presentation(path).slides) > 0
        return len(openpyxl.load_workbook(path).worksheets) > 0
    except Exception as err:
        print(f"{path.name} does not open: {err}")
        return False


def score(originals, cleaned, answers, pairs):
    pairs = {old: cleaned / new for old, new in pairs.items()}
    before = {p.name: load(p) for p in originals.iterdir() if p.name in pairs}
    after = {name: load(p) for name, p in pairs.items()}
    result = {"files": len(pairs), "files_open": sum(opens(p) for p in pairs.values()), "types": {}, "missed": [], "not_measured": [], "lost": []}

    def present(item, side):
        text, numbers, pictures, _ = side[item["file"]]
        if item.get("cell_value") is not None and any(abs(n - float(item["cell_value"])) < 1e-6 for n in numbers):
            return True
        if item.get("sha256"):
            return item["sha256"] in pictures
        if any(norm(s) in text for s in item.get("strings", [])):
            return True
        # Long texts may wrap in a PDF table, and some fonts store hyphens in other ways. Compare once more without both.
        tight = side[item["file"]][3]
        return any(len(s) >= 10 and TIGHT.sub("", s.casefold()) in tight for s in item.get("strings", []))

    for item in answers["items"]:
        if item["file"] not in pairs:
            continue
        key = "unfair" if item.get("unfair") else item["type"]
        row = result["types"].setdefault(key, {"planted": 0, "removed": 0})
        if item.get("drawn"):       # no text to search for, so count the drawn shapes
            gone = drawings(pairs[item["file"]]) == 0 < drawings(originals / item["file"])
            row["planted"] += 1
            row["removed"] += gone
            if not gone:
                result["missed"].append(item)
            continue
        if item["type"] == "picture" and not item.get("strings") and not item.get("sha256"):
            gone = not (before[item["file"]][2] & after[item["file"]][2])
            row["planted"] += 1
            row["removed"] += gone
            if not gone:
                result["missed"].append(item)
            continue
        if not present(item, before):
            result["not_measured"].append(item["id"])
            continue
        row["planted"] += 1
        if present(item, after):
            result["missed"].append(item)
        else:
            row["removed"] += 1
    kept = 0
    stay = [m for m in answers["must_stay"] if m["file"] in pairs and norm(m["text"]) in before[m["file"]][0]]
    for m in stay:
        if norm(m["text"]) in after[m["file"]][0]:
            kept += 1
        else:
            result["lost"].append(m)
    result["must_stay"] = {"planted": len(stay), "kept": kept}
    return result


def show(result):
    print(f"Files: {result['files']}, still open after cleaning: {result['files_open']}")
    total = [0, 0]
    for kind, row in sorted(result["types"].items()):
        print(f"  {kind:10} removed {row['removed']} of {row['planted']}")
        total[0] += row["removed"]
        total[1] += row["planted"]
    print(f"  {'total':10} removed {total[0]} of {total[1]}")
    print(f"Text that must stay: kept {result['must_stay']['kept']} of {result['must_stay']['planted']}")
    for item in result["missed"]:
        print(f"  MISSED {item['id']} in {item['file']}, {item['place']}: {item.get('strings') or item.get('cell_value') or 'picture'}")
    for item in result["lost"]:
        print(f"  WRONGLY CHANGED in {item['file']}: {item['text']}")
    if result["not_measured"]:
        print("  Not measured, the scorer cannot see them in the original:", ", ".join(map(str, result["not_measured"])))


if __name__ == "__main__":
    folder = [Path(a) for a in sys.argv[1:5]]
    show(score(folder[0], folder[1], *(json.loads(f.read_text(encoding="utf-8")) for f in folder[2:4])))
