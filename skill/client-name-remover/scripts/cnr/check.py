"""Second look at a cleaned file. Shares no reading code with the cleaner."""
import html
import io
import re
import zipfile
from urllib.parse import unquote

from .plan import squeeze


STRUCTURE = {"prst", "r", "ref", "sqref", "t", "type", "spans", "algn", "presetClass"}   # fixed words and cell addresses
ADDRESS = re.compile(r"(?<![\w.])\$?[A-Z]{1,3}\$?\d+(?![\w.(])|(?<![\w.])\$?[A-Z]{1,3}:\$?[A-Z]{1,3}(?![\w.(])")
COLOUR = re.compile(r"<\w+:(schemeClr|sysClr|prstClr|srgbClr)\b")


def check(data, plan, originals=()):
    """Return a list of (level, place, message). Level "leak" fails the file, "look" needs a person."""
    found = []
    if data[:5] == b"%PDF-":
        strings, extra = _pdf(data)
    else:
        strings, extra = _zip(data, "", originals, plan)
    found += extra
    for place, text, raw in strings:
        found += _names(place, text, raw, plan)
    return list(dict.fromkeys(found))


def _names(place, text, raw, plan):
    out = []
    if "&" in text and '"' in text:      # text glued together inside a formula
        text += "\n" + re.sub(r'"\s*&\s*"', "", text)
    if "%" in text:
        text += "\n" + unquote(text, errors="ignore")
    text = text.replace("&&", "&")
    folded = squeeze(text)
    for form, label in plan.forms:
        small = squeeze(form)
        if form in plan.exact:
            if re.search(rf"(?<![^\W\d_])(?:{re.escape(form)}|{re.escape(form.upper())})(?![^\W\d_])", text):
                out.append(("leak", place, f'"{form}" is still there'))
            continue
        if len(small) >= 6:
            if small in folded:
                close = re.search(r"\W*".join(map(re.escape, small)), _plain(text))
                out.append(("leak" if close else "look", place, f'"{form}" is still there' if close else f'"{form}" may be spelled across pieces of text'))
        elif "picture data" not in place and re.search(rf"(?<![^\W\d_]){re.escape(form)}(?![^\W\d_])", text, 0 if len(small) < 5 else re.I):
            out.append(("leak", place, f'"{form}" is still there'))
        elif not raw and len(small) >= 3:
            spaced = (r"\W{0,3}" if len(small) > 3 else r"[^\w\s]{0,2}").join(map(re.escape, small))
            for m in re.finditer(rf"\w*{spaced}\w*", _plain(text) if len(small) > 3 else text, 0 if len(small) < 4 else re.I):
                out.append(("look", place, f'"{" ".join(m.group().split())}" looks like "{form}"'))
    for item in plan.data.get("hints", []):
        if squeeze(item["find"]) in folded:
            whole = re.search(r"(?<!\w)" + r"\W*".join(map(re.escape, squeeze(item["find"]))) + r"(?!\w)", _plain(text))
            out.append(("leak" if whole else "look", place, f'"{item["find"]}" is still there' + ("" if whole else ", as part of longer text")))
    if raw:
        return out
    for item in plan.data.get("numbers", []):
        value = str(item["value"]).replace(",", "")
        digits = re.escape(value).replace(r"\.", "[.,]")
        grouped = f"{float(value):,.{len(value.partition('.')[2])}f}"
        for rx in (digits, re.escape(grouped), re.escape(grouped.translate(str.maketrans(",.", ".,")))):
            if re.search(rf"(?<![\d.,]){rx}(?![\d]|[.,]\d)", text):
                out.append(("leak", place, f"the figure {value} is still there"))
                break
    if "email" in plan.data.get("patterns", ["email"]) and re.search(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)*\.[a-z]{2,}", text.replace("\u00ad", "-")):
        out.append(("leak", place, "an email address is still there"))
    return out


def _plain(text):
    import unicodedata
    text = text.replace("ß", "ss")
    for a, b in (("ä", "ae"), ("ö", "oe"), ("ü", "ue"), ("Ä", "ae"), ("Ö", "oe"), ("Ü", "ue")):
        text = text.replace(a, b)
    return "".join(c for c in unicodedata.normalize("NFKD", text).casefold() if not unicodedata.combining(c))


def _zip(data, prefix, originals, plan):
    strings, extra = [], []
    try:
        z = zipfile.ZipFile(io.BytesIO(data))
        bad = z.testzip()
    except zipfile.BadZipFile:
        return [], [("leak", prefix or "file", "the file does not open")]
    if bad:
        extra.append(("leak", prefix + bad, "damaged part"))
    if z.comment:
        extra.append(("leak", prefix + "zip", "the zip has a comment"))
    names = set(z.namelist())
    import hashlib
    for name in z.namelist():
        body, low, place = z.read(name), name.lower(), prefix + name
        strings.append((place + " (part name)", name, True))
        if low.endswith((".xlsx", ".pptx", ".docx")):
            s, e = _zip(body, place + " > ", originals, plan)
            strings += s
            extra += e
        elif low.endswith((".xml", ".rels", ".vml", ".svg")):
            text = body.decode("utf-8", "replace")
            # Cell addresses in formulas, such as A1250 or BQ:BQ, are not figures or names.
            text = re.sub(r"(<(?:\w+:)?(?:f|formula\d?|sqref|definedName)\b[^>]*>)([^<]*)", lambda m: m.group(1) + ADDRESS.sub(" ", m.group(2)), text)
            # Runs inside one paragraph are glued together, paragraphs and cells are kept apart.
            apart = re.sub(r"</(?:\w+:)?(?:p|si|is|c|v|row|text|f|pt|author|definedName|title)>|<(?:\w+:)?br\b[^>]*>", "\n", text)
            strings.append((place, html.unescape(re.sub(r"<[^>]+>", "", apart)), False))
            quoted = "\n".join(v for tag in re.findall(r"<[^>]+>", text) for k, v in re.findall(r'([\w:]+)="([^"]*)"', tag)
                               if k not in STRUCTURE and not (k == "val" and COLOUR.match(tag)))
            strings.append((place + " (attributes)", html.unescape(quoted), True))
            if low.endswith(".rels"):
                extra += _links(name, text, names, prefix)
            if low.endswith("docprops/core.xml") and re.search(r"<(?:dc:creator|cp:lastModifiedBy|dc:title)>[^<]", text):
                extra.append(("leak", place, "file properties are still filled"))
        elif low.endswith((".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff", ".emf", ".wmf", ".wdp")):
            if hashlib.sha256(body).hexdigest() in originals:
                extra.append(("leak", place, "an original picture is still there"))
            strings.append((place + " (picture data)", body.decode("latin-1"), True))
            strings.append((place + " (picture data)", body.decode("utf-16-le", "ignore"), True))
        if re.search(r"(comments|commentauthors|/persons/|/authors\.xml|customxml/|docprops/(custom|thumbnail))", low) and "commentsext" not in low:
            extra.append(("leak", place, "a hidden part that should be gone is still there"))
    return strings, extra


def _links(name, text, names, prefix):
    out = []
    folder = name.split("_rels/")[0]
    for tag in re.findall(r"<Relationship\b[^>]*>", text):
        target = re.search(r'Target="([^"]*)"', tag).group(1)
        if 'TargetMode="External"' in tag:
            if "example.invalid" not in target:
                out.append(("leak", prefix + name, "an outside link is still there"))
            continue
        path = target.lstrip("/") if target.startswith("/") else folder + target
        steps = []
        for step in path.split("/"):
            if step == "..":
                steps = steps[:-1]
            elif step not in (".", ""):
                steps.append(step)
        if "/".join(steps) not in names:
            out.append(("leak", prefix + name, f"broken link to {target}"))
    return out


def _pdf(data):
    import pikepdf
    import pypdf
    strings, extra = [], []
    reader = pypdf.PdfReader(io.BytesIO(data))
    for i, page in enumerate(reader.pages, 1):
        strings.append((f"page {i}", page.extract_text(), False))
        if page.get("/Annots"):
            extra.append(("leak", f"page {i}", "comments or links are still there"))
    if reader.metadata:
        for k, v in reader.metadata.items():
            if str(v).strip() and k != "/Producer":
                extra.append(("leak", f"file property {k}", "file properties are still filled"))
    pdf = pikepdf.open(io.BytesIO(data))
    for key in ("/Metadata", "/Names", "/StructTreeRoot", "/AcroForm", "/OCProperties"):
        if key in pdf.Root:
            extra.append(("leak", "PDF " + key, "a hidden part that should be gone is still there"))
    if data.count(b"%%EOF") > 1:
        extra.append(("look", "file", "the PDF may hold an older version of itself"))
    for obj in pdf.objects:
        place = f"PDF object {obj.objgen[0]}" if hasattr(obj, "objgen") else "PDF object"
        strings += [(place, t, True) for t in _strings(obj, 0)]
        if isinstance(obj, pikepdf.Stream) and obj.get("/Subtype") == "/Image":
            strings.append((place + " (picture data)", obj.read_raw_bytes().decode("latin-1"), True))
        elif isinstance(obj, pikepdf.Stream) and obj.get("/Type") != "/ObjStm":
            try:
                body = obj.read_bytes()
            except pikepdf.PdfError:
                continue
            if re.search(rb"\bT[jJ]\b", body):
                strings.append((place, _shown(body), True))
    return strings, extra


def _strings(obj, depth):
    import pikepdf
    if depth > 6:
        return
    if isinstance(obj, (pikepdf.String, pikepdf.Name)):
        yield str(obj)
    elif isinstance(obj, pikepdf.Array):
        for x in obj:
            if not getattr(x, "is_indirect", False):
                yield from _strings(x, depth + 1)
    elif isinstance(obj, (pikepdf.Dictionary, pikepdf.Stream)):
        for key, x in obj.items():
            yield key
            if not getattr(x, "is_indirect", False):
                yield from _strings(x, depth + 1)


def _shown(body):
    """Letters drawn by a content stream, for fonts with plain one-byte codes."""
    out = []
    for m in re.finditer(rb"\(((?:\\.|[^\\()])*)\)|<([0-9A-Fa-f\s]+)>", body):
        if m.group(1) is not None:
            out.append(re.sub(rb"\\([()\\])", rb"\1", m.group(1)).decode("latin-1"))
        else:
            h = re.sub(rb"\s", b"", m.group(2)).decode()
            out.append(bytes.fromhex(h + "0" * (len(h) % 2)).decode("latin-1"))
    return "".join(out)
