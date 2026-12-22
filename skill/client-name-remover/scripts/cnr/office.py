"""Read and clean pptx and xlsx files at package level.

Every part of the zip is handled, not only the text a normal reader shows. Anything
that cannot be read stops the file, so an unknown part is never passed through quietly.
"""
import hashlib
import io
import posixpath
import re
import zipfile

from lxml import etree
from PIL import Image

NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS_S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
CT = "{http://schemas.openxmlformats.org/package/2006/content-types}"
REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
GROUPS = {f"{{{NS_A}}}p", f"{{{NS_W}}}p", f"{{{NS_S}}}si", f"{{{NS_S}}}is", f"{{{NS_S}}}text"}
LEAVES = {f"{{{NS_A}}}t", f"{{{NS_W}}}t", f"{{{NS_S}}}t"}
BREAKS = {f"{{{NS_A}}}br", f"{{{NS_W}}}br"}
FORMULAS = {f"{{{NS_S}}}f", f"{{{NS_S}}}definedName", f"{{{NS_C}}}f", f"{{{NS_S}}}formula",
            f"{{{NS_S}}}formula1", f"{{{NS_S}}}formula2", f"{{{NS_S}}}calculatedColumnFormula",
            "{http://schemas.microsoft.com/office/excel/2006/main}f"}
RASTER = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff"}
VECTOR = {".emf", ".wmf", ".svg", ".wdp"}
OFFICE = {".xlsx", ".pptx", ".docx"}
# Parts that only carry history, settings or people. They are removed whole.
DROP = re.compile(
    r"^(docProps/(thumbnail|custom)[^/]*|customXml/.*|ppt/comments/.*|ppt/commentAuthors\.xml|ppt/authors\.xml"
    r"|ppt/changesInfos/.*|ppt/revisionInfo\.xml|ppt/tags/.*|xl/comments[^/]*\.xml|xl/comments/.*"
    r"|xl/threadedComments/.*|xl/persons/.*|xl/revisions/.*|.*/printerSettings[^/]*|docMetadata/.*"
    r"|ppt/fonts/.*|word/comments[^/]*\.xml|word/people\.xml)$", re.I)
# Attributes that hold free text. All others are structure, such as cell addresses and shape types.
TEXT_ATTRIBUTES = {"descr", "title", "name", "displayName", "alt", "altText", "altTextSummary", "author", "initials", "tooltip",
                   "caption", "display", "prompt", "promptTitle", "error", "errorTitle", "formatCode", "typeface", "url", "uri", "href",
                   "src", "string", "text", "refreshedBy", "userName", "uniqueName", "sourceName", "dataCaption", "grandTotalCaption",
                   "rowHeaderCaption", "colHeaderCaption", "description", "comment", "help", "statusBar", "command", "connection",
                   "totalsRowLabel", "headerRowCellStyle", "dataCellStyle", "label", "tag", "oddHeader", "oddFooter", "codeName", "ddeTopic"}
VALUE_HOLDERS = {"filter", "customFilter", "name", "rFont", "font", "alias", "tag"}
NEUTRAL_LINK = "https://example.invalid/removed"


class Blocked(Exception):
    """The file holds something this tool cannot read, so it refuses to write a cleaned copy."""


def extension(name):
    base = posixpath.basename(name).lower()
    return "." + base.rsplit(".", 1)[1] if "." in base else ""


def parse(data):
    return etree.fromstring(data, etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True,
                                                  remove_comments=True))


def dump(root):
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def digest(data):
    return hashlib.sha256(data).hexdigest()[:16]


def rels_path(part):
    folder, name = posixpath.split(part)
    return posixpath.join(folder, "_rels", name + ".rels")


def rels_source(path):
    folder, name = posixpath.split(path)
    return posixpath.join(posixpath.dirname(folder), name[:-5])


def resolve(source, target):
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(source), target))


def open_package(data):
    if not zipfile.is_zipfile(io.BytesIO(data)):
        raise Blocked("This is not a normal Office file. It may be password protected or in an old format.")
    parts = {}
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        for info in z.infolist():
            if not info.is_dir():
                parts[info.filename] = z.read(info)
    if "[Content_Types].xml" not in parts:
        raise Blocked("This is not an Office file.")
    return parts


def blank_picture(data, ext):
    """A plain grey picture with the same size."""
    try:
        with Image.open(io.BytesIO(data)) as im:
            size = im.size
    except Exception:
        size = (400, 200)
    out = io.BytesIO()
    fmt = {".jpg": "JPEG", ".jpeg": "JPEG", ".gif": "GIF", ".bmp": "BMP", ".tif": "TIFF", ".tiff": "TIFF"}.get(ext, "PNG")
    Image.new("RGB", size, (222, 225, 223)).save(out, fmt)
    return out.getvalue()


def fresh_picture(data, ext):
    """A kept picture is saved again so that camera data and comments do not travel with it."""
    if ext not in RASTER:
        return data
    with Image.open(io.BytesIO(data)) as im:
        if getattr(im, "n_frames", 1) > 1:
            return blank_picture(data, ext)
        fmt, icc = im.format, im.info.get("icc_profile")
        extra = {"transparency": im.info["transparency"]} if "transparency" in im.info else {}
        clean = im.copy()
        clean.info = {}
        out = io.BytesIO()
        clean.save(out, fmt, **({"quality": 95} if fmt == "JPEG" else {}), **({"icc_profile": icc} if icc else {}), **extra)
        return out.getvalue()


# Text access ---------------------------------------------------------------

def text_groups(root):
    """Text that reads as one piece, even when formatting splits it into runs."""
    groups, order = {}, []
    for el in root.iter():
        if el.tag in LEAVES or el.tag in BREAKS:
            parent = el.getparent()
            while parent is not None and parent.tag not in GROUPS:
                parent = parent.getparent()
            if parent is not None:
                if parent not in groups:
                    groups[parent] = []
                    order.append(parent)
                groups[parent].append(el)
    return [(g, groups[g]) for g in order]


def joined(leaves):
    return "".join("\n" if el.tag in BREAKS else (el.text or "") for el in leaves)


def replace_in_leaves(leaves, spans):
    owner = [(i, k) for i, el in enumerate(leaves)
             for k in range(1 if el.tag in BREAKS else len(el.text or ""))]
    texts = [None if el.tag in BREAKS else list(el.text or "") for el in leaves]
    for s in spans:
        first = True
        for i, k in owner[s.start:s.end]:
            if texts[i] is None:
                continue
            texts[i][k] = s.new if first else ""
            first = False
    for el, chars in zip(leaves, texts):
        if chars is not None:
            el.text = "".join(chars)
            if el.text != el.text.strip() and not el.tag.startswith(f"{{{NS_A}}}"):
                el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def is_number_node(el):
    if el.tag == f"{{{NS_S}}}v":
        return el.getparent().get("t", "n") == "n"
    if el.tag == f"{{{NS_C}}}v":
        up = el.getparent()
        while up is not None:
            if up.tag == f"{{{NS_C}}}numCache" or up.tag == f"{{{NS_C}}}numLit":
                return True
            up = up.getparent()
    return False


def is_text_attribute(el, key):
    local, name = etree.QName(el).localname, etree.QName(key).localname
    if local == "gd":
        return False
    return name in TEXT_ATTRIBUTES or (name == "val" and local in VALUE_HOLDERS) or (name == "v" and local == "s")


def is_index_node(el):
    return el.tag == f"{{{NS_S}}}v" and el.getparent().get("t") in ("s", "b", "e")


# Reading -------------------------------------------------------------------

def slide_labels(parts):
    labels = {}
    if "ppt/presentation.xml" not in parts:
        return labels
    rels = {r.get("Id"): resolve("ppt/presentation.xml", r.get("Target"))
            for r in parse(parts["ppt/_rels/presentation.xml.rels"]) if r.get("TargetMode") != "External"}
    n = 0
    for el in parse(parts["ppt/presentation.xml"]).iter("{*}sldId"):
        part = rels.get(el.get(f"{{{NS_R}}}id"))
        if part is None or part not in parts:
            continue
        n += 1
        hidden = " (hidden)" if parse(parts[part]).get("show") == "0" else ""
        labels[part] = f"slide {n}{hidden}"
        if rels_path(part) in parts:
            for r in parse(parts[rels_path(part)]):
                if r.get("TargetMode") != "External":
                    target = resolve(part, r.get("Target"))
                    kind = r.get("Type").rsplit("/", 1)[-1]
                    if kind in ("notesSlide", "chart", "comments"):
                        labels[target] = {"notesSlide": "speaker notes", "chart": "chart", "comments": "comment"}[kind] + f" of slide {n}{hidden}"
    return labels


def sheet_labels(parts):
    labels = {}
    if "xl/workbook.xml" not in parts:
        return labels
    rels = {r.get("Id"): resolve("xl/workbook.xml", r.get("Target"))
            for r in parse(parts["xl/_rels/workbook.xml.rels"]) if r.get("TargetMode") != "External"}
    for el in parse(parts["xl/workbook.xml"]).iter(f"{{{NS_S}}}sheet"):
        state = f" ({el.get('state')})" if el.get("state", "visible") != "visible" else ""
        labels[rels.get(el.get(f"{{{NS_R}}}id"))] = f'sheet "{el.get("name")}"{state}'
    return labels


def sheet_rows(root, shared, used):
    """Each row as one line, so that a label and its figure stay together."""
    for row in root.iter(f"{{{NS_S}}}row"):
        cells = []
        for c in row.iter(f"{{{NS_S}}}c"):
            v = c.find(f"{{{NS_S}}}v")
            if c.get("t") == "s" and v is not None and v.text and int(v.text) < len(shared):
                used.add(int(v.text))
                cells.append(shared[int(v.text)])
            elif c.get("t") == "inlineStr":
                cells.append("".join(t.text or "" for t in c.iter(f"{{{NS_S}}}t")))
            elif v is not None and v.text:
                cells.append(v.text)
        if any(x.strip() for x in cells):
            yield row.get("r", "?"), " | ".join(x for x in cells if x.strip())


def read(data, prefix=""):
    """Return (texts, pictures, notices). Texts are (place, text) pairs from every part."""
    parts = open_package(data)
    labels = {**slide_labels(parts), **sheet_labels(parts)}
    texts, pictures, notices = [], [], []
    shared, used = [], set()
    if "xl/sharedStrings.xml" in parts:
        shared = ["".join(t.text or "" for t in si.iter(f"{{{NS_S}}}t")) for si in parse(parts["xl/sharedStrings.xml"]).iter(f"{{{NS_S}}}si")]
    for name in sorted(parts, key=lambda n: (n == "xl/sharedStrings.xml", n)):
        if name == "xl/sharedStrings.xml":       # text that no cell shows any more
            texts += [(f"{prefix}unused text in the workbook", t) for i, t in enumerate(shared) if i not in used and t.strip()]
            continue
        ext = extension(name)
        place = prefix + labels.get(name, name)
        if ext in OFFICE:
            t, p, n = read(parts[name], prefix=f"{prefix}file inside {name}, ")
            texts += t
            pictures += p
            notices += n
        elif ext in RASTER | VECTOR:
            pictures.append((place, ext, parts[name]))
        elif ext in (".xml", ".rels", ".vml"):
            if name == "[Content_Types].xml":
                continue
            root = parse(parts[name])
            if ext == ".rels":
                for r in root:
                    if r.get("TargetMode") == "External":
                        texts.append((f"{prefix}link in {labels.get(rels_source(name), rels_source(name))}", r.get("Target", "")))
                continue
            grouped = set()
            if name.startswith("xl/worksheets/"):
                texts += [(f"{place}, row {n}", line) for n, line in sheet_rows(root, shared, used)]
                grouped.update(el for c in root.iter(f"{{{NS_S}}}c") for el in c.iter() if el.tag != f"{{{NS_S}}}f")
            for _, leaves in text_groups(root):
                if leaves[0] in grouped:
                    continue
                grouped.update(leaves)
                texts.append((place, joined(leaves)))
            for drawn in root.iter(f"{{{NS_A}}}custGeom"):
                shape = drawn.getparent().getparent()
                label = next((e.get("name") for e in shape.iter("{*}cNvPr")), "shape")
                notices.append(f"{place}: {label} is a drawn shape. This tool cannot read it, look at the slide")
            for el in root.iter():
                if not isinstance(el.tag, str):
                    continue
                if "/drawings/" in name and el not in grouped and not re.search(r"[^\W\d_]{3}", el.text or ""):
                    pass       # positions and sizes
                elif el not in grouped and el.text and el.text.strip() and not is_index_node(el):
                    header = etree.QName(el).localname.endswith(("Header", "Footer"))
                    texts.append((place, re.sub(r'&(?:[LCRBIUESXY]|"[^"]*"|\d+|K[0-9A-F]{6})', " ", el.text).strip() if header else el.text))
                for key, value in el.attrib.items():
                    if key == "typeface" and "/theme" in name and el.get("script"):
                        continue      # the long list of standard fonts per language
                    if is_text_attribute(el, key) and re.search(r"[^\W\d_]{3}", value) and not value.startswith(("http://schemas.", "{")):
                        texts.append((f"{place}, {etree.QName(key).localname}", value))
    for part, label in labels.items():
        if label.endswith("(hidden)") or label.endswith("(veryHidden)"):
            if "slide" not in label or label.startswith("slide"):
                notices.append(f"{prefix}{label} is hidden but still in the file")
    return texts, pictures, notices


# Cleaning ------------------------------------------------------------------

class Cleaner:
    def __init__(self, data, plan, log, prefix="", file=""):
        self.file = file
        self.parts = open_package(data)
        self.plan, self.log, self.prefix = plan, log, prefix
        self.labels = {**slide_labels(self.parts), **sheet_labels(self.parts)}
        self.sheets = {}
        self.identifiers = {}
        self.columns = {}
        self.trees = {}

    def note(self, place, old, new, rule):
        self.log.append({"place": self.prefix + place, "old": old, "new": new, "rule": rule})

    def swap(self, text, place, identifier=False):
        new, spans = self.plan.replace(text)
        if not spans:
            return text
        for s in spans:
            self.note(place, text[s.start:s.end], s.new, s.rule)
        if identifier:
            for s in reversed(spans):
                text = text[:s.start] + re.sub(r"\W+", "_", s.new).strip("_") + text[s.end:]
            return text
        return new

    def run(self):
        self.refuse_unreadable()
        for main in ("xl/workbook.xml", "ppt/presentation.xml", "word/document.xml"):
            if b"purl.oclc.org/ooxml" in self.parts.get(main, b""):
                raise Blocked(f'{self.prefix}This file uses the "Strict Open XML" format. Save it as a normal file first.')
        for name in [n for n in self.parts if DROP.match(n) or (self.plan.notes == "remove" and n.startswith("ppt/notesSlides/"))]:
            if not name.endswith(".rels"):
                if re.search(r"comments", name, re.I) and name.endswith(".xml"):
                    for _, leaves in text_groups(parse(self.parts[name])):
                        self.note("comment", joined(leaves), "removed", "comment")
                self.drop(name)
        for name in [n for n in self.parts if n.endswith(".vml")]:   # drawings that only hold comment boxes
            kinds = re.findall(rb'ObjectType="(\w+)"', self.parts[name])
            if kinds and set(kinds) == {b"Note"}:
                self.drop(name)
        self.load()
        self.nested()
        self.rename_sheets()
        self.rename_identifiers()
        self.rename_columns()
        self.remove_drawings()
        for name, root in self.trees.items():
            if name.endswith(".rels"):
                self.clean_rels(name, root)
            elif name != "[Content_Types].xml":
                self.clean_part(name, root)
        self.pictures()
        self.rename_parts()
        return self.pack()

    def refuse_unreadable(self):
        known = {".xml", ".rels", ".vml"} | RASTER | VECTOR | OFFICE
        for name in self.parts:
            ext = extension(name)
            if ext not in known and not DROP.match(name):
                raise Blocked(f"{self.prefix}{name} cannot be read by this tool (macro, video, old embedded object or data model). "
                              "Remove it from a copy of the file in Office, then run again.")

    def load(self):
        for name in self.parts:
            if name.endswith((".xml", ".rels", ".vml")):
                try:
                    self.trees[name] = parse(self.parts[name])
                except etree.XMLSyntaxError as err:
                    raise Blocked(f"{self.prefix}{name} is damaged and cannot be read") from err

    def drop(self, name):
        """Remove a part, the relationships to it, and the elements that point to it."""
        self.parts.pop(name, None)
        self.parts.pop(rels_path(name), None)
        for rel_name in [n for n in self.parts if n.endswith(".rels")]:
            root, source, gone = parse(self.parts[rel_name]), rels_source(rel_name), []
            for r in list(root):
                if r.get("TargetMode") != "External" and resolve(source, r.get("Target")) == name:
                    gone.append(r.get("Id"))
                    root.remove(r)
            if gone:
                self.parts[rel_name] = dump(root)
                if source in self.parts and source.endswith(".xml"):
                    tree = parse(self.parts[source])
                    for el in [e for e in tree.iter() if e.get(f"{{{NS_R}}}id") in gone]:
                        if etree.QName(el).localname == "pageSetup":
                            del el.attrib[f"{{{NS_R}}}id"]     # keep landscape and paper size
                        else:
                            el.getparent().remove(el)
                    self.parts[source] = dump(tree)
        types = parse(self.parts["[Content_Types].xml"])
        for el in list(types):
            if el.get("PartName") == "/" + name:
                types.remove(el)
        self.parts["[Content_Types].xml"] = dump(types)
        self.note(name, "whole part", "removed", "hidden data")

    def nested(self):
        for name in self.parts:
            if extension(name) in OFFICE:
                inner = Cleaner(self.parts[name], self.plan, self.log, f"{self.prefix}file inside {name}, ")
                self.parts[name] = inner.run()
                self.sheets.update(inner.sheets)

    def remove_drawings(self):
        """Shapes a person marked, for logos and names drawn as lines."""
        for r in self.plan.drawings:
            if r["file"] != self.file or "slide" not in r:
                continue
            hits = [el for part, root in self.trees.items() if self.labels.get(part, "").split(" (")[0] == f"slide {r['slide']}"
                    for el in root.iter("{*}cNvPr") if el.get("name") == r["shape"]]
            if not hits:
                raise Blocked(f"The plan wants to remove {r['shape']} on slide {r['slide']}, but it is not there.")
            for el in hits:
                shape = el.getparent().getparent()
                shape.getparent().remove(shape)
                self.note(f"slide {r['slide']}", r["shape"], "removed", "drawing")

    def rename_sheets(self):
        book = self.trees.get("xl/workbook.xml")
        if book is None:
            return
        sheets = list(book.iter(f"{{{NS_S}}}sheet"))
        taken = {el.get("name").casefold() for el in sheets if not self.plan.spans(el.get("name"))}
        for el in sheets:
            old = el.get("name")
            if not self.plan.spans(old):
                continue
            new = re.sub(r"[\[\]:*?/\\]", "", self.swap(old, "sheet name"))[:31].strip("' ")
            base, n = new, 2
            while new.casefold() in taken:
                new = f"{base[:27]} {n}"
                n += 1
            taken.add(new.casefold())
            if new != old:
                self.sheets[old] = new
                el.set("name", new)

    def rename_identifiers(self):
        """Defined names and table names: no spaces, no doubles."""
        found = [(el, ("name",)) for n, r in self.trees.items() for el in r.iter(f"{{{NS_S}}}definedName")]
        found += [(r, ("name", "displayName")) for n, r in self.trees.items() if r.tag == f"{{{NS_S}}}table"]
        taken = {el.get(k, "").casefold() for el, keys in found for k in keys}
        for el, keys in found:
            for key in keys:
                old = el.get(key)
                if not old or not self.plan.spans(old):
                    continue
                if old.casefold() not in self.identifiers:
                    base = new = self.swap(old, "table or range name", identifier=True)
                    n = 2
                    while new.casefold() in taken:
                        new, n = f"{base}_{n}", n + 1
                    taken.add(new.casefold())
                    self.identifiers[old.casefold()] = new
                el.set(key, self.identifiers[old.casefold()])

    def rename_columns(self):
        """Table headers must stay different from each other, in the table and in the header cells."""
        for name, table in list(self.trees.items()):
            if table.tag != f"{{{NS_S}}}table":
                continue
            columns = list(table.iter(f"{{{NS_S}}}tableColumn"))
            olds = [c.get("name") for c in columns]
            taken = {o.casefold() for o in olds if not self.plan.spans(o)}
            changed = {}
            for i, (el, old) in enumerate(zip(columns, olds)):
                if not self.plan.spans(old):
                    continue
                base = new = self.plan.replace(old)[0]
                n = 2
                while new.casefold() in taken:
                    new, n = f"{base} {n}", n + 1
                taken.add(new.casefold())
                self.note(name, old, new, "name")
                el.set("name", new)
                self.columns[old] = new
                if new != base:
                    changed[i] = new
            if changed and table.get("headerRowCount") != "0":
                self.set_headers(name, table.get("ref"), changed)

    def set_headers(self, table_name, ref, changed):
        first = re.match(r"\$?([A-Z]+)\$?(\d+)", ref)
        start = 0
        for ch in first.group(1):
            start = start * 26 + ord(ch) - 64
        for rel_name, rels in self.trees.items():
            if not rel_name.startswith("xl/worksheets/_rels/"):
                continue
            sheet = rels_source(rel_name)
            if not any(r.get("TargetMode") != "External" and resolve(sheet, r.get("Target")) == table_name for r in rels):
                continue
            for i, new in changed.items():
                n, letters = start + i, ""
                while n:
                    n, rest = divmod(n - 1, 26)
                    letters = chr(65 + rest) + letters
                for cell in self.trees[sheet].iter(f"{{{NS_S}}}c"):
                    if cell.get("r") == letters + first.group(2):
                        for child in list(cell):
                            cell.remove(child)
                        cell.set("t", "inlineStr")
                        etree.SubElement(etree.SubElement(cell, f"{{{NS_S}}}is"), f"{{{NS_S}}}t").text = new

    def formula_code(self, text, place):
        """The part of a formula outside quotes and brackets. Cell addresses and functions stay as they are."""
        def word(m):
            token, before, after = m.group(), text[:m.start()][-1:], text[m.end():][:1]
            if token.casefold() in self.identifiers:
                return self.identifiers[token.casefold()]
            if after == "(" or re.fullmatch(r"[A-Za-z]{1,3}\d+", token) or (len(token) <= 3 and ":" in (before, after)):
                return token
            return self.swap(token, place, identifier=True)

        def number(m):
            new = self.plan.number(m.group())
            if new is not None:
                self.note(place, m.group(), new, "number")
            return new or m.group()

        text = re.sub(r"(?<![\w$.\\])[^\W\d][\w.]*", word, text)
        return re.sub(r"(?<![\w$.:])\d+(?:\.\d+)?(?![\w.:!(])", number, text)

    def formula(self, text, place):
        for old, new in self.sheets.items():
            quoted = "'" + old.replace("'", "''") + "'!"
            target = "'" + new.replace("'", "''") + "'!"
            text = text.replace(quoted, target)
            text = re.sub(r"(?<![\w.'\]])" + re.escape(old) + "!", lambda _: target, text)
        def glue(m):       # "Nord"&"wall" becomes "Nordwall" when that is a name
            whole = "".join(p[1:-1] for p in re.findall(r'"(?:[^"]|"")*"', m.group()))
            return f'"{whole}"' if self.plan.spans(whole) else m.group()
        text = re.sub(r'"(?:[^"]|"")*"(?:\s*&\s*"(?:[^"]|"")*")+', glue, text)
        out = []
        for piece in re.split(r"(\"(?:[^\"]|\"\")*\"|'(?:[^']|'')*'|\[[^\]]*\])", text):
            if piece[:1] == "[" and piece[1:-1].lstrip("[@#") in self.columns:
                old = piece[1:-1].lstrip("[@#")
                out.append(piece.replace(old, self.columns[old]))
            elif piece[:1] in ("'", '"', "["):
                out.append(self.swap(piece, place))
            else:
                out.append(self.formula_code(piece, place))
        return "".join(out)

    def clean_part(self, name, root):
        place = self.labels.get(name, name)
        if name.startswith("docProps/"):
            return self.clean_properties(name, root)
        for el in list(root.iter("{*}embeddedFontLst", "{*}absPath")):   # font files and the folder on the author's computer
            up = el.getparent()
            while up is not None and etree.QName(up).localname in ("Choice", "AlternateContent"):
                el, up = up, up.getparent()
            up.remove(el)
        grouped = set()
        for _, leaves in text_groups(root):
            grouped.update(leaves)
            text = joined(leaves)
            spans = self.plan.spans(text)
            for s in spans:
                self.note(place, text[s.start:s.end], s.new, s.rule)
            if spans:
                replace_in_leaves(leaves, spans)
        for el in root.iter():
            if not isinstance(el.tag, str):
                continue
            if el.tag in FORMULAS and el.text:
                el.text = self.formula(el.text, place + ", formula")
            elif el not in grouped and el.text and el.text.strip() and not is_index_node(el):
                if is_number_node(el):
                    new = self.plan.number(el.text)
                    if new is not None:
                        self.note(place, el.text, new, "number")
                        el.text = new
                        self.freeze(el, place)
                elif el.tag.endswith(("}oddHeader", "}oddFooter", "}evenHeader", "}evenFooter", "}firstHeader", "}firstFooter")):
                    el.text = "".join(p if re.fullmatch(r"&[LCR]", p) else self.swap(p, place + ", page header or footer")
                                      for p in re.split(r"(&[LCR])", el.text))
                elif etree.QName(el).localname not in ("sqref", "ref"):
                    el.text = self.swap(el.text, place)
            if el.tail and el.tail.strip():
                el.tail = self.swap(el.tail, place)
            self.clean_attributes(el, place)
        if name.endswith(".vml"):
            self.strip_note_shapes(root)
        if "/pivotCache/" in name:
            self.no_doubles(root)

    def freeze(self, value, place):
        """A formula would work out the exact figure again, so a rounded cell keeps only the value."""
        cell = value.getparent()
        formula = cell.find(f"{{{NS_S}}}f") if cell.tag == f"{{{NS_S}}}c" else None
        if formula is None:
            return
        if formula.get("t") in ("shared", "array", "dataTable"):
            raise Blocked(f"{self.prefix}{place}, cell {cell.get('r')}: the figure to round comes from a shared formula. "
                          "Paste it as a value in a copy of the file, then run again.")
        self.note(f"{place}, cell {cell.get('r')}", "formula " + (formula.text or ""), "value only", "number")
        cell.remove(formula)

    def no_doubles(self, root):
        for tag, key in (("cacheField", "name"), ("s", "v")):
            seen = {}
            for el in root.iter(f"{{{NS_S}}}{tag}"):
                taken = seen.setdefault(el.getparent(), set())
                base = value = el.get(key, "")
                n = 2
                while value.casefold() in taken and etree.QName(el.getparent()).localname != "r":
                    value, n = f"{base} {n}", n + 1
                taken.add(value.casefold())
                el.set(key, value)

    def clean_attributes(self, el, place):
        local = etree.QName(el).localname
        for key, value in el.attrib.items():
            if key.startswith(f"{{{NS_R}}}") or not value:
                continue
            if el.tag == f"{{{NS_S}}}sheet" and key == "name":
                continue
            if el.tag in (f"{{{NS_S}}}definedName", f"{{{NS_S}}}table", f"{{{NS_S}}}tableColumn") and key in ("name", "displayName"):
                continue
            if local == "n" and key == "v":
                new = self.plan.number(value)
                if new is not None:
                    self.note(place, value, new, "number")
                    el.set(key, new)
            elif local == "worksheetSource" and key == "sheet":
                el.set(key, self.sheets.get(value, value))
            elif local == "worksheetSource" and key == "name":
                el.set(key, self.identifiers.get(value.casefold(), value))
            elif local == "hyperlink" and key == "location":
                el.set(key, self.formula(value, place))
            elif is_text_attribute(el, key) and re.search(r"[^\W\d_]", value):
                el.set(key, self.swap(value, f"{place}, {etree.QName(key).localname}"))

    def strip_note_shapes(self, root):
        """The small yellow boxes of removed cell comments."""
        for el in list(root.iter("{urn:schemas-microsoft-com:vml}shape")):
            if any(c.get("ObjectType") == "Note" for c in el.iter("{urn:schemas-microsoft-com:office:excel}ClientData")):
                el.getparent().remove(el)

    def clean_properties(self, name, root):
        for el in list(root.iter()):
            if el is root or not isinstance(el.tag, str):
                continue
            local = etree.QName(el).localname
            if name.endswith("core.xml") or local in ("Company", "Manager", "HyperlinkBase", "Template"):
                if el.text and el.text.strip():
                    self.note(f"file property {local}", el.text, "removed", "hidden data")
                if el.getparent() is not None:
                    el.getparent().remove(el)
            elif el.text and el.text.strip():
                el.text = self.sheets.get(el.text) or self.swap(el.text, f"file property {local}")
        if name.endswith("core.xml"):    # some readers hang on a properties part with nothing in it
            etree.SubElement(root, "{http://purl.org/dc/elements/1.1/}creator", nsmap={"dc": "http://purl.org/dc/elements/1.1/"}).text = ""

    def clean_rels(self, name, root):
        for r in root:
            if r.get("TargetMode") == "External" and r.get("Target") != NEUTRAL_LINK:
                self.note(f"link in {self.labels.get(rels_source(name), rels_source(name))}", r.get("Target"), "removed", "link")
                r.set("Target", NEUTRAL_LINK)

    def pictures(self):
        for name in list(self.parts):
            ext = extension(name)
            if ext not in RASTER | VECTOR:
                continue
            data = self.parts[name]
            if digest(data) in self.plan.keep_pictures:
                self.parts[name] = fresh_picture(data, ext)
                continue
            self.note(name, "picture " + digest(data), "grey box", "picture")
            if ext == ".svg":
                self.parts[name] = (b'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 400 200">'
                                    b'<rect width="400" height="200" fill="#dee1df"/></svg>')
            elif ext in VECTOR:
                self.move(name, posixpath.splitext(name)[0] + "_grey.png", blank_picture(data, ".png"))
            else:
                self.parts[name] = blank_picture(data, ext)

    def move(self, old, new, data):
        self.parts.pop(old, None)
        self.parts[new] = data
        for rel_name, root in self.trees.items():
            if rel_name.endswith(".rels"):
                for r in root:
                    if r.get("TargetMode") != "External" and resolve(rels_source(rel_name), r.get("Target")) == old:
                        r.set("Target", "/" + new)
        types = self.trees["[Content_Types].xml"]
        for el in types:
            if el.get("PartName") == "/" + old:
                el.set("PartName", "/" + new)
        ext = posixpath.splitext(new)[1][1:]
        if ext == "png" and not any(el.get("Extension", "").lower() == "png" for el in types):
            el = etree.Element(CT + "Default", Extension="png", ContentType="image/png")
            types.insert(0, el)

    def rename_parts(self):
        for name in list(self.parts):
            folder, base = posixpath.split(name)
            stem, ext = posixpath.splitext(base)
            if self.plan.spans(stem) and ext != ".rels":
                n = 1
                while f"{folder}/part{n}{ext}" in self.parts:
                    n += 1
                new = f"{folder}/part{n}{ext}"
                self.note(name, base, posixpath.basename(new), "name")
                tree, rels = self.trees.pop(name, None), rels_path(name)
                self.move(name, new, self.parts[name])
                if tree is not None:
                    self.trees[new] = tree
                if rels in self.parts:
                    self.parts[rels_path(new)] = self.parts.pop(rels)
                    if rels in self.trees:
                        self.trees[rels_path(new)] = self.trees.pop(rels)

    def pack(self):
        for name, root in self.trees.items():
            if name in self.parts:
                self.parts[name] = dump(root)
        out = io.BytesIO()
        names = sorted(self.parts, key=lambda n: (n != "[Content_Types].xml", n))
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
            for name in names:   # a fixed date, so the zip does not tell when the file was made
                z.writestr(zipfile.ZipInfo(name, (1980, 1, 1, 0, 0, 0)), self.parts[name], zipfile.ZIP_DEFLATED)
        return out.getvalue()


def clean(data, plan, log, file=""):
    return Cleaner(data, plan, log, file=file).run()
