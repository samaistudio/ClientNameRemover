"""Read and clean PDF files. Text is deleted from the page, not covered."""
import io
import math
import unicodedata

import pikepdf
import pymupdf

from .office import Blocked, blank_picture, digest

FLAGS = pymupdf.TEXT_PRESERVE_WHITESPACE    # ligatures such as fi come back as two letters
EVERYWHERE = pymupdf.INFINITE_RECT()


def open_pdf(data):
    try:
        doc = pymupdf.open(stream=data, filetype="pdf")
    except Exception as err:
        raise Blocked("This is not a readable PDF.") from err
    if doc.needs_pass or doc.is_encrypted:
        raise Blocked("This PDF is password protected. Save an open copy first.")
    if doc.page_count == 0:
        raise Blocked("This PDF has no pages.")
    return doc


def prepare(data):
    """Drop layers and tags first, so that hidden layers show and count as normal page text."""
    try:
        pdf = pikepdf.open(io.BytesIO(data))
    except pikepdf.PasswordError as err:
        raise Blocked("This PDF is password protected. Save an open copy first.") from err
    except pikepdf.PdfError as err:
        raise Blocked("This is not a readable PDF.") from err
    if pdf.is_encrypted:
        raise Blocked("This PDF is password protected. Save an open copy first.")
    if "/XFA" in pdf.Root.get("/AcroForm", {}):
        raise Blocked("This PDF uses an XFA form, which this tool cannot read.")
    for key in ("/OCProperties", "/StructTreeRoot", "/MarkInfo", "/PieceInfo", "/Dests", "/Threads", "/Collection"):
        if key in pdf.Root:
            del pdf.Root[key]
    _refuse_masks(pdf)
    seen = set()
    for page in pdf.pages:
        for key in ("/PieceInfo", "/Metadata", "/Thumb", "/B"):
            if key in page.obj:
                del page.obj[key]
        if "/CropBox" in page.obj:     # text outside the visible area must be found too
            del page.obj["/CropBox"]
        page.Contents = pdf.make_stream(plain_marks(page))
        _forms(page.obj, pdf, seen)
    out = io.BytesIO()
    pdf.save(out)
    return out.getvalue()


def plain_marks(container):
    """Page content without tag properties (they can repeat the text) and without inline pictures."""
    result = []
    for ins in pikepdf.parse_content_stream(container):
        op = str(ins.operator)
        if op == "INLINE IMAGE":
            continue
        if op in ("BDC", "BMC"):
            result.append(pikepdf.ContentStreamInstruction([pikepdf.Name.Span], pikepdf.Operator("BMC")))
        elif op in ("DP", "MP"):
            continue
        else:
            result.append(ins)
    return pikepdf.unparse_content_stream(result)


def _forms(holder, pdf, seen):
    res = holder.get("/Resources")
    if res is None:
        return
    for kind in ("/XObject", "/Pattern"):
        for _, obj in (res.get(kind) or {}).items():
            if not isinstance(obj, pikepdf.Stream) or obj.objgen in seen:
                continue
            seen.add(obj.objgen)
            if kind == "/Pattern" and _draws_text(obj):
                raise Blocked("This PDF has text inside a fill pattern, which this tool cannot remove safely.")
            if obj.get("/Subtype") == "/Form" or kind == "/Pattern":
                obj.write(plain_marks(obj))
                for key in ("/PieceInfo", "/Metadata", "/OC"):
                    if key in obj:
                        del obj[key]
                _forms(obj, pdf, seen)


def _draws_text(stream):
    return any(str(i.operator) in ("Tj", "TJ", "'", '"') for i in pikepdf.parse_content_stream(stream))


def _refuse_masks(pdf):
    for obj in pdf.objects:
        if isinstance(obj, pikepdf.Dictionary) and isinstance(obj.get("/SMask"), pikepdf.Dictionary):
            group = obj.SMask.get("/G")
            if isinstance(group, pikepdf.Stream) and _draws_text(group):
                raise Blocked("This PDF has text inside a transparency mask, which this tool cannot remove safely.")


def page_chars(page):
    """The page as one string, with the box, direction, size and colour of every character."""
    text, chars = [], []
    for block in page.get_text("rawdict", flags=FLAGS, clip=EVERYWHERE)["blocks"]:
        for line in block.get("lines", []):
            for span in line["spans"]:
                for c in span["chars"]:
                    for one in c["c"]:
                        text.append(one)
                        chars.append((pymupdf.Rect(c["bbox"]), line["dir"], span["size"], span["color"],
                                      pymupdf.Point(c["origin"]), span["font"]))
            text.append("\n")
            chars.append(None)
    return "".join(text), chars


def page_pictures(doc, page):
    out = []
    for item in page.get_images(full=True):
        xref = item[0]
        try:
            raw = doc.extract_image(xref)
            out.append((xref, "." + raw["ext"], raw["image"]))
        except Exception:
            out.append((xref, ".bin", b""))
    return out


def read(data):
    source = open_pdf(data)
    texts, pictures, notices = [], [], []
    for page in source:
        if page.cropbox.get_area() < 0.98 * page.mediabox.get_area():
            notices.append(f"page {page.number + 1} is cropped. The part outside the visible area stays in the file, without the names")
    for key, value in (source.metadata or {}).items():
        if value and key not in ("format", "encryption", "creationDate", "modDate", "trapped"):
            texts.append((f"file property {key}", value))
    for _, title, _ in source.get_toc():
        texts.append(("bookmark", title))
    for name in source.embfile_names():
        notices.append(f"attachment {name} will be removed")
    for page in source:
        for a in page.annots() or []:
            for key in ("content", "title", "subject"):
                if a.info.get(key):
                    texts.append((f"comment on page {page.number + 1}", a.info[key]))
        for w in page.widgets() or []:
            for option in w.choice_values or []:
                texts.append((f"form choice on page {page.number + 1}", option if isinstance(option, str) else " ".join(map(str, option))))
        for link in page.get_links():
            if link.get("uri"):
                texts.append((f"link on page {page.number + 1}", link["uri"]))
    doc = open_pdf(prepare(data))
    doc.bake(annots=False, widgets=True)
    for page in doc:
        n = page.number + 1
        text, chars = page_chars(page)
        texts += [(f"page {n}", t) for t in _paragraphs(text)]
        seen = [c for c in text if not c.isspace()]
        odd = sum(1 for c in seen if c == "\ufffd" or "\ue000" <= c <= "\uf8ff")
        if odd > 0.05 * max(1, len(seen)):
            notices.append(f"page {n}: part of the text has no readable letters. Names there cannot be found")
        pics = page_pictures(doc, page)
        if len(seen) < 20 and pics:
            notices.append(f"page {n} looks like a scan. Its picture becomes a grey box unless you keep it")
        box = drawn_letters(page)
        if box:
            notices.append(f"page {n} has drawn lines or curves in the area {box}. This tool cannot read them, look at the page")
        pictures += [(f"page {n}", ext, raw) for _, ext, raw in pics]
    return texts, pictures, notices


def save_pages(data, folder, stem):
    """Pictures of the pages, for a person to look at."""
    folder.mkdir(parents=True, exist_ok=True)
    for page in open_pdf(data):
        page.get_pixmap(dpi=90).save(folder / f"{stem}, page {page.number + 1}.png")


def _paragraphs(text):
    lines = [t for t in text.split("\n")]
    return ["\n".join(lines[i:i + 40]) for i in range(0, len(lines), 40)]


def clean(data, plan, log, file=""):
    doc = open_pdf(prepare(data))
    source = open_pdf(data)
    old_toc = source.get_toc()
    with pikepdf.open(io.BytesIO(data)) as first:
        crops = [[float(x) for x in p.obj.CropBox] if "/CropBox" in p.obj else None for p in first.pages]
    doc.bake(annots=False, widgets=True)
    for key, value in (doc.metadata or {}).items():
        if value and key not in ("format", "encryption"):
            log.append({"place": f"file property {key}", "old": value, "new": "removed", "rule": "hidden data"})
    done = set()
    for page in doc:
        n = page.number + 1
        for link in page.get_links():
            page.delete_link(link)
        for annot in list(page.annots() or []):
            log.append({"place": f"comment on page {n}", "old": annot.info.get("content", ""), "new": "removed", "rule": "comment"})
            page.delete_annot(annot)
        for xref, ext, raw in page_pictures(doc, page):
            if xref in done or (raw and digest(raw) in plan.keep_pictures):
                continue
            done.add(xref)
            page.replace_image(xref, stream=blank_picture(raw, ".png"))
            log.append({"place": f"page {n}", "old": "picture " + digest(raw), "new": "grey box", "rule": "picture"})
        remove_drawings(page, plan, log, file)
        redact(page, plan, log)
    toc = []
    for level, title, target in old_toc:
        new, spans = plan.replace(title)
        for s in spans:
            log.append({"place": "bookmark", "old": title[s.start:s.end], "new": s.new, "rule": s.rule})
        toc.append([level, new, target])
    doc.scrub(redactions=False, clean_pages=False, reset_fields=False)
    doc.set_toc(toc)
    doc.set_metadata({})
    out = io.BytesIO()
    doc.save(out, garbage=4, deflate=True, clean=True)
    return finish(out.getvalue(), plan, crops)


def redact(page, plan, log):
    text, chars = page_chars(page)
    writes = []
    for s in plan.spans(text):
        log.append({"place": f"page {page.number + 1}", "old": text[s.start:s.end], "new": s.new, "rule": s.rule})
        pieces = [[]]       # one piece per line that the name runs over
        for c in chars[s.start:s.end]:
            if c is None:
                pieces.append([])
            else:
                pieces[-1].append(c)
        pieces = [p for p in pieces if p]
        for piece in pieces:
            for i, c in enumerate(piece):
                page.add_redact_annot(target(c, piece[i + 1] if i + 1 < len(piece) else None), fill=False, cross_out=False)
        if pieces:
            writes.append((pieces[0], s.new))
    if not writes:
        return
    options = {"images": pymupdf.PDF_REDACT_IMAGE_NONE, "graphics": pymupdf.PDF_REDACT_LINE_ART_NONE}
    page.apply_redactions(**options)
    # Look again. Whatever survived is removed with its whole box, even if a neighbour letter goes too.
    text, chars = page_chars(page)
    left = plan.spans(text)
    for s in left:
        for c in chars[s.start:s.end]:
            if c is not None:
                page.add_redact_annot(c[0], fill=False, cross_out=False)
    if left:
        page.apply_redactions(**options)
        if plan.spans(page_chars(page)[0]):
            raise Blocked(f"Page {page.number + 1} holds a name that could not be deleted.")
    rest = [c for c in page_chars(page)[1] if c is not None and not c[0].is_empty]
    ends = [(piece[0][0], piece) for piece, _ in writes]
    for piece, new in writes:
        write(page, piece, new, free_space(page, piece, rest, ends))


def slanted(direction):
    return min(abs(direction[0]), abs(direction[1])) > 0.05


def target(c, following):
    """A small area inside one letter, so that letters and lines next to it stay whole."""
    box, direction, size, _, origin, _ = c
    if slanted(direction):       # the boxes of slanted letters overlap, so aim at the middle of the letter itself
        step = abs(pymupdf.Point(following[4]) - origin) if following else size * .5
        x = origin.x + direction[0] * step / 2 + direction[1] * size * .1
        y = origin.y + direction[1] * step / 2 - direction[0] * size * .1
        return pymupdf.Rect(x - .1, y - .1, x + .1, y + .1)
    wide, high = (.25, .4) if abs(direction[0]) >= abs(direction[1]) else (.4, .25)
    return pymupdf.Rect(box.x0 + box.width * wide, box.y0 + box.height * high, box.x1 - box.width * wide, box.y1 - box.height * high)


def remove_drawings(page, plan, log, file):
    """Areas a person marked, for logos and names drawn as lines."""
    areas = [r for r in plan.drawings if r["file"] == file and r.get("page") == page.number + 1]
    for r in areas:
        page.add_redact_annot(pymupdf.Rect(r["box"]), fill=(.87, .88, .87), cross_out=False)
        log.append({"place": f"page {page.number + 1}", "old": f"area {r['box']}", "new": "grey box", "rule": "drawing"})
    if areas:
        page.apply_redactions(images=pymupdf.PDF_REDACT_IMAGE_PIXELS, graphics=pymupdf.PDF_REDACT_LINE_ART_REMOVE_IF_TOUCHED)


def drawn_letters(page):
    """Boxes of line drawings that could be a name or logo. Plain tables and charts have few slanted or curved lines."""
    boxes = []
    for d in page.get_drawings():
        odd = sum(1 for i in d["items"] if i[0] == "c" or (i[0] == "l" and abs(i[1].x - i[2].x) > .5 and abs(i[1].y - i[2].y) > .5))
        if odd:
            boxes.append(d["rect"])
    if len(boxes) < 1:
        return None
    whole = pymupdf.Rect(boxes[0])
    for b in boxes:
        whole = pymupdf.Rect(min(whole.x0, b.x0), min(whole.y0, b.y0), max(whole.x1, b.x1), max(whole.y1, b.y1))
    grown = True       # letters such as T or E have only straight lines, so take in what stands right beside
    while grown:
        grown = False
        near = whole + (-15, -3, 15, 3)
        for d in page.get_drawings():
            r = d["rect"]
            inside = r.x0 >= whole.x0 and r.x1 <= whole.x1 and r.y0 >= whole.y0 and r.y1 <= whole.y1
            if not inside and r.y0 >= near.y0 and r.y1 <= near.y1 and r.x1 >= near.x0 and r.x0 <= near.x1 and r.width < 3 * whole.height:
                whole = pymupdf.Rect(min(whole.x0, r.x0), min(whole.y0, r.y0), max(whole.x1, r.x1), max(whole.y1, r.y1))
                grown = True
    return [round(x) for x in (whole.x0 - 1, whole.y0 - 1, whole.x1 + 1, whole.y1 + 1)]


def simple(text):
    """The built-in PDF fonts only know Western European letters."""
    for a, b in (("\u2013", "-"), ("\u2014", "-"), ("\u201c", '"'), ("\u201d", '"'), ("\u201e", '"'), ("\u2018", "'"), ("\u2019", "'"),
                 ("\u0141", "L"), ("\u0142", "l"), ("\u20ac", "EUR"), ("\u0111", "d"), ("\u0131", "i")):
        text = text.replace(a, b)
    out = []
    for c in text:
        base = unicodedata.normalize("NFKD", c)[0]
        out.append(c if ord(c) < 256 else base if ord(base) < 256 else "?")
    return "".join(out)


def free_space(page, piece, rest, others):
    """How far a label may run to the right before it meets other text, lines aside. Only for level text."""
    _, direction, size, _, origin, _ = piece[0]
    if direction[0] < .99 or page.rotation:
        return 0
    end = piece[-1][0].x1
    boxes = [c[0] for c in rest] + [box for box, other in others if other is not piece]
    right = [b.x0 for b in boxes if b.x0 >= end - 1 and b.y0 < origin.y - size * .1 and b.y1 > origin.y - size * .5]
    return min(right + [page.rect.width - 20]) - origin.x - size * .3


def write(page, piece, new, free=0):
    new = simple(new)
    _, direction, size, colour, origin, fontname = piece[0]
    font = "hebo" if "bold" in fontname.lower() else "helv"
    last = piece[-1]
    room = abs(pymupdf.Point(last[4]) - origin) + max(size * .3, last[0].width if not slanted(direction) and abs(direction[0]) > .5 else size * .5)
    room = max(room, free)
    width = pymupdf.get_text_length(new, fontname=font, fontsize=size) or 1
    size = max(min(size, size * room / width), min(size, 5.5))
    rgb = tuple(((colour >> shift) & 255) / 255 for shift in (16, 8, 0))
    if page.rotation:
        origin = origin * page.derotation_matrix
        end = pymupdf.Point(direction) * pymupdf.Matrix(page.derotation_matrix.a, page.derotation_matrix.b, page.derotation_matrix.c, page.derotation_matrix.d, 0, 0)
        direction = (end.x, end.y)
    angle = math.degrees(math.atan2(-direction[1], direction[0]))
    page.insert_text(origin, new, fontsize=size, fontname=font, color=rgb,
                     morph=(origin, pymupdf.Matrix(angle)) if abs(angle) > .1 else None)


def bare_jpeg(raw):
    """A JPEG without camera data and comments. The picture itself is not touched."""
    if raw[:2] != b"\xff\xd8":
        return raw
    out, i = bytearray(raw[:2]), 2
    while i + 4 <= len(raw) and raw[i] == 0xFF and raw[i + 1] != 0xDA:
        size = 2 + int.from_bytes(raw[i + 2:i + 4], "big")
        if raw[i + 1] not in (0xFE, 0xE1, 0xED):
            out += raw[i:i + size]
        i += size
    return bytes(out + raw[i:])


def clean_names(obj, plan, depth=0):
    """Font names and colour names can carry the client's name too."""
    if depth > 6 or not isinstance(obj, (pikepdf.Dictionary, pikepdf.Stream, pikepdf.Array)):
        return
    pairs = list(enumerate(obj)) if isinstance(obj, pikepdf.Array) else list(obj.items())
    for key, value in pairs:
        if isinstance(value, pikepdf.Name):
            words = str(value)[1:].replace("#20", " ")
            if plan.spans(words.split("+", 1)[-1]):
                obj[key] = pikepdf.Name("/AAAAAA+Font" if key in ("/BaseFont", "/FontName") else "/Removed")
        elif not getattr(value, "is_indirect", False):
            clean_names(value, plan, depth + 1)


def finish(data, plan, crops):
    """Last pass: no document information, no named targets, no scripts, no attachments."""
    pdf = pikepdf.open(io.BytesIO(data))
    for key in ("/Info",):
        if key in pdf.trailer:
            del pdf.trailer[key]
    for key in ("/Metadata", "/Names", "/OpenAction", "/AA", "/AcroForm", "/PageLabels", "/URI", "/Lang", "/AF"):
        if key in pdf.Root:
            del pdf.Root[key]
    for page in pdf.pages:
        for key in ("/AA", "/AF", "/Annots"):
            if key in page.obj:
                del page.obj[key]
    for page, crop in zip(pdf.pages, crops):
        if crop:
            page.obj.CropBox = pikepdf.Array(crop)
    for obj in pdf.objects:
        clean_names(obj, plan)
        if isinstance(obj, pikepdf.Stream) and obj.get("/Filter") in (pikepdf.Name.DCTDecode, pikepdf.Array([pikepdf.Name.DCTDecode])):
            obj.write(bare_jpeg(obj.read_raw_bytes()), filter=pikepdf.Name.DCTDecode)
    out = io.BytesIO()
    pdf.save(out, deterministic_id=True, object_stream_mode=pikepdf.ObjectStreamMode.generate)
    return out.getvalue()
