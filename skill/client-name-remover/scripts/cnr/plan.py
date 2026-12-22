"""The plan: what a person approved for removal, and how to find it in text."""
import json
import re
import unicodedata
from urllib.parse import unquote
from dataclasses import dataclass

LETTER = r"[^\W\d_]"
# Invisible characters, or a hyphen at a line end, may sit inside a word.
GLUE = r"(?:[\u00ad\u200b-\u200d\u2060\ufeff]|-\n)*"
GAP = r"[\s\u00a0\u00ad\u200b-\u200d\u2060\ufeff_.\-\u2010-\u2015]*"
FOLD = {
    "ä": "(?:ä|a\u0308|ae|a)", "ö": "(?:ö|o\u0308|oe|o)", "ü": "(?:ü|u\u0308|ue|u)",
    "ß": "(?:ß|ss)", "é": "(?:é|e\u0301|e)", "è": "(?:è|e\u0300|e)", "á": "(?:á|a\u0301|a)",
    "ó": "(?:ó|o\u0301|o)", "ç": "(?:ç|c\u0327|c)", "ñ": "(?:ñ|n\u0303|n)", "å": "(?:å|a\u030a|a)",
    "ø": "(?:ø|o)", "'": "['\u2019]", "\u2019": "['\u2019]",
}
TLD = "de|com|eu|net|org|io|at|ch|fr|it|nl|be|es|pl|dk|se|no|fi|uk|cz|biz|info|test|example|invalid"
EMAIL = r"[\w.+\-]+@[\w\-]+(?:\.[\w\-]+)+"
URL = (r"(?:https?://|www\.)[^\s<>\"')\]]+"
       r"|(?<![\w@.])[\w\-]+(?:\.[\w\-]+)*\.(?:" + TLD + r")(?![\w])(?:/[^\s<>\"')\]]*)?")
PHONE = (r"(?<![\w.,+])(?:\+|00)[1-9]\d{0,2}[ \u00a0()/.\-]*\d(?:[ \u00a0()/.\-]{0,3}\d){5,12}(?!\d)"
         r"|(?<![\w.,\-/])\(?0[1-9]\d{1,4}\)?[ /\-]{1,3}\d(?:[ \-]?\d){4,9}(?![\d.,]*\d)")
IBAN = r"\b[A-Z]{2}\d{2}(?: ?[A-Z0-9]{4}){3,7}(?: ?[A-Z0-9]{1,3})?\b"
VAT = r"\b(?:DE ?\d{9}|ATU ?\d{8}|FR ?[A-Z0-9]{2} ?\d{9}|NL ?\d{9}B\d{2}|IT ?\d{11}|PL ?\d{10}|BE ?0\d{9})\b"
REGISTER = r"\bHR[AB] ?\d{2,6}\b"
PATTERNS = {"email": (EMAIL, "[email]"), "phone": (PHONE, "[phone]"), "iban": (IBAN, "[bank account]"),
            "vat": (VAT, "[company ID]"), "register": (REGISTER, "[company ID]")}


class PlanError(ValueError):
    pass


def flexible(form):
    """Regex for one spelling: tolerant of spacing, umlaut spelling and hidden characters."""
    form = unicodedata.normalize("NFC", form.strip())
    out = []
    for word in re.split(r"[\s\-_.]+", form):
        if not word:
            continue
        chars = []
        for ch in word:
            low = ch.lower()
            base = unicodedata.normalize("NFD", low)
            if ch == "&":
                chars.append(r"\s*(?:&{1,2}|and|und|\+)\s*")
            elif low in FOLD:
                chars.append(FOLD[low])
            elif len(base) > 1:     # any other accent: whole, taken apart, or left out
                chars.append(f"(?:{re.escape(ch)}|{re.escape(ch.upper())}|[{base[0]}{base[0].upper()}][\u0300-\u036f]*)")
            else:
                chars.append(re.escape(ch))
        joined = GLUE.join(chars)
        for pair, sign in (("fi", "\ufb01"), ("fl", "\ufb02"), ("ff", "\ufb00")):
            for a in (pair, pair.capitalize()):
                joined = joined.replace(a[0] + GLUE + a[1], f"(?:{a[0]}{GLUE}{a[1]}|{sign})")
        if len(word) >= 4 and word.isalpha():      # letters set apart: V E L M O
            joined = f"(?:{joined}|" + r"[ \u00a0]{1,2}".join(chars) + ")"
        out.append(joined)
    return GAP.join(out) + (r"\.?" if form.endswith(".") else "")


def letters(text):
    return sum(c.isalnum() for c in text)


@dataclass
class Span:
    start: int
    end: int
    new: str
    rule: str


class Plan:
    def __init__(self, data):
        self.data = data
        self.keep_pictures = set(data.get("keep_pictures", []))
        self.notes = data.get("speaker_notes", "clean")
        self.drawings = data.get("remove_drawings", [])
        for r in self.drawings:
            if "file" not in r or not (("page" in r and len(r.get("box", [])) == 4) or ("slide" in r and "shape" in r)):
                raise PlanError(f"remove_drawings needs file, page and box, or file, slide and shape. Got {r}")
        if self.notes not in ("clean", "remove"):
            raise PlanError('speaker_notes must be "clean" or "remove"')
        self.rules = []   # (priority, compiled regex, replacement or function, rule name)
        self.exact = set()   # names that are also ordinary words, such as Prompt
        self.forms = []   # (form, placeholder), used by the checker
        self.numbers = []
        self._build()
        if not self.forms:
            raise PlanError("The plan has no names in it")

    @classmethod
    def load(cls, path):
        try:
            with open(path, encoding="utf-8") as fh:
                return cls(json.load(fh))
        except json.JSONDecodeError as err:
            raise PlanError(f"The plan is not valid JSON: {err}") from err

    def _build(self):
        placeholder_of = {}
        for item in self.data.get("names", []):
            label = item["placeholder"].strip()
            exact = [f.strip() for f in item.get("exact_case", [])]
            self.exact.update(exact)
            for form in item.get("forms", []) + exact:
                form = form.strip()
                if letters(form) < 2:
                    raise PlanError(f'"{form}" is too short to search for safely')
                key = form.casefold()
                if placeholder_of.setdefault(key, label) != label:
                    raise PlanError(f'"{form}" is listed under both {placeholder_of[key]} and {label}')
                self.forms.append((form, label))
        for form, label in self.forms:
            if any(re.search(flexible(f), label, re.I) for f, _ in self.forms if letters(f) >= 4 and f not in self.exact):
                raise PlanError(f'The placeholder "{label}" itself contains a name from the plan')
        for form, label in self.forms:
            core = flexible(form)
            tail = r"(?P<gen>(?:['\u2019]s|s)(?!" + LETTER + "))?"
            if form in self.exact:
                rx = re.compile(f"(?<!{LETTER})(?:{flexible(form)}|{flexible(form.upper())}){tail}(?!{LETTER})")
            elif letters(form) >= 6:
                # Long names are also removed inside longer words, such as German compounds.
                rx = re.compile(core + tail, re.I)
            elif letters(form) == 5:
                rx = re.compile(f"(?<!{LETTER}){core}{tail}", re.I)
            elif letters(form) == 4 and not form.isupper():
                rx = re.compile(f"(?<!{LETTER}){core}{tail}(?!{LETTER})", re.I)
            else:
                # Short names must match the case, otherwise NOW would remove the word now.
                rx = re.compile(f"(?<!{LETTER})(?:{core}|{flexible(form.upper())}){tail}(?!{LETTER})")
            self.rules.append((2, rx, label, "name"))
        for item in self.data.get("hints", []):
            if letters(item["find"]) < 3:
                raise PlanError(f'The hint "{item["find"]}" is too short to search for safely')
            rx = re.compile(f"(?<![^\\W_]){flexible(item['find'])}(?![^\\W_])", re.I)
            self.rules.append((1, rx, item["replace"], "hint"))
        for item in self.data.get("numbers", []):
            self._number(item)
        for key in self.data.get("patterns", list(PATTERNS)):
            if key not in PATTERNS:
                raise PlanError(f"Unknown pattern: {key}")
            rx, label = PATTERNS[key]
            self.rules.append((0, re.compile(rx), label, key))
        self.url = re.compile(URL, re.I)

    def _number(self, item):
        raw = str(item["value"]).replace(",", "")
        try:
            value, new = float(raw), float(str(item["replace"]).replace(",", ""))
        except ValueError as err:
            raise PlanError(f"Numbers need plain values such as 412.7, got {item}") from err
        whole, _, dec = raw.lstrip("-").partition(".")
        if len((whole + dec).strip("0")) < 2 or len((whole + dec).lstrip("0")) < 3:
            raise PlanError(f"{raw} is too common a number to replace everywhere. Use a hint with words around it.")
        self.numbers.append((value, new, len(dec)))
        for step in range(3):   # the same figure in units, thousands or millions
            factor = 1000 ** step
            shown = raw if step == 0 else f"{abs(value) * factor:.6f}".rstrip("0").rstrip(".")
            whole, _, dec = shown.lstrip("-").partition(".")
            groups = f"{int(whole):,}".split(",")
            rx = r"[.,\s\u00a0\u202f'\u2019]?".join(groups)
            # Three digits after a separator are thousands, not decimals: 387,400 is not 387.4.
            guard = r"(?!\d{3}(?!\d))" if len(dec) < 3 else ""
            rx += (r"[.,]" + guard + dec + "0*") if dec else r"(?:[.,]0{1,2}(?!\d))?"
            rx = r"(?<![\d])(?<!\d[.,])" + rx + r"(?!\d)(?![.,]\d)"
            text = item.get("text") if step == 0 else None
            self.rules.append((3, re.compile(rx), text or f"{new * factor:,.10g}", "number"))

    def spans(self, text):
        """Every replacement in this text, without overlaps. The longest match of the most specific rule wins."""
        if not text or not any(c.isalnum() for c in text):
            return []
        found = []
        # Some PDF fonts store a normal hyphen as a soft hyphen. Same length, so positions still fit.
        plain = text.translate({0xAD: "-", 0x2010: "-", 0x2011: "-", 0xA0: " "})
        for prio, rx, new, rule in self.rules:
            for m in rx.finditer(plain if rule in PATTERNS else text):
                if m.end() == m.start():
                    continue
                label = new
                if rule == "name":
                    if (m.groupdict().get("gen") or "")[:1] in ("'", "\u2019"):
                        label += "'s"
                    # "supplier Nordwall" should not turn into "supplier Supplier 1"
                    kind, _, number = label.partition(" ")
                    if number and re.search(rf"(?<!\w){re.escape(kind)} $", text[:m.start()], re.I):
                        label = number
                    if text[m.end():m.end() + 1].isalpha():
                        label += "-"
                    if text[max(0, m.start() - 1):m.start()].isalpha():
                        label = "-" + label
                found.append((prio, Span(m.start(), m.end(), label, rule)))
        # A web address goes as a whole when any name is part of it.
        for m in self.url.finditer(plain):
            low = squeeze(unquote(m.group()))
            if any(squeeze(f) in low for f, _ in self.forms if letters(f) >= 3 and f not in self.exact):
                found.append((0, Span(m.start(), m.end(), "[link]", "link")))
        found.sort(key=lambda x: (x[0], -(x[1].end - x[1].start), x[1].start))
        chosen = []
        for _, s in found:
            if all(s.end <= c.start or s.start >= c.end for c in chosen):
                chosen.append(s)
        return sorted(chosen, key=lambda s: s.start)

    def replace(self, text):
        spans = self.spans(text)
        for s in reversed(spans):
            text = text[:s.start] + s.new + text[s.end:]
        return text, spans

    def number(self, raw):
        """Replacement for a stored numeric value, or None."""
        try:
            value = float(raw)
        except (TypeError, ValueError):
            return None
        for old, new, dec in self.numbers:
            for step in range(3):
                factor = 1000 ** step
                shown = abs(value) / factor
                if round(shown, dec) == round(abs(old), dec) and abs(shown - abs(old)) <= 0.5001 * 10 ** -dec:
                    # Whole-number figures must match exactly when stored as whole numbers
                    return repr((new if value >= 0 else -new) * factor).removesuffix(".0")
        return None


def squeeze(text):
    """Letters and digits only, lower case, accents folded. Finds names split by formatting."""
    text = text.replace("ß", "ss").replace("&amp;", "&")
    for a, b in (("ä", "ae"), ("ö", "oe"), ("ü", "ue"), ("Ä", "ae"), ("Ö", "oe"), ("Ü", "ue")):
        text = text.replace(a, b)
    text = unicodedata.normalize("NFKD", text)
    return "".join(c for c in text.casefold() if c.isalnum())
