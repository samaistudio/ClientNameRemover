"""Suggest what may identify a client or supplier. A person decides."""
import re
from collections import Counter, defaultdict

from .plan import EMAIL, IBAN, PHONE, REGISTER, VAT

WORD = r"[A-ZÄÖÜÉ][\w&'\u2019\-]*"
FORMS = (r"GmbH & Co\.? KGaA|GmbH & Co\.? KG|AG & Co\.? KGaA|GmbH|gGmbH|AG|SE|KGaA|KG|OHG|eG|e\.K\.|Ltd\.?|Limited|LLC|LLP|PLC|plc"
         r"|Inc\.?|Corp\.?|S\.?p\.?A\.?|S\.?r\.?l\.?|B\.?V\.?|N\.?V\.?|S\.A\.S?\.?|SAS|SA|A/S|ApS|AB|Oy|AS|Sp\. z o\.o\.|s\.r\.o\.|S\.L\.|Kft\.?")
COMPANY = re.compile(rf"(?<!\w)((?:{WORD}(?: (?:&|und|and|de|di|van|von) | )){{1,4}}?)({FORMS})(?!\w)")
SUPPLIER = re.compile(r"suppl|vendor|lieferant|zuliefer|carrier|incumbent|bidder|bieter|quote|angebot|contractor", re.I)
CLIENT = re.compile(r"client|customer|kunde|mandant|auftraggeber|our project|steering|prepared for", re.I)
PERSON = re.compile(r"\b(?:Mr|Ms|Mrs|Dr|Prof|Herrn?|Frau)\.? (?:Dr\. |Prof\. )?([A-ZÄÖÜ][\w\-]+(?: [A-ZÄÖÜ][\w\-]+)?)"
                    r"|\b([A-ZÄÖÜ][a-zäöüß\-]+ [A-ZÄÖÜ][a-zäöüß\-]+)(?=\s*(?:,|\()\s*(?:CEO|CFO|COO|CPO|CIO|Head|Director|VP|Leit|Gesch|Eink|Procurement|Plant))")
LABELLED = re.compile(r"\b(?:contact|interview(?:ed)?(?: with)?|author|prepared by|owner|ansprechpartner(?:in)?|sponsor)\s*:?\s+([A-ZÄÖÜ][a-zäöüß\-]+ [A-ZÄÖÜ][a-zäöüß\-]+)", re.I)
FIGURE = re.compile(r"(?:(?<![A-Z$])(?:EUR|USD|GBP|CHF|€|\$|£) ?\d[\d.,]*(?: ?(?:million|billion|mn|bn|m|k|Mio\.?|Mrd\.?|Tsd\.?))?"
                    r"|\d[\d.,]*\d ?(?:million|billion|mn|bn|Mio\.?|Mrd\.?|EUR|USD|€|employees|FTE|Mitarbeit\w*|sites|plants|stores|Standorte|Filialen|tonnes|pallets))")
PLACE = re.compile(r"\b(?:headquarter(?:s|ed)?(?: in)?|based in|located in|plant in|plant|site in|factory in|warehouse in|Werk|Standort|Sitz in|near|bei)\s+([A-ZÄÖÜ][\w\-]+(?: [A-ZÄÖÜ][\w\-]+)?)")
CAPITAL = re.compile(r"(?<![\w.])([A-ZÄÖÜ][a-zäöüß]{3,}|[A-Z]{3,6})(?![\w])")
COMMON = set("""the this that with from when what where which will would should project projekt summary overview total page slide sheet table chart
figure source note notes year month january february march april may june july august september october november december januar februar märz juni juli
oktober dezember monday tuesday wednesday thursday friday europe germany german deutschland client customer supplier suppliers vendor market strategy
savings cost costs price prices volume revenue spend category result results next steps current target baseline analysis option options phase team
company group logistics logistik services service office theme calibri arial inter title content placeholder click edit master text style second third
fourth fifth level layout blank section header comparison picture caption vertical number date footer series categories microsoft excel powerpoint
default normal hyperlink accent light dark sheet1 worksheet annual average contract contracts region north south east west eur usd kpi roi rfp rfq sla
leiter leiterin geschäftsführer geschäftsführerin manager director head fte tco ceo cfo coo cpo cio einkauf umsatz kosten lieferant lieferanten kunde ergebnis quelle seite""".split())
GENERIC_FIRST = set("""the our new north south east west deutsche german european euro global united international group first general nord süd ost
die der das for and our with""".split())


def short_names(company):
    """Likely short versions of a company name: leading words and initials."""
    words = re.split(r"[ \-]+", company)
    words = [w for w in words if w]
    out = []
    if len(words) > 1 and len(words[0]) >= 4 and words[0].lower() not in GENERIC_FIRST:
        out.append(words[0])
    initials = "".join(w[0] for w in words if w[0].isupper())
    return out, initials if len(initials) >= 2 else ""


def suggest(texts, rules):
    # A line end inside a name should not cut it in two.
    texts = [(p, re.sub(r"(?<=[\w,&])\n(?=\w)", " ", t) if ", page " in p or p.startswith("page ") else t) for p, t in texts]
    whole = "\n".join(t for _, t in texts)
    places, companies, people = defaultdict(list), Counter(), Counter()
    for place, text in texts:
        for m in COMPANY.finditer(text):
            base = m.group(1).strip()
            words = base.split()
            while words and words[0].lower() in COMMON | GENERIC_FIRST and len(words) > 1:
                words.pop(0)
            # "Report Nordwall GmbH": drop a first word when the rest often stands without it.
            while len(words) > 1:
                rest = len(re.findall(rf"(?<!\w){re.escape(words[1])}(?!\w)", whole))
                if rest > 2 * len(re.findall(rf"(?<!\w){re.escape(words[0])}(?!\w)", whole)):
                    words.pop(0)
                else:
                    break
            base = " ".join(words)
            if len(base) < 3 or base.lower() in COMMON:
                continue
            companies[(base, m.group(2))] += 1
            places[base].append((place, text[max(0, m.start() - 70):m.end() + 50]))
        for rx in (PERSON, LABELLED):
            for m in rx.finditer(text):
                who = next(g for g in m.groups() if g)
                if not any(w.lower() in COMMON for w in who.split()):
                    people[who] += 1
        if re.search(r"(creator|lastModifiedBy|author|Manager)$", place) and re.match(r"^[A-Z][\w\-]+ [A-Z][\w\-]+$", text.strip()):
            people[text.strip()] += 1
    names, by_base = [], {}
    for (base, legal), _ in companies.most_common():
        entry = by_base.get(base.lower())
        if entry is None:
            around = " ".join(c for _, c in places[base])
            votes = len(SUPPLIER.findall(around)) - len(CLIENT.findall(around))
            entry = {"kind": "supplier" if votes > 0 else "client" if votes < 0 else "company", "forms": [f"{base} {legal}", base]}
            leading, initials = short_names(base)
            entry["forms"] += [w for w in leading if w not in entry["forms"]]
            for tag in set() if re.fullmatch(FORMS, initials) else {initials, initials + "G" if legal.startswith("G") else initials}:
                if tag and re.search(rf"(?<![A-Za-z]){re.escape(tag)}(?![A-Za-z])", whole):
                    entry["forms"].append(tag)
            by_base[base.lower()] = entry
            names.append(entry)
        elif f"{base} {legal}" not in entry["forms"]:
            entry["forms"].insert(0, f"{base} {legal}")
    names = [e for e in merge(names) if not any(f.casefold() in rules.kept for f in e["forms"])]
    count = Counter()
    for entry in names:
        count[entry["kind"]] += 1
        entry["placeholder"] = placeholder(entry["kind"], count[entry["kind"]], rules.labels)
    for i, person in enumerate(people, 1):
        names.append({"kind": "person", "placeholder": f"{rules.labels['person']} {i}", "forms": [person, person.split()[-1]]})
    names = dedupe(names)
    for e in names:      # a short name that also appears as an ordinary word, such as prompt or margin
        words = [f for f in e["forms"] if " " not in f and len(f) > 3 and re.search(rf"(?<!\w){re.escape(f.lower())}(?!\w)", whole)]
        if words:
            e["forms"] = [f for f in e["forms"] if f not in words]
            e["exact_case"] = words
    return {
        "names": names,
        "look_at": {
            "figures": tally(FIGURE, texts, exact=True),
            "telling_statements": telling(texts, rules),
            "places": tally(PLACE, texts),
            "repeated_words": repeated(texts, names),
            "contact_data": sorted({m.group() for rx in (EMAIL, PHONE, IBAN, VAT, REGISTER) for m in re.finditer(rx, whole)}),
        },
    }


def merge(names):
    """Two spellings that share the same first form are one company."""
    out = []
    for e in names:
        twin = next((o for o in out if set(map(str.lower, o["forms"])) & set(map(str.lower, e["forms"]))), None)
        if twin:
            twin["forms"] += [f for f in e["forms"] if f not in twin["forms"]]
        else:
            out.append(e)
    return out


def placeholder(kind, n, labels):
    label = labels.get(kind, labels["company"])
    return f"{label} {chr(64 + n)}" if kind == "client" and n <= 26 else f"{label} {n}"


def dedupe(names):
    taken = set()
    for e in names:
        e["forms"] = [f for f in dict.fromkeys(e["forms"]) if f.casefold() not in taken]
        taken |= {f.casefold() for f in e["forms"]}
    return [{k: e[k] for k in ("placeholder", "kind", "forms")} for e in names if e["forms"]]


def telling(texts, rules):
    rx, hits = rules.words("telling_words"), {}
    for place, text in texts:
        for line in re.split(r"\n|(?<=[a-zäöüß])\. ", text):
            if rx.search(line) and " " in line.strip() and line.strip() != "Title Only":
                hits.setdefault(" ".join(line.split()), place)
    return [{"text": k, "place": v} for k, v in hits.items()]


def tally(rx, texts, exact=False):
    hits = {}
    for place, text in texts:
        for m in rx.finditer(text):
            value = " ".join((m.group(1) if rx.groups else m.group()).split())
            if exact and len(re.sub(r"\D", "", value).strip("0")) < 3:
                continue
            hits.setdefault(value, place)
    return [{"text": k, "place": v} for k, v in hits.items()]


def repeated(texts, names):
    known = " ".join(f.lower() for e in names for f in e["forms"])
    count, where = Counter(), {}
    for place, text in texts:
        for m in CAPITAL.finditer(text):
            w = m.group(1)
            if w.lower() not in COMMON and w.lower() not in known:
                count[w] += 1
                where.setdefault(w, place)
    return [{"text": w, "times": n, "place": where[w]} for w, n in count.most_common(60) if n >= 2]
