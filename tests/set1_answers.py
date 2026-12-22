"""The answer list for sample set 1, written next to make_samples.py by hand."""
import json
import sys

DECK, BOOK, PDF = "Nordwall steering deck.pptx", "Nordwall spend.xlsx", "Nordwall final report.pdf"
ITEMS = [
    (DECK, "slide 1 title", "direct", "Procurement review for Nordwall"), (DECK, "slide 1 contact", "direct", "Contact: Katrin Vossberg"),
    (DECK, "logo", "picture", None), (DECK, "alt text", "direct", "Logo of Nordwall"), (DECK, "split run", "direct", "Nordwall buys worktops"),
    (DECK, "slide 2 revenue", "indirect", "48.37"), (DECK, "slide 2 supplier", "direct", "Supplier Tarnholz AG"), (DECK, "slide 2 supplier 2", "direct", "Brevik Beslag AS"),
    (DECK, "initials", "direct", "NWK is"), (DECK, "one of a kind fact", "indirect", "only kitchen maker"), (DECK, "town", "indirect", "Hintersee"),
    (DECK, "speaker notes", "direct", "said that Tarnholz"), (DECK, "speaker notes person", "direct", "Katrin Vossberg said"),
    (DECK, "speaker notes short name", "direct", "share with Brevik"), (DECK, "chart category", "direct", "Tarnholz\n"), (DECK, "chart series and workbook", "direct", "Nordwall spend 2025"),
    (DECK, "hidden slide person", "direct", "K. Vossberg"), (DECK, "hidden slide spelling", "direct", "Tarn-Holz"), (DECK, "link", "direct", "nordwall-dataroom"),
    (DECK, "author", "metadata", "Jonas Petermann"), (DECK, "title", "metadata", "Nordwall steering deck"), (DECK, "project name", "metadata", "Project Birch"),
    (BOOK, "sheet name", "direct", "Nordwall spend"), (BOOK, "cell", "direct", "Tarnholz AG"), (BOOK, "cell", "direct", "Brevik Beslag AS"), (BOOK, "cell", "direct", "Lumeno S.r.l."),
    (BOOK, "email", "direct", "k.vossberg@"), (BOOK, "phone", "direct", "+49 30 5550 1234"), (BOOK, "comment", "direct", "sent the wrong invoice"), (BOOK, "comment author", "metadata", "Jonas Petermann"),
    (BOOK, "page header", "direct", "Nordwall Küchen GmbH, confidential"), (BOOK, "table name", "direct", "Tarnholz_prices"), (BOOK, "formula text", "direct", "Nordwall is above plan"),
    (BOOK, "revenue cell", "indirect", 387.4), (BOOK, "headcount cell", "indirect", 1912), (BOOK, "chart title", "direct", "Nordwall suppliers"),
    (BOOK, "very hidden sheet", "direct", "Lumeno rebate"), (BOOK, "very hidden sheet spelling", "direct", "NORDWALL KUECHEN"), (BOOK, "defined name", "direct", "Nordwall_total"),
    (PDF, "title", "direct", "report for Nordwall Küchen GmbH"), (PDF, "logo", "picture", None), (PDF, "text", "direct", "Nordwall Küchen makes"), (PDF, "town", "indirect", "Hintersee"),
    (PDF, "revenue", "indirect", "387.4"), (PDF, "headcount", "indirect", "1,912"), (PDF, "supplier", "direct", "Tarnholz AG"), (PDF, "name over two lines", "direct", "Beslag AS"),
    (PDF, "supplier 3", "direct", "Lumeno S.r.l."), (PDF, "person", "direct", "Katrin Vossberg"), (PDF, "phone", "direct", "+49 30 5550 1234"), (PDF, "white text", "direct", "Internal: Nordwall"),
    (PDF, "turned text", "direct", "Source: Nordwall"), (PDF, "comment", "direct", "Check with Jonas"), (PDF, "link", "direct", "nordwall-dataroom"), (PDF, "price table", "direct", "offered by Tarnholz"),
    (PDF, "bookmark", "direct", "Report for Nordwall"), (PDF, "bookmark 2", "direct", "Offer from Tarnholz"), (PDF, "author", "metadata", "Jonas Petermann"),
    (PDF, "attachment", "direct", "Raw data Nordwall"), (PDF, "XMP data", "metadata", "Nordwall Kuechen"),
]
STAY = [(DECK, "Where the spend goes"), (DECK, "A new wall unit and better north side storage are not part of this project"), (DECK, "holds 62% of the volume"),
        (DECK, "Next steps"), (DECK, "Tender for worktops"), (BOOK, "below plan"), (BOOK, "Worktops"), (BOOK, "=SUM(C2:C4)".strip("=")), (BOOK, "29990000"),
        (PDF, "We suggest a second source for worktops, which saves about 6%."), (PDF, "41.20 per piece"), (PDF, "Market average 38.90 per piece"), (PDF, "makes fitted kitchens at its plant in")]


def answers():
    items = []
    for i, (file, place, kind, what) in enumerate(ITEMS, 1):
        item = {"id": f"A{i}", "file": file, "place": place, "type": kind, "strings": []}
        if isinstance(what, str):
            item["strings"] = [what.strip()]
        elif what is not None:
            item["cell_value"] = what
        items.append(item)
    return {"items": items, "must_stay": [{"file": f, "text": t} for f, t in STAY]}


if __name__ == "__main__":
    json.dump(answers(), sys.stdout, indent=1, ensure_ascii=False)
