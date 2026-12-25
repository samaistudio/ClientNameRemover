# ClientNameRemover

Consulting teams reuse old project files. Before that, nobody should be able to tell who the client was, or which suppliers were in the project. This tool removes client, supplier and people names from PowerPoint, Excel and PDF files. It then checks its own work and lists what a person still has to look at.

It is a set of Python scripts plus a skill for Claude. The scripts run on your computer and upload nothing.

![The first page of a framework agreement before and after](docs/before_after.png)

All companies, people and numbers in this repo are invented. The picture also shows two weak points: a long supplier name does not fit where a short one stood, and a shorter sentence leaves a gap.

## How it works

1. **Rules.** The team writes its rules once in [guideline.toml](skill/client-name-remover/guideline.toml), a short text file.
2. **Find.** The script reads the files, including places people forget, and suggests names.
3. **Plan.** You, or Claude with you, complete the list: nicknames, brands, towns, contract numbers, exact revenue, one of a kind facts. You approve it.
4. **Clean.** The script writes new files. The client becomes Client A and each supplier keeps one label, such as Supplier 3, in every file of the project. A bid comparison still makes sense. The originals are never changed.
5. **Check.** A second script searches the new files for anything that is left, compares them with the originals and writes a report.
6. **Release.** A person opens the files, reads the report and types their name. Until then the files stay where they are.

## The guideline

You can change it in any text editor. It sets:

- the labels, for example Supplier or Bidder
- which contact data always goes
- what happens to speaker notes, hidden slides and hidden sheets
- words that must stay, such as ISO 9001
- texts that are replaced in every project
- words that make the report ask a question, such as "largest" or "revenue"
- the checklist for the person who releases the files

## The check report

For each file it shows what was removed, if slides, sheets, cells or formulas are missing, and what a person must look at. Here is [the report of the demo](demo/check_report.md). A real report can hold real names, so it belongs in a private folder.

## The demo

The folder [demo](demo) holds four files of a packaging tender: a negotiation deck, a bid comparison, a framework agreement and a savings report. `before` has the originals, `after` the cleaned files, and `plan.json` is the list that was used.

You need Python 3.11 or newer.

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements-dev.txt
.venv/bin/python skill/client-name-remover/scripts/run.py find demo/before/* --work work/demo
```

Open `work/demo/plan.json` and complete it, or use the finished plan:

```bash
cp demo/plan.json work/demo/plan.json
```

```bash
.venv/bin/python skill/client-name-remover/scripts/run.py clean demo/before/* --plan work/demo/plan.json --out cleaned/demo
```

The report is then in `work/demo/check_report.md`.

To use it as a Claude skill, copy the folder `skill/client-name-remover` into `~/.claude/skills`. **The scripts are local, but whatever Claude reads goes to the AI model.** Only do this with files your company allows. The scripts also work without any AI.

## Test results

I hid hints in invented files and counted how many were gone after cleaning. The files of both sets were written separately, without knowledge of how the tool works. The plans were completed with the skill, without seeing the answers.

| | Mixed project files | Procurement demo |
|---|---|---|
| Files | 5 | 4 |
| Script alone, nobody completes the plan | 56 of 90 | 47 of 80 |
| **First try with the skill and a completed plan** | **87 of 90** | **80 of 80** |
| Harmless text kept in that first try | 30 of 30 | 24 of 25 |

- **The three misses:** two names drawn as lines, and one name put together inside a formula. I fixed these cases afterwards, and the set now reaches 90 of 90. That number proves little, because I knew the answers by then.
- **The 80 of 80 is not a promise.** The demo has no drawn names, and it was cleaned with a version that had already learned from the first set.
- **The lost text** was a harmless note in an Excel comment. Comments are always removed, and the report says how many.
- **The script alone misses about four in ten.** It finds company names with GmbH or Ltd, but not a brand, a town or "the oldest corrugator in northern Germany". That is why the plan and the person matter.

There are 91 automatic tests. More detail is in [docs/test_results.md](docs/test_results.md).

## What it covers

- **PowerPoint:** slides, hidden slides, speaker notes, comments, charts and the workbook behind them, masters, picture descriptions, links, file properties, edit history.
- **Excel:** cells, hidden sheets, sheet names, formulas, comments, tables, defined names, headers, charts, pivot data, file properties.
- **PDF:** text (deleted, not covered), hidden and white text, switched off layers, form fields, comments, bookmarks, links, attachments, file properties, font names.

Pictures become grey boxes unless you say that a picture is fine. Exact figures can be rounded, also inside charts and cells. If a file holds something the tool cannot read, such as a macro or a video, it stops and writes nothing.

## Limits

- **It does not make a file anonymous.** Someone who knows the market may still recognise a client or supplier from the story, the prices or the date.
- It removes what is in the plan. A name nobody listed stays, and the check may not notice it. "Passed" only means that nothing from the plan was found.
- It cannot read pictures, scans or drawn logos. It greys out pictures and points at drawn shapes, and a person has to look.
- Names of up to four letters are only found as whole words. A supplier whose name is also a normal word, such as Margin, needs a special entry in the plan.
- Rounded figures can still be worked out if the parts of the sum stay in the file.
- PDF layout can suffer: gaps, small labels, and accessibility tags are lost.
- Comments, links, embedded fonts and custom file data are always removed, even harmless ones.
- Word files, old formats (ppt, xls), macros and password protected files are not supported.
- The cleaned files open in the Python libraries, and most were checked in the macOS preview. I have not tested them in PowerPoint or Excel yet, or with real project files.
- PDF work uses PyMuPDF, which has an AGPL or commercial licence. A company should check that before using it.

Why I built this version and not another one: [docs/decision.md](docs/decision.md).

## Licence

The code in this repo is under the [MIT licence](LICENSE). It uses PyMuPDF for PDF files, which is a separate package under AGPL or a commercial licence. Whoever passes on or hosts the tool together with PyMuPDF has to follow that licence too. Project by Sam Zeidi.
