# ClientNameRemover

Old project files are useful, but nobody outside the project should be able to tell who the client was. This tool removes client, supplier and people names from PowerPoint, Excel and PDF files, and then checks its own work.

It is a set of Python scripts plus a skill for Claude. The scripts run on your computer and upload nothing.

![The first page of a sample report before and after](docs/before_after.png)

All companies, people and numbers in this repo are invented.

## How it works

1. **Find.** The script reads the files, including places people forget, and suggests names.
2. **Plan.** You, or Claude with you, complete the list: nicknames, initials, towns, exact revenue, one of a kind facts. You approve it.
3. **Clean.** The script writes new files. Nordwall becomes Client A everywhere, in every file of the project. The originals are never changed.
4. **Check.** A second script searches the new files for anything that is left.
5. **Release.** A person opens the files, reads the report and types their name. Until then the files stay where they are.

The places it covers:

- **PowerPoint:** slides, hidden slides, speaker notes, comments, charts and the workbook behind them, masters, picture descriptions, links, file properties, edit history.
- **Excel:** cells, hidden sheets, sheet names, formulas, comments, tables, defined names, headers, charts, pivot data, file properties.
- **PDF:** text (deleted, not covered), hidden and white text, switched off layers, form fields, comments, bookmarks, links, attachments, file properties, font names.

Pictures become grey boxes unless you say that a picture is fine. Exact figures can be rounded, also inside charts and cells. If a file holds something the tool cannot read, such as a macro or a video, it stops and writes nothing.

## Try it

You need Python 3.10 or newer.

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements-dev.txt
.venv/bin/python skill/client-name-remover/scripts/run.py find samples/set1/* --work work/test
```

Open `work/test/plan.json` and complete it, or use the finished plan for this sample:

```bash
cp tests/set1_plan.json work/test/plan.json
```

```bash
.venv/bin/python skill/client-name-remover/scripts/run.py clean samples/set1/* --plan work/test/plan.json --out cleaned/test
```

This also writes the reports next to the plan. The reports hold the real names, so keep them private.

To use it as a Claude skill, copy the folder `skill/client-name-remover` into `~/.claude/skills`. **The scripts are local, but whatever Claude reads goes to the AI model.** Only do this with files your company allows. The scripts also work without any AI.

## Test results

The honest test is set 2: five files with 90 planted hints. They were written separately, without knowledge of how this tool works.

| Set 2, German and English | Hints removed | Harmless text kept |
|---|---|---|
| Script suggestions only, nobody completes the plan | 56 of 90 | 29 of 30 |
| First run with the skill and a completed plan | 87 of 90 | 30 of 30 |
| Same run, after two more rounds of corrections | 88 of 90 | 30 of 30 |
| After I fixed what this test showed | 90 of 90 | 30 of 30 |

The last line is not a promise. I had seen the answers by then. **Expect new files to look more like the second line.** The first line shows why the plan matters: the script alone misses about four in ten.

The three misses were two names drawn as lines and one name put together inside a formula. My own easier sample, set 1, reaches 60 of 60. There are 71 automatic tests, and more detail is in [docs/test_results.md](docs/test_results.md).

## Limits

- **It does not make a file anonymous.** Someone who knows the market may still recognise a client from the story, the numbers or the date.
- It removes what is in the plan. A name nobody listed stays, and the check will not know about it. "Passed" only means that nothing from the plan was found.
- It cannot read pictures, scans or drawn logos. It greys out pictures and points at drawn shapes, and a person has to look.
- Names of up to four letters are only found as whole words.
- Rounded figures can still be worked out if the parts of the sum stay in the file.
- PDF layout can suffer: gaps, small labels, and accessibility tags are lost.
- Comments, links, embedded fonts and custom file data are always removed, even harmless ones.
- Word files, old formats (ppt, xls), macros and password protected files are not supported.
- The cleaned files open in the Python libraries, and most were checked in the macOS preview. I have not tested them in PowerPoint or Excel yet, or with real project files.
- PDF work uses PyMuPDF, which has an AGPL or commercial licence. A company should check that before using it.

Why I built this version and not another one: [docs/decision.md](docs/decision.md).
