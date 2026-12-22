# Test results

December 2026, Python 3.12 on macOS.

## What was tested

| | Set 1 | Set 2 |
|---|---|---|
| Files | 3 (deck, workbook, PDF) | 5 (deck, 2 workbooks, 2 PDFs) |
| Planted hints | 60 | 90, of which 8 marked as unfair |
| Harmless text that must stay | 13 | 30 |
| Written by | the same hand as the tool | separately, without seeing the tool |

Both sets are invented. The answer lists are in `tests/set1_answers.py` and `tests/set2_answers.json`. The script `tests/score.py` compares them with the cleaned files. It has its own reading code, so it does not repeat the tool's mistakes. If a hint stays anywhere in a file, every planted copy of it in that file counts as missed.

## Set 2, step by step

| Kind | Suggestions only | First completed plan | Third round | After fixes |
|---|---|---|---|---|
| Names and contact data | 41 of 59 | 59 of 59 | 59 of 59 | 59 of 59 |
| Indirect hints | 1 of 10 | 10 of 10 | 10 of 10 | 10 of 10 |
| File properties | 9 of 11 | 11 of 11 | 11 of 11 | 11 of 11 |
| Pictures | 2 of 2 | 2 of 2 | 2 of 2 | 2 of 2 |
| Unfair cases | 3 of 8 | 5 of 8 | 6 of 8 | 8 of 8 |
| **Total** | **56 of 90** | **87 of 90** | **88 of 90** | **90 of 90** |
| Harmless text kept | 29 of 30 | 30 of 30 | 30 of 30 | 30 of 30 |

The plan in columns two and three was written by an AI session that followed the skill and had not seen the answers. The last column uses that plan plus the two drawn names, after the tool was changed. With the current version, suggestions alone reach 59 of 90 and keep 30 of 30.

Missed in the first run:

- a supplier name drawn as a free shape on a slide
- the client name drawn as lines in a PDF
- a formula that builds the name from two pieces of text

In the third round, the two drawn names were still visible, but the tool's own check had passed that PDF. The tool now points at drawn shapes and can remove an area that a person marks.

## Mistakes the numbers did not show

Counting alone was not enough. These were found by looking at the files or by a separate review:

- One letter of a slanted watermark stayed behind. The count called it removed.
- The first score said 90 of 90 because the scorer could not see drawn names. It now counts drawn shapes.
- A rule for rounding numbers changed cell addresses in Excel and damaged the file, while the check said "Passed".
- Cleaned workbooks opened in Python but froze the macOS preview, because the file properties were completely empty.

Each one has its own test now. There are 71 tests, all passing.

## Do the files still open?

- All 8 cleaned files open with python-pptx, openpyxl or pypdf.
- I looked at the PDF pages as drawn by PyMuPDF.
- The macOS preview shows all 3 workbooks and the deck of set 1. It freezes on the deck of set 2, before and after cleaning.
- Not tested in PowerPoint or Excel.

## Run it again

```bash
.venv/bin/python -m pytest tests
```
