# Why this version

Decision note, December 2026.

## The need

Consulting teams want to reuse old project material. Before a deck, workbook or report goes into a shared library, nobody should be able to tell who the client or the suppliers were. Today this is mostly careful manual work, and the names sit in places people do not look.

## Versions I looked at

1. **Fully automatic.** AI reads the file and removes what it finds. Fast to demo, but one missed name is a breach and nobody can say what was checked. Rejected.
2. **Scanner only.** Lists risky places, changes nothing. Safe, but leaves the slow work to people. Too small on its own, so it became the first step here.
3. **Approved list, local removal, separate check.** A script and Claude suggest, a person approves the list, scripts remove, a second script tries to find what is left, a person releases. **Chosen.**
4. **Rebuild the deck.** Write a new, neutral deck from the old one. Best protection, but it is new writing and not cleaning, and charts and layout get lost. Rejected for now.
5. **Web app.** Easier for non technical users, but asks people to put confidential files into a website. Rejected.

## What exists already

- [Knovari](https://alternativeto.net/software/knovari/about/) is a paid online service that redacts consulting decks. So the problem is real, and the idea is not new. I only read a listing of it and did not test it.
- [Presidio](https://microsoft.github.io/presidio/) finds personal data in text. Its own [FAQ](https://github.com/microsoft/presidio/blob/main/docs/faq.md) says it can not promise to find everything.
- [Document Inspector](https://support.microsoft.com/en-us/office/remove-hidden-data-and-personal-information-by-inspecting-documents-presentations-or-workbooks-356b7b5d-77af-44fe-a07f-9aa4d085966f) in Office removes comments, file properties, notes and hidden sheets. It does not know the client's name, so it leaves the name in slides, cells and charts.

A short search did not turn up a free, local tool that covers all three file types and then proves the result. That does not mean there is none.

## What could make this idea weak

- **Names are the easy part.** A clean deck can still give the client away through one fact. So the plan has its own section for such facts, and the check report lists what is left for a person to judge. This is not solved, only made visible.
- **AI reads confidential text.** The scripts are local, but a Claude skill sends what it reads to the AI model. The skill asks first, and the scripts work without AI.
- **Trust.** A green tick invites people to stop reading. So unknown content stops the file, pictures are grey unless someone keeps them, and the release step needs a person.

## Defaults I set

- Pictures are replaced unless listed. A lost picture is annoying, a leaked logo is worse.
- Comments, file properties, attachments, links and custom data are always removed.
- Speaker notes are cleaned, not deleted. The team guideline can change that.
- Macros, videos and unknown embedded objects stop the file.
- PyMuPDF does the PDF removal because it deletes the letters from the page. Its licence is AGPL or commercial. A company would have to look at that before using it.
