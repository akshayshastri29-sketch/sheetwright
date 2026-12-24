# Sheetwright

**Anything written. One tidy sheet.**

Sheetwright is a local-first Windows app for professors and anyone else who lives in spreadsheets. Drop in a file, snap a photo, or just speak — and get back a tidy Excel workbook in the layout you already use, faster than typing it by hand.

> **Status:** early design and roadmap stage. The application has not been built yet; this repository currently holds the roadmap and a small sample workbook.

## What it will do

- **Accept any written input:** Excel, CSV, Word, PowerPoint, PDF, photos and scans, email, saved web pages, and live or recorded speech.
- **Fit it to the layout you already use:** for example, a gradebook with one row per student and one column per exam. Every student gets a stable hidden ID, so a new exam links to the right students without moving old marks.
- **Show before saving:** a plain-English summary ("Adds 12 students, adds Exam 2, changes 2 marks") plus a highlighted preview of the spreadsheet.
- **Save safely:** one click on **Looks good** saves immediately and keeps an automatic checkpoint, so the previous version can be restored with one click.
- **Stay local:** runs on the user's machine, offline by default, with no account and no telemetry.

## How it will work

1. Readers turn each input into structured rows and columns, keeping track of where every value came from (page, cell, or spoken phrase).
2. Proposed changes are applied to a working copy — the original file is never edited while work is being prepared.
3. The user reviews the summary and preview, fixes anything unclear, and approves.
4. The workbook is saved instantly, the old version becomes a checkpoint, and **Undo** is always one click away.

## What is in this repository today

- [`roadmap.md`](roadmap.md) — the product plan in nine parts: the promise, the professor's experience, the speed target, the layout model, inputs, safe saving, app components, build order, and success measures.
- `Sheetwright.xlsx` — a tiny synthetic gradebook used as a sample file. All names are fictional.

## Inputs we plan to support

| Input | Planned reader |
|---|---|
| Live or recorded speech | Local speech-to-text (Whisper or Parakeet) |
| PDF, Word, PowerPoint | Local document reader that keeps tables and page numbers |
| Excel, CSV | Existing sheets, rows, and formulas |
| Photos and scans | Local photo-to-text; handwriting is flagged for a quick look |
| Email | Message plus attachments |
| Saved web pages | Table extraction |

## Privacy

Student marks and other records are sensitive. Sheetwright is designed to work offline with nothing leaving the laptop by default. Everything in this repository is synthetic — **never commit real student or personal data**, real workbooks, or local app data.

## Roadmap and status

See [`roadmap.md`](roadmap.md). Build order starts with the core loop (file drop, one learned gradebook layout, preview, instant save with checkpoints and undo), then live voice, then the remaining input types.

## Development

The app has not been scaffolded yet. Once code lands, this section will describe how to set up a development environment, run tests, and build the installer.

Team workflow, commit rules, and release process are in [`GITHUB_PRACTICES.md`](GITHUB_PRACTICES.md); the detailed staged CI/CD approach is in [`CI_CD_PLAN.md`](CI_CD_PLAN.md).
