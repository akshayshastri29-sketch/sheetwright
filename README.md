# Sheetwright

**Anything written. One tidy sheet.**

Sheetwright is a local-first Windows app for professors and anyone else who lives in spreadsheets. Drop in a file, snap a photo, or just speak — and get back a tidy Excel workbook in the layout you already use, faster than typing it by hand.

> **Status:** early prototype. The core loop works through a command-line interface and a local Tkinter desktop shell, including marks from CSV, Excel, Word, and text PDF files, updating an existing exam, editing marks in a preview, updating a class roster, offline voice entry for marks on Windows, and a per-user Windows installer built locally or as a CI artifact; photo/scan readers, code signing, and public releases are not built yet.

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
- `src/sheetwright/` — the core-loop prototype and its `sheetwright` command-line interface.
- `packaging/windows/` — PyInstaller and Inno Setup files, build script, and packaged-app smoke test.
- `tests/` — synthetic tests for the core loop and safety checks.

## Open the desktop app

If you installed Sheetwright with the Windows installer, open **Sheetwright** from the Start menu. The installed `Sheetwright.exe` opens the desktop window when double-clicked and also accepts the command-line commands below.

From a source checkout, after installing with `pip install -e ".[dev]"` from the steps below:

```powershell
sheetwright app
```

A local window opens. Start in **1 · Drop anything**: drop or choose any supported file and Sheetwright works out what it is. You can also choose the gradebook and marks file directly in **2 · Gradebook** and **3 · Marks & exam** (CSV, Excel, Word `.docx`, or PDF), or click **Voice entry…** to speak marks instead. Edit the exam name, and click **Preview changes** to see every mark and cell before saving. Click any student row in the preview to correct a mark, add a missing one, or clear one; the summary updates straight away. With a gradebook already open, drop or choose an updated class roster to preview adding and renaming students in that gradebook. Then click **Looks good — save now**, **Discard preview**, or **Undo last change**. Click **History…** to see earlier saved versions in plain words and restore any of them; your current workbook is saved as a new checkpoint first, so nothing is lost. If a workbook has several sheets that look like gradebooks, pick the right one from the Sheet list. Nothing leaves the laptop.

### One place to drop anything

**1 · Drop anything** (or dropping a file anywhere on the main cards when `tkinterdnd2` is available) recognizes:

- **An existing gradebook (`.xlsx`)** — opens it in **2 · Gradebook** ready for new marks, using the same inspection as `inspect`.
- **A marks file** — CSV, Word `.docx`, text PDF, or a simple Excel sheet with one mark column. It loads into **3 · Marks & exam**. If a gradebook is already open, a simple `.xlsx` sheet with one mark column and no Average is treated as marks for that gradebook; use **Choose workbook…** if you meant to switch gradebooks. Marks chosen before a gradebook or roster are kept for when you add one.
- **A class roster** — a CSV, Excel, or Word table with a `Name`/`Student` (optionally `Student ID`) column and no numeric mark column, for example `Student ID, Name` or `Name, Email`. If no gradebook is open, Sheetwright asks where to save a new gradebook (suggesting `Gradebook.xlsx` next to the roster), creates it with hidden student IDs, and opens it. If a gradebook is already open, the roster is staged as a class roster update for that gradebook instead. You can also click **New from roster…** in **2 · Gradebook** to always create a new gradebook.

Conflicts are never guessed: unsupported files, unreadable documents, and tables that are neither a usable gradebook nor a roster are refused with a plain message. Nothing is written to a new gradebook until you pick the save location, and existing files are never overwritten.

## Try the prototype (command line)

Requires Python 3.12. From the repository root:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -e ".[dev]"

# 1. Create a gradebook from a class roster (CSV or XLSX with Name, optional Student ID)
sheetwright init --roster class.csv --out Gradebook.xlsx

# 2. See what Sheetwright understands about a workbook (read-only)
sheetwright inspect --workbook Gradebook.xlsx

# 3. Add a new exam, or update an exam the workbook already has (CSV, XLSX, Word .docx, or PDF)
# Works on a workbook from `init` or a professor's existing gradebook.
# If several sheets look like gradebooks, choose one with --sheet "Sheet name".
# Prints a plain-English preview of each mark and cell before saving.
sheetwright add --workbook Gradebook.xlsx --exam "Exam 2" --marks exam2.csv

# 4. Update the class roster (add or rename students; existing marks stay in place)
sheetwright update-roster --workbook Gradebook.xlsx --roster class-updated.csv

# 5. Re-show the staged preview any time, then save it (original is never touched before this)
sheetwright preview --workbook Gradebook.xlsx --staging <staging-id>
sheetwright approve --workbook Gradebook.xlsx --staging <staging-id>

# 6. History and one-command undo
sheetwright history --workbook Gradebook.xlsx
sheetwright undo --workbook Gradebook.xlsx
```

What is guaranteed in this prototype:

- `inspect` is read-only and shows the detected sheet, layout, students, existing exams, Average column, and Student ID status.
- `add` works on a staging copy under `.sheetwright/<workbook-name>/staging/`; the original workbook is unchanged until `approve`. It prints a plain-English preview listing the new exam column, Average update, each student's mark and cell, and any notes. If the exam name matches an existing exam column (ignoring upper/lower case), `add` previews the corrections instead: added, changed, and unchanged marks are reported, blank cells in the marks file are left unchanged, and nothing is saved when every mark already matches. `preview` re-displays that staged change without modifying anything.
- `approve` refuses if the original was changed by hand, looks open in Excel, or the staged copy was tampered with. It keeps the previous version in `Versions/` next to the workbook and records checkpoints per workbook in `.sheetwright/<workbook-name>/history.json`.
- `undo` restores the previous version and saves the current one as a checkpoint first, so nothing is lost.
- `app` opens the local desktop shell for the same staging → preview → approve/discard/undo loop, with a unified **Drop anything** intake that recognizes gradebooks, marks files, and class rosters (and creates a new gradebook from a roster in-app); marks in a preview can be corrected, added for missing students, or cleared before saving while the summary updates live; **Discard preview** removes only the staged copy, and **History…** lists saved checkpoints and restores any chosen one after keeping the current workbook as a checkpoint. Missing or tampered checkpoints are refused, and restore is blocked while a preview is open.
- `add` accepts marks from CSV, XLSX, Word `.docx`, and PDF files. Unknown students, ambiguous names, duplicate conflicting marks, and invalid marks are reported as conflicts — nothing is guessed. Updating an existing exam refuses formula or non-numeric mark cells and makes no changes when the marks already match.
- `update-roster` (or dropping a roster on an open gradebook in `app`) works on a staging copy and previews student additions and renames, reporting any workbook students missing from the new roster without changing them. It uses Student IDs when both sides have them, otherwise unique normalized names; ambiguous duplicate names are refused. New rows copy the previous student row's formatting and simple Average formula expression, and existing marks, hidden IDs, other formulas, and other sheets are untouched. `app` shows the same preview notes and saves with the normal checkpoint and undo flow.

### Marks from Word and PDF

Marks files can be `.docx` or `.pdf` instead of CSV/Excel:

- **Word:** a table whose row 1 has a `Student`/`Name` (and optionally `Student ID`) column plus a mark column, or simple lines such as `Alice 88`, `Alice: 88`, or `Alice — 88`. Heading lines like `Exam 3`, `Page 1`, and `Class average 86` are ignored.
- **PDF:** text-based documents with one student per line, such as `Alice 88` (a trailing `/100` is allowed). Layout is read locally with `pypdf`; scanned image PDFs are not recognized yet and are refused with a plain message.
- Both formats use the same roster matching, conflict checks, preview, save, and undo as CSV/Excel. Documents with no readable marks, password-protected PDFs, and Word files with several marks tables are refused instead of guessed at.

### Voice entry (offline)

With a gradebook open, click **Voice entry…** in **3 · Marks & exam** to speak marks using Windows' built-in local speech recognition (`System.Speech`):

- Press **Start listening** and say entries such as “Alice 88” or “Ben seventy nine”. Rows fill in live as each phrase is recognized, with Student IDs or unique names matched against the open gradebook roster; unknown or ambiguous names and invalid marks are refused without changing the draft.
- Quick spoken commands (also available as buttons): **undo** removes the last entry (restoring any mark it replaced), and **read back** reports the current count and total and reads them aloud locally.
- **Use these marks** saves the draft as the marks source for the normal **Preview changes → Looks good** flow, with the same preview editing, checkpoint, and undo behavior. Nothing is written to the original workbook until you save.
- Everything runs on this PC with no network calls. If Windows speech recognition, PowerShell/System.Speech, or a microphone is unavailable, the dialog shows a plain message and you can still choose or drop a marks file. The parser and draft model work on plain text and are tested with synthetic transcripts, so CI needs no microphone.

### Updating the class roster

`update-roster` (and dropping a roster on an open gradebook in the desktop app) stages roster changes for the current gradebook:

- matches students by Student ID when both the roster and the workbook have IDs; otherwise it matches by unique normalized name and refuses names that match more than one student;
- renames changed students in place, appends new students below the last student row, and keeps students who are only in the workbook unchanged, reporting them in the summary, preview, and CLI output;
- adds a hidden Student ID column if the workbook has none, using roster IDs where supplied and generated `S###` IDs for gaps;
- copies the previous student row's formatting and rewrites a simple Average formula for new rows; it refuses a blank Average cell when there are exam columns to average, custom Average formulas, and rows that already contain content instead of guessing;
- refuses rosters with no changes, rosters with no students in common with the workbook, duplicate/ambiguous names, or tampered previews, and saves through the same checkpoint and undo flow.

### Existing gradebooks

`add` and `inspect` can also work on an `.xlsx` gradebook that Sheetwright did not create. They look for one visible sheet whose row 1 has a Student/Name header, exam columns with numeric marks (or formulas), and optionally an Average column. When `add` edits the staging copy, it:

- appends the new exam column to the right of the existing columns, without inserting or moving old columns;
- updates marks in place when the exam name matches an existing exam column, keeping Average formulas, styles, other columns, and other sheets unchanged;
- copies the existing header and mark styles, and leaves existing marks, other formulas, and other sheets untouched;
- adds a hidden Student ID column (generated from row order, or taken from an updated roster when present) if the workbook has none, so later exams and roster updates link to the same students;
- extends an Average formula only when every row uses a simple `AVERAGE` over exactly all exam columns (or `IFERROR(AVERAGE(...), "")`). Custom/weighted/partial Average formulas, non-numeric extra columns, missing headers, and ambiguous layouts are refused instead of guessed;
- stores names and IDs from files as text, never as formulas.

The prototype is limited to `.xlsx` gradebooks, exact student ID or exact normalised name matching, and one row per student in row order. If several sheets look like gradebooks, `add` asks for `--sheet "<name>"`.

## Inputs we plan to support

| Input | Planned reader |
|---|---|
| Live or recorded speech | Windows built-in speech recognition for live marks now; recorded speech and other local engines later |
| Word `.docx` and text PDF | Marks lists supported now; PowerPoint, scans, and handwriting later |
| Excel, CSV | Existing sheets, rows, and formulas |
| Photos and scans | Local photo-to-text; handwriting is flagged for a quick look |
| Email | Message plus attachments |
| Saved web pages | Table extraction |

## Privacy

Student marks and other records are sensitive. Sheetwright is designed to work offline with nothing leaving the laptop by default. Everything in this repository is synthetic — **never commit real student or personal data**, real workbooks, or local app data.

## Roadmap and status

See [`roadmap.md`](roadmap.md). Build order starts with the core loop (file drop, one learned gradebook layout, preview, instant save with checkpoints and undo), then live voice, then the remaining input types.

## Development

With the virtual environment active from the steps above:

```powershell
ruff check .
ruff format --check .
pytest
```

CI runs the same lint, format, and test checks on `windows-latest` for every pull request and push to `main`.

### Build the Windows app and installer locally

The installer is built with PyInstaller (standalone `Sheetwright.exe`) and Inno Setup 6 (per-user setup). From the repository root with the virtual environment active:

```powershell
python -m pip install -e ".[dev,build]"
winget install --id JRSoftware.InnoSetup --exact --scope user
python packaging\windows\build.py
python packaging\windows\smoke_test.py
```

The build creates `dist\Sheetwright\Sheetwright.exe` and `dist\Sheetwright (Setup).exe`. Double-click the setup file to install Sheetwright for the current user: it needs no admin rights, installs under the current user's local Programs folder, adds a Start-menu shortcut, and registers an uninstall entry in Windows Settings → Apps. `build.py` finds Inno Setup automatically or accepts `--iscc PATH`; use `--skip-installer` to build only the standalone app. The smoke test runs the packaged executable with `--version`, creates a tiny synthetic gradebook, adds and updates an exam, and checks the saved workbook and checkpoint.

`dist/`, `build/`, and `*.exe` stay out of git. The GitHub Actions workflow [`.github/workflows/build.yml`](.github/workflows/build.yml) builds and smoke-tests the app on pull requests, pushes to `main`, and manual runs, then uploads the installer as the `Sheetwright-Setup` workflow artifact for download from the Actions run. It does not sign or publish a release; public releases remain a later, deliberate step.

Team workflow, commit rules, and release process are in [`GITHUB_PRACTICES.md`](GITHUB_PRACTICES.md); the detailed staged CI/CD approach is in [`CI_CD_PLAN.md`](CI_CD_PLAN.md).
