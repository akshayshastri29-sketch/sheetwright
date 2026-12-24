# Sheetwright — Roadmap

**Anything written. One tidy sheet.**

Sheetwright is a small Windows app for professors. Install it once; then drag in a file, snap a photo, or just speak. It turns whatever written information was given into the Excel file the professor wants — laid out the way they already work.

Everything runs on the professor’s laptop. No account, no internet needed, no telemetry.

---

## Part 1 — The one-sentence promise

**Any input in → the right Excel file out, in the professor’s own layout, faster than typing it by hand.**

The professor never has to prepare their data first, never has to learn a new system, and never has to worry that a bad edit ruined their original file.

---

## Part 2 — What the professor actually does

1. Runs `Sheetwright (Setup).exe` once. No Python, no settings screens, no extra installs.
2. Drops a file or folder, takes a photo, or holds a key and talks.
3. Says what they want only when it isn’t obvious:
   - “Add these marks to my Gradebook — one row per student.”
   - “Make a new sheet like last semester’s.”
4. Watches rows appear while they are still talking. Can say “fix Ben to 89” or click a cell.
5. Presses **Looks good**.

That’s it. The app handles the rest.

---

## Part 3 — Faster than typing by hand

This is a design rule, not an afterthought.

- **Rows appear while the professor is still speaking.** “Asha 82” creates that row immediately; “Ben 35” adds the next. No waiting for the recording to finish.
- **Quick commands stay on the laptop.** “Next”, “undo”, “Ben 87”, “delete that row” work in a fraction of a second without asking an AI.
- **Voice-entry mode for lists.** For 30 marks, the professor speaks name + mark down the list while the table fills in. At the end the app reads back: “12 students, 12 marks, total 840.”
- **One-click approval.** Changes are highlighted; uncertainties are asked in one sentence with a small picture of the original.
- **Existing formatting, formulas, and other sheets stay untouched.**

**Honest limit:** changing one single cell is already fast in Excel. So the goal is:

- *Faster on real jobs* — adding a class list, entering an exam’s marks, fixing several entries.
- *Never slow on tiny ones* — a single voice line like “Ben 87” takes a moment, not a setup process.

**Test with a stopwatch:** 30 marks by voice should take well under two minutes, versus several minutes of typing. If it isn’t clearly faster, simplify the flow before adding features.

---

## Part 4 — How the app knows where everything goes

Every spreadsheet has a simple shape:

- a **row** is a student (or customer, item, whatever the file is about),
- **columns** are the facts about them,
- each mark also belongs to a particular exam and that student.

The app gives every student a hidden ID, so two students with the same name never get mixed up. A new exam becomes a new set of marks linked to the right students and exam — old marks never move.

- **First time:** the professor teaches it by dropping the Excel file they already use. The app remembers “this is my Gradebook layout” for that course.
- **Starting from nothing:** it offers simple layouts (gradebook, attendance, mark tracker) or takes a spoken description.
- **When something is unclear:** one plain question with a preview — “I found two people called Chen — same person or two people?”
- **Conflicts are never guessed:** same student and same exam with two different marks → “I have 78 and 87 for Quiz 2 — which one?”

---

## Part 5 — What it can read

All of this runs locally, offline.

| Input | What reads it |
|---|---|
| Live or recorded speech | Built-in speech-to-text (Whisper or Parakeet, running locally) |
| PDF, Word, PowerPoint | Document reader that pulls out paragraphs and tables, keeping page numbers |
| Excel, CSV | Reads the existing sheets, rows, and formulas |
| Photos, scans | Photo-to-text on the laptop; handwriting is flagged for a quick look since it is less reliable |
| Email | Reads the message and any attachments |
| Saved web page | Reads the tables |

Files are never executed — no macros run. Every value remembers which page or cell it came from, so “where did this 87 come from?” is one click.

Inputs that are badly laid out or messy are still accepted: the app shows what it understood and lets the professor fix it in place.

---

## Part 6 — Safe saving (no 24-hour wait)

**Decision: instant save + automatic checkpoints + one-click undo.**

The original is never edited while work is being prepared. When the professor presses **Looks good**, the copy saves immediately — and the previous version is tucked away automatically.

### What happens on save

1. The app works on a copy. The original stays locked.
2. Before swapping, it checks:
   - the original file hasn’t been changed by hand since the preview,
   - the workbook isn’t open or locked in Excel,
   - the new file was written completely and opens correctly.
3. If any check fails, it does nothing and explains why in plain words.
4. On success, the old file is saved as a checkpoint, e.g. `Gradebook — saved 24 Dec, 2.15pm.xlsx`, in a hidden `Versions` folder next to the workbook.
5. A small message appears: **“Saved. Undo last change.”** One click brings the previous version back — today, tomorrow, or next week.
6. A **History** menu lists past saves in plain words: “Before Exam 2 marks were added — 24 Dec, 2.15pm.”
7. Keep the last 10 saves (or 30 days), then quietly clean up the oldest. An optional setting can keep everything.
8. If power cuts out mid-save, the app recovers the intact old or new version on next launch.

### Why this replaced the 24-hour rule

| 24-hour rule | Instant save + checkpoints |
|---|---|
| Professor waits a day | Updated right away |
| Needs a timer; laptop must be on | Nothing to schedule |
| One chance to catch a mistake | Undo works whenever the mistake is noticed |
| Old version gets overwritten | Every previous version is recoverable |
| Confusing: “which file is current?” | One current file, clear history |

Mistakes are usually noticed when the professor opens the sheet later, not within 24 hours — so a real undo history protects them far better than a delay.

### Optional extras

- **“Apply now” is no longer needed** — saves happen immediately.
- **“Keep a backup in OneDrive”** (or another folder) is available as an optional safety net.
- **Plain summary at save time:** “Added 12 students, added Exam 2, changed 2 marks, deleted nothing.”

---

## Part 7 — The parts inside the app

- **Installer** (`Sheetwright (Setup).exe`) — carries everything the app needs, so the professor installs nothing else.
- **Tray app** — the face of the app: drop area, big mic button, preview pane, one green **Looks good** button.
- **Readers** — turn speech, photos, PDFs, Word files, and spreadsheets into rows and columns.
- **Local helper (optional)** — a local model for messy text or uncertain layout; by default nothing leaves the laptop.
- **Spreadsheet writer** — makes and edits `.xlsx` files while keeping formatting and formulas. Excel itself is only needed for a few extras (refreshable imports, screenshots). If Excel is missing, the core file-based features still work.
- **Version cupboard** — the checkpoints, undo history, and automatic backup before each save.
- **Our MCP tools** — the hands behind the app: read, prepare, preview, save, undo. In chat, the assistant uses those tools; the professor sees an app.

---

## Part 8 — Build order

Keep the first version small and useful. Resist adding every input type at once.

### Step 1 — The core loop
- Windows installer + tray app.
- Drop Excel, CSV, Word, and PDF files.
- One learned layout (teacher gradebook first).
- Working copy, plain-English preview, **Looks good**, instant save with checkpoints and undo.
- Stopwatch test against hand typing.

### Step 2 — Live voice
- Offline speech-to-text.
- Rows appear while speaking; quick commands (“next”, “undo”, “Ben 87”).
- Voice-entry mode for lists with read-back at the end.

### Step 3 — More inputs
- Photos and scans with handwriting flagged for review.
- Emails with attachments.
- Automatic layout guessing; simple starting templates.

### Step 4 — Polish and safety
- Conflict questions (“I have 78 and 87 for Quiz 2 — which one?”).
- History screen in plain words.
- Optional OneDrive backup.
- Accessibility and keyboard-only paths.
- Broader test files and real professor feedback.

---

## Part 9 — How we know it is working

- **Stopwatch tests** on real tasks: 30 marks by voice should clearly beat typing; adding an exam from a PDF should beat retyping the sheet.
- **Zero data loss:** every save has a recoverable previous version; power-cut and locked-file tests pass.
- **Correctness first:** the professor should never have to hunt for a misplaced mark. When unsure, the app asks one clear question with a preview.
- **Works offline** by default on a clean Windows laptop with just the installer.
- **Used without a manual:** a professor can complete their first task within two minutes of opening the app.
