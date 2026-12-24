# CI/CD Plan — Sheetwright

**Approach:** automate the checks, keep releases deliberate, and keep CI boring. CI is mandatory; CD to users is not — nothing ever installs itself on a professor's machine automatically.

Read alongside [`GITHUB_PRACTICES.md`](GITHUB_PRACTICES.md), which governs how everything here is committed and released.

---

## Guiding rules

- Every workflow runs on `windows-latest` — Windows is the only platform we ship for.
- Only synthetic data in CI. Fake students, fake marks. Real professor data never touches GitHub.
- Keep the main check fast (under ~5 minutes) so it doesn't get skipped or disabled.
- Pin Python/Node versions and action versions (official actions by major, third-party actions by full commit SHA).
- Use `actions/checkout@v6.0.3+` (currently `@v7`) for this SHA-256 repository. Older versions create a SHA-1 local repository and fail to check out.
- Keep workflow permissions minimal (`contents: read` by default) and never expose secrets.
- No telemetry or external network calls from tests.

---

## Stage 0 — Now (no application code yet)

No workflow files yet. A placeholder CI that tests nothing is noise. The first workflow ships with the first real code commit.

---

## Stage 1 — CI when the first code lands

**File:** `.github/workflows/ci.yml`  
**Triggers:** every pull request and every push to `main`

### What it runs

1. **Lint and format check** — Python (`ruff`); ESLint/TypeScript if the facade is Node.
2. **Unit tests** — pure logic: normalisers, validators, entity resolution, diff summaries, checkpoint naming, staging state machine.
3. **Workbook tests with `openpyxl`** — build/extract/round-trip `.xlsx` files and compare cells, formulas, and styles.
4. **Core-loop fixture tests** — the most important tests:
   - drop a class list → creates the gradebook;
   - drop an Exam 2 CSV → adds the exam and leaves old marks untouched;
   - **Looks good** → saves and creates a checkpoint;
   - **Undo** → previous version restored byte-for-byte;
   - failure cases: workbook open in Excel, original changed by hand, partial-write recovery.
5. **No COM-dependent tests** — hosted runners have no desktop Excel. `excel-mcp` features (QueryTable, screenshot, live recalculation) are tested locally; a self-hosted runner can cover them later if needed.

### Workflow details

- Cache dependencies (`pip`, `npm`).
- `concurrency`: one group per PR, `cancel-in-progress: true` so stale runs cancel.
- `permissions: contents: read`.
- Once this workflow exists, require it to pass and protect `main`: PR required, no force-push, no direct pushes.

---

## Stage 2 — Build workflow once there is something to build

**File:** `.github/workflows/build.yml`  
**Triggers:** pull requests, pushes to `main`, manual run

- Package the app and installer (PyInstaller / Inno Setup or MSIX) on a Windows runner.
- Upload the installer as a **workflow artifact** on each run, so a reviewer can download and try the build from a PR.
- Run a **smoke test** on the packaged executable before uploading:
  - launch with `--version`;
  - create a tiny sample workbook;
  - confirm it exists and opens with `openpyxl`.
- No signing and no publishing here — just "does it build and run".

---

## Stage 3 — Release workflow when the app is ready for testers

**File:** `.github/workflows/release.yml`  
**Trigger:** pushing a version tag such as `v0.1.0` (owner action only)

1. Run the full test suite again on the tagged commit.
2. Build the installer.
3. Sign it if a code-signing certificate is available — certificate and password live in GitHub Secrets under a protected `release` environment that requires manual approval.
4. Generate a SHA-256 checksum file.
5. Create the GitHub Release with installer, checksum, and release notes (`CHANGELOG.md` excerpt).
6. Fail loudly if signing or the smoke test fails — never publish a broken installer.

No auto-update push to users; the professor downloads and installs from the Release page.

---

## Stage 4 — Hardening later

- **Nightly regression run** on a larger synthetic corpus (PDF layouts, Word tables, messy CSVs, audio samples) with accuracy metrics; open an issue for the owner if accuracy drops.
- **Performance guardrails** — speed is the product promise, so time core operations (CSV → staging workbook, append via voice command) and flag regressions past generous limits. Use trend tracking, not fragile stopwatch thresholds.
- **CodeQL and Dependabot** once dependencies exist.
- **Windows version matrix** (`windows-2022`, `windows-latest`) only — no Linux/macOS jobs.

---

## What stays out of CI

- Tests that need real desktop Excel installed (slow, flaky, unavailable on hosted runners).
- Live microphone tests — test the command parser with synthetic transcripts instead.
- Real student or workbook files.
- Automatic deployment or auto-updates to users' machines.
- Cloud model calls — tests stay offline; any optional model test requires explicit secrets and must never be a required PR check.

---

## Summary

| Stage | Workflow | Trigger | Purpose |
|---|---|---|---|
| 0 | none | — | nothing to test yet |
| 1 | `ci.yml` | PR, push to `main` | lint + tests on Windows |
| 2 | `build.yml` | PR, `main`, manual | build installer + smoke test artifact |
| 3 | `release.yml` | version tag | test, sign, checksum, GitHub Release |
| 4 | nightly + security | schedule | regression corpus, perf tracking, CodeQL, Dependabot |

The first workflow (`ci.yml`) is added alongside the first real code commit, in the same PR.
