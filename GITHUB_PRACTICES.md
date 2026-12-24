# GitHub Practices — Sheetwright

How work is done in this repository. Applies to everything GitHub-related: commits, branches, pull requests, issues, projects, releases, repository settings, and CI/CD. Follow it for every change, whether made by a person or with an AI assistant.

> **Living document, not a fixed rulebook.** If you notice an improvement, gap, or something outdated here or in [`CI_CD_PLAN.md`](CI_CD_PLAN.md), propose the change to the owner first and wait for approval before editing or applying it.

---

## 1. Before code lands

- Keep `README.md` accurate — it is the front door of the repo.
- **No license for now.** Do not add a license file without an explicit decision from the owner.
- Keep `.gitignore` current: virtual environments, dependencies, build output, logs, secrets, local data, and temporary Office files must never be committed.
- **Never commit secrets:** tokens, API keys, passwords, certificates, `.env` files. If one is pushed, treat it as leaked and rotate it immediately.
- **Synthetic data only.** Test files must use fictional names and marks (like the existing `Sheetwright.xlsx`). Never commit real student records, real workbooks, scans, recordings, or a professor's personal data.
- Set and maintain the repo description and topics so it is easy to find.

## 2. Commits

- Make **small, focused commits** — one logical change per commit.
- Write the subject in the imperative, under 72 characters: `Add staging diff summary`, not `misc fixes`.
- Add a body when the reason isn't obvious: what changed and why.
- Do not commit generated files, build artifacts, installers, logs, local databases, or anything covered by `.gitignore`.
- **Workbooks are binary.** Git stores a complete new copy each time an `.xlsx` changes. Keep sample workbooks tiny, avoid repeatedly committing edited `.xlsx` files, and use Git LFS or generated fixtures if test files grow large.
- Pull before pushing (`git pull --rebase`) to keep history linear.
- Commit before and after each work session.

## 3. Branches and pull requests

- `main` must always be in a working state.
- Use short-lived branches for non-trivial work, named by type:
  - `feat/voice-entry`
  - `fix/excel-lock`
  - `docs/readme`
  - `chore/ci-setup`
- Open a **pull request** for anything non-trivial, even when working alone. The PR description should say what changed, why, and link the issue (`Closes #12`).
- Review the diff before every commit and push — check for unintended edits, secrets, personal data, and binary files.
- Never rewrite history on `main` (`push --force`, rebase of shared commits).
- **Branch cleanup:** keep a safety window of branches for the 5 most recently merged PRs. After every 5th merged PR, sweep local and remote branches and delete merged branches older than those 5 — after the first sweep this is normally the previous batch of 5. Only delete branches whose PR is merged; keep `main`, branches with open PRs, and any branch with unmerged commits.
- Once the app has code and tests, protect `main`: require PRs, block force pushes, and require CI checks to pass.

## 4. Issues, projects, and milestones

- Every idea, bug, or task gets an **issue** — this is where work is tracked, not chat messages.
- Label issues by roadmap area: `roadmap`, `core-loop`, `voice`, `inputs`, `safety`, `docs`, `bug`.
- Keep the **GitHub Project board** up to date: To do / Doing / Done.
- Link PRs to issues with `Closes #N` so issues close on merge.
- Use **milestones** for versions, e.g. `v0.1 — core loop`, `v0.2 — live voice`.

## 5. Releases and versioning

- Tag releases with semantic versions: `v0.1.0`, `v0.2.0`, `v1.0.0`.
- Keep a short `CHANGELOG.md` (or release notes) describing what changed in each version.
- Attach installers and files to a **GitHub Release** — never commit installers, `.exe`/`.msi`/`.msix` files, or large binaries to the repository.
- Releases are triggered deliberately by the owner, not automatically on every push.

## 6. CI/CD — staged plan

CI/CD is worth doing, but in stages so it never blocks early work. The full detail (workflow files, triggers, test scope, release steps) is in [`CI_CD_PLAN.md`](CI_CD_PLAN.md). Summary:

### When the first application code lands

- Add **CI** on GitHub Actions that runs on every push and pull request:
  - lint and unit tests,
  - on `windows-latest` (the target platform),
  - with pinned Python/Node versions matching the project.
- Keep the workflow small and fast (a few minutes at most).
- Once CI exists, require it to pass before merging to `main`.

### When there is something to build

- Add a **build workflow** that produces the app/installer as a downloadable artifact on pull requests and tags, so builds can be verified before release.

### When the app is ready for users

- Add a **release workflow** triggered only by a version tag: build the installer, attach it to the GitHub Release, and publish checksums.
- No automatic deployment to users' machines; releases stay manual and tag-triggered.

### Rules for workflows

- Keep permissions minimal (`permissions: contents: read` by default).
- Pass secrets only through GitHub Secrets; never echo them or commit them.
- Prefer official actions and pin versions; pin third-party actions to a full commit SHA.
- Use `actions/checkout@v6.0.3+` (currently `@v7`) for this SHA-256 repository. Older versions create a SHA-1 local repository and fail to check out.
- No telemetry or network calls to external services from CI beyond what is required to run tests.
- Do not add placeholder CI before there is code to test; the first workflow ships with the first code commit.

## 7. Repository-specific cautions

- **Binary workbooks:** keep `Sheetwright.xlsx` and future fixtures small; check the diff/status before committing binary changes.
- **Sensitive domain:** student marks, scans, and recordings are private. Test fixtures are synthetic. Real data never enters the repo or CI.
- **Keep MCP servers separate:** general-purpose tools live outside this repo; Sheetwright's own app code lives here.
- **No local app data:** never commit `.sheetwright/`, `workspaces/`, `vault/`, `staging/`, `*.db`, logs, or downloaded models.
- **Hash format:** this GitHub repository uses Git's SHA-256 object format. Normal `git clone` handles it automatically; if re-initialising locally from scratch, use `git init --object-format=sha256 -b main`.
- **Public visibility:** the repo is public. Review everything before pushing.

## 8. Working with an AI assistant

- Read this file before any GitHub-related action in this repo.
- Use the owner's existing `git` and `gh` authentication; never print, store, or commit tokens.
- Show or review the diff before committing; keep commits small and well-messaged.
- Do not add a license, change visibility, rewrite history, force-push, or delete branches/releases without explicit approval, apart from the merged-branch cleanup rule in section 3.
- Follow the CI/CD rules above; do not invent extra workflows beyond the staged plan.

## 9. Repository settings checklist

- [x] Secret scanning enabled
- [x] Secret scanning push protection enabled
- [ ] Topics added (`excel`, `windows`, `education`, `local-first`, `speech-to-text`)
- [ ] Branch protection on `main` once code and CI exist
- [ ] Dependabot alerts / updates once dependencies exist
- [ ] Required status checks on `main` once CI exists

---

## Quick pre-commit checklist

1. Is this change small and focused?
2. Is the commit message clear (imperative subject, why in the body)?
3. Any secrets, real student data, local app data, logs, or build artifacts staged?
4. Any `.xlsx`/binary changes that are unnecessarily large or repeated?
5. Did I check `git status` and `git diff --staged`?
6. Am I on the right branch, and is `main` still working?
