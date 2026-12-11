# AGENTS.md

Instructions for AI agents (Claude Code, Codex, Gemini and others) working in this repository.

## Living user procedure: keep it current

- The lawyer-facing working procedure is **[docs/procedura-pracy.md](docs/procedura-pracy.md)** (Polish). It describes what the program really does today when a client sends a document: clean version, version with tracked changes, silently changed version, PDF export, working with another editor.
- The lawyer-facing user manual ("where is what" guide: launching, screen map, buttons, tabs, filters, shortcuts, files, MCP tools, troubleshooting) is **[docs/instrukcja-obslugi.md](docs/instrukcja-obslugi.md)** (Polish, with screenshots in `docs/instrukcja/`).
- **Any change that alters how the lawyer works or changes user-visible behaviour must update both `docs/procedura-pracy.md` (if workflow changes) and `docs/instrukcja-obslugi.md` in the same commit or branch.** This includes:
  - a new or changed button, tab, filter, shortcut, file, export, refusal or warning;
  - a changed file name or CLI launch flag;
  - a finished item from the "Czego jeszcze nie ma" list.

  Also update the "Ostatnia aktualizacja" line in each updated document.
- Reviewers: a branch that changes user-visible behaviour without updating those documents is not ready to merge.

## Test gate on GitHub Actions

- **[.github/workflows/ci.yml](.github/workflows/ci.yml)** runs on `push` to `main`, `pull_request` to `main`, and manual `workflow_dispatch` (`gh workflow run ci.yml --ref <branch>`), with `concurrency` (`cancel-in-progress: true` per branch). On the public repository `kointeligencja/TropWord`, standard Linux GitHub Actions runners are free and unlimited:
  - `lint-build-fuzz` (`npm run lint`, `npm run build`, `npm run test:fuzz`);
  - `test` (full `npm test` with LibreOffice + `xmllint`, split into 4 parallel shards);
  - `test-ooxml` (legacy `ooxml` suite with LibreOffice + `xmllint`, split into 2 parallel shards);
  - `e2e` (Chromium Playwright suite `tests/e2e/`, split into 2 parallel shards).
- **Mandatory workflow rules for agents:**
  1. **Before running the GitHub gate**, run locally `npm run lint` and **all test files touched or affected by your change** (`npx tsx --test <file>`, `npx playwright test <spec>`).
  2. **Trigger the GitHub Actions gate once**, on a finished, reviewed branch (via a PR to `main` or `gh workflow run ci.yml --ref <branch>`), **never after every incremental fix**.
  3. **Documentation-only commits do not need the GitHub gate.**
  4. **Never change GitHub billing settings, spending limits, budgets, or payment methods.**

## Other rules

- Contributor rules: [CONTRIBUTING.md](CONTRIBUTING.md). Security: [SECURITY.md](SECURITY.md).
- Do not change the Trop file contract without an explicit owner decision. That covers:
  - file names `X.docx`, `X.asystent.docx`, `X.asystent.session.json`, `X.klient.docx`, `X.final.docx`;
  - the `verification` field;
  - the 8 MCP tools;
  - the action values.

  Changes must be additive only.
- Use synthetic or public test data only. Never commit real contracts or personal data.
