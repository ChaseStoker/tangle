# Tangle — agent instructions

## Project
Tangle is a frontend-only Excel dependency visualizer: React, TypeScript, Vite, SheetJS, React Flow and a Tauri Windows wrapper. See [architecture](docs/architecture.md) and [contributing](CONTRIBUTING.md). Track release readiness in [the release checklist](docs/release-checklist.md) and issue #44; reliability and performance are tracked in #11 and #31. Do not assume older planning files or closed experimental PRs describe current main.

## Verification
```bash
npm ci
npm run lint
npx tsc -b --noEmit
npm test
npm run build
npx playwright install --with-deps chromium firefox webkit
npm run test:e2e
```
Run targeted tests while iterating, then the full relevant suite. On Windows with Rust installed, run `npm run tauri:build` for installer changes. Report exact commands, test results, skipped checks and unresolved risks; do not claim a check passed if it was not run.

## Design
- Keep parsing, reference resolution, graph construction and layout in focused framework-independent modules under `src/lib/`; keep React concerns in components/hooks and theme tokens in the existing theme system.
- Prefer deleting dead code, consolidating genuinely shared behavior and using existing types, helpers and UI primitives over introducing a new framework or abstraction. Avoid speculative generalization, unrelated refactors, and duplicate sources of truth.
- Preserve behavior with focused regression tests before reorganizing working code.

## Code Review Rules
- Workbook imports are untrusted. Preserve the local-data boundary: no workbook bytes, formulas or filenames sent to remote services. Review storage lifecycle, including restore, individual removal, clear-all and user-visible failure handling. Do not describe persisted files as memory-only.
- Reference parsing and layout must preserve identity, correct direction, safe collision handling, and repeatable behavior for the same inputs. Flag changes that silently discard valid references, create spurious edges or break grouping, selection or pinned positions.
- Keep release provenance verifiable: build/test and tag the same commit, preserve stable installer filenames, and never publish, move a released tag, or merge a release candidate without maintainer approval.

## CI and release
- Keep a single workflow file: `.github/workflows/ci.yml`.
- `package.json` is the version source of truth; keep lockfile metadata and desktop configuration aligned as appropriate. Release files must be named `Tangle-Setup.exe` and `Tangle-Setup.msi`.
- Use `VITE_PAGES=true` only for the Pages build; desktop builds must use the normal base path.
- `release/` PRs run a Windows installer preflight without publishing. Once the updated workflow is on main, manual CI runs default to preflight; publishing Windows releases requires explicitly selecting `publish_release` on main. Main pushes still deploy Pages.
- Open small PRs; do not push to main, automatically merge, or publish releases on behalf of the maintainer.
