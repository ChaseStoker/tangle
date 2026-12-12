# Tangle Work-Readiness Build-Out — Design

**Date:** 2026-12-10
**Status:** Approved (2026-12-10). Owner decisions: the gap warning counts only references whose target sheet is unknown; parser bugs B1–B5 are deferred past 2.0.1 except the double-count fix. Superseded in detail by `docs/architecture-review-2026-12-12.md`.
**Baseline:** v2.0.1 (`4cdbfd9`)

## Intent

Tangle should be good enough to use on real work spreadsheets, after a long pause in development. "Formal" means a work user can trust the graph. Above all, the graph must never look complete when it isn't. It also has to handle large real-world models without freezing, and fit how work files get documented and shared.

The owner picked **Approach A: trust first, then scale, then polish**. Claude does the build-out; no AI features go into the app.

## Goals

1. **Trustworthy baseline.** A clean install builds; lint, type check, unit and e2e tests pass. No known-vulnerable parser dependency.
2. **No silent gaps.** Every reference Tangle can't statically resolve, such as `INDIRECT` or `OFFSET`, is surfaced to the user, never dropped.
3. **Stays responsive on big models.** Parsing never blocks the UI. Parse and layout time is measured against fixed budgets.
4. **Work-friendly output.** The dependency map can be exported in formats that go into audit docs, tickets or other tools.
5. **Maintainable code.** The oversized modules are split along the boundaries in `docs/system-design-review.md`, so future changes are low-risk.

## Non-goals

- AI or LLM features of any kind. Workbook content never leaves the machine.
- A backend, accounts or sync.
- Editing workbooks. Tangle stays read-only.
- New themes or visual redesign.
- macOS or Linux installers. Windows plus the web build stays the distribution.

## Anti-goals (failure even if it "works")

- A graph that omits dependencies without telling the user.
- Any network request carrying workbook data, including telemetry.
- Regressions in existing features: the three layouts, focus mode, path tracing, cycle warnings, themes and persistence.
- Breaking the project's CI rules in `AGENTS.md`: one workflow file, stable installer names, `VITE_PAGES` only on the Pages build, and `package.json` as the single version source.

## Constraints

- Frontend-only SPA (React 19, TypeScript, Vite 7, Tailwind v4, React Flow v12, dagre). Desktop via Tauri v2.
- The `xlsx` package on npm is frozen at 0.18.5, which has known prototype-pollution and ReDoS advisories. Fixed releases are published only from the SheetJS CDN, as a tarball installed by URL in `package.json`. This environment's network policy may block `cdn.sheetjs.com`. If it does, the builder stops and reports the block instead of substituting another library silently.
- Existing tests must keep passing: 16 unit suites, 8 e2e specs, and the fixtures in `tests/fixtures/`, including the 7-workbook Acme set.

## Approaches considered

| | Approach | Trade-off | Outcome |
|---|---|---|---|
| **A** | Trust → scale → structure → polish, in phases | Ordered by risk; visible features land last | **Chosen** |
| B | Feature-led: impact analysis and exports first, fix the parser and refactor on demand | Faster visible wins, but the graph can be silently incomplete | Rejected: conflicts with the "no silent gaps" goal |
| C | Replace the regex parser with a formula tokenizer up front | Removes a whole bug class, but is the largest rewrite with the most regression risk | Deferred: Phase 2 tests decide whether it's needed (see Phase 2) |

## Design — four phases, each shippable on its own

Each phase ends with every check green and a CHANGELOG entry. Phases 1–2 together are a patch or minor release, and phase 4 is the minor release (2.1.0). The builder picks the exact numbers, bumping `package.json` only.

### Phase 1 — Baseline and security

- `npm ci`, then record the current state of lint, `tsc -b`, `vitest` and Playwright, and fix whatever is red.
- Replace `xlsx@0.18.5` with the current SheetJS CDN release. Re-run the full parser suite; any behavioral diff in parse output is investigated, not just snapshot-updated.
- Run `npm audit` and resolve high and critical findings.
- Set a real Content Security Policy in `src-tauri/tauri.conf.json` (today `csp: null`) that allows no remote origins. This enforces the "files never leave the machine" promise in the desktop app.
- Sync the stale `version` in `tauri.conf.json` (1.2.0) for local builds. CI already overwrites it at release time.
- Fix stale project docs: `AGENTS.md` references `.planning/` files that don't exist.

### Phase 2 — Correctness: no silent gaps

- **Dynamic references.** Detect `INDIRECT`, `OFFSET`, and `INDEX` used as a reference. Detect them in cell formulas *and* named-range definitions. For each, record a "dynamic reference" finding on the source sheet with cell, formula text and function name.
  - If the argument is a string literal that resolves to a sheet reference (for example `INDIRECT("Sheet2!A1")`), draw a normal edge marked *dynamic-resolved*.
  - Otherwise, show an *unresolved* marker on the node, a count in the stats panel, and a list in the detail panel.
- **Other gap sources, surfaced the same way:** external links Tangle can't map to an uploaded file (already partially shown as the amber "external" kind), and formulas that fail to parse. Parse failures become a per-sheet warning instead of being skipped.
- **Coverage banner.** After parsing, the graph shows one honest summary line, for example "312 references mapped · 4 dynamic references could not be resolved". Clicking it lists the gaps.
- **Test corpus.** Extend the fixture generator (`tests/fixtures/generate.ts`) with dynamic-ref, mixed-dynamic and parse-failure workbooks, plus cases drawn from the changelog's past bugs. Every gap type gets a unit test asserting it's reported.
- **Tokenizer decision point.** If new fixtures expose more than a handful of regex mis-parses, the builder raises it with the owner before starting Phase 3. Swapping in a tokenizer (Approach C) would then become its own planned phase.

### Phase 3 — Scale and structure

- **Web Worker parsing.** `parseWorkbookFromBuffer` runs in a worker, and the UI shows per-file progress and stays interactive. IndexedDB restore goes through the same path.
- **Performance budgets.** Add a benchmark script over the fixtures plus a generated large model (≥200 sheets, ≥100k formulas). It records decode, extract, graph-build and layout time separately. Starting budgets, adjustable after the first measurement: a 20 MB workbook parses in under 10 s, and the UI thread is never blocked for more than 200 ms. CI runs the benchmark and fails on a regression of more than 50%.
- **Module split**, following `docs/system-design-review.md` §1–2:
  - `src/lib/parsing/` holds `externalLinks`, `namedRanges`, `tables`, `formulaRefs`, `dynamicRefs` and `parseWorkbook`.
  - `src/components/Graph/hooks/` holds the URL state, focus neighborhood, styled edges and layout code currently inside the 1,029-line `GraphView.tsx`.
  - One identity module (`normalizeWorkbookName`, `makeSheetId`, `makeEdgeId`) replaces the ad hoc `NR|…`, `TBL|…` and `3D|…` keys.
- Behavior is unchanged in this phase. The existing test suite is the safety net, and no test expectations change.

### Phase 4 — Work-readiness

- **Export the dependency map** from the toolbar. Exports cover the current filter and visibility state, or everything:
  - CSV: one row per reference (source workbook, sheet and cell; target workbook, sheet and range; kind; formula).
  - JSON: the full graph, with nodes, edges and gap findings.
  - Mermaid: diagram text that pastes into Markdown, wikis and tickets.
  - Existing PNG export, unchanged.
- **Impact view.** "If I change this sheet, what's affected?" extends the existing downstream focus mode to unlimited depth and adds a flat, exportable list of affected sheets.
- **Docs.** Replace the README's "screenshot coming soon" with real screenshots taken from the Acme fixtures. Add a short "Using Tangle at work" section on privacy, supported formats, what "dynamic reference" warnings mean, and export.
- **Installer sanity.** The NSIS installer already supports per-user install. Confirm it, so no admin rights are needed, and document it.

## Owner decisions recorded

- Claude builds; no AI features in the app.
- Approach A, phased as above.

## Calls made after builder review (owner may override)

- **SheetJS CDN is blocked in this cloud environment (verified 2026-12-10).** At the start of Phase 1, the builder requests network access to `cdn.sheetjs.com` through the environment's approval prompt. If the owner declines, Phases 2–4 proceed on 0.18.5, and the upgrade stays as an open, documented item. In that case, Phase 2 fixtures assert on reference *output*, not on SheetJS internals, so a later upgrade doesn't invalidate them.
- **Benchmarks.** A committed baseline JSON file. The large model is generated deterministically at benchmark time and not committed. Budgets are measured on the CI runner. The CI gate is generous (>50% regression) to absorb runner noise. The UI-blocking budget is checked in Playwright with the Long Tasks API, not in Node.
- **"Fails to parse"** means a SheetJS or parser exception for a cell, plus cheap structural signals: unbalanced quotes or brackets, and `#REF!` inside a formula. Sheet-like tokens that match no sheet are already shown as external refs and stay that way.
- **Tokenizer trigger.** The owner is reachable, so at the end of Phase 2 the builder reports the mis-parse count with examples and the owner decides.
- **CSP applies to both builds.** Tauri config for desktop, and a `<meta>` CSP for the web build (dev server excluded). Both allow `worker-src 'self' blob:` for Phase 3.
- **Named-range findings** are attributed to each sheet that uses the name, with the definition's location shown in the detail.

## Left to the builder

- Exact SheetJS version, CSP string, worker messaging shape and module file names.
- Visual treatment of unresolved markers and the coverage banner, within the existing theme tokens.
- Version numbers per phase.
- Whether Phase 3's split happens before or alongside the worker move, as long as behavior is unchanged.
