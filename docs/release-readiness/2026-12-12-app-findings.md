# 2.0.1 readiness: application findings, changes and test results

**Date:** 2026-12-12
**Branch:** `claude/trusting-davinci-zqw7vj` (not merged; no release or tag)
**Scope:** application correctness, E2E stability, dependency vulnerabilities and
workbook persistence. Release infrastructure, documentation, version sync and CI
safety are covered separately by issue #44 / PR #45 and are not duplicated here.
**Plan:** `docs/architecture-review-2026-12-12.md` (approved). This report covers
Steps 0–7 of that plan. Steps 8–9 (layouts, CSS hover, path search) were not
started: the owner chose to keep the layouts for now, and the rest is optional.

## Summary

| Area | Before | After |
|---|---|---|
| Restore after reload, dev server (StrictMode) | Never restored | Restores; covered by e2e |
| Removing or clearing saved workbooks | Could delete files the user did not remove; failures silent | Intent-based callbacks; failures shown in the UI |
| One unreadable saved file | Aborted the whole restore | Others restore; the bad one is named and dropped |
| `npm audit` | 25 advisories (3 critical, 10 high) | 0 |
| E2E-31/32 | Intermittent (8 of 30 repeats failed) | 30/30, no forced clicks |
| Zoom after clicking a node | Snapped back to fit-all | Kept |
| User-drawn edges | Could be created by dragging between handles | Not possible |
| Structured / spill references | Counted twice per formula | Counted once |
| Cross-file cycle written as `[b.XLSX]` or `[a]` | Missed | Found (B5) |
| Picking a layout | Snapped nodes and cleared the selection | Animates; selection kept |
| Search + cycle highlight together | Nodes and edges could disagree | One rule for both |
| Duplicate copy in the graph | `Budget_a1b2c3` | `Budget (2)` |
| PERSIST-04 | 9 of 30 runs failed | 150/150 (test race, not an app bug) |
| Production TS/TSX lines | 7,481 | 5,955 (−20%) |

## Findings and fixes

### 1. Persistence (IndexedDB) — `26d6082`

**F3. Restore never ran under React StrictMode.** The restore effect set a ref to
block re-entry. StrictMode mounts, unmounts (setting `cancelled`) and remounts,
so the first run was cancelled and the second was blocked by the ref. Every
reload on the dev server started empty. Production builds don't double-invoke,
which is why this went unnoticed.
*Fix:* rely on the effect's `cancelled` flag alone, and merge restored files into
the current list by id so a repeat is harmless.

**F4. Stale list could delete saved files.** `FilePanel` sent App a whole
replacement list (`onWorkbooksChange([...workbooks, ...new])`) built from props
captured before an `await`. App diffed lists to infer removals and deleted them
from IndexedDB. Two uploads in quick succession, or an upload during restore,
could make App "see" files as removed and delete them.
*Fix:* `FilePanel` reports intent (`onAddWorkbooks`, `onRemoveWorkbook`), and
App updates from current state (`setWorkbooks(prev => …)`). The diffing code is
gone.

**F5. Restore could overwrite uploads.** `setWorkbooks(restored)` replaced
anything uploaded while the restore was loading. *Fix:* the merge in F3.

**F6. Storage operations could hang or fail silently.** There was no `onabort`
handler, so a transaction aborted by quota exhaustion never settled, and every
error was swallowed.
*Fix:* one `run()` helper handles `oncomplete`, `onerror` and `onabort`, logs,
and rethrows. App shows a dismissible message naming what didn't persist.
*Not changed:* operation ordering. IndexedDB already runs connection requests
and overlapping readwrite transactions in creation order; a unit test confirms a
remove issued right after a save wins. An extra queue I had drafted was dropped.

**F7. One bad file blocked all.** Each stored file is now parsed on its own.
Failures are listed by name in the `storage-error` banner and removed from
storage, so the warning doesn't repeat on every load. The user still has the
original file.

Also: the remove button now has an accessible name ("Remove file").

### 2. E2E flake and two graph bugs — `2a915cb`

**Root cause of E2E-31/32 (traced, not guessed).** Instrumenting pointer events
showed that, in failing runs, the first click landed on the edge-kind filter bar
that overlays the top of the canvas, not on the node. Two things combined:

1. Auto-fit ran on every change to `nodes`. React Flow changes `nodes` for
   selection, drag and measurement, so every click restarted a 300 ms viewport
   animation, and the initial fit kept restarting from the unfitted origin.
2. The tests used `click({ force: true })`, which skips Playwright's check that
   the element would actually receive the click.

*Fix:* auto-fit runs only when a new layout is built or fit is switched on.
React Flow 12.10 queues `fitView` until nodes are measured, so no
`requestAnimationFrame` is needed. E2E-31/32 no longer force their clicks.

**User-visible bug, same cause.** After zooming in, clicking any node snapped
the view back to fit-all. E2E-37 covers it: it fails on the old code (zoom 2.5×
→ 1.62×) and passes now.

**Fake dependencies.** `onConnect` let users drag between node handles to add an
edge with no data behind it, styled like a real reference, in a read-only
analysis tool. It's removed and `nodesConnectable={false}` is set. E2E-38 covers
it (fails on the old code).

### 3. Dependencies — `0d7119a`, `2593b78`, `5fc4b27`

- `@playwright/test` pinned to **1.63.0**. 1.58.2 can't launch on
  `ubuntu-latest` (now Ubuntu 26.04, the cause of PR #45's failed CI run) or
  against the preinstalled browsers here.
- **24 advisories** cleared with in-range lockfile updates (vite 7.3.8, vitest
  4.1.12, typescript-eslint 8.75, postcss 8.5.35 and transitive packages).
  `package.json` is unchanged. npm 10's `audit fix` crashes on vitest's optional
  peers (arborist `edgesOut` bug), so the lockfile was resolved with npm 11 and
  reinstalled with `npm ci` under npm 10.
- **SheetJS 0.18.5 → 0.20.3** (prototype pollution CVE-2023-30533, ReDoS
  CVE-2024-22363). Fixed releases are only on `cdn.sheetjs.com`, so
  `package.json` points at the CDN tarball and the lockfile pins its sha512.
  **Parser output is byte-identical to 0.18.5 across all 30 fixtures.** A
  personal cloud environment "tangle" was created (with approval) to allow that
  host for future sessions.

### 4. Parser double counting — `5ad4f5d` (owner-approved for 2.0.1)

Three of the eight regex passes re-recorded references an earlier pass had
already found, under different map keys:

| Formula | Refs before | Refs after |
|---|---|---|
| `SUM(Sales[[#Headers],[Amt]])` | 2 (and 2 within-sheet if local) | 1 |
| `SUM(Data!A1#)` | 2 | 1 |
| `SUM(Sales.Result[Amt])` | 1 (redundant pass) | 1 |
| `SUM(Jan:Mar!B5)+Jan!C1` | 3 (Jan twice) | 2 (Jan, Mar) |

These inflated edge thickness, reference badges, workload and stats. The passes
and the fields only they wrote (`structuredRef`, `isSpill`, `is3DRef`,
`sheetRangeEnd`) are removed; nothing read them.

*Behavior note:* a bare `A1#` no longer adds to the within-sheet count, matching
a bare `A1`.

### 5. Dead code — `2211579` (no behavior change)

About 870 production lines were removed:
- grouped and by-table layouts
- cluster nodes
- reorganize/randomize helpers
- the resolver's structured-reference parser, rename and topological sort
- unused types and a sanitizer helper
- `parseWorkbook(File)`
- a Google Fonts `@import` that the build already dropped from output, so it
  never loaded

The README no longer advertises a "Grouped" layout the UI can't reach. The
built graph for the Acme and mixed fixture sets (node ids, positions, edges and
cycles) is identical before and after.

### 6. One table per kind — `28be4df`

Edge-kind labels and colors were defined in five components with differing
wording ("Internal" / "Same workbook", "Named Range" / "Named range"). They now
come from one `EDGE_KINDS` table; the same-workbook kind reads "Cross-sheet"
everywhere. Node colors were derived three ways and disagreed: an uploaded file
in the overview was amber on the canvas but blue in the minimap, and an
unresolved sheet the other way round. The detail panel and minimap now use the
canvas rule (`nodeKind`/`nodeAccent` in `constants.ts`).

### 7. Persistence test race — `2f0d0dc`

The full suite repeated 3× failed PERSIST-04 once; repeated alone it failed
9 of 30. After reload, one or both files were missing. Instrumenting the page
showed the database held the same count as the UI after the reload, so restore
was not losing files. Saves commit 35–70 ms after the file list updates, and the
test reloaded inside that window, aborting the in-flight writes. The tests now
poll the store's record count before reloading (the read queues behind pending
writes). This may also explain the unidentified 52/53 run noted earlier.

### 8. One base graph, one emphasis rule, URL helpers — `b20d495`

- GraphView memoizes `buildGraph` for its inputs. Reset, Randomize and the
  advanced layouts re-lay out that graph through one `applyLayout`, instead of
  four call sites rebuilding it. Because the rebuild effect also depended on the
  algorithm, picking a different layout rebuilt the graph: nodes snapped instead
  of animating and the selection was cleared. E2E-39 covers it (fails on the old
  code).
- `emphasisFor()` picks the one active highlight (path > search > cycle > focus)
  and nodes and edges both read it. Before, nodes used the first active source
  but edges dimmed if any source excluded them. Unit tests EMPH-01..04.
- URL read/write are pure functions in `urlState.ts`; CTRL-03 tests them instead
  of a copy pasted into the test.

### 9. One graph and ID scheme — `04c93c5`

- `detectCycles` runs on the edges `buildGraph` produced. The separate
  dependency-graph builder keyed nodes by the workbook name as written in the
  formula, so `[b.XLSX]S1` and `B.xlsx::S1` were different nodes and the cycle
  was missed (B5). CYC-03 fails on the old resolver and passes now. `resolver.ts`
  is deleted.
- Inside `graph.ts`, one `addRef` replaces five copies of the edge upsert, and one
  `finalize` serves both builders, so edge IDs are no longer parsed back apart.
- Labels come from node data instead of string-splitting IDs (cycle chains,
  connected sheets). The stats panel reads `incomingCount`.
- *Behavior note:* cycles follow the graph as drawn, so hiding a file or
  switching to the overview changes the cycle list. Highlighting needed that
  already: a cycle through a hidden file had nothing to highlight.

### 10. Workbook identity — `c8c810d`

`storageName` and `filenameSanitizer.ts` (222 lines) are removed. Names are
never written to disk; saved files are keyed by id. A further copy is named
`Budget (2).xlsx`. Formula references match `originalName` only, so a formula
naming a real file `Budget (2).xlsx` can't resolve to a numbered copy. Matching
normalizes to NFC, which the sanitizer used to do. See the architecture review
for why nodes stay keyed by name rather than the UUID.

**Graph output for Steps 5 and 7 was byte-compared** on the 7-workbook Acme set, a
mixed set, and all 21 loadable top-level fixtures loaded together. That's 48 configurations: graph and overview,
with and without named ranges and tables, LR and TB, with and without a hidden
file. The output is identical. Fixture cycles are identical too.

## Test results (final state, `c8c810d`)

| Check | Result |
|---|---|
| `npm run lint` | pass |
| `npx tsc -b --noEmit` | pass |
| `npm test` (Vitest) | 19 files, **247 passed**. Down from 339: tests of deleted code were removed (resolver, sanitizer, grouped layouts); storage, parser, kind, emphasis, cycle and naming regression tests were added. |
| `npm run build`, `VITE_PAGES=true npm run build` | pass |
| Playwright Chromium, full suite | **54/54**. Stress: 3 repeats, 162/162; persistence 30 repeats, 150/150; E2E-39 20/20; E2E-31/32 repeated 15× each, 30/30. |
| `npm audit` | **0 vulnerabilities** |

Run e2e locally with a UTF-8 locale (`LANG=C.UTF-8`). Under a POSIX locale,
Chromium silently drops non-ASCII upload paths and E2E-27/28 (`财务数据.xlsx`)
fail. That's an environment issue, not an app bug.

## Remaining risks and follow-ups

1. **Firefox and WebKit were not run here.** Only Chromium is installed in this
   environment. CI runs all three. Opening a draft PR would let CI verify them,
   along with Playwright 1.63 on Ubuntu 26.04.
2. **One unexplained e2e failure.** A single full-suite run showed 52/53 after
   Step 2 and its name wasn't captured. The PERSIST-04 race (section 7) is the
   likely cause; nothing else has failed since that fix.
3. **`waitForDetailPanel` still force-clicks with retries.** This was a
   workaround for the same moving-canvas bug. It's left alone because it was
   added for Firefox, which can't be tested here. Remove it once CI confirms.
4. **SheetJS from the CDN.** Dependabot and `npm audit` can't see future SheetJS
   advisories for a tarball URL. Check https://cdn.sheetjs.com for releases
   periodically.
5. **Fixtures don't exercise tables, spill or overlapping 3D references.** Even
   `structured-ref.xlsx` only contains plain `Sheet!A1` formulas. Parser fixes
   in these areas rest on unit tests with hand-built sheets.
6. **Clear all during a slow restore.** If a user uploads, then clicks Clear all
   before an in-flight restore returns, the restore can repopulate the list. The
   window is very small, so it's left as is.
7. **Deferred parser bugs** (owner decision): B1 3D ranges don't expand to
   middle sheets; B2 formula-defined named ranges; B3 sheet-scoped name
   resolution; B4 the 20-external-link cap. (B5 is fixed; see section 9.)
8. **Type-checking of test files.** `tsconfig.test.json` isn't run anywhere and
   reports 20 pre-existing errors (mostly missing DOM lib). One test helper was
   missing `originalName` and only failed once matching relied on it, so
   enabling this check in CI would catch real fixture drift.
9. **Closing the tab right after an upload.** A save commits 35–70 ms after the
   file appears. Closing or reloading inside that window loses that file's saved
   copy (it's still on disk). Not worth a `beforeunload` guard.
10. **Visible wording changes.** The same-workbook edge kind is now labelled
   "Cross-sheet" (was "Internal" and "Same workbook"), and copies show as
   "Name (2)". Nothing in the e2e suite matched the old labels.

## Notes for PR #45

- `SECURITY.md` / README: the caveat that IndexedDB errors "may not surface" is
  no longer accurate. Save, remove, clear and restore failures are now shown in
  the file panel.
- CI: Playwright 1.63.0 supports Ubuntu 26.04, so no runner pin should be
  needed. CI hasn't confirmed this yet.
- `CHANGELOG.md`: this branch adds entries under 2.0.1 and corrects the
  E2E-31/32 entry. PR #45 changes only the 2.0.1 heading and link footer, so
  they shouldn't conflict.
