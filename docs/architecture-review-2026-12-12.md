# Tangle — Architectural review and simplification plan (2026-12-12)

## Context

The owner asked for a read-only, evidence-based architecture review to make Tangle smaller, simpler and easier to extend. The approved 2.0.1 readiness work (persistence, E2E/CI, dependencies) was in progress and is paused, with these uncommitted changes on `claude/trusting-davinci-zqw7vj`:
- `@playwright/test` pinned to 1.63.0
- `tests/unit/storage.test.ts`
- `tests/e2e/persistence.spec.ts`

This report folds that work in as Step 0. **Status: approved by the owner on 2026-12-12.** Progress on each step is recorded in the commit history and in `docs/release-readiness/2026-12-12-app-findings.md`.

**Evidence base:**
- Every production file was read or measured: 7,904 lines; `graph.ts` 1,457, `GraphView.tsx` 1,029, `parser.ts` 617, `DetailPanel.tsx` 597, `Toolbar.tsx` 528, `resolver.ts` 526.
- An export-usage scan showed what production actually imports.
- The parser was run read-only on sample formulas.
- Four chromium e2e runs:
  - The 46 existing tests passed 45, 46, 44 and 46. The only failures were E2E-31/32, intermittently.
  - New persistence tests: 4 of 5 fail, as expected, confirming the restore bug.

---

## 1. Architectural assessment

**Domain.**
- Workbooks contain sheets.
- Formulas in a sheet reference other sheets, files, named ranges or tables.
- Tangle turns this into a directed graph (data source → consumer) and lets users explore it: filter, focus, search, cycles, paths and stats.

**Main data flow** (it's a clean pipeline, and that's the main strength):

`File → parser.parseWorkbookFromBuffer → WorkbookFile[]` (App state, persisted as raw bytes in IndexedDB) `→ graph.buildGraph → {nodes, edges} → GraphView` (styling/emphasis) `→ React Flow`.

**Strengths:**
- Pure library functions (`parser`, `graph`, `pathfinder`) are testable and well tested: 339 unit tests.
- The theme system uses CSS variables (`--tg-*`) through `C`, so components never hard-code colors.
- `SheetNode` already has a clean `nodeKind()` plus a token table (`ACCENT_TOKENS`).
- One persisted format (raw bytes) avoids schema migration.

**Primary sources of accidental complexity:**
1. **Dead code from abandoned features**, about 900 lines: grouped/by-table layouts, cluster nodes, layout reorganize/randomize, and the resolver's structured-reference parser, rename and topological sort. Only tests use it, so it costs maintenance and misleads readers. The README still advertises a "Grouped" layout the UI can't reach.
2. **Duplicated knowledge with multiple sources of truth:**
   - Edge-kind labels and colors are defined 5 times.
   - Node-kind colors are re-derived in 3 places.
   - Workbook identity has 3 name fields plus a UUID.
   - The dependency graph is built twice, by `graph.ts` and `resolver.buildDependencyGraph`, with different ID rules (old bug B5).
   - Selection lives in both React state and React Flow's `node.selected`.
   - Workbook-list changes are sent as whole replacement lists (persistence findings F4/F5).
3. **The parser's pass structure.**
   - Eight independent regex passes, each with its own key prefix (`|`, `NR|`, `TBL|`, `SREF|`, `SPILL|`, `3D|`), so one textual reference is recorded more than once.
   - Several passes produce fields nothing reads.
4. **`GraphView` is a 1,029-line coordinator.** About 20 state variables and 30+ hooks. Graph construction is called in 4 places, and emphasis/dimming rules differ between nodes and edges.

**What's essential (leave it):**
- React Flow plus dagre.
- Per-theme CSS variables.
- Regex-based reference extraction. A tokenizer is unproven, and the earlier plan already defers it.
- The IndexedDB byte store.

---

## 2. Prioritized findings

Priority: **P1** = correctness or high value at low risk; **P2** = meaningful simplification; **P3** = optional.

### P1-1 Dead production code (confidence: high)

Evidence comes from the export-usage scan: these symbols have no importer in `src/`, only in tests.

| Symbol(s) | File | ~Lines |
|---|---|---|
| `parseStructuredRefs`, `parseStructuredRefsCached`, `clearParseCache`, schema-signature cache, `renameReference`, `topoSort`, three regexes | `src/lib/resolver.ts:20-262, 425-526` | 340 |
| `groupedLayout`, `byTableLayout`, `GroupingMode` and its branches in `applyLayout` | `src/lib/graph.ts:300-314, 415-618` | 210 |
| `computeClusterNodes`, `ClusterData`, `ClusterNode.tsx`, the `cluster` entry in `nodeTypes` | `graph.ts:752-841`, `ClusterNode.tsx` | 120 |
| `reorganizeLayout`, `randomizeLayout`; the unused `positionedById` in `organicLayout` | `graph.ts:934-1003, 1057` | 75 |
| `FormulaRefError`, `FormulaRefErrorKind`; resolver-only `StructuredRefKind` members | `src/types.ts:33-48` | 20 |
| `createFileNameEntry`, `FileNameEntry` | `filenameSanitizer.ts:189-222` | 34 |

- `layoutMode` can only be `'graph'` or `'overview'` (`GraphView.tsx:195`), so `'grouped'` is unreachable.
- **Fix:** delete these, and delete or trim their tests (`resolver.test.ts` structured/rename/topo blocks, `graph.helpers.test.ts` HELPER-02, `controls.test.ts` grouping cases). Remove "Grouped" from the README's layout list; coordinate with PR #45, which edits the README.
- **Risk:** none at runtime. Validate with `tsc`, unit tests and e2e.

### P1-2 Parser records one reference two or more times (confidence: high, reproduced)

Running `extractReferences` on one formula each:

| Formula | Result |
|---|---|
| `SUM(Sales[[#Headers],[Amt]])` | 2 refs, crossSheet = 2 |
| `SUM(Data!A1#)` | 2 refs |
| `SUM(Jan:Mar!B5)` | refs to Mar and Jan, Feb missing |
| `Sales[Amt]` and `Data!A1` | 1 ref each (correct) |

- **Cause:** passes key by *how* the reference was found (`SREF|`, `SPILL|`), not by *what* it targets. The eighth pass (structured, `parser.ts:503-558`) and the seventh (spill, `438-501`) only add fields nobody reads: `structuredRef`, `isSpill`. `is3DRef` and `sheetRangeEnd` are also unread.
- The fifth pass (Power Query `Name.Result[…]`, `374-402`) is fully covered by the third pass's table regex, which already matches `Name` followed by `.`, and produces the same `TBL|` key.
- **Why it matters:** edge thickness, ref-count badges, workload numbers and stats are inflated for structured and spill references. That breaks the "trustworthy graph" goal.
- **Fix:** delete passes 5, 7 and 8, plus the write-only fields `structuredRef`, `isSpill` and `StructuredRef*` types. About 150 lines go and the double count disappears.
  - Keep the 3D pass until the deferred 3D-expansion fix (B1), but key it by target sheet so it can't double up with the first pass.
- **Risk:** visible counts drop where they were inflated. That's intended. Update the tests that asserted `structuredRef` or `isSpill`, and add regression tests: one reference per formula and target for structured, spill and 3D forms.
- **Scope note:** the owner deferred parser *bugs* past 2.0.1, but approved this fix for 2.0.1 (2026-12-12) because it is mostly a deletion.

### P1-3 Workbook-list ownership and persistence (confidence: high; this is the approved 2.0.1 work)

- F3–F7, already in the approved plan:
  - StrictMode makes the restore effect a no-op in dev.
  - A stale list can trigger `removeFile` on files the user didn't remove.
  - Restore can overwrite uploads.
  - Storage operations aren't ordered or abort-safe.
  - Storage errors are swallowed.
- **Architectural root cause:** `FilePanel` sends a whole replacement list (`onWorkbooksChange`), and `App` infers intent by diffing it. **Fix:** intent callbacks (`onAddWorkbooks`, `onRemoveWorkbook`, `onClearAll`) with functional state updates, and side effects outside the updaters. This also deletes the diffing code at `App.tsx:45-67`.
- Validation: `tests/e2e/persistence.spec.ts` (currently 4 of 5 fail, as expected) and `tests/unit/storage.test.ts`.

### P1-4 Auto-fit runs on every node change (confidence: high on the behavior; medium that it causes the E2E-31/32 flake)

- `GraphView.tsx:363-368` runs `fitView` when `[nodes, fitEnabled]` change. `nodes` changes on every selection and every drag frame, because React Flow applies select and position changes through `onNodesChange`. So with fit on (the default), every click or drag re-animates the viewport for 300 ms.
- E2E-31/32 click a node and then immediately shift-click a second one with `force: true`, which skips Playwright's stability wait. A viewport animating in between plausibly sends the second click to the pane, which clears the selection. That matches the failure snapshots: no detail panel at all.
- **Fix:** fit only when the *layout* changes. Trigger on the graph-build result or layout version, not on `nodes`. Confirm with a `--trace on` repro before and after.
- **Risk:** the fit-after-layout UX must stay; existing E2E-10, the controls tests and the fit toggle cover it.

### P1-5 Users can draw fake dependencies (confidence: high)

- `onConnect` (`GraphView.tsx:479-482`) plus the source and target `Handle`s in `SheetNode.tsx:247-250` let a user drag between nodes and create an edge with no data. That edge is a fabricated "dependency", styled as `internal`, in a read-only analysis tool.
- **Fix:** delete `onConnect` and set `nodesConnectable={false}`. Handles stay for edge anchoring.
- **Validation:** an e2e test that drags handle to handle and asserts the edge count is unchanged.

### P2-1 One table per kind instead of five copies (confidence: high)

- **Edge-kind label and color** appear in `EdgeKindFilterBar.tsx:8-13`, `StatsPanel.tsx:8-13`, `DetailPanel.tsx:8-13`, `Legend.tsx:40-48` and `WeightedEdge.tsx:209-212`, with inconsistent casing ("Cross-File" vs "Cross-file", "Named range" vs "Named Range").
- The zero-count record `{internal:0,'cross-file':0,…}` is also written out 3 times.
- **Fix:** add `EDGE_KINDS: Record<EdgeKind, {label, color}>` in `edge-helpers.ts`, which already owns `EDGE_COLOR_VAR` and `edgeAccentColor`. Consumers map over it.

  ```ts
  // edge-helpers.ts
  export const EDGE_KINDS: Record<EdgeKind, { label: string }> = {
    internal: { label: 'Cross-sheet' }, 'cross-file': { label: 'Cross-file' },
    external: { label: 'External' }, 'named-range': { label: 'Named range' }, table: { label: 'Table' },
  };
  export const emptyKindCounts = () =>
    Object.fromEntries(Object.keys(EDGE_KINDS).map((k) => [k, 0])) as Record<EdgeKind, number>;
  ```
- **Node kind:** move `nodeKind()` and `ACCENT_TOKENS` out of `SheetNode.tsx:6-25` into `constants.ts`. Reuse them in `DetailPanel.tsx:180-226` (four nested ternaries) and in GraphView's MiniMap `nodeColor`.
  - Also share the duplicated table and named-range SVG paths (`SheetNode` vs the GraphView toggle buttons).
- **Impact:** about 60 lines removed. Adding a kind becomes a 2–3 place change instead of 9 (see §4).
- **Risk:** label text changes; e2e tests that match on labels must be checked.

### P2-2 Build the graph once per input in GraphView (confidence: high)

- `buildGraph(workbooks, layoutMode, hiddenFiles, showNamedRanges, showTables, layoutDirection)` is called in the effect at `:344` and in `handleResetLayout`, `handleRandomizeLayout` and `handleApplyLayoutAlgorithm` (`:508-557`), each with a 9-item dependency list.
- **Fix:** add `const base = useMemo(() => buildGraph(...), [inputs])`. The effect and handlers use `base`; handlers only set `{algorithm, seed}` and call `animateLayoutUpdate(applyLayoutAlgorithm(base…))`.
- Also delete the identity wrappers `setViewMode` and `setLayoutDirection` (`:188-191`). Their own comment shows they serve no purpose.
- **Impact:** about 45 lines removed and one place where graph inputs are listed.

### P2-3 One emphasis set (confidence: high)

- Four highlight sources (path, search, cycle, focus) are combined differently for nodes and edges:
  - Nodes (`:673-703`) use first-wins priority.
  - Edges (`:643-657`) dim if *any* source excludes them.
  - So nodes and edges can disagree, for example when search and cycle are both active.
- **Fix:** compute `emphasis = pathResult ?? searchMatchIds ?? cycleHighlightIds ?? focusNeighborIds` once (path also carries edge IDs). Nodes and edges both read it.
- **Impact:** about 20 lines removed, consistent behavior, and the planned "impact view" becomes one more emphasis source instead of edits in two places.
- **Risk:** visual change only when several modes are active together. It's verified by search and cycle e2e tests and a new combined-mode unit test of a pure `emphasisFor()` helper.

### P2-4 One graph, one ID scheme (confidence: high)

- `resolver.buildDependencyGraph` (`resolver.ts:397-424`) rebuilds sheet-to-sheet edges with raw `targetWorkbook` names. `graph.ts` resolves aliases (`normWb`, collision-renamed names), so cross-file cycles get missed or fail to highlight (B5).
- `graph.ts` also encodes source and target into edge IDs, parses them back with `indexOf('->')` (`:265-289`, `:719-746`), and duplicates edge upsert 5 times plus degree counting and edge materialization between `buildGraph` and `buildOverviewGraph`. `buildOverviewGraph` also re-creates `makeFileNode` inline twice (`:639-655`, `:683-699`).
- `DetailPanel` derives labels by regex-parsing node IDs (`:68-79`) instead of reading node data. `StatsPanel` recomputes in-degree that `buildGraph` already stores in `incomingCount`.
- **Fix:**
  - `detectCycles` takes the built `edges`. Delete `buildDependencyGraph`, `DepGraph` and `DepEdge`. Move `detectCycles` next to `findAllPaths`, so `resolver.ts` goes away.
  - Inside `graph.ts`, keep `Map<id, {source, target, data}>` with an `addRef(source, target, kind, ref)` helper, plus one `finalize(nodesMap, edgesMap)` shared by both builders, and reuse `makeFileNode`.
  - Labels come from node data, and `StatsPanel` uses `incomingCount`.
- **Impact:** about 120 lines removed, fixes B5 by construction, and IDs are no longer parsed.
- **Behavior note:** cycles become "cycles in the visible graph", so they respect hidden files and overview mode. Highlighting already needs that.
- **Risk:** cycle-detection tests are rewritten to use built graphs. Keep the existing cycle fixtures.

### P2-5 Workbook identity: use the UUID (confidence: medium-high)

- `WorkbookFile` has `id` (UUID), `name`, `storageName` (always equal to `name` after import, `importUtils.ts:26`) and `originalName`.
- `filenameSanitizer.ts` (222 lines) strips Windows-reserved names, path traversal and OS-invalid characters. That solves a problem Tangle doesn't have: names are never written to disk (IndexedDB is keyed by UUID; PNG export names itself). The sanitized name only serves as a collision-free internal key, which `id` already is.
- **Fix:**
  - Key graph nodes, `hiddenFiles` and `highlightedFile` by `wb.id`.
  - Keep `originalName` (rename to `name`) for display and for matching external references.
  - Delete `filenameSanitizer.ts`, `storageName` and `resolveCollision`.
  - `importUtils` keeps only duplicate-name detection for the notice.
- **Impact:** about 270 production lines and about 330 test lines removed; one identity concept.
- **Risk:** medium. Node IDs and hidden and highlight state change format, and many graph tests assert `"File.xlsx::Sheet"` IDs.
  - Mitigation: an `wbKey(wb)` accessor used everywhere, a test-fixture update, and e2e coverage for hide, locate and duplicate upload (E2E-07/08/29).
  - This is the largest optional change; do it after P2-4.

### P3-1 Layout algorithms (needs a product decision; confidence: high on cost)

- About 450 lines implement `classic` (dagre, then a rank shuffle, then a **random rotation of up to ±12°**), `organic` (an O(n²·240) force simulation on the main thread), `radial`, and "Randomize".
- Rotation makes edges harder to read, and the organic layout is a performance risk on large work models.
- **Option:** keep `structured` (dagre) and `radial`, remove `classic`, `organic`, rotation and Randomize. That's about 300 fewer lines.
- **Do not do this without the owner's decision.** It removes user-visible features.

### P3-2 Hover styling via CSS (confidence: medium)

- 27 `onMouseEnter`/`onMouseLeave` pairs mutate `style.color` imperatively, alongside 242 inline `style={}` objects. Hover state set this way can get stuck after a re-render.
- **Option:** a few `.tg-btn`/`.tg-btn-active` classes in `index.css` using existing `--tg-*` variables. Moderate churn, so do it only when touching those components anyway.

### P3-3 Paths in linear time (confidence: medium)

- `findAllPaths` enumerates every simple path with array copies. That's exponential in density, though bounded by depth 5.
- Equivalent highlight: a node is on a path of length ≤ 5 when `dist(start, n) + dist(n, end) ≤ 5`. Two BFS passes give O(V+E) with the same `PathResult` shape.
- It only matters on dense graphs, so leave it unless profiling shows a problem.

### Self-review: recommendations withdrawn or changed
- **Earlier plan's Phase 3 GraphView split into six hooks:** withdrawn. After P2-2 and P2-3 plus the P1 deletions, GraphView loses about 150 lines; splitting would move complexity, not remove it. Revisit only if it's still over about 800 lines.
- **Earlier plan's `identity.ts` module and 6-file parser split:** withdrawn. P2-5 (use `id`) removes the need for an identity module. After P1-2 the parser is about 450 lines with one job; a folder of six files would add navigation cost.
- **Theme module (6 small files):** leave as is. The split is required by the React fast-refresh lint rule (context, hook and provider in separate modules).
- **`constants.ts` `C` token map:** leave. It's a thin, useful indirection over CSS variables.
- **Strongly connected components instead of DFS cycle enumeration:** noted but not recommended now. Current behavior is understood and tested.

---

## 3. Shared-component opportunities
- **Reuse:**
  - `SheetNode.nodeKind`/`ACCENT_TOKENS` → shared (P2-1).
  - `edge-helpers` → home of `EDGE_KINDS` (P2-1).
  - `makeFileNode` → also used by the overview builder (P2-4).
  - Node `incomingCount`/`outgoingCount` → `StatsPanel` (P2-4).
  - `findAllPaths`' module → also holds `detectCycles` (P2-4).
- **Consolidate:**
  - Four `buildGraph` call sites → one memo (P2-2).
  - Four emphasis sources → one set (P2-3).
  - Two dependency-graph builders → one (P2-4).
  - Three workbook-name fields → `id` + `name` (P2-5).
  - Two selection sources: after P1-4, make React Flow's `selected` flags the source and derive `selectedNodes` with `useMemo(nodes.filter(n => n.selected))`. That deletes the manual sync in `clearSelection`, `handleNavigateToNode` and the highlight effect (`:268-289`, `:303-324`, `:371-397`), about 40 lines. *Medium confidence:* verify with the multi-select and detail-panel e2e tests.
- **Test duplication:** `controls.test.ts:80-101` tests a *copy* of `readUrlParams`/`writeUrlParams`. Move the two functions to `src/components/Graph/urlState.ts` and test the real ones.

## 4. Extensibility assessment

| Future change (realistic; several are already planned) | Today | After refactor |
|---|---|---|
| New edge kind (e.g. "dynamic") | 9 places: `EdgeKind`, `EDGE_COLOR_VAR`, Legend, FilterBar, Stats, Detail, WeightedEdge label, default filter state, 3 zero-count records, CSS ×3 themes | 3: `EdgeKind` plus `EDGE_KINDS` row, CSS variable per theme, assignment in `graph.ts` |
| New node kind (e.g. pivot) | Boolean flag, `make*` fn, `SheetNode` kind and tokens, `DetailPanel` 4 ternaries, MiniMap, `StatsPanel` filter | `nodeKind` plus tokens row and its `make*` fn |
| New reference form (planned `INDIRECT`) | New pass with its own key prefix; double-count risk (see P1-2) | New pass that writes through target-keyed entries; one test per form |
| New highlight mode (planned impact view) | Edit node priority chain and edge dimming expressions separately | Add one source to `emphasis` |
| New export (planned CSV/Mermaid) | Must re-derive source and target from IDs or use React Flow edges | Edges carry explicit source/target/kind; export is a pure function over `base` |
| Change a cycle rule | Two graph builders must agree | One graph |

## 5. Refactoring plan (dependency-ordered; each step separately committed, tested and revertible)

**Necessary:**
- **Step 0 — approved 2.0.1 work (resume):** Playwright 1.63.0 pin (done, uncommitted), persistence fixes P1-3 (F3–F7) with the already-written tests, `npm audit fix`, xlsx CDN decision, findings report.
- **Step 1 — P1-5 and P1-4:**
  - Remove `onConnect` and make nodes non-connectable.
  - Fit only on layout change.
  - Then rerun E2E-31/32 ×10 serially with a trace to confirm the flake is gone. If not, find the root cause before moving on.
- **Step 2 — P1-1:** delete dead code and its tests, and fix the README layout list. No behavior change.

**Recommended:**
- **Step 3 — P2-1:** kind tables.
- **Step 4 — P2-2 and P2-3:** one base graph, one emphasis set, and URL helpers in their own module.
- **Step 5 — P2-4:** one graph and ID scheme; cycles from built edges (fixes B5); delete `resolver.ts`.
- **Step 6 — P1-2:** parser double counting. **Owner decision (2026-12-12): ships in 2.0.1.** It can run before Steps 3–5 because it only touches `parser.ts`, `types.ts` and the parser tests; I'll do it right after Step 2.
- **Step 7 — P2-5:** UUID identity, delete the sanitizer.

**Optional:**
- **Step 8 — P3-1:** **Owner decision (2026-12-12): keep the layouts for now.** Revisit once performance budgets have measured real work models. Only the dead `positionedById` variable is removed, in Step 2.
- **Step 9 — P3-2 / P3-3:** opportunistic.

The deferred parser bugs (B1 3D expansion, B2 formula named ranges, B3 scoped names, B4 20-link cap) come after Steps 5–6, because both of those simplify where the fixes land.

## 6. Expected impact (diagnostic estimates)

| Measure | Now | After Steps 1–7 | Plus Step 8 |
|---|---|---|---|
| Production TS/TSX lines | ~7,480 (excluding CSS) | ~6,250 (−16%) | ~5,950 |
| Production modules | 31 | 27 (−`resolver`, −`ClusterNode`, −`filenameSanitizer`, −`importUtils` → inline; +`urlState`) | 27 |
| Exported lib functions | 30 | ~17 | ~15 |
| Copies of edge-kind metadata | 5 | 1 | 1 |
| `buildGraph` call sites | 4 | 1 | 1 |
| Dependency-graph builders | 2 | 1 | 1 |
| Workbook identity fields | 4 | 2 | 2 |
| Files touched to add an edge kind | 9 | 3 | 3 |
| Unit-test lines | 4,316 | ~3,300 (tests of deleted code go; regression tests are added) | — |

### Outcome (Steps 0–7 done; 8–9 not started)

| Measure | Before | Actual after Steps 0–7 |
|---|---|---|
| Production TS/TSX lines | 7,481 | 5,955 (−20%) |
| Production modules | 31 | 30 (−`resolver`, −`ClusterNode`, −`filenameSanitizer`; +`urlState`, +`emphasis`) |
| Exported lib functions | 30 | 16 |
| Copies of edge-kind metadata | 5 | 1 (`EDGE_KINDS`) |
| `buildGraph` call sites in GraphView | 4 | 1 |
| Dependency-graph builders | 2 | 1 |
| Workbook identity fields | 4 | 3 (`id`, `name`, `originalName`) |
| Unit-test lines | 4,316 | 3,015 |

**Deviation in Step 7.** Nodes stay keyed by `name`, not the UUID. Duplicate copies get a readable `File (2).xlsx` name instead of a hash. Keying by UUID would have made two copies look identical in the graph and changed every ID-based test, for no further deletion. `originalName` stays because formula references must match the uploaded filename for every copy.

## Verification (every step)
- `npm run lint`, `npx tsc -b --noEmit`, `npm test`.
- `LANG=C.UTF-8 npx playwright test --project=chromium --trace off`: full suite, serial and parallel. The locale is required here because Chromium drops non-ASCII upload paths under this container's POSIX locale.
- `npm run build` and `VITE_PAGES=true npm run build`.
- Per-step regression checks are listed with each finding:
  - persistence e2e (Step 0)
  - connect-drag and multi-select ×10 (Step 1)
  - one-reference-per-target parser tests (Step 6)
  - hide, locate and duplicate e2e tests (Step 7)
- Before Steps 2, 5 and 7: build the Acme fixture set (`tests/fixtures/acme-corp`) and snapshot node and edge counts and IDs. Afterwards, diff them; only the intended differences may appear (Step 6 counts drop, Step 7 IDs change).
- No merge to main, tag or release. Each step is pushed to `claude/trusting-davinci-zqw7vj`, and a PR is opened only if the owner asks.
