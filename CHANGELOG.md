# Changelog

All notable changes to Tangle will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/),
and this project adheres to [Semantic Versioning](https://semver.org/).

## [2.0.1] - Unreleased

### Added

- **Access databases.** Drop `.accdb` or `.mdb` files to see their tables, linked tables and saved queries as a graph. Each query links to what it reads (FROM and JOIN tables, other queries, subqueries, UNION parts, `DLookUp`-style functions) and action queries link to the table they change, in their own colors. Linked tables connect to the Access file, Excel sheet, CSV or ODBC source they come from, so a front end, its back end and the workbooks it links load as one graph. Click a query to read its SQL.
- **Glass layout, with Light and Dark themes.** The canvas fills the window and the controls float over it as translucent panels:
  - The workbook sidebar slides away behind a button at the top left, and remembers whether you left it open.
  - The header holds the title, a summary of what is shown, Graph and Matrix tabs, the layout tools, a Statistics button and an always-visible search field.
  - The right-hand pane shows the selected sheet's details, or Statistics when nothing is selected. A selected sheet that the pane would cover slides into view, and fitting the graph leaves room for the pane and the sidebar.
  - Light and Dark follow the system setting until you pick a theme.

- **Workbook islands.** Each workbook's sheets sit together on one island, laid out left to right in the order data flows, with external files on dashed islands of their own:
  - Sheets are compact capsules. Hovering one peeks at its workbook and link counts; clicking opens a small card with **Focus** and **Close**, and the full details in the right-hand pane.
  - Links rest in a quiet neutral colour and light up in their kind's colour around the selection.
  - Fitting the graph no longer zooms in past 125%.
  - **Reset** in the layout menu returns to islands; the older layouts are still under the same menu.

- **Matrix tab, in place of Overview.** A who-reads-whom grid: one row and one column per sheet, a filled cell where the row reads from the column, coloured by link kind and labelled with its reference count. Rows sort by workbook, by number of links or by depth; hovering traces the row and column; clicking a cell shows that link's formulas in the right-hand pane; dashed rings mark circular references. Links built from old `view=overview` addresses open the Graph tab.

- **Focus columns.** Focusing a sheet moves the sheets that feed it into columns on its left and the sheets that read from it into columns on its right, one column per step, and parks unconnected sheets underneath. The focus bar picks **Neighbours**, **Two steps** or **Everything**, **Back** returns to the sheet focused before, and **Exit focus** or Escape animates the graph back. This replaces the hop slider and direction toggle.

- **Closer to the design prototype.**
  - The workbook sidebar now starts closed, so the graph gets the whole window, and files dropped anywhere in the window load as if dropped on the sidebar.
  - Selecting a sheet fades the sheets and islands it has no link with, and its links stay solid in their kind's colour instead of animating.
  - The right-hand pane reads like the prototype: Statistics shows links by kind, the busiest and most depended-on sheets (click to select them), external files, named ranges, circular references and hidden workbooks; a selected sheet shows Formulas, Feeds and Reads from, where its formulas point, and the sheets it reads from and feeds, each a link.
  - Islands put the biggest workbook first among equals and each external file just before the workbook that reads it, so its link no longer crosses other islands. Links between islands are plain curves; only sheets on one island arc over each other.
  - Layout, direction, auto-fit and PNG export share one **View options** menu. The Query reads and Query writes filters only appear when Access files are loaded, and the bottom bar is one hint plus the link kinds these files have.
  - Focus shows the longest chain of links through the focused sheet along the bottom, from first input to last output; click a step to focus it.
  - A selected link reads as a sentence ("Income reads Assumptions") with its reference count, kind and formulas. In Matrix, Statistics adds the sheet that reads the most, the heaviest link and the sheets nothing reads.
  - Sheet capsules are a little wider, large formula counts are shortened (45.4k), and a cut-off name shows in full on hover.
  - Big models stay readable. Islands are packed into rows that match the window's shape, so fitting the graph draws the sheets larger. Once there are more than 24 links, links rest thin and light, and hovering a sheet lights its own links and fades the rest.

### Fixed

- **Show Paths follows the direction data flows and answers at once.** It used to walk every path in both directions, which froze the app for over 10 seconds on a 40-sheet model and lit up sheets that only share an input. It now shows the sheets on the way from one selected sheet to the other (or back), in linear time.
- **Loops are cut where an analyst would cut them.** When sheets read each other, the graph, the Matrix's depth order and the focus chain now treat the link with the fewest references as the one that closes the loop, instead of whichever sheet's name sorts first. In a three-statement model, Income Statement now comes before Balance Sheet.
- **Fewer crossing links.** Sheets inside each island column, and inside each focus column, are ordered to keep their links from crossing (26% fewer crossings in the three-statement model, 53% fewer in a focus on Chain Ladder). Islands also try an order where each workbook follows the workbooks it reads, and use it when it is clearly tidier (actuarial model: 38% fewer crossings).
- **A selected sheet loop lights only its own links,** not every link between two of its sheets.
- **Links the parser missed or invented**, found in a review with ten Excel users' models:
  - A table in another workbook (`[1]!Sales[Amount]`) links to that table's sheet, and its table node sits in the workbook that owns it.
  - A name built on other names (`TotalLoad = OffBal*(1+ExpenseLoad)`), on another workbook's name (`Base = [1]!BaseRate`) or a LAMBDA called like a function (`RatePremium(B5,I5)`) links to every sheet it reaches.
  - `INDIRECT("'Plant 1'!B4")` links to the address in its text. An INDIRECT whose address is built at run time is counted as "not followed" on the sheet and in Statistics.
  - `#REF!B4` is no longer drawn as a sheet called REF. Broken references are counted on the sheet and in Statistics.
  - "Refs within the sheet" counts plain references such as `SUM(B3:B5)`, not only `Sheet!A1` written out.
- **Circular references mean what they mean in Excel.** The warning lists cells that depend on themselves, on one sheet, across sheets or across loaded workbooks, as a chain of cells (`'Debt Schedule'!E6 → E9 → E8 → E6`). Sheets that only read each other on different cells are listed apart as sheet loops, with a neutral badge when there is nothing else. Before, every sheet loop was called a circular reference, and a loop of cells on one sheet was missed.
- **Files restore after reload in development builds too.** Under React StrictMode the restore was always skipped.
- **Removing or clearing files is reliable.** A stale file list could delete saved files you hadn't removed, and an upload made while files were restoring could be overwritten.
- **Storage problems are shown, not swallowed.** If a file can't be saved, removed or restored (for example, storage is full), the file panel says which one. One unreadable saved file no longer blocks the others.
- **Clicking a node keeps your zoom.** Auto-fit used to rerun on every selection, snapping the view back to fit-all and moving nodes under the pointer. This was also the root cause of the intermittent E2E-31/32 failures.
- **No more user-drawn edges.** Dragging between node handles could add an edge with no reference behind it.
- **Reference counts are no longer inflated.** Structured table references (`Table[[#Headers],[Col]]`) and spill references (`Sheet!A1#`) were each counted twice per formula; a 3D reference and a plain reference to the same sheet were counted separately.
- **3D references include every sheet in the range.** `SUM(Jan:Dec!B5)` now links to each sheet from `Jan` to `Dec` in workbook order, not only the first and last.
- **Excel tables are read.** Structured references like `GL[Amount]` now link to the table's sheet.
- **Sheets named like cells (`Q1`, `M01`, `FY24`) stay themselves.** Filled formulas such as `SUM(Q1:Q4!C12)` no longer turn into references to invented sheets `R1`, `S1`... With monthly sheets `M01` to `M36` that flood of invented sheets made the graph take minutes to build.
- **Quoted 3D references cover every sheet in the span.** `SUM('Month 01:Month 36'!C5)` was read as one sheet named `Month 01:Month 36`.
- **Names that point into another workbook link to it.** A name like `LOB` defined as `[Assumptions.xlsx]Control!$B$5` no longer becomes a local sheet called `[1]Control`.
- **External names link across files.** `[Reserving-Model.xlsx]!TotalIBNR` now links to the sheet the name points at.
- **Names defined by formulas link to the sheets they read.** A name like `OFFSET(Ledger!$B$2,0,0,COUNTA(Ledger!$A:$A)-1,1)` no longer becomes a sheet called `OFFSET(Ledger`; it links to `Ledger`, and to every sheet a formula such as `'Balance Sheet'!$I$14+Debt!$B$3` reads. A constant name (`0.035`) adds no reference and no empty sheet node.
- **Sheet-scoped names resolve to their own sheet.** When several sheets each define `MonthNum`, a formula uses its own sheet's definition, and `Jan!MonthNum` from another sheet uses Jan's. Each scope gets its own name node, labelled like `Jan!MonthNum`.
- **Every external link is read,** not only the first 20.
- **Circular references across files are found when a formula spells the file name differently** (case, or no extension). Cycles now follow the graph as shown, including hidden files and the overview.
- **Choosing a layout keeps your selection.** Picking another layout used to rebuild the graph, snapping nodes into place and clearing the selected node.
- **Highlights agree.** With search and a cycle both active, edges could stay lit while their nodes were dimmed.
- **Colors agree.** The minimap and detail panel now color uploaded files and unresolved sheets the same way as the canvas.
- E2E-31 / E2E-32 use Playwright's `modifiers: ['Shift']` for an atomic shift-click.
- Dense theme's `MiniMap` and `Legend` overlays now lift above the bottom hotkey strip instead of overlapping it.

### Changed

- A second copy of a file is labelled `Budget (2)` in the graph instead of `Budget_a1b2c3`.
- Edge kinds use one set of names everywhere: the same-workbook kind is "Cross-sheet" (was "Internal" in some places and "Same workbook" in others).
- The desktop app reports the same version as the web app (it said 1.2.0).
- Releases are published when the owner pushes a version tag, not on every push to `main`. The release adds `SHA256SUMS.txt` next to the installers. CI runs on Node 24.
- `AGENTS.md` is the one guide for contributors, people and agents alike. Tests now enforce its rules on layers, versions and graph output (`tests/golden/graph.txt`).

### Security

- SheetJS upgraded from 0.18.5 to 0.20.3 (prototype pollution CVE-2023-30533, ReDoS CVE-2024-22363). Fixed releases are only published on the SheetJS CDN, so the dependency is pinned to that tarball by integrity hash.
- Development and build dependencies updated within their ranges; `npm audit` reports no vulnerabilities.

### Removed

- **The Refined, Dense and Cinematic themes.** The glass Light and Dark themes replace them. A saved choice of one of them falls back to Light or Dark to match the system.
- Unused code paths with no UI: the grouped/by-table layouts and cluster nodes, layout reorganize/randomize helpers, the standalone structured-reference resolver, rename and topological-sort helpers. The README no longer mentions a "Grouped" layout.
- The filename sanitizer. Names are never written to disk, so it only served to make duplicate names unique.
- Docs that described removed code or past plans: `CONTRIBUTING.md` (folded into the README and `AGENTS.md`), `docs/architecture.md`, `docs/system-design-review.md`, the pull request template and the separate Copilot and Gemini instruction files.

## [2.0.0] - 2026-04-25

### Added — Theme system

- Three swappable visual themes with `Ctrl+\` (or `Cmd+\`) to cycle, plus a moon-icon switcher in the toolbar:
  - **Refined** — original polished dark theme, curved edges, dot grid (default).
  - **Dense** — mono-forward typography, sharp corners, orthogonal edges, denser line grid for power users.
  - **Cinematic** — full-bleed starfield with floating glass panels, blue-shifted palette, gentle pulse on the selected node (respects `prefers-reduced-motion`).
- Theme choice persists across reloads via `localStorage` (`tangle.theme`).
- Per-theme CSS custom properties on `:root[data-theme="..."]` — every color is a token; adding a fourth theme is a CSS-only change.
- `alpha(color, pct)` helper using `color-mix(in srgb, …)` so transparency math works on top of CSS variables.

### Added — Graph features (since 1.2.0)

- **PNG export** — toolbar button writes a timestamped, 2× resolution image of the current viewport.
- **Node search** — `Ctrl+F` or `/` to fuzzy-search by sheet, workbook, named range, or table; matched nodes stay vivid while non-matches dim.
- **Circular reference warnings** — toolbar badge surfaces detected cycles; click a cycle to fit-view its nodes and highlight the loop.
- **Stats panel** — workbook/sheet/formula counts, edge breakdown by kind, busiest sheets.
- **Edge hover tooltips** — source → target, edge kind, ref count, first cell ranges, first formula.
- **Click-to-navigate** — clicking sheet names in the detail panel pans to and selects that node.
- **IndexedDB persistence** — uploaded files survive page refresh; "Clear all" button; restored banner on revisit.
- **Path tracing** — Shift-select two nodes and click "Show paths" to highlight every route between them up to depth 5.
- **Acme Corp test fixtures** — 7-workbook financial model with realistic corporate patterns (22 sheets, named ranges, tables, cross-file refs).

### Fixed (since 1.2.0)

- Quoted sheet names with apostrophes — formula regex handled escaped quotes incorrectly in 4 places.
- String-literal false positives — formulas like `="A1"` were being parsed as references; `maskStringLiterals()` now strips literals before regex passes.
- Named-range shadowing — references to a name shadowing a function were misclassified.
- Radial layout infinite loop on cyclic graphs — BFS now visits each node once.
- Hex-alpha appended to CSS var strings (`${var}33`) — produced silently invalid CSS, hiding hover/path/cycle glow effects on three components.
- Side effect inside `setWorkbooks` updater — `removeFile` was called twice under React 19 StrictMode; now scheduled outside the pure updater.
- IndexedDB errors swallowed — `saveFile`/`loadAllFiles`/`removeFile`/`clearAllFiles` now log via `console.warn` and surface a "Could not restore previous files" banner when restore fails.
- Batch upload no longer drops the entire batch when one file fails to parse; failed file names are reported.

### Changed

- `edgeAccentColor()` and `edgeRestColor()` now return CSS-var references instead of literal hex/rgba — edges automatically retint when the theme changes.
- `WeightedEdge` and `SheetNode` are now `React.memo`-wrapped so unaffected items skip re-render on selection events.
- `SheetNode` collapsed from four near-identical render branches into a single shell driven by a `NODE_ACCENT` lookup.
- `Theme` interface trimmed to fields actually consumed at runtime (`canvas`, `edge.type`); typography, node radii, and chrome behaviour live in CSS variables now.
- `selectedNodeIds` state collapsed — derived from `selectedNodes` via memo so the three representations of selection stay in sync.
- CI workflows consolidated into a single `ci.yml` with `needs:` dependencies (no more cross-workflow artifact passing).
- 339 unit tests + 4 new theme E2E tests (theme cycle, hotkey, persistence, reduced-motion).

### Breaking

- `edgeRestColor()` returns a `color-mix(...)` string instead of `rgba(...)`. Visual output is equivalent, but downstream consumers that match on the `rgba(` prefix must update.
- `Theme` interface no longer carries `font`, `node`, `chrome`, or `edge.animated` fields. Forks that read those should migrate to CSS variables on `:root[data-theme="..."]`.

### Migration notes

If you have a fork that relied on the v1 color helpers:

- `${C.accent}33` style hex-alpha concatenation no longer works — `C.*` are CSS-var strings. Use `alpha(C.accent, 20)`.
- Color tokens are defined in `src/components/Graph/constants.ts`; per-theme palettes are in `src/index.css`.

## [1.2.0] - 2026-03-06

### Added

- Graph Reorganizer for on-demand deterministic layout reflow
- External file naming integrity with sanitization, collision handling, and display/storage separation
- Graph Controls redesign with improved grouping reliability
- Resizable left panel for file list
- Table reference tests (PARSE-12, PARSE-13, GRAPH-09)
- Comprehensive unit test pass covering graph helpers, edge helpers, and parser branches
- E2E modernization with cross-browser coverage, failure artifacts, and new test scenarios
- CONTRIBUTING.md with contributor guide
- GitHub issue and PR templates
- Architecture documentation
- SECURITY.md with data flow diagrams
- CHANGELOG.md backfilled from v1.0.0

### Changed

- README overhauled with live demo link, download links, and usage options
- CI steps reordered for faster failure feedback
- GraphView.tsx refactored into focused modules

### Fixed

- Structured formula reference resolution, cycle detection, and rename support
- Parser regex for hyphens and apostrophes in sheet names
- Edge ID safety for special characters
- Button accessibility attributes

## [1.1.0] - 2026-02-28

### Added

- CI/CD pipeline with GitHub Actions (lint, typecheck, unit tests, E2E tests, build)
- GitHub Pages auto-deployment of live demo
- Tauri desktop installer build (Windows .exe and .msi) attached to GitHub releases
- Auto-versioning: package.json version → git tag → GitHub release
- CI badge in README

### Changed

- README rewritten as a full user tutorial

### Fixed

- Use `VITE_PAGES` env var for base path instead of `GITHUB_ACTIONS` (which broke Tauri builds)
- Stable installer filenames for permanent download links
- Release created as draft until installer is attached

## [1.0.2] - 2026-02-27

### Added

- Vitest test infrastructure with coverage reporting
- Playwright E2E test suite (upload, interaction, detail panel, error handling)
- Parser unit tests (PARSE-01 through PARSE-11)
- Graph unit tests (GRAPH-01 through GRAPH-07)
- Excel test fixture generator and seven `.xlsx` fixture files
- Tables toggle with intermediate table nodes in graph
- `ExcelTable` type and `extractTables` parser

## [1.0.1] - 2026-02-25

### Fixed

- Overview nodes showing sheet count instead of file name
- README links updated for new GitHub username

## [1.0.0] - 2026-02-25

### Added

- Excel (`.xlsx`) file parsing with SheetJS
- Cross-sheet reference detection (`Sheet!A1`, `'Sheet Name'!A1:B2`)
- External file reference detection (`[Workbook.xlsx]Sheet!A1`)
- Named range and named range node toggle
- Interactive graph visualization with React Flow
- Drag-and-drop and click-to-browse file upload
- Three layout modes (left-right, top-bottom, grouped)
- File-level overview layout mode
- Edge kind filter with toggles and cross-file preset
- Highlight file in graph with locate button
- Per-file collapse to single node
- Hide/show file toggle
- Focus mode with hop-depth slider for neighborhood filtering
- Upstream/downstream direction toggle for focus mode
- Cluster view with workbook bounding boxes
- Detail panel for node and edge inspection
- Tauri v2 desktop app (Windows)

[2.0.1]: https://github.com/bizbrf/tangle/compare/v2.0.0...HEAD
[2.0.0]: https://github.com/bizbrf/tangle/compare/v1.2.0...v2.0.0
[1.2.0]: https://github.com/bizbrf/tangle/compare/v1.1.0...v1.2.0
[1.1.0]: https://github.com/bizbrf/tangle/compare/v1.0.2...v1.1.0
[1.0.2]: https://github.com/bizbrf/tangle/compare/v1.0.1...v1.0.2
[1.0.1]: https://github.com/bizbrf/tangle/compare/v1.0.0...v1.0.1
[1.0.0]: https://github.com/bizbrf/tangle/releases/tag/v1.0.0
