# How Tangle works

A short tour of the code for someone opening it for the first time. [AGENTS.md](../AGENTS.md) has the rules the code follows; this page explains the shape.

## The big picture

Tangle is a single-page React app with no server. Everything happens in the browser (or in the Windows app, which is the same web page inside a Tauri window):

```
 files you drop
      │
      ▼
 parse ──────────► WorkbookFile[]  (sheets, formulas, references, names, tables)
 src/lib/parser.ts, accessParser.ts
      │
      ▼
 build the graph ► nodes (sheets) and edges (links between them)
 src/lib/graph.ts
      │
      ▼
 lay it out ─────► x/y positions: islands, focus columns, or another layout
 src/lib/islands.ts, focus.ts, graph.ts
      │
      ▼
 draw it ────────► React Flow canvas, Matrix grid, side panels
 src/components/Graph/
```

A copy of each file's bytes is kept in the browser's IndexedDB (`src/lib/storage.ts`), so the files come back after a refresh.

## Where things live

```
src/
  App.tsx              holds the list of loaded workbooks; saves and restores them
  main.tsx             mounts the app
  types.ts             the shared data types (WorkbookFile, SheetReference, ...)
  lib/                 the core, plain TypeScript with no React
    importFile.ts      picks the Excel or Access reader by file extension
    parser.ts          Excel: reads formulas with SheetJS and finds every reference in them
    workbookParts.ts   Excel: reads the parts SheetJS skips (tables, external links, shared formulas)
    accessParser.ts    Access: tables, linked tables and queries, and which tables each query reads or writes
    graph.ts           turns workbooks into nodes and edges; the Classic, Layered, force and Radial layouts
    islands.ts         the default layout: one island per workbook, sheets in the order data flows
    focus.ts           focus mode: inputs in columns on the left, readers on the right
    matrix.ts          the who-reads-whom grid
    pathfinder.ts      paths between two sheets, and sheet loops
    cellGraph.ts       cell-level dependencies inside one workbook, found while parsing
    circular.ts        circular references: cells that depend on themselves, across workbooks too
    storage.ts         the IndexedDB copies of your files
  components/
    FilePanel/         the sidebar: upload, file list, hide, locate, remove
    Graph/             the canvas and everything floating on it
      GraphView.tsx    the main screen: owns view state and wires the pieces together
      Toolbar.tsx      header, tabs, search, view options
      SheetNode.tsx    a sheet capsule;  WeightedEdge.tsx  a link
      DetailPanel.tsx  the right-hand pane for a selected sheet or link
      StatsPanel.tsx   the right-hand pane when nothing is selected
      MatrixView.tsx   the Matrix tab
      edge-helpers.ts  every link kind's name and color
  themes/              Light and Dark, as CSS variables
src-tauri/             the Windows desktop wrapper (Rust, mostly config)
tests/
  unit/                Vitest tests for the core
  e2e/                 Playwright tests that click through the real app
  fixtures/            sample workbooks, from tiny edge cases to real actuarial models
  golden/              recorded output that tests compare against
```

The arrows only point one way: `components` use `lib`, `lib` uses `types`, and `lib` never imports React. A test (`tests/unit/layers.test.ts`) fails if that rule breaks, which keeps the core easy to test on its own.

## Step by step: dropping a file

1. **Read the bytes.** `FilePanel` (or a drop anywhere on the window) skips Excel lock files (`~$Book.xlsx`) and hands each other file to `parseFileFromBuffer` in `importFile.ts`, which refuses bytes that aren't really a workbook.
2. **Find the references.** For Excel, `parser.ts` walks every formula, strips out text in quotes, and matches references like `Sheet2!A1`, `'My Sheet'!B4`, `[Other.xlsx]Data!C1`, named ranges and table references (`Sales[Amount]`). External links stored as `[1]Sheet!A1` are resolved to real file names from the workbook's link parts. For Access, `accessParser.ts` rebuilds each query's SQL and reads which tables it uses.
3. **Name it.** `planImport` drops a file that is already loaded byte for byte and lets a changed version replace the loaded one. `resolveImportedWorkbooks` gives a second, different file of the same name added in the same upload a unique name (`Model (2).xlsx`).
4. **Store it.** `App.tsx` adds it to the `workbooks` list and saves the bytes with `saveFile`.
5. **Build the graph.** `GraphView` calls `buildGraph`, which makes one node per sheet and one edge per pair of sheets that reference each other, counting the formulas behind each edge and tagging its kind (cross-sheet, cross-file, external, named range, table, Access read or write). References to files you didn't load become external nodes.
6. **Lay it out.** The islands layout groups sheets by workbook and orders them so data flows left to right. The same input always gives the same positions.
7. **Draw it.** React Flow draws the nodes and edges. Statistics, sheet loops and paths are all computed from those same edges, so the numbers always match the picture. Circular references are checked cell by cell instead (`circular.ts`), because two sheets can read each other without any cell depending on itself.

## Where to look when something is wrong

| Symptom | Start in |
| --- | --- |
| A link is missing or wrong | `src/lib/parser.ts` (`extractReferences`); add a fixture that shows it |
| An Access query links to the wrong table | `src/lib/accessParser.ts` (`sqlSources`) |
| Sheets in the wrong place | `src/lib/islands.ts`, or `focus.ts` in focus mode |
| Wrong counts in Statistics or Matrix | `src/lib/graph.ts` (`buildGraph`), then `matrix.ts` |
| A file doesn't come back after refresh | `src/lib/storage.ts` and the restore code in `App.tsx` |
| Something looks off in one theme | `src/themes/themes.ts` |

## Tests

- `npm test` runs the unit tests in a few seconds. The golden files in `tests/golden/` record the full graph for every fixture, so any change to the output shows up as a diff you can read.
- `npm run test:e2e` drives the real app in Chromium, Firefox and WebKit.
- `tests/fixtures/models/` has realistic multi-file models (a three-statement model, a 26-file consolidation, actuarial reserving, a budget). Drop one of those folders onto the app to try things by hand.
