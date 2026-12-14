<p align="center">
  <img src="src-tauri/icons/icon.png" alt="Tangle" width="128" />
</p>

<h1 align="center">Tangle</h1>

<p align="center">
  Visualize references within and between Excel files as an interactive node graph.
</p>

<p align="center">
  <strong><a href="https://bizbrf.github.io/tangle">▶ Try it in your browser</a></strong> · <a href="https://github.com/bizbrf/tangle/releases/latest/download/Tangle-Setup.exe">Download for Windows</a> · <a href="#3-run-from-source">Run from source</a>
</p>

<p align="center">
  <a href="https://github.com/bizbrf/tangle/actions/workflows/ci.yml">
    <img src="https://github.com/bizbrf/tangle/actions/workflows/ci.yml/badge.svg" alt="CI" />
  </a>
  <a href="https://github.com/bizbrf/tangle/blob/main/LICENSE">
    <img src="https://img.shields.io/github/license/bizbrf/tangle" alt="License" />
  </a>
  <a href="https://github.com/bizbrf/tangle/releases/latest">
    <img src="https://img.shields.io/github/v/release/bizbrf/tangle" alt="Release" />
  </a>
</p>

---

![Example multi-workbook dependency graph](screenshots/16-acme-corp-v2-realistic.png)

*Example: a multi-workbook financial model. [Try the live app](https://bizbrf.github.io/tangle).*

## Why Tangle?

- Excel workbooks grow into tangled webs of cross-sheet and cross-file references that are invisible in Excel itself
- Tangle makes these hidden dependencies visible as an interactive graph
- Runs entirely in your browser — your files never leave your machine
- Free, open source, no account required

## Features

- 📊 Visualize sheet-to-sheet and file-to-file references as an interactive graph
- 🔍 Click any node or edge to see formula details
- 📁 Drag-and-drop multiple `.xlsx` files
- 🗄️ Access databases (`.accdb`, `.mdb`): tables, linked tables and saved queries, with the flows between them
- 🔀 Sheet and file-level views, left-right or top-bottom, with several layout styles
- 🎯 Focus mode — isolate a sheet and its neighbors
- 🙈 Hide/show workbooks to reduce clutter
- 🔎 Search sheets, workbooks, named ranges and tables
- 🧭 Trace the paths between two sheets and step through circular references
- 📈 Graph statistics, edge tooltips and PNG export
- ♻️ Files come back after a refresh (saved in this browser only)
- 🎨 Light and Dark glass themes that follow your system, plus Refined / Dense / Cinematic — cycle with `Ctrl+\`
- 🌐 Works in any modern browser — no install needed
- 💻 Optional Windows desktop app via Tauri
- 🔒 Client-side processing — workbook bytes are stored locally for session restoration

## Themes

Tangle ships with five swappable visual themes. It starts in Light or Dark to match your system. Cycle them with the moon button in the toolbar, or press <kbd>Ctrl</kbd>+<kbd>\</kbd> (<kbd>Cmd</kbd>+<kbd>\</kbd> on macOS). Your choice persists across reloads.

| Theme | Best for | Notes |
|---|---|---|
| **Light** / **Dark** | Daily use | Translucent glass panels floating over a full-bleed canvas. The default. |
| **Refined** | A darker, denser look | Original polished dark theme — curved edges, dot grid. |
| **Dense** | Power users on big graphs | Mono-forward typography, sharper corners, orthogonal edges. |
| **Cinematic** | Demos & screenshots | Starfield background, floating glass panels, blue-shifted palette, gentle pulse on selected node. |

Cinematic respects `prefers-reduced-motion` — animations collapse to near-instant when the OS asks for less motion.

## What it does

Drop `.xlsx` files into Tangle and instantly see how sheets reference each other. Every cross-sheet and cross-file formula becomes a visible edge in an interactive graph — making it easy to understand complex spreadsheet dependencies at a glance.

- **Cross-sheet references** — `Sheet1!A1`, `'Sheet Name'!A1:B2`
- **Cross-file references** — `[Workbook.xlsx]Sheet!A1`, `'[File Name.xlsx]Sheet'!A1`
- **No data leaves your machine** — everything is parsed and rendered client-side

## Quick start

1. Open **[bizbrf.github.io/tangle](https://bizbrf.github.io/tangle)** in your browser.
2. Drag one or more `.xlsx` files onto the left panel — or click the upload zone to browse.
3. The graph builds instantly. Every sheet becomes a node; every cross-sheet or cross-file formula becomes an edge.
4. Click any node or edge to open the detail panel and inspect formulas, cell references, and workload metrics.

## Using the graph

### Layout modes

Switch between two views using the toolbar at the top of the graph canvas:

- **Graph** — every sheet is its own node. Good for exploring a single workbook or a small multi-file set.
- **Overview** — one node per uploaded file; only cross-file edges are shown. Use this when you have many sheets and want the high-level picture first.

Either view can run left → right or top → bottom. **⟳ Reorganize** switches the layout style: Layered (the default), Classic, Fruchterman-Reingold (force-directed) or Radial.

### Edge colors

Each edge is color-coded by the kind of reference it represents:

| Color | Meaning |
|-------|---------|
| Red / coral | Cross-sheet reference within the same workbook |
| Indigo / blue-purple | Cross-file reference between two uploaded workbooks |
| Amber / orange | Reference to an external file not uploaded |
| Emerald / green | Named range reference |
| Violet / purple | Excel table reference |
| Cyan | An Access query reads a table or query |
| Pink | An Access action query (append, update, delete, make-table) writes a table |

Edge thickness scales with reference count — a thicker edge means more formulas share that connection. A number badge on an edge shows the exact count when greater than 1.

### Focus mode

Focus mode narrows the graph to a single node's neighborhood so you can trace dependencies without distraction.

1. Click any node to select it, then open the detail panel (it appears on the right).
2. Click the **Focus** button in the detail panel to enter focus mode centered on that node.
3. Use the **hop-depth slider** (1–3) to expand how many hops away from the selected node remain visible.
4. Use the **direction toggle** to control which connections are shown:
   - **Upstream** — what does this sheet depend on?
   - **Downstream** — what depends on this sheet?
   - **Both** — show the full neighborhood in both directions
5. All other nodes and edges dim; only the neighborhood stays highlighted.
6. Click the canvas background or press Escape to exit focus mode.

### Filtering edges

Use the Edge Kind filter controls (in the graph toolbar) to show or hide specific edge types:

- Toggle each color (red / indigo / amber / emerald / violet) independently to hide edge kinds you don't care about.
- The **Cross-File Only** preset hides all within-workbook edges, leaving only the inter-file connections — useful when you have many sheets and want the high-level cross-file picture.

### File panel controls

The left panel lists every uploaded file. Click the chevron next to a file name to expand the sheet list; each sheet shows a reference count badge.

Hover over any file row to reveal three icon buttons:

- **Eye** — hide or show that file's nodes in the graph without removing the file. Use this to temporarily declutter the canvas.
- **Crosshair** — pan and zoom the graph canvas to that file's nodes so you can locate them instantly.
- **X** — remove the file entirely from the session.

## Sheet detail panel

Clicking any node opens a detail panel on the right side of the canvas. The panel shows:

- **Workload grid** — total formulas, within-sheet refs, cross-sheet refs, and cross-file refs for that sheet.
- **Edge kind breakdown** — count of references per category (cross-sheet, cross-file, external, named range, table).
- **Formula list** — the actual cell addresses and formula text for every reference on the selected edge (click an edge to populate this).
- **Quick actions** — **Focus** to enter focus mode centered on this node, and **Hide** to remove the node from view without deleting the file.

The `f(x)` badge on a node indicates it contains formulas.

## Ways to use Tangle

### 1. Web app (easiest)

Open **[bizbrf.github.io/tangle](https://bizbrf.github.io/tangle)** — no install, no sign-up, works in any modern browser. Your files stay on your machine; nothing is uploaded.

### 2. Windows desktop app

Download the latest installer — no dependencies required.

- **[Tangle-Setup.exe](https://github.com/bizbrf/tangle/releases/latest/download/Tangle-Setup.exe)** — recommended (NSIS installer)
- **[Tangle-Setup.msi](https://github.com/bizbrf/tangle/releases/latest/download/Tangle-Setup.msi)** — MSI format

### 3. Run from source

Requires Node.js 20.19 or later (CI uses 24).

```bash
git clone https://github.com/bizbrf/tangle.git
cd tangle
npm ci
npm run dev
```

Open [http://localhost:5173](http://localhost:5173) in your browser.

To build the desktop app from source, you also need [Rust](https://rustup.rs/):

```bash
npm run tauri:build
```

The installer will be at `src-tauri/target/release/bundle/nsis/`.

## Tech stack

| Layer | Technology |
|-------|-----------|
| UI | React 19, TypeScript, Tailwind CSS v4 |
| Graph | React Flow (@xyflow/react v12), Dagre |
| Excel parsing | SheetJS (xlsx) — client-side only |
| Access parsing | mdb-reader — client-side only |
| Desktop | Tauri v2 (Rust + WebView2) |
| Build | Vite 7 |

## Development

Before opening a pull request, run `npm run lint`, `npm run typecheck` and `npm test`; `npm run test:e2e` runs the browser tests. [AGENTS.md](AGENTS.md) is the guide for contributors, people and agents alike: the layout, the rules the tests enforce, and how releases are made. [docs/under-the-hood.md](docs/under-the-hood.md) walks through the code for newcomers.

## Security & data privacy

Tangle parses workbook data locally. Uploaded workbook bytes can remain in IndexedDB after closing or refreshing the app, and theme preferences are stored in localStorage. Use **Clear all** or remove individual workbooks to request deletion from the app's local storage. On a shared device, also clear the site's storage (or the desktop WebView's app data as appropriate). See **[SECURITY.md](SECURITY.md)** for the storage lifecycle, limitations and security considerations.

## License

MIT
