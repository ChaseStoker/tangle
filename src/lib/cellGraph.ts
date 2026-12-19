/**
 * Cell-level dependencies inside one workbook, for telling a real circular
 * reference (a cell that depends on itself, which Excel warns about) from
 * sheets that merely read each other on different cells.
 *
 * The parser hands over every formula cell with the ranges it reads.
 * `analyzeCells` finds the circular references inside the workbook and, for
 * each formula cell that depends on another workbook, which of the workbook's
 * external reads it depends on, so `circular.ts` can follow loops across files.
 */
import type { CellCheck, CellRef, ExcelTable, ExternalRead } from '../types';

export interface FormulaDeps {
  sheet: string;
  cell: string;
  /** Ranges in this workbook: `{ sheet: 'Jan', range: '$B$3:$B$9' }`. */
  reads: Array<{ sheet: string; range: string }>;
  /** Ranges in other workbooks. */
  external: Array<Omit<ExternalRead, 'sheet' | 'cell'>>;
  /** The range an array formula fills, when more than its own cell. */
  output?: string;
}

/** Links between formula cells this workbook may hold before the check gives up. */
export const MAX_CELL_LINKS = 3_000_000;
/** External reads the formula cells may depend on, summed over cells, before the cross-file check gives up. */
export const MAX_REACH = 3_000_000;
const MAX_CIRCULAR = 200;

export interface Box { c1: number; r1: number; c2: number; r2: number }

function colNumber(letters: string): number {
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

/** A1, $A$1:$B$2, A:A or 1:10 as a box; whole columns and rows are open-ended. */
export function rangeBox(range: string): Box | null {
  const parts = range.replace(/\$/g, '').toUpperCase().split(':');
  if (parts.length > 2) return null;
  const ends = parts.map((p) => /^([A-Z]{0,3})(\d*)$/.exec(p));
  if (ends.some((m) => !m || (!m[1] && !m[2]))) return null;
  const [a, b = a] = ends as RegExpExecArray[];
  const col = (m: RegExpExecArray, open: number) => (m[1] ? colNumber(m[1]) : open);
  const row = (m: RegExpExecArray, open: number) => (m[2] ? Number(m[2]) : open);
  const c1 = col(a, 1), c2 = col(b, Infinity), r1 = row(a, 1), r2 = row(b, Infinity);
  return { c1: Math.min(c1, c2), c2: Math.max(c1, c2), r1: Math.min(r1, r2), r2: Math.max(r1, r2) };
}

function colLetters(n: number): string {
  let s = '';
  for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

/**
 * The cells a structured reference reads, for the cell-level check:
 * Sales[Amount] is that column's data (not its totals row), Sales[[#This Row],[Rate]] and
 * Sales[@Rate] the cell in the formula's row, Sales[#All] the whole table.
 */
export function structuredRanges(table: ExcelTable, spec: string, sourceCell: string): string[] {
  const box = rangeBox(table.ref);
  if (!box || !Number.isFinite(box.r2) || !Number.isFinite(box.c2)) return [table.cells];
  const dataEnd = box.r2 - (table.totalsRows ?? 0);
  let rows: [number, number] = [box.r1 + 1, dataEnd];
  let cols: [number, number] = [box.c1, box.c2];
  let text = spec.trim();
  const sourceRow = rangeBox(sourceCell)?.r1 ?? box.r1;
  if (text.startsWith('@')) { rows = [sourceRow, sourceRow]; text = text.slice(1); }
  const items = text.match(/\[(?:[^\]']|'.)*\]|[^,[\]]+/g)?.map((t) => t.replace(/^\[|\]$/g, '').replace(/'(.)/g, '$1').trim()) ?? [];
  const columnsNamed: number[] = [];
  for (const item of items) {
    const special = item.toLowerCase();
    if (special === '#all') rows = [box.r1, box.r2];
    else if (special === '#data') rows = [box.r1 + 1, dataEnd];
    else if (special === '#headers') rows = [box.r1, box.r1];
    else if (special === '#totals') rows = [Math.min(dataEnd + 1, box.r2), box.r2];
    else if (special === '#this row') rows = [sourceRow, sourceRow];
    else if (item && item !== ':') {
      const i = table.columns?.findIndex((c) => c.toLowerCase() === special) ?? -1;
      if (i === -1) return [table.cells];
      columnsNamed.push(box.c1 + i);
    }
  }
  if (columnsNamed.length) cols = [Math.min(...columnsNamed), Math.max(...columnsNamed)];
  return [`${colLetters(cols[0])}${rows[0]}:${colLetters(cols[1])}${rows[1]}`];
}

export function cellKey(sheet: string, cell: string): string {
  return `${sheet.toLowerCase()}\u0000${cell.replace(/\$/g, '').toUpperCase()}`;
}

/** The formula cells of each sheet, by column, with sorted rows, for finding those inside a range. */
export class CellIndex {
  private bySheet = new Map<string, Map<number, Array<{ row: number; id: number }>>>();
  /** An array formula's output was too big to place cell by cell, so reads of it may be missed. */
  truncated = false;

  /** Adds `id` at every cell of `range` (one cell, or an array formula's output, up to 10,000 cells). */
  add(sheet: string, range: string, id: number): void {
    const box = rangeBox(range);
    if (!box || !Number.isFinite(box.r2) || !Number.isFinite(box.c2)) return;
    if ((box.r2 - box.r1 + 1) * (box.c2 - box.c1 + 1) > 10_000) {
      this.truncated = true;
      return this.add(sheet, `${colLetters(box.c1)}${box.r1}`, id);
    }
    const key = sheet.toLowerCase();
    let cols = this.bySheet.get(key);
    if (!cols) this.bySheet.set(key, (cols = new Map()));
    for (let c = box.c1; c <= box.c2; c++) {
      let rows = cols.get(c);
      if (!rows) cols.set(c, (rows = []));
      for (let r = box.r1; r <= box.r2; r++) rows.push({ row: r, id });
    }
  }

  sort() {
    for (const cols of this.bySheet.values()) for (const rows of cols.values()) rows.sort((x, y) => x.row - y.row);
  }

  /** Calls `visit` with each formula cell in `range` on `sheet`; stops early when it returns false. */
  each(sheet: string, range: string, visit: (id: number) => boolean | void) {
    const cols = this.bySheet.get(sheet.toLowerCase());
    const box = rangeBox(range);
    if (!cols || !box) return;
    // A narrow range looks up its own columns; a wide one walks the columns present
    const columns: Iterable<[number, Array<{ row: number; id: number }>]> = box.c2 - box.c1 < cols.size
      ? (function* () { for (let c = box.c1; c <= box.c2; c++) { const rows = cols.get(c); if (rows) yield [c, rows] as [number, Array<{ row: number; id: number }>]; } })()
      : cols;
    for (const [col, rows] of columns) {
      if (col < box.c1 || col > box.c2) continue;
      let lo = 0, hi = rows.length;
      while (lo < hi) { const mid = (lo + hi) >> 1; if (rows[mid].row < box.r1) lo = mid + 1; else hi = mid; }
      for (let i = lo; i < rows.length && rows[i].row <= box.r2; i++) if (visit(rows[i].id) === false) return;
    }
  }
}

/**
 * Strongly connected components of a graph given as adjacency lists, in
 * reverse topological order: a component comes after every component it
 * reaches. Iterative Tarjan, so long chains do not overflow the stack.
 */
export function stronglyConnected(adjacency: number[][]): number[][] {
  const n = adjacency.length;
  const index = new Int32Array(n).fill(-1);
  const low = new Int32Array(n);
  const onStack = new Uint8Array(n);
  const stack: number[] = [];
  const components: number[][] = [];
  let counter = 0;
  for (let start = 0; start < n; start++) {
    if (index[start] !== -1) continue;
    const work: Array<[number, number]> = [[start, 0]];
    while (work.length) {
      const frame = work[work.length - 1];
      const [v, i] = frame;
      if (i === 0) {
        index[v] = low[v] = counter++;
        stack.push(v);
        onStack[v] = 1;
      }
      const next = adjacency[v];
      if (i < next.length) {
        frame[1]++;
        const w = next[i];
        if (index[w] === -1) work.push([w, 0]);
        else if (onStack[w]) low[v] = Math.min(low[v], index[w]);
        continue;
      }
      work.pop();
      if (work.length) { const parent = work[work.length - 1][0]; low[parent] = Math.min(low[parent], low[v]); }
      if (low[v] === index[v]) {
        const component: number[] = [];
        let w: number;
        do { w = stack.pop()!; onStack[w] = 0; component.push(w); } while (w !== v);
        components.push(component);
      }
    }
  }
  return components;
}

/** A shortest loop from `start` back to itself, staying inside `members`. */
export function loopThrough(adjacency: number[][], start: number, members: Set<number>): number[] {
  const previous = new Map<number, number>();
  const queue = [start];
  for (let q = 0; q < queue.length; q++) {
    const v = queue[q];
    for (const w of adjacency[v]) {
      if (!members.has(w)) continue;
      if (w === start) {
        const path = [v];
        for (let u = v; u !== start; ) { u = previous.get(u)!; path.push(u); }
        return path.reverse();
      }
      if (!previous.has(w)) { previous.set(w, v); queue.push(w); }
    }
  }
  return [start];
}

export function analyzeCells(formulas: FormulaDeps[]): CellCheck {
  const index = new CellIndex();
  const ids = new Map<string, number>();
  formulas.forEach((f, i) => {
    const key = cellKey(f.sheet, f.cell);
    if (ids.has(key)) return;
    ids.set(key, i);
    index.add(f.sheet, f.output ?? f.cell, i);
  });
  index.sort();

  const externalReads: ExternalRead[] = [];
  const ownReads: number[][] = formulas.map((f) => f.external.map((x) => externalReads.push({ sheet: f.sheet, cell: f.cell, ...x }) - 1));

  // f → every formula cell it reads
  const adjacency: number[][] = formulas.map(() => []);
  let links = 0;
  let complete = true;
  outer: for (let i = 0; i < formulas.length; i++) {
    const seen = new Set<number>();
    for (const { sheet, range } of formulas[i].reads) {
      index.each(sheet, range, (j) => {
        if (seen.has(j)) return;
        seen.add(j);
        adjacency[i].push(j);
        if (++links > MAX_CELL_LINKS) return false;
      });
      if (links > MAX_CELL_LINKS) { complete = false; break outer; }
    }
  }
  if (!complete) return { circular: [], externalReads, externalReach: new Map(), complete };

  const components = stronglyConnected(adjacency);
  const circular: CellRef[][] = [];
  const reachOf = new Int32Array(formulas.length).fill(-1); // component index
  // What each component depends on outside the workbook. A running total over
  // external cells makes these grow with every row, so the sum is capped.
  const reach: number[][] = [];
  let reachTotal = 0;
  let reachComplete = true;
  components.forEach((component, ci) => {
    for (const v of component) reachOf[v] = ci;
    const loops = component.length > 1 || adjacency[component[0]].includes(component[0]);
    if (loops && circular.length < MAX_CIRCULAR) {
      const start = component.reduce((best, v) => (v < best ? v : best), component[0]);
      circular.push(loopThrough(adjacency, start, new Set(component)).map((v) => ({ sheet: formulas[v].sheet, cell: formulas[v].cell })));
    }
    if (!reachComplete) return;
    // Components that come earlier are the ones this one reads
    const set = new Set<number>();
    for (const v of component) {
      for (const x of ownReads[v]) set.add(x);
      for (const w of adjacency[v]) {
        const other = reachOf[w];
        if (other !== ci && other !== -1 && reach[other] !== reach[ci]) for (const x of reach[other]) set.add(x);
      }
    }
    reachTotal += set.size * component.length;
    if (reachTotal > MAX_REACH) { reachComplete = false; return; }
    reach.push([...set]);
  });

  const externalReach = new Map<string, number[]>();
  if (reachComplete) {
    formulas.forEach((f, v) => {
      const list = reach[reachOf[v]];
      if (list.length > 0) externalReach.set(cellKey(f.sheet, f.cell), list);
    });
  }
  complete = reachComplete && !index.truncated;
  return { circular, externalReads, externalReach, complete };
}
