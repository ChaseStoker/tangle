/**
 * Circular references as Excel means them: a cell that depends on itself,
 * through any number of cells, sheets and loaded workbooks. Sheets that read
 * each other on different cells are not circular; pathfinder's `detectCycles`
 * finds those sheet loops.
 */
import type { CellRef, ExternalRead, WorkbookFile } from '../types';
import { CellIndex, MAX_CELL_LINKS, cellKey, loopThrough, stronglyConnected, structuredRanges } from './cellGraph';
import { namedRangeOf, workbooksNamed } from './graph';

export interface CircularCell extends CellRef {
  /** The workbook's unique name (WorkbookFile.name). */
  workbook: string;
}

export interface CircularReference {
  /** The loop: each cell reads the next, and the last reads the first. Across workbooks, only the cells that read another workbook are listed. */
  cells: CircularCell[];
  crossFile: boolean;
}

export interface CircularResult {
  circular: CircularReference[];
  /** Workbooks too big to check cell by cell; a loop through them may be missed. */
  unchecked: string[];
}

/**
 * The sheets and ranges an external read covers: a range, a 3D span of
 * sheets, every target of a name, or a table's selected cells. A name can
 * point into a third workbook; those ranges carry that workbook's name as
 * written in the link.
 */
function remoteRanges(target: WorkbookFile, x: ExternalRead): Array<{ workbook?: string; sheet: string; range: string }> {
  // A 3D span covers every sheet between its ends, in the workbook's order
  if (x.throughSheet) {
    const order = target.sheets.map((s) => s.sheetName.toLowerCase());
    const a = order.indexOf(x.targetSheet.toLowerCase());
    const b = order.indexOf(x.throughSheet.toLowerCase());
    if (a === -1 || b === -1) return [];
    return target.sheets.slice(Math.min(a, b), Math.max(a, b) + 1).map((s) => ({ sheet: s.sheetName, range: x.range }));
  }
  if (!x.remoteName) return x.targetSheet ? [{ sheet: x.targetSheet, range: x.range }] : [];
  const lower = x.remoteName.toLowerCase();
  const table = target.tables.find((t) => t.name.toLowerCase() === lower);
  if (table && x.spec !== undefined) return structuredRanges(table, x.spec, x.cell).map((range) => ({ sheet: table.targetSheet, range }));
  const nr = target.namedRanges.find((n) => n.scope === 'workbook' && n.name.toLowerCase() === lower);
  if (nr) {
    const targets = nr.targets ?? [{ targetWorkbook: nr.targetWorkbook, targetSheet: nr.targetSheet, cells: nr.cells }];
    return targets.filter((t) => t.targetSheet)
      .flatMap((t) => t.cells.split(/,\s*/).map((range) => ({ workbook: t.targetWorkbook ?? undefined, sheet: t.targetSheet, range })));
  }
  const named = namedRangeOf(target, x.remoteName);
  return named ? named.cells.split(/,\s*/).map((range) => ({ sheet: named.targetSheet, range })) : [];
}

export function findCircularReferences(workbooks: readonly WorkbookFile[]): CircularResult {
  const circular: CircularReference[] = [];
  const unchecked: string[] = [];
  for (const wb of workbooks) {
    if (!wb.cellCheck) continue;
    if (!wb.cellCheck.complete) unchecked.push(wb.name);
    for (const loop of wb.cellCheck.circular) {
      circular.push({ cells: loop.map((c) => ({ workbook: wb.name, ...c })), crossFile: false });
    }
  }

  // Across workbooks: one node per cell that reads another workbook. Node a
  // links to node b when a cell in the range a reads depends on b.
  const nodes: Array<{ wb: WorkbookFile; read: number }> = [];
  const nodeOf = new Map<string, number>();
  workbooks.forEach((wb, w) => wb.cellCheck?.externalReads.forEach((_, read) => {
    nodeOf.set(`${w}:${read}`, nodes.length);
    nodes.push({ wb, read });
  }));
  if (nodes.length === 0) return { circular, unchecked };

  // Each workbook's cells that depend on another workbook, indexed by
  // position, so a read finds the cells in its range without a scan
  const reachIndex = new Map<WorkbookFile, { index: CellIndex; lists: number[][] }>();
  const indexOf = (target: WorkbookFile) => {
    let entry = reachIndex.get(target);
    if (!entry) {
      const index = new CellIndex();
      const lists: number[][] = [];
      for (const [key, reads] of target.cellCheck!.externalReach) {
        const [sheet, cell] = key.split('\u0000');
        index.add(sheet, cell, lists.push(reads) - 1);
      }
      index.sort();
      reachIndex.set(target, (entry = { index, lists }));
    }
    return entry;
  };

  const adjacency: number[][] = nodes.map(() => []);
  let work = 0;
  let stopped = false;
  nodes.forEach(({ wb, read }, a) => {
    if (stopped) return;
    const x = wb.cellCheck!.externalReads[read];
    for (const target of workbooksNamed(workbooks, x.workbook)) {
      if (!target.cellCheck || target === wb) continue;
      const linked = new Set<number>();
      for (const { workbook, sheet, range } of remoteRanges(target, x)) {
        // A name in the target that points into another workbook is read there
        for (const holder of workbook ? workbooksNamed(workbooks, workbook) : [target]) {
          if (!holder.cellCheck) continue;
          const t = workbooks.indexOf(holder);
          const { index, lists } = indexOf(holder);
          index.each(sheet, range, (id) => {
            for (const r of lists[id]) linked.add(nodeOf.get(`${t}:${r}`)!);
            work += lists[id].length;
            if (work > MAX_CELL_LINKS) { stopped = true; return false; }
          });
          if (stopped) break;
        }
        if (stopped) break;
      }
      for (const n of linked) adjacency[a].push(n);
      if (stopped) break;
    }
  });
  if (stopped) {
    // Too many links between the files to follow: say so rather than report none
    for (const wb of workbooks) if (wb.cellCheck?.externalReads.length && !unchecked.includes(wb.name)) unchecked.push(wb.name);
    return { circular, unchecked };
  }

  for (const component of stronglyConnected(adjacency)) {
    const loops = component.length > 1 || adjacency[component[0]].includes(component[0]);
    if (!loops) continue;
    const start = component.reduce((best, v) => (v < best ? v : best), component[0]);
    const path = loopThrough(adjacency, start, new Set(component));
    const cells = path.map((v) => {
      const { wb, read } = nodes[v];
      const { sheet, cell } = wb.cellCheck!.externalReads[read];
      return { workbook: wb.name, sheet, cell };
    });
    // A cell that reads several ranges of one file appears once
    const deduped = cells.filter((c, i) => i === 0 || cellKey(c.sheet, c.cell) !== cellKey(cells[i - 1].sheet, cells[i - 1].cell) || c.workbook !== cells[i - 1].workbook);
    circular.push({ cells: deduped, crossFile: true });
  }
  return { circular, unchecked };
}

export interface CircularGroup {
  /** The first loop as text: `Mike's list!D5 → D6 → D5`. */
  label: string;
  /** The sheets it runs through, as graph node IDs. */
  nodeIds: string[];
  crossFile: boolean;
  /** Other loops through the same sheets (an interest loop in every month column). */
  more: number;
}

/** A loop of cells as text, naming a sheet or workbook only where it changes. */
export function circularLabel(ref: CircularReference): string {
  const cells = [...ref.cells, ref.cells[0]];
  return cells.map((c, i) => {
    const prev = cells[i - 1];
    const book = ref.crossFile && (!prev || prev.workbook !== c.workbook) ? `[${c.workbook}]` : '';
    const sheet = book || !prev || prev.sheet !== c.sheet ? `${/^[\p{L}_][\p{L}\p{N}_.]*$/u.test(c.sheet) ? c.sheet : `'${c.sheet.replace(/'/g, "''")}'`}!` : '';
    return `${book}${sheet}${c.cell}`;
  }).join(' → ');
}

/** Circular references grouped by the sheets they run through, in the order found. */
export function groupCircular(refs: readonly CircularReference[]): CircularGroup[] {
  const groups = new Map<string, CircularGroup>();
  for (const ref of refs) {
    const nodeIds = [...new Set(ref.cells.map((c) => `${c.workbook}::${c.sheet}`))];
    const key = [...nodeIds].sort().join('\u0000');
    const group = groups.get(key);
    if (group) group.more++;
    else groups.set(key, { label: circularLabel(ref), nodeIds, crossFile: ref.crossFile, more: 0 });
  }
  return [...groups.values()];
}

/**
 * A loop's sheets plus the name and table nodes (`between`) drawn on the way
 * from one of its sheets back to one, so selecting the loop lights its whole path.
 */
export function loopPathIds(
  sheetIds: readonly string[], edges: ReadonlyArray<{ source: string; target: string }>, between: ReadonlySet<string>,
): string[] {
  const inLoop = new Set(sheetIds);
  const into = new Map<string, string[]>();
  const outOf = new Map<string, string[]>();
  for (const e of edges) {
    into.set(e.target, [...(into.get(e.target) ?? []), e.source]);
    outOf.set(e.source, [...(outOf.get(e.source) ?? []), e.target]);
  }
  const reached = new Set<string>();
  const queue = sheetIds.flatMap((id) => outOf.get(id) ?? []);
  while (queue.length) {
    const id = queue.pop()!;
    if (reached.has(id) || inLoop.has(id) || !between.has(id)) continue;
    reached.add(id);
    for (const next of outOf.get(id) ?? []) queue.push(next);
  }
  const path = new Set<string>();
  const back = [...sheetIds];
  while (back.length) {
    for (const s of into.get(back.pop()!) ?? []) if (reached.has(s) && !path.has(s)) { path.add(s); back.push(s); }
  }
  return [...sheetIds, ...path];
}
