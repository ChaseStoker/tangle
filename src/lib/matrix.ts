import type { Node, Edge } from '@xyflow/react';
import type { EdgeData, EdgeKind, NodeData } from './graph';
import { flowDepths } from './islands';

/** How the matrix orders its rows (and, the same way, its columns). */
export type MatrixSort = 'workbook' | 'links' | 'depth';

export interface MatrixCell {
  edgeId: string;
  /** The sheet whose formulas read (the row) and the sheet read from (the column). */
  reader: string;
  source: string;
  refCount: number;
  kind: EdgeKind;
  /** The link is part of a circular reference: the reader also feeds, directly or not, the sheet it reads. */
  circular: boolean;
}

export interface MatrixBand {
  workbookName: string;
  external: boolean;
  start: number;
  count: number;
}

export interface Matrix {
  /** Sheets in display order; row i and column i are the same sheet. */
  order: Node<NodeData>[];
  /** Keyed `${reader}|${source}`: the row's sheet reads from the column's sheet. */
  cells: Map<string, MatrixCell>;
  /** Runs of rows from one workbook, only when sorted by workbook. */
  bands: MatrixBand[];
  /** How many sheets each sheet reads from, and how many read from it. */
  reads: Map<string, number>;
  readBy: Map<string, number>;
}

export const cellKey = (reader: string, source: string) => `${reader}|${source}`;

/**
 * Strongly connected components (iterative Tarjan, O(nodes + links)). A link
 * A -> B is part of a circular reference exactly when B can reach back to A,
 * which is when both ends share a component.
 */
function components(edges: Edge<EdgeData>[]): Map<string, number> {
  const out = new Map<string, string[]>();
  for (const e of edges) {
    const list = out.get(e.source);
    if (list) list.push(e.target);
    else out.set(e.source, [e.target]);
  }
  const ids = new Set<string>();
  for (const e of edges) { ids.add(e.source); ids.add(e.target); }

  const index = new Map<string, number>();
  const low = new Map<string, number>();
  const onStack = new Set<string>();
  const stack: string[] = [];
  const comp = new Map<string, number>();
  let counter = 0;
  let compCount = 0;

  for (const root of ids) {
    if (index.has(root)) continue;
    const work: { id: string; next: number }[] = [{ id: root, next: 0 }];
    index.set(root, counter); low.set(root, counter); counter++;
    stack.push(root); onStack.add(root);
    while (work.length) {
      const top = work[work.length - 1];
      const targets = out.get(top.id) ?? [];
      if (top.next < targets.length) {
        const t = targets[top.next++];
        if (!index.has(t)) {
          index.set(t, counter); low.set(t, counter); counter++;
          stack.push(t); onStack.add(t);
          work.push({ id: t, next: 0 });
        } else if (onStack.has(t)) {
          low.set(top.id, Math.min(low.get(top.id)!, index.get(t)!));
        }
        continue;
      }
      work.pop();
      if (work.length) {
        const parent = work[work.length - 1].id;
        low.set(parent, Math.min(low.get(parent)!, low.get(top.id)!));
      }
      if (low.get(top.id) === index.get(top.id)) {
        let id: string;
        do {
          id = stack.pop()!;
          onStack.delete(id);
          comp.set(id, compCount);
        } while (id !== top.id);
        compCount++;
      }
    }
  }
  return comp;
}

const byLabel = (a: Node<NodeData>, b: Node<NodeData>) =>
  a.data.label.localeCompare(b.data.label) || a.id.localeCompare(b.id);

/** Builds the who-reads-whom matrix for the sheets on the canvas. */
export function buildMatrix(nodes: Node<NodeData>[], edges: Edge<EdgeData>[], sort: MatrixSort): Matrix {
  const ids = new Set(nodes.map((n) => n.id));
  const links = edges.filter((e) => ids.has(e.source) && ids.has(e.target) && e.source !== e.target);
  const comp = components(links);

  const cells = new Map<string, MatrixCell>();
  const reads = new Map<string, number>();
  const readBy = new Map<string, number>();
  for (const e of links) {
    const key = cellKey(e.target, e.source);
    const prev = cells.get(key);
    const refCount = (prev?.refCount ?? 0) + (e.data?.refCount ?? 1);
    cells.set(key, {
      edgeId: prev?.edgeId ?? e.id,
      reader: e.target,
      source: e.source,
      refCount,
      kind: prev?.kind ?? e.data?.edgeKind ?? 'internal',
      circular: comp.get(e.target) === comp.get(e.source),
    });
    if (!prev) {
      reads.set(e.target, (reads.get(e.target) ?? 0) + 1);
      readBy.set(e.source, (readBy.get(e.source) ?? 0) + 1);
    }
  }

  const depth = flowDepths(nodes, links);
  const byDepth = (a: Node<NodeData>, b: Node<NodeData>) => depth.get(a.id)! - depth.get(b.id)! || byLabel(a, b);
  let order: Node<NodeData>[];
  const bands: MatrixBand[] = [];
  if (sort === 'links') {
    const degree = (n: Node<NodeData>) => (reads.get(n.id) ?? 0) + (readBy.get(n.id) ?? 0);
    order = [...nodes].sort((a, b) => degree(b) - degree(a) || byLabel(a, b));
  } else if (sort === 'depth') {
    order = [...nodes].sort(byDepth);
  } else {
    // Loaded workbooks in the order data flows through them, files Tangle only knows from formulas last.
    const groups = new Map<string, Node<NodeData>[]>();
    for (const n of nodes) groups.set(n.data.workbookName, [...(groups.get(n.data.workbookName) ?? []), n]);
    const books = [...groups.entries()].map(([name, members]) => ({
      name,
      members: members.sort(byDepth),
      external: members.every((m) => m.data.isExternal),
      // Mean depth, so one stand-alone sheet does not pull a whole workbook to the front.
      first: members.reduce((sum, m) => sum + depth.get(m.id)!, 0) / members.length,
    }));
    books.sort((a, b) => Number(a.external) - Number(b.external) || a.first - b.first || a.name.localeCompare(b.name));
    order = [];
    for (const book of books) {
      bands.push({ workbookName: book.name, external: book.external, start: order.length, count: book.members.length });
      order.push(...book.members);
    }
  }
  return { order, cells, bands, reads, readBy };
}
