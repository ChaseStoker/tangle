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

/** Nodes each node can reach by following links forward. */
function reachable(edges: Edge<EdgeData>[]): (from: string, to: string) => boolean {
  const out = new Map<string, string[]>();
  for (const e of edges) out.set(e.source, [...(out.get(e.source) ?? []), e.target]);
  const memo = new Map<string, Set<string>>();
  return (from, to) => {
    let seen = memo.get(from);
    if (!seen) {
      seen = new Set<string>();
      const stack = [from];
      while (stack.length) {
        for (const next of out.get(stack.pop()!) ?? []) {
          if (!seen.has(next)) {
            seen.add(next);
            stack.push(next);
          }
        }
      }
      memo.set(from, seen);
    }
    return seen.has(to);
  };
}

const byLabel = (a: Node<NodeData>, b: Node<NodeData>) =>
  a.data.label.localeCompare(b.data.label) || a.id.localeCompare(b.id);

/** Builds the who-reads-whom matrix for the sheets on the canvas. */
export function buildMatrix(nodes: Node<NodeData>[], edges: Edge<EdgeData>[], sort: MatrixSort): Matrix {
  const ids = new Set(nodes.map((n) => n.id));
  const links = edges.filter((e) => ids.has(e.source) && ids.has(e.target) && e.source !== e.target);
  const reaches = reachable(links);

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
      circular: reaches(e.target, e.source),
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
