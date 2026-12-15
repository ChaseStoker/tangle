import type { Node, Edge } from '@xyflow/react';
import type { EdgeData, LayoutDirection, NodeData } from './graph';

/** The size every node is drawn at in the islands layout: a sheet capsule. */
export const CAPSULE_W = 176;
export const CAPSULE_H = 38;

/** Room around the capsules inside an island; the top leaves space for its label. */
export const ISLAND_PAD = { x: 22, top: 50, bottom: 20 };

const COL_GAP = 44;      // between capsule columns in an island
const ROW_GAP = 24;      // between capsule rows in an island
const BAND_GAP = 18;     // between bands when an island wraps its columns
const MAX_COLS = 5;      // columns per band before an island wraps
const ISLAND_GAP = 40;   // between islands
/** Width over height of the space the graph is usually fitted into, beside the side pane. */
export const CANVAS_ASPECT = 1.45;
/** Extra room above an island whose links arc over its sheets. */
export const ARC_ROOM = 56;

/** A workbook drawn as a rounded region holding its sheets. */
export interface Island {
  workbookName: string;
  /** A workbook Tangle only knows from formulas that point at it. */
  external: boolean;
  /** Sheet nodes in it, not counting named ranges and tables. */
  sheetCount: number;
  x: number;
  y: number;
  width: number;
  height: number;
}

/** Edge indexes that close a cycle, found by a depth-first walk in id order. */
function backEdges(nodes: Node<NodeData>[], edges: Edge<EdgeData>[]): Set<number> {
  const out = new Map<string, number[]>();
  edges.forEach((e, i) => {
    const list = out.get(e.source) ?? [];
    list.push(i);
    out.set(e.source, list);
  });
  // Walk targets in id order too, so the edges' order never changes which edge closes a cycle.
  for (const list of out.values()) list.sort((a, b) => (edges[a].target < edges[b].target ? -1 : edges[a].target > edges[b].target ? 1 : a - b));
  const state = new Map<string, 1 | 2>();
  const back = new Set<number>();
  const visit = (start: string) => {
    // Iterative, so very deep chains do not overflow the stack.
    const stack: { id: string; next: number }[] = [{ id: start, next: 0 }];
    state.set(start, 1);
    while (stack.length) {
      const top = stack[stack.length - 1];
      const list = out.get(top.id) ?? [];
      if (top.next >= list.length) {
        state.set(top.id, 2);
        stack.pop();
        continue;
      }
      const i = list[top.next++];
      const target = edges[i].target;
      const s = state.get(target);
      if (s === 1) back.add(i);
      else if (s === undefined) {
        state.set(target, 1);
        stack.push({ id: target, next: 0 });
      }
    }
  };
  for (const n of [...nodes].sort((a, b) => a.id.localeCompare(b.id))) {
    if (!state.has(n.id)) visit(n.id);
  }
  return back;
}

/** Longest path from a source to each node, over `edges` without the back edges. */
function depths(ids: string[], edges: Edge<EdgeData>[], back: Set<number>, edgeIndex: Map<Edge<EdgeData>, number>): Map<string, number> {
  const depth = new Map(ids.map((id) => [id, 0]));
  const forward = edges.filter((e) => !back.has(edgeIndex.get(e)!) && depth.has(e.source) && depth.has(e.target));
  // Kahn's order over the acyclic part, then relax in that order.
  const indeg = new Map(ids.map((id) => [id, 0]));
  for (const e of forward) indeg.set(e.target, indeg.get(e.target)! + 1);
  const queue = ids.filter((id) => indeg.get(id) === 0).sort();
  const bySource = new Map<string, Edge<EdgeData>[]>();
  for (const e of forward) bySource.set(e.source, [...(bySource.get(e.source) ?? []), e]);
  while (queue.length) {
    const id = queue.shift()!;
    for (const e of bySource.get(id) ?? []) {
      depth.set(e.target, Math.max(depth.get(e.target)!, depth.get(id)! + 1));
      indeg.set(e.target, indeg.get(e.target)! - 1);
      if (indeg.get(e.target) === 0) queue.push(e.target);
    }
  }
  return depth;
}

/**
 * Whether a link joins two of these nodes that share a row but are not
 * neighbours. The canvas draws such a link as an arc over the row.
 */
function hasArc(ids: string[], edges: Edge<EdgeData>[], at: (id: string) => { x: number; y: number }): boolean {
  const members = new Set(ids);
  return edges.some((e) => {
    if (!members.has(e.source) || !members.has(e.target)) return false;
    const a = at(e.source), b = at(e.target);
    return Math.abs(a.y - b.y) < 4 && Math.abs(a.x - b.x) > CAPSULE_W * 1.5;
  });
}

/**
 * Splits islands, kept in order, into rows so the whole layout comes out close to
 * the canvas's shape: the arrangement that lets fit-to-view draw it largest. Each
 * row width that some run of islands fills is tried; ties go to fewer rows.
 */
export function packRows(boxes: { width: number; height: number }[], aspect: number): { rowOf: number[]; width: number; height: number } {
  const widest = Math.max(...boxes.map((b) => b.width));
  const limits = new Set<number>([widest]);
  for (let i = 0; i < boxes.length; i++) {
    let run = -ISLAND_GAP;
    for (let j = i; j < boxes.length; j++) {
      run += boxes[j].width + ISLAND_GAP;
      if (run >= widest) limits.add(run);
    }
  }
  let best: { rowOf: number[]; width: number; height: number; cost: number; rows: number } | null = null;
  for (const limit of [...limits].sort((a, b) => a - b)) {
    const rowOf: number[] = [];
    let row = 0, x = 0, rowHeight = 0, width = 0, height = 0;
    boxes.forEach((b, i) => {
      if (i > 0 && x + b.width > limit + 0.5) {
        height += rowHeight + ISLAND_GAP;
        row++;
        x = 0;
        rowHeight = 0;
      }
      rowOf.push(row);
      x += b.width + ISLAND_GAP;
      width = Math.max(width, x - ISLAND_GAP);
      rowHeight = Math.max(rowHeight, b.height);
    });
    height += rowHeight;
    // The scale fit-to-view can use is set by whichever side runs out first.
    const cost = Math.max(width / aspect, height);
    if (!best || cost < best.cost - 0.5 || (Math.abs(cost - best.cost) <= 0.5 && row + 1 < best.rows)) {
      best = { rowOf, width, height, cost, rows: row + 1 };
    }
  }
  return best!;
}

function isSheet(node: Node<NodeData>): boolean {
  return !node.data.isFileNode && !node.data.isNamedRange && !node.data.isTable;
}

/**
 * Groups nodes into one island per workbook. Inside an island, sheets sit in
 * columns by how far down the workbook's own chain they are; islands are
 * ordered by where their first sheet falls in the whole graph and packed into
 * rows. The same input always gives the same positions.
 */
export function islandsLayout(
  nodes: Node<NodeData>[],
  edges: Edge<EdgeData>[],
  direction: LayoutDirection = 'LR',
  aspect = CANVAS_ASPECT,
): Node<NodeData>[] {
  if (nodes.length === 0) return nodes;
  const back = backEdges(nodes, edges);
  const edgeIndex = new Map(edges.map((e, i) => [e, i]));
  const globalDepth = depths(nodes.map((n) => n.id), edges, back, edgeIndex);

  const groups = new Map<string, Node<NodeData>[]>();
  for (const n of [...nodes].sort((a, b) => a.id.localeCompare(b.id))) {
    const list = groups.get(n.data.workbookName) ?? [];
    list.push(n);
    groups.set(n.data.workbookName, list);
  }

  const tb = direction === 'TB';
  const local = new Map<string, { x: number; y: number }>();
  const boxes = [...groups.entries()].map(([name, members]) => {
    const ids = members.map((n) => n.id);
    const depth = depths(ids, edges, back, edgeIndex);
    const columns: string[][] = [];
    for (const id of ids) (columns[depth.get(id)!] ??= []).push(id);
    const filled = columns.filter((c) => c && c.length > 0);
    const bands = Math.ceil(filled.length / MAX_COLS);
    const across = tb ? CAPSULE_H + ROW_GAP : CAPSULE_W + COL_GAP; // step along the flow
    const down = tb ? CAPSULE_W + COL_GAP : CAPSULE_H + ROW_GAP;   // step across it
    let offset = 0;
    let span = 0;
    for (let b = 0; b < bands; b++) {
      const band = filled.slice(b * MAX_COLS, (b + 1) * MAX_COLS);
      const rows = Math.max(...band.map((c) => c.length));
      band.forEach((column, c) => {
        column.forEach((id, r) => {
          const along = c * across;
          const side = offset + (r + (rows - column.length) / 2) * down;
          local.set(id, tb ? { x: side, y: along } : { x: along, y: side });
        });
      });
      span = Math.max(span, (band.length - 1) * across);
      offset += rows * down + BAND_GAP;
    }
    offset -= BAND_GAP;
    const arcs = hasArc(ids, edges, (id) => local.get(id)!);
    if (arcs) for (const id of ids) local.get(id)!.y += ARC_ROOM;
    const innerW = tb ? offset - (down - CAPSULE_W) : span + CAPSULE_W;
    const innerH = tb ? span + CAPSULE_H : offset - (down - CAPSULE_H);
    return {
      name,
      ids,
      width: innerW + ISLAND_PAD.x * 2,
      height: innerH + ISLAND_PAD.top + ISLAND_PAD.bottom + (arcs ? ARC_ROOM : 0),
      order: Math.min(...ids.map((id) => globalDepth.get(id)!)),
      external: members.every((n) => n.data.isExternal),
      size: members.length,
    };
  });

  // Loaded workbooks by where their chain starts, the bigger one first among equals,
  // so the main model leads. Each external file then goes just before the first
  // workbook that reads it, keeping its links short instead of crossing other islands.
  const workbookOf = new Map(nodes.map((n) => [n.id, n.data.workbookName]));
  const loaded = boxes.filter((b) => !b.external)
    .sort((a, b) => a.order - b.order || b.size - a.size || a.name.localeCompare(b.name));
  const externals = boxes.filter((b) => b.external).sort((a, b) => a.name.localeCompare(b.name));
  const readers = new Map(externals.map((b) => [b.name, new Set<string>()]));
  for (const e of edges) {
    const from = workbookOf.get(e.source), to = workbookOf.get(e.target);
    if (from !== undefined && to !== undefined && from !== to) readers.get(from)?.add(to);
  }
  const ordered = [...loaded];
  for (const ext of externals) {
    const reader = ordered.findIndex((b) => !b.external && readers.get(ext.name)!.has(b.name));
    if (reader >= 0) ordered.splice(reader, 0, ext);
    else ordered.push(ext);
  }
  boxes.splice(0, boxes.length, ...ordered);
  const { rowOf } = packRows(boxes, aspect);
  const position = new Map<string, { x: number; y: number }>();
  let x = 0;
  let y = 0;
  let rowHeight = 0;
  boxes.forEach((box, i) => {
    if (i > 0 && rowOf[i] !== rowOf[i - 1]) {
      x = 0;
      y += rowHeight + ISLAND_GAP;
      rowHeight = 0;
    }
    for (const id of box.ids) {
      const p = local.get(id)!;
      position.set(id, { x: x + ISLAND_PAD.x + p.x, y: y + ISLAND_PAD.top + p.y });
    }
    x += box.width + ISLAND_GAP;
    rowHeight = Math.max(rowHeight, box.height);
  });

  return nodes.map((n) => ({ ...n, position: position.get(n.id)! }));
}

/**
 * The region each workbook's nodes cover, padded so the label fits above
 * them. Drawn from current positions, so an island follows a dragged sheet.
 */
export function islandBounds(
  nodes: Node<NodeData>[],
  edges: Edge<EdgeData>[],
  size: (node: Node<NodeData>) => { width: number; height: number },
): Island[] {
  const byId = new Map(nodes.map((n) => [n.id, n]));
  const centre = (id: string) => {
    const n = byId.get(id)!;
    const { width, height } = size(n);
    return { x: n.position.x + width / 2, y: n.position.y + height / 2 };
  };
  const groups = new Map<string, Node<NodeData>[]>();
  for (const n of nodes) {
    const list = groups.get(n.data.workbookName) ?? [];
    list.push(n);
    groups.set(n.data.workbookName, list);
  }
  return [...groups.entries()]
    .sort(([a], [b]) => a.localeCompare(b))
    .map(([workbookName, members]) => {
      let x0 = Infinity, y0 = Infinity, x1 = -Infinity, y1 = -Infinity;
      for (const n of members) {
        const { width, height } = size(n);
        x0 = Math.min(x0, n.position.x);
        y0 = Math.min(y0, n.position.y);
        x1 = Math.max(x1, n.position.x + width);
        y1 = Math.max(y1, n.position.y + height);
      }
      const room = hasArc(members.map((n) => n.id), edges, centre) ? ARC_ROOM : 0;
      return {
        workbookName,
        external: members.every((n) => n.data.isExternal),
        sheetCount: members.filter(isSheet).length,
        x: x0 - ISLAND_PAD.x,
        y: y0 - ISLAND_PAD.top - room,
        width: x1 - x0 + ISLAND_PAD.x * 2,
        height: y1 - y0 + ISLAND_PAD.top + ISLAND_PAD.bottom + room,
      };
    });
}

/** Longest chain of links leading into each node, ignoring the links that close a cycle. */
export function flowDepths(nodes: Node<NodeData>[], edges: Edge<EdgeData>[]): Map<string, number> {
  const back = backEdges(nodes, edges);
  const edgeIndex = new Map(edges.map((e, i) => [e, i]));
  return depths(nodes.map((n) => n.id), edges, back, edgeIndex);
}

/** The links left once the ones that close a cycle are dropped: what flows one way only. */
export function forwardEdges(nodes: Node<NodeData>[], edges: Edge<EdgeData>[]): Edge<EdgeData>[] {
  const back = backEdges(nodes, edges);
  return edges.filter((e, i) => !back.has(i) && e.source !== e.target);
}
