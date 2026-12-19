import type { Node, Edge } from '@xyflow/react';
import type { EdgeData, LayoutDirection, NodeData } from './graph';
import { stronglyConnected } from './pathfinder';

/** Appends to a map's list in place, so building lists stays linear for busy sheets. */
export function pushTo<K, V>(map: Map<K, V[]>, key: K, value: V): void {
  const list = map.get(key);
  if (list) list.push(value);
  else map.set(key, [value]);
}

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

/**
 * Edge indexes that close a cycle. Sheets are put in one order with the greedy
 * Eades-Lin-Smyth heuristic, weighted by reference count: sheets nothing reads
 * go last, sheets that read nothing go first, and otherwise the sheet that
 * feeds the most references, less those it reads, goes next. A link pointing
 * back against that order closes a loop. So a loop is cut at its weakest link,
 * not at whichever sheet's name sorts first. Ties go by id, so the same graph
 * always gives the same cut, whatever order its edges come in.
 */
function backEdges(nodes: Node<NodeData>[], edges: Edge<EdgeData>[]): Set<number> {
  const known = new Set(nodes.map((n) => n.id));
  const back = new Set<number>();
  // A link from a sheet to itself always closes a loop.
  edges.forEach((e, i) => { if (e.source === e.target) back.add(i); });
  // Only a link inside a loop (both ends in one strongly connected group) can close it,
  // so the ordering runs per group and a one-way link between groups always stays.
  const inside = edges.filter((e) => e.source !== e.target && known.has(e.source) && known.has(e.target));
  const comp = stronglyConnected(inside);
  const groups = new Map<number, string[]>();
  for (const [id, c] of comp) {
    const group = groups.get(c);
    if (group) group.push(id);
    else groups.set(c, [id]);
  }
  // Each group's own links, gathered in one pass so many small loops stay linear.
  const insideOf = new Map<number, Edge<EdgeData>[]>();
  for (const e of inside) {
    const c = comp.get(e.source);
    if (c === undefined || c !== comp.get(e.target)) continue;
    const list = insideOf.get(c);
    if (list) list.push(e);
    else insideOf.set(c, [e]);
  }
  const rank = new Map<string, number>();
  for (const [c, group] of groups) {
    if (group.length < 2) continue;
    loopOrder(group.sort(), insideOf.get(c) ?? []).forEach((id, i) => rank.set(id, i));
  }
  edges.forEach((e, i) => {
    const a = rank.get(e.source), b = rank.get(e.target);
    if (a !== undefined && b !== undefined && comp.get(e.source) === comp.get(e.target) && a > b) back.add(i);
  });
  return back;
}

/**
 * The Eades-Lin-Smyth order of the sheets in one loop, weighted by reference count.
 * Sinks, sources and the next best sheet come off heaps, so a loop of thousands
 * of sheets is ordered in n log n rather than rescanning every sheet each step.
 */
function loopOrder(ids: string[], edges: Edge<EdgeData>[]): string[] {
  const outW = new Map<string, Map<string, number>>(ids.map((id) => [id, new Map()]));
  const inW = new Map<string, Map<string, number>>(ids.map((id) => [id, new Map()]));
  for (const e of edges) {
    const w = e.data?.refCount ?? 1;
    outW.get(e.source)!.set(e.target, (outW.get(e.source)!.get(e.target) ?? 0) + w);
    inW.get(e.target)!.set(e.source, (inW.get(e.target)!.get(e.source) ?? 0) + w);
  }
  const outSum = new Map(ids.map((id) => [id, [...outW.get(id)!.values()].reduce((a, b) => a + b, 0)]));
  const inSum = new Map(ids.map((id) => [id, [...inW.get(id)!.values()].reduce((a, b) => a + b, 0)]));
  const byId = (a: string, b: string) => (a < b ? -1 : a > b ? 1 : 0);
  const sinks = new Heap<string>(byId);
  const sources = new Heap<string>(byId);
  // Largest out-minus-in first, ties by id. Entries go stale as weights change; stale ones are skipped.
  const best = new Heap<[string, number]>((a, b) => b[1] - a[1] || byId(a[0], b[0]));
  const delta = (id: string) => outSum.get(id)! - inSum.get(id)!;
  for (const id of ids) {
    if (outSum.get(id)! <= 0) sinks.push(id);
    if (inSum.get(id)! <= 0) sources.push(id);
    best.push([id, delta(id)]);
  }
  const alive = new Set(ids);
  const remove = (id: string) => {
    alive.delete(id);
    for (const [t, w] of outW.get(id)!) {
      if (!alive.has(t)) continue;
      inSum.set(t, inSum.get(t)! - w);
      if (inSum.get(t)! <= 0) sources.push(t);
      best.push([t, delta(t)]);
    }
    for (const [f, w] of inW.get(id)!) {
      if (!alive.has(f)) continue;
      outSum.set(f, outSum.get(f)! - w);
      if (outSum.get(f)! <= 0) sinks.push(f);
      best.push([f, delta(f)]);
    }
  };
  const head: string[] = [];
  const tail: string[] = [];
  while (alive.size > 0) {
    const sink = sinks.pop();
    if (sink !== undefined) { if (alive.has(sink)) { tail.push(sink); remove(sink); } continue; }
    const source = sources.pop();
    if (source !== undefined) { if (alive.has(source)) { head.push(source); remove(source); } continue; }
    const top = best.pop();
    if (top === undefined) break;
    const [id, d] = top;
    if (alive.has(id) && d === delta(id)) { head.push(id); remove(id); }
  }
  return [...head, ...tail.reverse()];
}

/** A small binary heap; `before(a, b) < 0` puts a first. */
class Heap<T> {
  private items: T[] = [];
  private before: (a: T, b: T) => number;
  constructor(before: (a: T, b: T) => number) { this.before = before; }
  push(item: T): void {
    const items = this.items;
    items.push(item);
    let i = items.length - 1;
    while (i > 0) {
      const parent = (i - 1) >> 1;
      if (this.before(items[i], items[parent]) >= 0) break;
      [items[i], items[parent]] = [items[parent], items[i]];
      i = parent;
    }
  }
  pop(): T | undefined {
    const items = this.items;
    if (items.length === 0) return undefined;
    const top = items[0];
    const last = items.pop()!;
    if (items.length > 0) {
      items[0] = last;
      let i = 0;
      for (;;) {
        const l = 2 * i + 1, r = l + 1;
        let m = i;
        if (l < items.length && this.before(items[l], items[m]) < 0) m = l;
        if (r < items.length && this.before(items[r], items[m]) < 0) m = r;
        if (m === i) break;
        [items[i], items[m]] = [items[m], items[i]];
        i = m;
      }
    }
    return top;
  }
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
  for (const e of forward) pushTo(bySource, e.source, e);
  // Read by index: shift() is linear, which made thousands of sources quadratic.
  for (let head = 0; head < queue.length; head++) {
    const id = queue[head];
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

/** Above this many links, layouts are not scored against each other (scoring is quadratic). */
const SCORE_LIMIT = 600;
/** Rounds of reordering sheets inside their columns. */
const SWEEPS = 8;

type Point = { x: number; y: number };

function segmentsCross(a: Point, b: Point, c: Point, d: Point): boolean {
  const side = (p: Point, q: Point, r: Point) => Math.sign((q.x - p.x) * (r.y - p.y) - (q.y - p.y) * (r.x - p.x));
  return side(a, b, c) * side(a, b, d) < 0 && side(c, d, a) * side(c, d, b) < 0;
}

function segmentHitsBox(a: Point, b: Point, x0: number, y0: number, x1: number, y1: number): boolean {
  let t0 = 0, t1 = 1;
  const dx = b.x - a.x, dy = b.y - a.y;
  const p = [-dx, dx, -dy, dy];
  const q = [a.x - x0, x1 - a.x, a.y - y0, y1 - a.y];
  for (let i = 0; i < 4; i++) {
    if (p[i] === 0) {
      if (q[i] < 0) return false;
      continue;
    }
    const t = q[i] / p[i];
    if (p[i] < 0) t0 = Math.max(t0, t);
    else t1 = Math.min(t1, t);
    if (t0 > t1) return false;
  }
  return true;
}

/** How far a layout must zoom out to fit a canvas `aspect` times wider than tall. */
function fitSize(position: Map<string, Point>, aspect: number): number {
  let x0 = Infinity, y0 = Infinity, x1 = -Infinity, y1 = -Infinity;
  for (const p of position.values()) {
    x0 = Math.min(x0, p.x); y0 = Math.min(y0, p.y);
    x1 = Math.max(x1, p.x + CAPSULE_W); y1 = Math.max(y1, p.y + CAPSULE_H);
  }
  return Math.max((x1 - x0) / aspect, y1 - y0);
}

/**
 * How cluttered a layout looks: pairs of links that cross, plus links that pass
 * over a sheet they do not touch, with links drawn as straight lines between
 * sheet centres. Lower is better.
 */
export function layoutScore(position: Map<string, Point>, links: Edge<EdgeData>[]): number {
  const centre = (id: string) => {
    const p = position.get(id)!;
    return { x: p.x + CAPSULE_W / 2, y: p.y + CAPSULE_H / 2 };
  };
  const segs = links.map((e) => ({ s: e.source, t: e.target, a: centre(e.source), b: centre(e.target) }));
  let score = 0;
  for (let i = 0; i < segs.length; i++) {
    for (let j = i + 1; j < segs.length; j++) {
      const u = segs[i], v = segs[j];
      if (u.s === v.s || u.s === v.t || u.t === v.s || u.t === v.t) continue;
      if (segmentsCross(u.a, u.b, v.a, v.b)) score++;
    }
    for (const [id, p] of position) {
      if (id === segs[i].s || id === segs[i].t) continue;
      if (segmentHitsBox(segs[i].a, segs[i].b, p.x + 4, p.y + 4, p.x + CAPSULE_W - 4, p.y + CAPSULE_H - 4)) score++;
    }
  }
  return score;
}

/**
 * Reorders the sheets inside each column of each island (one band at a time)
 * so each sits near the average position of the sheets it links to: the
 * barycenter heuristic from layered graph drawing. Sweeps run forwards and
 * backwards through the columns; when `scored`, the arrangement with the
 * lowest layoutScore is kept. Returns the column orders per island.
 */
function reduceCrossings<I extends { ids: string[]; bands: string[][][] }>(
  order: I[],
  place: (order: I[]) => Map<string, Point>,
  links: Edge<EdgeData>[],
  cross: 'x' | 'y',
  scored: boolean,
): Map<I, string[][][]> {
  const snapshot = () => new Map(order.map((island) => [island, island.bands.map((band) => band.map((c) => [...c]))]));
  const neighbours = new Map<string, string[]>();
  for (const e of links) {
    pushTo(neighbours, e.source, e.target);
    pushTo(neighbours, e.target, e.source);
  }
  const columns = order.flatMap((island) => island.bands.flatMap((band) => band)).filter((c) => c.length > 1);
  let position = place(order);
  let best = snapshot();
  let bestScore = scored ? layoutScore(position, links) : 0;
  if (columns.length === 0) return best;
  for (let sweep = 0; sweep < SWEEPS; sweep++) {
    const pass = sweep % 2 === 0 ? columns : [...columns].reverse();
    let moved = false;
    for (const column of pass) {
      const inColumn = new Set(column);
      const at = (id: string) => position.get(id)![cross];
      const slots = column.map(at).sort((a, b) => a - b);
      const centre = new Map(column.map((id) => {
        const others = (neighbours.get(id) ?? []).filter((n) => !inColumn.has(n));
        return [id, others.length > 0 ? others.reduce((sum, n) => sum + at(n), 0) / others.length : at(id)];
      }));
      const sorted = [...column].sort((a, b) => centre.get(a)! - centre.get(b)! || at(a) - at(b) || a.localeCompare(b));
      // Move the sheets in place, so later columns in this sweep see the new order.
      if (sorted.every((id, i) => id === column[i])) continue;
      moved = true;
      sorted.forEach((id, i) => { position.get(id)![cross] = slots[i]; });
      column.splice(0, column.length, ...sorted);
    }
    // A sweep that moved nothing settles it: later sweeps would repeat it exactly.
    if (!moved) break;
    position = place(order);
    if (scored) {
      const score = layoutScore(position, links);
      if (score < bestScore) {
        bestScore = score;
        best = snapshot();
      }
    } else {
      best = snapshot();
    }
  }
  return best;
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
  const across = tb ? CAPSULE_H + ROW_GAP : CAPSULE_W + COL_GAP; // step along the flow
  const down = tb ? CAPSULE_W + COL_GAP : CAPSULE_H + ROW_GAP;   // step across it
  const cross: 'x' | 'y' = tb ? 'x' : 'y';

  // Each island's sheets in columns by how far down the workbook's own chain they
  // are, wrapped into bands of MAX_COLS columns. Inside a column, id order to start.
  const islands = [...groups.entries()].map(([name, members]) => {
    const ids = members.map((n) => n.id);
    const depth = depths(ids, edges, back, edgeIndex);
    const columns: string[][] = [];
    for (const id of ids) (columns[depth.get(id)!] ??= []).push(id);
    const filled = columns.filter((c) => c && c.length > 0);
    const bands: string[][][] = [];
    for (let b = 0; b < filled.length; b += MAX_COLS) bands.push(filled.slice(b, b + MAX_COLS));
    return {
      name,
      ids,
      bands,
      order: Math.min(...ids.map((id) => globalDepth.get(id)!)),
      external: members.every((n) => n.data.isExternal),
      size: members.length,
    };
  });
  type Island = (typeof islands)[number];

  /** Where each sheet sits inside its island, and the island's size. */
  const localLayout = (island: Island) => {
    const local = new Map<string, { x: number; y: number }>();
    let offset = 0;
    let span = 0;
    for (const band of island.bands) {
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
    const arcs = hasArc(island.ids, edges, (id) => local.get(id)!);
    if (arcs) for (const id of island.ids) local.get(id)!.y += ARC_ROOM;
    const innerW = tb ? offset - (down - CAPSULE_W) : span + CAPSULE_W;
    const innerH = tb ? span + CAPSULE_H : offset - (down - CAPSULE_H);
    return {
      local,
      width: innerW + ISLAND_PAD.x * 2,
      height: innerH + ISLAND_PAD.top + ISLAND_PAD.bottom + (arcs ? ARC_ROOM : 0),
    };
  };

  // Reordering sheets inside columns rarely changes an island's size, so the
  // row packing (a search over every row width) is reused for the same sizes.
  const packed = new Map<string, number[]>();
  /** Packs islands, in this order, into rows. */
  const place = (order: Island[]) => {
    const laid = order.map((island) => ({ island, ...localLayout(island) }));
    const sizes = laid.map((box) => `${box.width}x${box.height}`).join(',');
    let rowOf = packed.get(sizes);
    if (!rowOf) {
      rowOf = packRows(laid, aspect).rowOf;
      packed.set(sizes, rowOf);
    }
    const position = new Map<string, { x: number; y: number }>();
    let x = 0;
    let y = 0;
    let rowHeight = 0;
    for (const [i, box] of laid.entries()) {
      if (i > 0 && rowOf[i] !== rowOf[i - 1]) {
        x = 0;
        y += rowHeight + ISLAND_GAP;
        rowHeight = 0;
      }
      for (const id of box.island.ids) {
        const p = box.local.get(id)!;
        position.set(id, { x: x + ISLAND_PAD.x + p.x, y: y + ISLAND_PAD.top + p.y });
      }
      x += box.width + ISLAND_GAP;
      rowHeight = Math.max(rowHeight, box.height);
    }
    return position;
  };

  // Loaded workbooks by where their chain starts, the bigger one first among equals,
  // so the main model leads. Each external file then goes just before the first
  // workbook that reads it, keeping its links short instead of crossing other islands.
  const workbookOf = new Map(nodes.map((n) => [n.id, n.data.workbookName]));
  const loaded = islands.filter((b) => !b.external)
    .sort((a, b) => a.order - b.order || b.size - a.size || a.name.localeCompare(b.name));
  const externals = islands.filter((b) => b.external).sort((a, b) => a.name.localeCompare(b.name));
  const readers = new Map(islands.map((b) => [b.name, new Set<string>()]));
  for (const e of edges) {
    const from = workbookOf.get(e.source), to = workbookOf.get(e.target);
    if (from !== undefined && to !== undefined && from !== to) readers.get(from)?.add(to);
  }
  const withExternals = (order: Island[]) => {
    const ordered = [...order];
    for (const ext of externals) {
      const reader = ordered.findIndex((b) => !b.external && readers.get(ext.name)!.has(b.name));
      if (reader >= 0) ordered.splice(reader, 0, ext);
      else ordered.push(ext);
    }
    return ordered;
  };
  // A second candidate: each workbook after every workbook it reads from, so links
  // between islands run forwards. A workbook that only collects (a consolidation)
  // then comes last instead of first. Loops between workbooks fall back to the first order.
  const flow: Island[] = [];
  {
    const indeg = new Map(loaded.map((b) => [b.name, 0]));
    for (const b of loaded) for (const t of readers.get(b.name)!) if (indeg.has(t)) indeg.set(t, indeg.get(t)! + 1);
    const left = [...loaded];
    while (left.length > 0) {
      let i = left.findIndex((b) => indeg.get(b.name) === 0);
      if (i < 0) i = 0;
      const [b] = left.splice(i, 1);
      flow.push(b);
      for (const t of readers.get(b.name)!) if (indeg.has(t)) indeg.set(t, indeg.get(t)! - 1);
    }
  }
  const candidates = [withExternals(loaded)];
  if (flow.some((b, i) => b !== loaded[i])) candidates.push(withExternals(flow));

  const links = edges.filter((e) => e.source !== e.target && workbookOf.has(e.source) && workbookOf.has(e.target));
  const scored = links.length <= SCORE_LIMIT;
  const startOrders = new Map(islands.map((island) => [island, island.bands.map((band) => band.map((c) => [...c]))]));
  let best: { position: Map<string, { x: number; y: number }>; score: number; size: number; bands: Map<Island, string[][][]> } | null = null;
  for (const order of candidates) {
    for (const island of islands) island.bands = startOrders.get(island)!.map((band) => band.map((c) => [...c]));
    const bands = reduceCrossings(order, place, links, cross, scored);
    for (const island of islands) island.bands = bands.get(island)!;
    const position = place(order);
    const score = scored ? layoutScore(position, links) : 0;
    const size = fitSize(position, aspect);
    // The second order must be clearly better once clutter and on-screen size are weighed
    // together (a layout drawn smaller reads worse), and never much smaller.
    if (!best || (score * size < best.score * best.size * 0.9 && size <= best.size * 1.25)) best = { position, score, size, bands };
    if (!scored) break;
  }
  const position = best!.position;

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
