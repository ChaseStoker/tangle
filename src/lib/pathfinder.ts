import type { Edge } from '@xyflow/react';

export interface PathResult {
  pathNodeIds: Set<string>;
  pathEdgeIds: Set<string>;
}

/** Steps from `start` to every node it reaches, never going on from `stop`. */
function distances(start: string, adj: Map<string, string[]>, stop: string): Map<string, number> {
  const dist = new Map<string, number>([[start, 0]]);
  const queue = [start];
  for (let i = 0; i < queue.length; i++) {
    const id = queue[i];
    if (id === stop) continue;
    for (const next of adj.get(id) ?? []) {
      if (dist.has(next)) continue;
      dist.set(next, dist.get(id)! + 1);
      queue.push(next);
    }
  }
  return dist;
}

/** The nodes and links on a directed path from `from` to `to` of at most `maxDepth` links. */
function directedPaths(from: string, to: string, edges: Edge[], maxDepth: number): PathResult {
  const out = new Map<string, string[]>();
  const into = new Map<string, string[]>();
  for (const e of edges) {
    if (!out.has(e.source)) out.set(e.source, []);
    if (!into.has(e.target)) into.set(e.target, []);
    out.get(e.source)!.push(e.target);
    into.get(e.target)!.push(e.source);
  }
  // A path never passes through its own ends again, so neither search goes on from the other end.
  const fromStart = distances(from, out, to);
  const toEnd = distances(to, into, from);
  const pathNodeIds = new Set<string>();
  const pathEdgeIds = new Set<string>();
  if (!fromStart.has(to) || fromStart.get(to)! > maxDepth) return { pathNodeIds, pathEdgeIds };
  for (const [id, d] of fromStart) {
    const rest = toEnd.get(id);
    if (rest !== undefined && d + rest <= maxDepth) pathNodeIds.add(id);
  }
  for (const e of edges) {
    const d = fromStart.get(e.source);
    const rest = toEnd.get(e.target);
    if (d !== undefined && rest !== undefined && d + 1 + rest <= maxDepth && e.source !== e.target && e.target !== from && e.source !== to) pathEdgeIds.add(e.id);
  }
  return withoutDetours(from, to, pathNodeIds, pathEdgeIds, edges);
}

/**
 * For each node, the nodes every path from `root` to it passes through (itself
 * included), following `next` (iterative data-flow over a small node set).
 */
function dominators(root: string, nodes: Set<string>, prev: Map<string, string[]>): Map<string, Set<string>> {
  const dom = new Map<string, Set<string>>();
  for (const id of nodes) dom.set(id, id === root ? new Set([root]) : new Set(nodes));
  let changed = true;
  while (changed) {
    changed = false;
    for (const id of nodes) {
      if (id === root) continue;
      let meet = null as Set<string> | null;
      for (const p of prev.get(id) ?? []) {
        const dp = dom.get(p)!;
        meet = meet === null ? new Set(dp) : new Set([...meet].filter((x) => dp.has(x)));
      }
      const next = new Set(meet ?? []);
      next.add(id);
      if (next.size !== dom.get(id)!.size) {
        dom.set(id, next);
        changed = true;
      }
    }
  }
  return dom;
}

/**
 * Drops loops hanging off the way between the two sheets. A sheet is only on a
 * path if it can be reached and left without going through the same sheet
 * twice: when every way in and every way out share a sheet (say X in
 * A -> X <-> Y, X -> B), the detour X -> Y -> X is not part of the connection.
 * Only needed when the sheets between the two contain a loop.
 */
function withoutDetours(from: string, to: string, nodeIds: Set<string>, edgeIds: Set<string>, edges: Edge[]): PathResult {
  const links = edges.filter((e) => edgeIds.has(e.id));
  const prev = new Map<string, string[]>();
  const next = new Map<string, string[]>();
  for (const e of links) {
    prev.set(e.target, [...(prev.get(e.target) ?? []), e.source]);
    next.set(e.source, [...(next.get(e.source) ?? []), e.target]);
  }
  if (detectCycles(links).length === 0) return { pathNodeIds: nodeIds, pathEdgeIds: edgeIds };
  const inward = dominators(from, nodeIds, prev);
  const outward = dominators(to, nodeIds, next);
  const shared = (a: Set<string>, b: Set<string>) => [...a].some((x) => b.has(x));
  const pathNodeIds = new Set([...nodeIds].filter((id) =>
    id === from || id === to || ![...inward.get(id)!].some((x) => x !== id && outward.get(id)!.has(x))));
  const pathEdgeIds = new Set(links
    .filter((e) => pathNodeIds.has(e.source) && pathNodeIds.has(e.target) && !shared(inward.get(e.source)!, outward.get(e.target)!))
    .map((e) => e.id));
  return { pathNodeIds, pathEdgeIds };
}

/**
 * The sheets and links on the way between two nodes, following the direction
 * data flows: from `startId` to `endId`, or, when no such path exists, from
 * `endId` back to `startId`. A node or link is included when some path of at
 * most `maxDepth` links passes through it. Linear in nodes plus links, so it
 * stays instant on dense models (the old undirected enumeration of every
 * simple path could take seconds).
 *
 * Returns the set of node IDs and edge IDs that lie on at least one path.
 */
export function findAllPaths(
  startId: string,
  endId: string,
  edges: Edge[],
  maxDepth: number = Infinity,
): PathResult {
  const forward = directedPaths(startId, endId, edges, maxDepth);
  if (forward.pathNodeIds.size > 0) return forward;
  return directedPaths(endId, startId, edges, maxDepth);
}

/**
 * Detect cycles in the graph using iterative DFS. Run it on the built edges so
 * cycle node IDs are the IDs on the canvas.
 *
 * @param edges  Directed edges (data source → consumer).
 * @returns      An array of cycles; each cycle is an ordered list of node IDs
 *               (the last node loops back to the first).  Returns `[]` if the
 *               graph is acyclic.
 */
export function detectCycles(edges: Pick<Edge, 'source' | 'target'>[]): string[][] {
  // Adjacency list; a node with no out-edges cannot start a cycle, so only edges matter
  const adjacency = new Map<string, string[]>();
  for (const { source, target } of edges) {
    const out = adjacency.get(source);
    if (out) out.push(target);
    else adjacency.set(source, [target]);
  }

  // 3-color DFS state: 0 = unvisited, 1 = visiting, 2 = done
  const state = new Map<string, 0 | 1 | 2>();
  const cycles: string[][] = [];
  const cycleSigs = new Set<string>(); // deduplicate cycles

  // Shared path for the current DFS stack; pathIndex maps node → its index in path
  // for O(1) cycle-start lookup instead of O(n) Array.indexOf.
  const path: string[] = [];
  const pathIndex = new Map<string, number>();

  type Frame = { node: string; index: number };

  // Iterative DFS with an explicit stack to avoid call-stack overflow on large graphs
  for (const startNode of adjacency.keys()) {
    if (state.get(startNode) === 2) continue; // already fully explored

    const stack: Frame[] = [{ node: startNode, index: 0 }];

    while (stack.length > 0) {
      const frame = stack[stack.length - 1];
      const node = frame.node;
      const nodeState = state.get(node) ?? 0;

      if (nodeState === 2) {
        // Node was fully explored via another path; pop and continue
        stack.pop();
        continue;
      }

      if (nodeState === 0) {
        // First time we see this node on this DFS: mark as visiting and add to path
        state.set(node, 1);
        pathIndex.set(node, path.length);
        path.push(node);
      }

      const neighbors = adjacency.get(node) ?? [];

      if (frame.index >= neighbors.length) {
        // All neighbors processed: mark node as done and unwind path
        state.set(node, 2);
        const completed = path.pop()!;
        pathIndex.delete(completed);
        stack.pop();
        continue;
      }

      const neighbor = neighbors[frame.index++];
      const neighborState = state.get(neighbor) ?? 0;

      if (neighborState === 1) {
        // Back-edge → cycle found (neighbor is on current DFS path)
        const cycleStart = pathIndex.get(neighbor);
        if (cycleStart !== undefined) {
          const cycle = path.slice(cycleStart);
          // Canonicalize by rotation: find the lexicographically smallest node and
          // rotate the cycle so it starts there. This preserves edge order (direction)
          // while producing a consistent signature for the same cycle regardless of
          // which node DFS happened to start from.
          const minIdx = cycle.reduce(
            (best, node, i) => (node < cycle[best] ? i : best),
            0,
          );
          const canonical = [...cycle.slice(minIdx), ...cycle.slice(0, minIdx)];
          const sig = canonical.join('\x00');
          if (!cycleSigs.has(sig)) {
            cycleSigs.add(sig);
            cycles.push(canonical);
          }
        }
        continue;
      }

      if (neighborState === 0) {
        // Unvisited neighbor: start exploring it
        stack.push({ node: neighbor, index: 0 });
      }
      // If neighborState === 2, it's already fully explored; skip it.
    }
  }

  return cycles;
}

/**
 * The links that make up a cycle from `detectCycles`, as `source|target` keys:
 * each sheet to the next, and the last back to the first. Other links between
 * the same sheets are not part of the loop.
 */
export function cycleLinkKeys(cycle: string[]): Set<string> {
  return new Set(cycle.map((id, i) => `${id}|${cycle[(i + 1) % cycle.length]}`));
}
