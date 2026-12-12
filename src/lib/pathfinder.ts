import type { Edge } from '@xyflow/react';

export interface PathResult {
  pathNodeIds: Set<string>;
  pathEdgeIds: Set<string>;
}

/**
 * Find all simple paths between two nodes in the graph, up to maxDepth hops.
 * Uses BFS to enumerate paths. Edges are treated as undirected (traversable
 * in either direction) to find all connecting paths.
 *
 * Returns the set of node IDs and edge IDs that lie on at least one path.
 */
export function findAllPaths(
  startId: string,
  endId: string,
  edges: Edge[],
  maxDepth: number = 5,
): PathResult {
  const pathNodeIds = new Set<string>();
  const pathEdgeIds = new Set<string>();

  // Build adjacency list: node -> [{ neighbor, edgeId }]
  const adj = new Map<string, { neighbor: string; edgeId: string }[]>();
  for (const edge of edges) {
    if (!adj.has(edge.source)) adj.set(edge.source, []);
    if (!adj.has(edge.target)) adj.set(edge.target, []);
    adj.get(edge.source)!.push({ neighbor: edge.target, edgeId: edge.id });
    adj.get(edge.target)!.push({ neighbor: edge.source, edgeId: edge.id });
  }

  // BFS over paths (each queue entry is a full path of node IDs + edge IDs used)
  const queue: { nodes: string[]; edgeIds: string[] }[] = [
    { nodes: [startId], edgeIds: [] },
  ];

  while (queue.length > 0) {
    const { nodes: path, edgeIds: pathEdges } = queue.shift()!;
    const current = path[path.length - 1];

    if (current === endId) {
      for (const nid of path) pathNodeIds.add(nid);
      for (const eid of pathEdges) pathEdgeIds.add(eid);
      continue;
    }

    // Stop exploring if we've reached max depth
    if (path.length > maxDepth) continue;

    const neighbors = adj.get(current);
    if (!neighbors) continue;

    for (const { neighbor, edgeId } of neighbors) {
      // Avoid cycles within the same path
      if (path.includes(neighbor)) continue;
      queue.push({
        nodes: [...path, neighbor],
        edgeIds: [...pathEdges, edgeId],
      });
    }
  }

  return { pathNodeIds, pathEdgeIds };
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
