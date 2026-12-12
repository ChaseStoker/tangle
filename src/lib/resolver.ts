/**
 * resolver.ts — Sheet dependency graph utilities.
 *
 * Provides:
 *  - Dependency graph construction from parsed workbooks
 *  - Cycle detection in the sheet dependency graph
 */

import type { WorkbookFile } from '../types';

// ── Dependency graph types ────────────────────────────────────────────────────

/** An edge in the dependency graph from node `from` → node `to`. */
export interface DepEdge {
  from: string;
  to: string;
}

/** A lightweight dependency graph: a list of node IDs and directed edges. */
export interface DepGraph {
  nodes: string[];
  edges: DepEdge[];
}

// ── Cycle detection ────────────────────────────────────────────────────────────

/**
 * Detect cycles in a directed dependency graph using iterative DFS.
 *
 * @param graph  The dependency graph to inspect.
 * @returns      An array of cycles; each cycle is an ordered list of node IDs
 *               (the last node loops back to the first).  Returns `[]` if the
 *               graph is acyclic.
 */
export function detectCycles(graph: DepGraph): string[][] {
  // Build adjacency list; include all known nodes
  const adjacency = new Map<string, string[]>();
  for (const node of graph.nodes) {
    if (!adjacency.has(node)) adjacency.set(node, []);
  }
  for (const edge of graph.edges) {
    if (!adjacency.has(edge.from)) adjacency.set(edge.from, []);
    adjacency.get(edge.from)!.push(edge.to);
    if (!adjacency.has(edge.to)) adjacency.set(edge.to, []);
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

// ── Dependency graph builder ───────────────────────────────────────────────────

/**
 * Build a dependency graph from a list of parsed workbooks.
 *
 * Each node represents a workbook sheet (`"WorkbookName::SheetName"`).
 * Each directed edge goes from the data-source sheet to the consumer sheet
 * (`from: dataSource, to: consumer`), matching the convention used by
 * `buildGraph` in `graph.ts`.
 *
 * @param workbooks  Parsed workbooks produced by `parseWorkbookFromBuffer()`.
 * @returns          A `DepGraph` suitable for `detectCycles()`.
 */
export function buildDependencyGraph(workbooks: WorkbookFile[]): DepGraph {
  const nodeSet = new Set<string>();
  const edges: DepEdge[] = [];
  const edgeSeen = new Set<string>();

  for (const wb of workbooks) {
    for (const sheet of wb.sheets) {
      const consumerIdLocal = `${wb.name}::${sheet.sheetName}`;
      nodeSet.add(consumerIdLocal);

      for (const ref of sheet.references) {
        const targetWb = ref.targetWorkbook ?? wb.name;
        const dataSourceId = `${targetWb}::${ref.targetSheet}`;
        nodeSet.add(dataSourceId);

        // Edge direction: data source → consumer (matches graph.ts convention)
        const edgeKey = `${dataSourceId}->${consumerIdLocal}`;
        if (!edgeSeen.has(edgeKey)) {
          edgeSeen.add(edgeKey);
          edges.push({ from: dataSourceId, to: consumerIdLocal });
        }
      }
    }
  }

  return { nodes: Array.from(nodeSet), edges };
}
