import type { PathResult } from '../../lib/pathfinder';

/** The nodes (and, for paths, the exact edges) to keep at full strength. */
export interface Emphasis {
  nodeIds: Set<string>;
  edgeIds?: Set<string>;
}

/**
 * The one highlight in effect, by priority: path, then search, then cycle,
 * then focus, then the selected sheet's neighbours. Null when none is active. Nodes and edges both read this, so
 * they never disagree about what is dimmed.
 */
export function emphasisFor(
  path: PathResult | null,
  search: Set<string> | null,
  cycle: Set<string> | null,
  focus: Set<string> | null,
  selection: Set<string> | null = null,
  /** The cycle's own links, so other links between its sheets stay dimmed. */
  cycleEdgeIds: Set<string> | null = null,
): Emphasis | null {
  if (path) return { nodeIds: path.pathNodeIds, edgeIds: path.pathEdgeIds };
  if (!search && cycle && cycleEdgeIds) return { nodeIds: cycle, edgeIds: cycleEdgeIds };
  const nodeIds = search ?? cycle ?? focus ?? selection;
  return nodeIds ? { nodeIds } : null;
}

export function isEdgeEmphasized(e: Emphasis, edge: { id: string; source: string; target: string }): boolean {
  return e.edgeIds ? e.edgeIds.has(edge.id) : e.nodeIds.has(edge.source) && e.nodeIds.has(edge.target);
}
