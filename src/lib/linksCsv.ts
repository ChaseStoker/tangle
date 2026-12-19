// The links on the graph as a CSV table, one row per formula, for Excel or an audit file.

import type { Edge, Node } from '@xyflow/react';
import type { EdgeData, EdgeKind, NodeData } from './graph';

const HEADER = ['Link kind', 'From workbook', 'From sheet', 'Cells read', 'To workbook', 'To sheet', 'Formula cell', 'Formula'];

/** Quote a field when it holds a comma, quote or line break, and keep a leading = + - @ from being run as a formula. */
function csvField(value: string): string {
  const safe = /^[=+\-@\t\r]/.test(value) ? `'${value}` : value;
  return /[",\r\n]/.test(safe) ? `"${safe.replace(/"/g, '""')}"` : safe;
}

function place(node: Node<NodeData> | undefined, fallback: string): [string, string] {
  if (!node) return ['', fallback];
  const d = node.data;
  if (d.isNamedRange) return [d.workbookName, d.namedRangeName ?? d.label];
  if (d.isTable) return [d.workbookName, d.tableName ?? d.label];
  // A workbook that is not loaded is one node; its label is the file, not a sheet
  if (d.isFileNode) return [d.workbookName, ''];
  return [d.workbookName, d.sheetName];
}

/**
 * One row per formula on each edge, in the edges' order. Rows for a link
 * through a name or table appear twice: data to the name, and name to the
 * formula, as the graph draws them.
 */
export function linksToCsv(
  nodes: readonly Node<NodeData>[],
  edges: readonly Edge<EdgeData>[],
  kindLabel: (kind: EdgeKind) => string,
): string {
  const byId = new Map(nodes.map((n) => [n.id, n]));
  const rows = [HEADER];
  for (const edge of edges) {
    if (!edge.data) continue;
    const [fromBook, fromSheet] = place(byId.get(edge.source), edge.source);
    const [toBook, toSheet] = place(byId.get(edge.target), edge.target);
    for (const ref of edge.data.references) {
      rows.push([kindLabel(edge.data.edgeKind), fromBook, fromSheet, ref.targetCells.join(', '), toBook, toSheet, ref.sourceCell, ref.formula]);
    }
  }
  return rows.map((row) => row.map(csvField).join(',')).join('\r\n') + '\r\n';
}
