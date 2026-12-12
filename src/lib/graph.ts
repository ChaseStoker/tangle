import Dagre from '@dagrejs/dagre';
import { MarkerType, type Node, type Edge } from '@xyflow/react';
import type { WorkbookFile, EdgeReference, SheetWorkload } from '../types';
import { EXCEL_EXT_RE } from './parser';

/** Strip any known Excel extension from a filename */
export function stripExcelExt(name: string): string {
  return name.replace(EXCEL_EXT_RE, '');
}

export type NodeData = {
  label: string;
  workbookName: string;
  sheetName: string;
  isExternal: boolean;
  isFileNode: boolean;
  isNamedRange: boolean;
  namedRangeName?: string;
  namedRangeRef?: string;
  namedRangeScope?: 'workbook' | 'sheet';
  namedRangeScopeSheet?: string;
  isTable: boolean;
  tableName?: string;
  tableRef?: string;
  tableColumns?: string[];
  sheetCount?: number;
  outgoingCount: number;
  incomingCount: number;
  workload: SheetWorkload | null;
  [key: string]: unknown;
};

export type EdgeKind = 'internal' | 'cross-file' | 'external' | 'named-range' | 'table';

export type EdgeData = {
  references: EdgeReference[];
  refCount: number;
  edgeKind: EdgeKind;
  [key: string]: unknown;
};

export type LayoutMode = 'graph' | 'overview';
export type LayoutDirection = 'LR' | 'TB';
export type LayoutAlgorithm = 'structured' | 'classic' | 'organic' | 'radial';
type LayoutOptions = {
  preserveInputOrder?: boolean;
  compactRanks?: boolean;
};

const NODE_W = 190;
const NODE_H = 88;

// Normalize a workbook name for fuzzy matching:
// - Extract filename from bracket notation: "[FileB.xlsx]" → "FileB.xlsx"
// - Strip .xlsx extension
// - Lowercase for case-insensitive comparison
function normWb(name: string): string {
  let n = name;
  // Extract from bracket notation if present
  const bracketMatch = n.match(/\[([^\]]+)\]/);
  if (bracketMatch) n = bracketMatch[1];
  return stripExcelExt(n.toLowerCase());
}

function registerWorkbookAlias(map: Map<string, WorkbookFile[]>, alias: string | undefined, workbook: WorkbookFile) {
  if (!alias) return;
  const key = normWb(alias);
  const existing = map.get(key) ?? [];
  if (!existing.some((candidate) => candidate.name === workbook.name)) {
    existing.push(workbook);
    map.set(key, existing);
  }
}

function getMatchedWorkbooks(map: Map<string, WorkbookFile[]>, rawWorkbookName: string): WorkbookFile[] {
  return map.get(normWb(rawWorkbookName)) ?? [];
}

export function buildGraph(
  workbooks: WorkbookFile[],
  layoutMode: LayoutMode = 'graph',
  hiddenFiles: Set<string> = new Set(),
  showNamedRanges: boolean = false,
  showTables: boolean = false,
  layoutDirection: LayoutDirection = 'LR',
): { nodes: Node<NodeData>[]; edges: Edge<EdgeData>[] } {
  const visibleWorkbooks = hiddenFiles.size > 0
    ? workbooks.filter((wb) => !hiddenFiles.has(wb.name))
    : workbooks;
  if (layoutMode === 'overview') return buildOverviewGraph(visibleWorkbooks);
  const uploadedSheetIds = new Set<string>();
  const uploadedWorkbookAliases = new Map<string, WorkbookFile[]>();
  const visibleWorkbookAliases = new Map<string, WorkbookFile[]>();
  const nodesMap = new Map<string, Node<NodeData>>();
  const edgesMap = new Map<string, EdgeData>();

  for (const wb of workbooks) {
    registerWorkbookAlias(uploadedWorkbookAliases, wb.name, wb);
    registerWorkbookAlias(uploadedWorkbookAliases, wb.originalName, wb);
  }
  for (const wb of visibleWorkbooks) {
    registerWorkbookAlias(visibleWorkbookAliases, wb.name, wb);
    registerWorkbookAlias(visibleWorkbookAliases, wb.originalName, wb);
  }

  // Build workload lookup from all workbooks (including hidden, for resolution)
  const workloadMap = new Map<string, SheetWorkload>();
  for (const wb of workbooks) {
    for (const sheet of wb.sheets) {
      workloadMap.set(sheetNodeId(wb.name, sheet.sheetName), sheet.workload);
    }
  }

  // Build lookup maps for named range scope and table columns
  const namedRangeMap = new Map<string, { scope: 'workbook' | 'sheet'; scopeSheet?: string }>();
  const tableColumnsMap = new Map<string, string[]>();
  for (const wb of workbooks) {
    for (const nr of wb.namedRanges) {
      namedRangeMap.set(`${wb.name}::${nr.name}`, { scope: nr.scope, scopeSheet: nr.scopeSheet });
    }
    for (const tbl of wb.tables) {
      if (tbl.columns && tbl.columns.length > 0) {
        tableColumnsMap.set(`${wb.name}::${tbl.name}`, tbl.columns);
      }
    }
  }

  // Pass 1 — register all uploaded sheet nodes
  for (const wb of visibleWorkbooks) {
    for (const sheet of wb.sheets) {
      const id = sheetNodeId(wb.name, sheet.sheetName);
      uploadedSheetIds.add(id);
      if (!nodesMap.has(id)) {
        nodesMap.set(id, makeSheetNode(id, wb.name, sheet.sheetName, workloadMap.get(id) ?? null));
      }
    }
  }

  // Pass 2 — build edges
  for (const wb of visibleWorkbooks) {
    for (const sheet of wb.sheets) {
      const consumerId = sheetNodeId(wb.name, sheet.sheetName);

      for (const ref of sheet.references) {
        const visibleTargets = ref.targetWorkbook
          ? getMatchedWorkbooks(visibleWorkbookAliases, ref.targetWorkbook)
          : [wb];
        const uploadedTargets = ref.targetWorkbook
          ? getMatchedWorkbooks(uploadedWorkbookAliases, ref.targetWorkbook)
          : [wb];
        const edgeKind: EdgeKind = ref.targetWorkbook === null
          ? 'internal'
          : uploadedTargets.length > 0
            ? 'cross-file'
            : 'external';

        const edgeRef: EdgeReference = {
          sourceCell: ref.sourceCell,
          targetCells: ref.cells,
          formula: ref.formula,
        };

        const dataSourceIds: string[] = [];
        if (visibleTargets.length > 0) {
          for (const targetWorkbook of visibleTargets) {
            const dataSourceId = sheetNodeId(targetWorkbook.name, ref.targetSheet);
            if (!nodesMap.has(dataSourceId)) {
              nodesMap.set(dataSourceId, makeSheetNode(dataSourceId, targetWorkbook.name, ref.targetSheet, workloadMap.get(dataSourceId) ?? null));
            }
            if (dataSourceId !== consumerId) {
              dataSourceIds.push(dataSourceId);
            }
          }
        } else {
          const fallbackWorkbookName = uploadedTargets[0]?.originalName ?? ref.targetWorkbook ?? wb.originalName;
          const dataSourceId = fileNodeId(fallbackWorkbookName);
          if (!nodesMap.has(dataSourceId)) {
            nodesMap.set(dataSourceId, makeFileNode(dataSourceId, fallbackWorkbookName));
          }
          if (dataSourceId !== consumerId) {
            dataSourceIds.push(dataSourceId);
          }
        }

        if (dataSourceIds.length === 0) continue;

        // Named range: when toggle is ON, create intermediate NR node + two edges
        if (showNamedRanges && ref.namedRangeName) {
          const nrId = `[nr]${wb.name}::${ref.namedRangeName}`;
          if (!nodesMap.has(nrId)) {
            const nrMeta = namedRangeMap.get(`${wb.name}::${ref.namedRangeName}`);
            nodesMap.set(nrId, makeNamedRangeNode(nrId, wb.name, ref.namedRangeName, ref.cells.join(', '), ref.targetSheet, nrMeta?.scope, nrMeta?.scopeSheet));
          }
          for (const dataSourceId of dataSourceIds) {
            // Edge 1: data source → NR node (named-range kind)
            const eid1 = edgeId(dataSourceId, nrId);
            if (!edgesMap.has(eid1)) {
              edgesMap.set(eid1, { references: [], refCount: 0, edgeKind: 'named-range' });
            }
            const ed1 = edgesMap.get(eid1)!;
            ed1.references.push(edgeRef);
            ed1.refCount = ed1.references.length;
          }

          // Edge 2: NR node → consumer (named-range kind)
          const eid2 = edgeId(nrId, consumerId);
          if (!edgesMap.has(eid2)) {
            edgesMap.set(eid2, { references: [], refCount: 0, edgeKind: 'named-range' });
          }
          const ed2 = edgesMap.get(eid2)!;
          ed2.references.push(edgeRef);
          ed2.refCount = ed2.references.length;
        } else if (showTables && ref.tableName) {
          // Table: when toggle is ON, create intermediate table node + two edges
          const tableId = `[table]${wb.name}::${ref.tableName}`;
          if (!nodesMap.has(tableId)) {
            const cols = tableColumnsMap.get(`${wb.name}::${ref.tableName}`);
            nodesMap.set(tableId, makeTableNode(tableId, wb.name, ref.tableName, ref.cells.join(', '), ref.targetSheet, cols));
          }
          for (const dataSourceId of dataSourceIds) {
            // Edge 1: data source → table node (table kind)
            const eid1 = edgeId(dataSourceId, tableId);
            if (!edgesMap.has(eid1)) {
              edgesMap.set(eid1, { references: [], refCount: 0, edgeKind: 'table' });
            }
            const ed1 = edgesMap.get(eid1)!;
            ed1.references.push(edgeRef);
            ed1.refCount = ed1.references.length;
          }

          // Edge 2: table node → consumer (table kind)
          const eid2 = edgeId(tableId, consumerId);
          if (!edgesMap.has(eid2)) {
            edgesMap.set(eid2, { references: [], refCount: 0, edgeKind: 'table' });
          }
          const ed2 = edgesMap.get(eid2)!;
          ed2.references.push(edgeRef);
          ed2.refCount = ed2.references.length;
        } else {
          for (const dataSourceId of dataSourceIds) {
            // Standard direct edge: data SOURCE → data CONSUMER
            const eid = edgeId(dataSourceId, consumerId);
            if (!edgesMap.has(eid)) {
              edgesMap.set(eid, { references: [], refCount: 0, edgeKind });
            }
            const ed = edgesMap.get(eid)!;
            ed.references.push(edgeRef);
            ed.refCount = ed.references.length;
          }
        }
      }
    }
  }

  // Fix isExternal
  for (const [id, node] of nodesMap.entries()) {
    node.data.isExternal = !uploadedSheetIds.has(id);
  }

  // Compute out/in degree
  const outCounts = new Map<string, number>();
  const inCounts = new Map<string, number>();
  for (const eid of edgesMap.keys()) {
    const sep = eid.indexOf('->');
    const src = eid.slice(0, sep);
    const tgt = eid.slice(sep + 2);
    outCounts.set(src, (outCounts.get(src) ?? 0) + 1);
    inCounts.set(tgt, (inCounts.get(tgt) ?? 0) + 1);
  }
  for (const [id, node] of nodesMap.entries()) {
    node.data.outgoingCount = outCounts.get(id) ?? 0;
    node.data.incomingCount = inCounts.get(id) ?? 0;
  }

  const edges: Edge<EdgeData>[] = Array.from(edgesMap.entries()).map(([eid, data]) => {
    const sep = eid.indexOf('->');
    const source = eid.slice(0, sep);
    const target = eid.slice(sep + 2);
    return {
      id: eid,
      source,
      target,
      data,
      type: 'weighted',
      markerEnd: { type: MarkerType.ArrowClosed, width: 7, height: 7 },
    };
  });

  const nodeList = dagreLayout(Array.from(nodesMap.values()), edges, layoutDirection, {
    preserveInputOrder: false,
    compactRanks: true,
  });
  return { nodes: nodeList, edges };
}

// ── Layout strategies ─────────────────────────────────────────────────────────

function dagreLayout(
  nodes: Node<NodeData>[],
  edges: Edge<EdgeData>[],
  rankdir: 'LR' | 'TB',
  options: LayoutOptions = {},
): Node<NodeData>[] {
  const g = new Dagre.graphlib.Graph().setDefaultEdgeLabel(() => ({}));
  g.setGraph({
    rankdir,
    ranksep: rankdir === 'LR' ? 130 : 90,
    nodesep: rankdir === 'LR' ? 55 : 45,
    marginx: 60,
    marginy: 60,
  });

  const orderedNodes = options.preserveInputOrder
    ? [...nodes]
    : [...nodes].sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0));
  const orderedEdges = options.preserveInputOrder
    ? [...edges]
    : [...edges].sort((a, b) => (a.id < b.id ? -1 : a.id > b.id ? 1 : 0));

  orderedNodes.forEach((n) => g.setNode(n.id, { width: NODE_W, height: NODE_H }));
  orderedEdges.forEach((e) => g.setEdge(e.source, e.target));

  Dagre.layout(g);

  const positionedNodes = nodes.map((node) => {
    const pos = g.node(node.id);
    return {
      ...node,
      position: { x: pos.x - NODE_W / 2, y: pos.y - NODE_H / 2 },
    };
  });

  if (rankdir === 'TB' && options.compactRanks !== false) {
    return compactVerticalRanks(positionedNodes);
  }

  return positionedNodes;
}

function compactVerticalRanks(nodes: Node<NodeData>[]): Node<NodeData>[] {
  if (nodes.length < 12) return nodes;

  const rankMap = new Map<number, Node<NodeData>[]>();
  for (const node of nodes) {
    const rankKey = Math.round(node.position.y);
    const rank = rankMap.get(rankKey) ?? [];
    rank.push(node);
    rankMap.set(rankKey, rank);
  }

  const sortedRanks = Array.from(rankMap.entries())
    .sort((a, b) => a[0] - b[0])
    .map(([, rankNodes]) => rankNodes.sort((a, b) => a.position.x - b.position.x));
  if (sortedRanks.length < 2) return nodes;

  const targetColumns = Math.max(8, Math.min(16, Math.ceil(Math.sqrt(nodes.length) + sortedRanks.length / 2)));
  const slotX = NODE_W + 52;
  const slotY = NODE_H + 28;
  const rankGap = 76;

  const wrappedRanks = sortedRanks.map((rankNodes) => {
    const rows: Node<NodeData>[][] = [];
    const rowSize = rankNodes.length > targetColumns ? targetColumns : rankNodes.length;
    for (let index = 0; index < rankNodes.length; index += rowSize) {
      rows.push(rankNodes.slice(index, index + rowSize));
    }
    return rows;
  });

  const maxColumns = Math.max(...wrappedRanks.flatMap((rows) => rows.map((row) => row.length)));
  const maxWidth = maxColumns * slotX - (slotX - NODE_W);
  const positionedById = new Map<string, { x: number; y: number }>();
  let cursorY = 60;

  for (const rows of wrappedRanks) {
    rows.forEach((row, rowIndex) => {
      const rowWidth = row.length * slotX - (slotX - NODE_W);
      const rowStartX = Math.max(0, Math.round((maxWidth - rowWidth) / 2));
      row.forEach((node, colIndex) => {
        positionedById.set(node.id, {
          x: rowStartX + colIndex * slotX,
          y: cursorY + rowIndex * slotY,
        });
      });
    });

    const rankHeight = rows.length * NODE_H + (rows.length - 1) * (slotY - NODE_H);
    cursorY += rankHeight + rankGap;
  }

  return nodes.map((node) => ({
    ...node,
    position: positionedById.get(node.id) ?? node.position,
  }));
}

// ── Overview graph (file-level) ───────────────────────────────────────────────

function buildOverviewGraph(
  workbooks: WorkbookFile[],
): { nodes: Node<NodeData>[]; edges: Edge<EdgeData>[] } {
  const uploadedWorkbookAliases = new Map<string, WorkbookFile[]>();
  for (const wb of workbooks) {
    registerWorkbookAlias(uploadedWorkbookAliases, wb.name, wb);
    registerWorkbookAlias(uploadedWorkbookAliases, wb.originalName, wb);
  }

  const nodesMap = new Map<string, Node<NodeData>>();
  const edgesMap = new Map<string, EdgeData>();

  // Create one file node per uploaded workbook
  for (const wb of workbooks) {
    const id = fileNodeId(wb.name);
    if (!nodesMap.has(id)) {
      const displayName = stripExcelExt(wb.name);
      nodesMap.set(id, {
        id,
        type: 'sheet',
        position: { x: 0, y: 0 },
        data: {
          label: displayName,
          workbookName: wb.name,
          sheetName: displayName,
          sheetCount: wb.sheets.length,
          isExternal: false,
          isFileNode: true,
          isNamedRange: false,
          isTable: false,
          outgoingCount: 0,
          incomingCount: 0,
          workload: null,
        },
      });
    }
  }

  // Build inter-file edges only
  for (const wb of workbooks) {
    const sourceFileId = fileNodeId(wb.name);
    for (const sheet of wb.sheets) {
      for (const ref of sheet.references) {
        if (!ref.targetWorkbook) continue; // skip internal refs

        const targetWorkbooks = getMatchedWorkbooks(uploadedWorkbookAliases, ref.targetWorkbook);
        const targetFileIds = targetWorkbooks.length > 0
          ? targetWorkbooks.map((targetWorkbook) => ({
              id: fileNodeId(targetWorkbook.name),
              workbookName: targetWorkbook.name,
              isExternal: false,
            }))
          : [{
              id: fileNodeId(ref.targetWorkbook),
              workbookName: ref.targetWorkbook,
              isExternal: true,
            }];

        for (const target of targetFileIds) {
          if (!nodesMap.has(target.id)) {
            const displayName = stripExcelExt(target.workbookName);
            nodesMap.set(target.id, {
              id: target.id,
              type: 'sheet',
              position: { x: 0, y: 0 },
              data: {
                label: displayName,
                workbookName: target.workbookName,
                sheetName: displayName,
                isExternal: target.isExternal,
                isFileNode: true,
                isNamedRange: false,
                isTable: false,
                outgoingCount: 0,
                incomingCount: 0,
                workload: null,
              },
            });
          }

          const edgeKind: EdgeKind = target.isExternal ? 'external' : 'cross-file';
          const eid = edgeId(target.id, sourceFileId);
          if (!edgesMap.has(eid)) {
            edgesMap.set(eid, { references: [], refCount: 0, edgeKind });
          }
          const ed = edgesMap.get(eid)!;
          ed.references.push({
            sourceCell: ref.sourceCell,
            targetCells: ref.cells,
            formula: ref.formula,
          });
          ed.refCount = ed.references.length;
        }
      }
    }
  }

  // Compute degrees
  const outCounts = new Map<string, number>();
  const inCounts = new Map<string, number>();
  for (const eid of edgesMap.keys()) {
    const sep = eid.indexOf('->');
    const src = eid.slice(0, sep);
    const tgt = eid.slice(sep + 2);
    outCounts.set(src, (outCounts.get(src) ?? 0) + 1);
    inCounts.set(tgt, (inCounts.get(tgt) ?? 0) + 1);
  }
  for (const [id, node] of nodesMap.entries()) {
    node.data.outgoingCount = outCounts.get(id) ?? 0;
    node.data.incomingCount = inCounts.get(id) ?? 0;
  }

  const edges: Edge<EdgeData>[] = Array.from(edgesMap.entries()).map(([eid, data]) => {
    const sep = eid.indexOf('->');
    const source = eid.slice(0, sep);
    const target = eid.slice(sep + 2);
    return {
      id: eid,
      source,
      target,
      data,
      type: 'weighted',
      markerEnd: { type: MarkerType.ArrowClosed, width: 7, height: 7 },
    };
  });

  const nodeList = dagreLayout(Array.from(nodesMap.values()), edges, 'LR');
  return { nodes: nodeList, edges };
}

// ── Helpers ───────────────────────────────────────────────────────────────────

function sheetNodeId(workbook: string, sheet: string): string {
  return `${workbook}::${sheet}`;
}

function fileNodeId(workbook: string): string {
  return `[file]${workbook}`;
}

function edgeId(source: string, target: string): string {
  return `${source}->${target}`;
}

function makeSheetNode(id: string, workbookName: string, sheetName: string, workload: SheetWorkload | null): Node<NodeData> {
  return {
    id,
    type: 'sheet',
    position: { x: 0, y: 0 },
    data: { label: sheetName, workbookName, sheetName, isExternal: false, isFileNode: false, isNamedRange: false, isTable: false, outgoingCount: 0, incomingCount: 0, workload },
  };
}

function makeFileNode(id: string, workbookName: string): Node<NodeData> {
  const displayName = stripExcelExt(workbookName);
  return {
    id,
    type: 'sheet',
    position: { x: 0, y: 0 },
    data: { label: displayName, workbookName, sheetName: displayName, isExternal: true, isFileNode: true, isNamedRange: false, isTable: false, outgoingCount: 0, incomingCount: 0, workload: null },
  };
}

function makeNamedRangeNode(id: string, workbookName: string, name: string, cells: string, targetSheet: string, scope?: 'workbook' | 'sheet', scopeSheet?: string): Node<NodeData> {
  return {
    id,
    type: 'sheet',
    position: { x: 0, y: 0 },
    data: {
      label: name,
      workbookName,
      sheetName: name,
      isExternal: false,
      isFileNode: false,
      isNamedRange: true,
      namedRangeName: name,
      namedRangeRef: `${targetSheet}!${cells}`,
      namedRangeScope: scope,
      namedRangeScopeSheet: scopeSheet,
      isTable: false,
      outgoingCount: 0,
      incomingCount: 0,
      workload: null,
    },
  };
}

function makeTableNode(id: string, workbookName: string, tableName: string, cells: string, targetSheet: string, columns?: string[]): Node<NodeData> {
  return {
    id,
    type: 'sheet',
    position: { x: 0, y: 0 },
    data: {
      label: tableName,
      workbookName,
      sheetName: tableName,
      isExternal: false,
      isFileNode: false,
      isNamedRange: false,
      isTable: true,
      tableName,
      tableRef: `${targetSheet}!${cells}`,
      tableColumns: columns,
      outgoingCount: 0,
      incomingCount: 0,
      workload: null,
    },
  };
}

// ── Reorganize layout ─────────────────────────────────────────────────────────

/** Seeded LCG pseudo-random number generator. Returns values in [0, 1). */
function seededPrng(seed: number): () => number {
  let s = (seed >>> 0) || 1;
  return () => {
    s = ((Math.imul(1664525, s) + 1013904223) >>> 0);
    return s / 0x100000000;
  };
}

export function applyLayoutAlgorithm(
  nodes: Node<NodeData>[],
  edges: Edge<EdgeData>[],
  algorithm: LayoutAlgorithm,
  direction: LayoutDirection = 'LR',
  seed: number = 1,
): Node<NodeData>[] {
  if (algorithm === 'structured') return nodes;
  if (algorithm === 'classic') return classicLayout(nodes, edges, direction, seed);
  if (algorithm === 'radial') return radialLayout(nodes, edges, direction, seed);
  return organicLayout(nodes, edges, direction, seed);
}

function classicLayout(
  nodes: Node<NodeData>[],
  edges: Edge<EdgeData>[],
  direction: LayoutDirection,
  seed: number,
): Node<NodeData>[] {
  let baseLayout: Node<NodeData>[];
  try {
    baseLayout = dagreLayout(nodes, edges, direction, {
      preserveInputOrder: false,
      compactRanks: true,
    });
  } catch {
    return nodes;
  }

  const shuffled = shuffleWithinRanks(baseLayout, direction, seed);
  return rotateLayout(shuffled, direction, seed);
}

function organicLayout(
  nodes: Node<NodeData>[],
  edges: Edge<EdgeData>[],
  direction: LayoutDirection,
  seed: number,
): Node<NodeData>[] {
  let baseLayout: Node<NodeData>[];
  try {
    baseLayout = dagreLayout(nodes, edges, direction, {
      preserveInputOrder: false,
      compactRanks: true,
    });
  } catch {
    return nodes;
  }

  const positions = new Map<string, { x: number; y: number }>(
    baseLayout.map((node) => [node.id, { x: node.position.x, y: node.position.y }]),
  );
  const rng = seededPrng(seed ^ 0x85ebca6b);
  const axis = direction === 'LR' ? 'x' : 'y';
  const crossAxis = direction === 'LR' ? 'y' : 'x';
  const iterations = Math.min(240, Math.max(120, nodes.length * 3));
  const nodeWeights = new Map(baseLayout.map((node) => [node.id, computeNodeWeight(node)]));
  const edgeWeights = edges.map((edge) => ({
    edge,
    weight: computeEdgeWeight(edge),
  }));

  for (const pos of positions.values()) {
    pos[axis] += Math.round((rng() - 0.5) * 40);
    pos[crossAxis] += Math.round((rng() - 0.5) * 120);
  }

  const area = Math.max(nodes.length, 1) * 90000;
  const k = Math.sqrt(area / Math.max(nodes.length, 1));

  for (let iteration = 0; iteration < iterations; iteration += 1) {
    const temperature = (1 - iteration / iterations) * Math.max(24, k * 0.08);
    const disp = new Map<string, { x: number; y: number }>(
      baseLayout.map((node) => [node.id, { x: 0, y: 0 }]),
    );

    for (let i = 0; i < baseLayout.length; i += 1) {
      for (let j = i + 1; j < baseLayout.length; j += 1) {
        const a = baseLayout[i];
        const b = baseLayout[j];
        const posA = positions.get(a.id)!;
        const posB = positions.get(b.id)!;
        let dx = posB.x - posA.x;
        let dy = posB.y - posA.y;
        let distance = Math.hypot(dx, dy);
        if (distance < 1) {
          dx = (rng() - 0.5) * 2;
          dy = (rng() - 0.5) * 2;
          distance = Math.hypot(dx, dy);
        }

        const weightA = nodeWeights.get(a.id) ?? 1;
        const weightB = nodeWeights.get(b.id) ?? 1;
        const repulsive = ((k * k) / distance) * (0.6 + (weightA + weightB) * 0.18);
        const collisionGap = 80 + Math.sqrt(weightA + weightB) * 18;
        const collisionBoost = distance < collisionGap
          ? (collisionGap - distance) * 2.8
          : 0;
        const factor = (repulsive + collisionBoost) / distance;
        const offsetX = dx * factor;
        const offsetY = dy * factor;

        disp.get(a.id)!.x -= offsetX;
        disp.get(a.id)!.y -= offsetY;
        disp.get(b.id)!.x += offsetX;
        disp.get(b.id)!.y += offsetY;
      }
    }

    for (const { edge, weight } of edgeWeights) {
      const source = positions.get(edge.source);
      const target = positions.get(edge.target);
      if (!source || !target) continue;

      const dx = target.x - source.x;
      const dy = target.y - source.y;
      const distance = Math.max(1, Math.hypot(dx, dy));
      const desiredLength = k * (0.85 + 0.18 / weight);
      const spring = ((distance - desiredLength) * 0.08 * weight) / distance;
      const offsetX = dx * spring;
      const offsetY = dy * spring;

      disp.get(edge.source)!.x += offsetX;
      disp.get(edge.source)!.y += offsetY;
      disp.get(edge.target)!.x -= offsetX;
      disp.get(edge.target)!.y -= offsetY;

      const flowGap = NODE_W * 0.9 + weight * 12;
      const flowAxisDelta = direction === 'LR' ? dx : dy;
      if (flowAxisDelta < flowGap) {
        const correction = ((flowGap - flowAxisDelta) * 0.18 * weight);
        if (direction === 'LR') {
          disp.get(edge.source)!.x -= correction;
          disp.get(edge.target)!.x += correction;
        } else {
          disp.get(edge.source)!.y -= correction;
          disp.get(edge.target)!.y += correction;
        }
      }
    }

    const gravityX = average(baseLayout.map((node) => positions.get(node.id)!.x));
    const gravityY = average(baseLayout.map((node) => positions.get(node.id)!.y));
    for (const node of baseLayout) {
      const pos = positions.get(node.id)!;
      const delta = disp.get(node.id)!;
      const weight = nodeWeights.get(node.id) ?? 1;
      delta.x += (gravityX - pos.x) * 0.0025 * weight;
      delta.y += (gravityY - pos.y) * 0.0025 * weight;

      const magnitude = Math.max(1, Math.hypot(delta.x, delta.y));
      pos.x += (delta.x / magnitude) * Math.min(temperature, magnitude);
      pos.y += (delta.y / magnitude) * Math.min(temperature, magnitude);
    }
  }

  const organicNodes = baseLayout.map((node) => ({
    ...node,
    position: positions.get(node.id) ?? node.position,
  }));
  const orderedNodes = enforceFlowOrdering(normalizeLayoutBounds(organicNodes), edgeWeights, direction);
  return rotateLayout(orderedNodes, direction, seed);
}

function shuffleWithinRanks(
  nodes: Node<NodeData>[],
  direction: LayoutDirection,
  seed: number,
): Node<NodeData>[] {
  const rankAxis = direction === 'LR' ? 'x' : 'y';
  const peerAxis = direction === 'LR' ? 'y' : 'x';
  const ranks = new Map<number, Node<NodeData>[]>();

  for (const node of nodes) {
    const rankKey = Math.round(node.position[rankAxis]);
    const rank = ranks.get(rankKey) ?? [];
    rank.push(node);
    ranks.set(rankKey, rank);
  }

  const positionedById = new Map<string, { x: number; y: number }>();
  let rankIndex = 0;

  for (const [, rankNodes] of Array.from(ranks.entries()).sort((a, b) => a[0] - b[0])) {
    const orderedNodes = [...rankNodes].sort((a, b) => a.position[peerAxis] - b.position[peerAxis]);
    const availableSlots = orderedNodes.map((node) => node.position[peerAxis]);
    const rng = seededPrng(seed + rankIndex * 9973);
    const shuffledNodes = [...orderedNodes];

    for (let index = shuffledNodes.length - 1; index > 0; index -= 1) {
      const swapIndex = Math.floor(rng() * (index + 1));
      [shuffledNodes[index], shuffledNodes[swapIndex]] = [shuffledNodes[swapIndex], shuffledNodes[index]];
    }

    shuffledNodes.forEach((node, index) => {
      const nextPeerPos = availableSlots[index];
      positionedById.set(node.id, direction === 'LR'
        ? { x: node.position.x, y: nextPeerPos }
        : { x: nextPeerPos, y: node.position.y });
    });

    rankIndex += 1;
  }

  return nodes.map((node) => ({
    ...node,
    position: positionedById.get(node.id) ?? node.position,
  }));
}

function rotateLayout(
  nodes: Node<NodeData>[],
  direction: LayoutDirection,
  seed: number,
): Node<NodeData>[] {
  if (nodes.length < 2) return nodes;

  const rng = seededPrng(seed ^ 0x9e3779b9);
  const baseAngle = direction === 'LR' ? 0.22 : 0.18;
  const angle = (rng() - 0.5) * 2 * baseAngle;
  if (Math.abs(angle) < 0.02) return nodes;

  const bounds = nodes.reduce((acc, node) => ({
    minX: Math.min(acc.minX, node.position.x),
    minY: Math.min(acc.minY, node.position.y),
    maxX: Math.max(acc.maxX, node.position.x + NODE_W),
    maxY: Math.max(acc.maxY, node.position.y + NODE_H),
  }), {
    minX: Number.POSITIVE_INFINITY,
    minY: Number.POSITIVE_INFINITY,
    maxX: Number.NEGATIVE_INFINITY,
    maxY: Number.NEGATIVE_INFINITY,
  });

  const centerX = (bounds.minX + bounds.maxX) / 2;
  const centerY = (bounds.minY + bounds.maxY) / 2;
  const cos = Math.cos(angle);
  const sin = Math.sin(angle);
  const margin = 40;

  const rotated = nodes.map((node) => {
    const x = node.position.x - centerX;
    const y = node.position.y - centerY;
    return {
      node,
      x: x * cos - y * sin,
      y: x * sin + y * cos,
    };
  });

  const minRotatedX = Math.min(...rotated.map((entry) => entry.x));
  const minRotatedY = Math.min(...rotated.map((entry) => entry.y));
  const offsetX = margin - minRotatedX;
  const offsetY = margin - minRotatedY;

  return rotated.map(({ node, x, y }) => ({
    ...node,
    position: {
      x: Math.round(x + offsetX),
      y: Math.round(y + offsetY),
    },
  }));
}

export function radialLayout(
  nodes: Node<NodeData>[],
  edges: Edge<EdgeData>[],
  direction: LayoutDirection = 'LR',
  seed: number = 1,
): Node<NodeData>[] {
  if (nodes.length === 0) return nodes;

  const incoming = new Map<string, number>();
  const outgoing = new Map<string, number>();
  const incomingWeight = new Map<string, number>();
  const adjacency = new Map<string, string[]>();
  for (const node of nodes) {
    incoming.set(node.id, 0);
    outgoing.set(node.id, 0);
    incomingWeight.set(node.id, 0);
    adjacency.set(node.id, []);
  }

  for (const edge of edges) {
    const weight = computeEdgeWeight(edge);
    incoming.set(edge.target, (incoming.get(edge.target) ?? 0) + 1);
    outgoing.set(edge.source, (outgoing.get(edge.source) ?? 0) + 1);
    incomingWeight.set(edge.target, (incomingWeight.get(edge.target) ?? 0) + weight);
    adjacency.get(edge.source)?.push(edge.target);
  }

  const roots = nodes
    .filter((node) => (incoming.get(node.id) ?? 0) === 0)
    .sort((a, b) => (outgoing.get(b.id) ?? 0) - (outgoing.get(a.id) ?? 0) || a.id.localeCompare(b.id));
  const traversalStarts = roots.length > 0
    ? roots.map((node) => node.id)
    : [...nodes]
      .sort((a, b) => (outgoing.get(b.id) ?? 0) - (outgoing.get(a.id) ?? 0) || a.id.localeCompare(b.id))
      .map((node) => node.id);

  const levels = new Map<string, number>();
  const visited = new Set<string>();
  const queue = traversalStarts.map((id) => ({ id, level: 0 }));
  while (queue.length > 0) {
    const current = queue.shift()!;
    if (visited.has(current.id)) continue;
    visited.add(current.id);
    levels.set(current.id, current.level);
    for (const next of adjacency.get(current.id) ?? []) {
      if (!visited.has(next)) {
        queue.push({ id: next, level: current.level + 1 });
      }
    }
  }
  for (const node of nodes) {
    if (!levels.has(node.id)) levels.set(node.id, 0);
  }

  const layers = new Map<number, Node<NodeData>[]>();
  for (const node of nodes) {
    const level = levels.get(node.id) ?? 0;
    const layer = layers.get(level) ?? [];
    layer.push(node);
    layers.set(level, layer);
  }

  const sortedLayers = Array.from(layers.entries()).sort((a, b) => a[0] - b[0]);
  const angleOffset = seededPrng(seed ^ 0xc2b2ae35)() * Math.PI * 2;
  const centerX = 420;
  const centerY = 320;
  const baseRadiusStep = Math.max(NODE_W * 0.9, 170);
  const positions = new Map<string, { x: number; y: number }>();
  const nodeArc = NODE_W + 42;
  let radiusCursor = 0;

  sortedLayers.forEach(([level, layerNodes]) => {
    const sorted = [...layerNodes].sort((a, b) => {
      const weightDiff = (incomingWeight.get(b.id) ?? 0) - (incomingWeight.get(a.id) ?? 0);
      if (weightDiff !== 0) return weightDiff;
      const outDiff = (outgoing.get(b.id) ?? 0) - (outgoing.get(a.id) ?? 0);
      if (outDiff !== 0) return outDiff;
      return a.id.localeCompare(b.id);
    });

    if (level === 0 && sorted.length === 1) {
      positions.set(sorted[0].id, {
        x: Math.round(centerX - NODE_W / 2),
        y: Math.round(centerY - NODE_H / 2),
      });
      radiusCursor = Math.max(radiusCursor, 90);
      return;
    }

    const maxPerRing = Math.max(6, Math.floor((2 * Math.PI * Math.max(baseRadiusStep, radiusCursor + baseRadiusStep)) / nodeArc));
    const chunkSize = Math.max(4, maxPerRing);

    for (let start = 0; start < sorted.length; start += chunkSize) {
      const ringNodes = sorted.slice(start, start + chunkSize);
      const minRadiusForCount = Math.ceil((ringNodes.length * nodeArc) / (2 * Math.PI));
      const radius = Math.max(radiusCursor + baseRadiusStep, minRadiusForCount + 40);
      const ringPhase = angleOffset + level * (direction === 'LR' ? 0.22 : -0.22) + (start / chunkSize) * 0.35;

      ringNodes.forEach((node, index) => {
        const angle = ringPhase + (index / Math.max(ringNodes.length, 1)) * Math.PI * 2;
        const radialX = centerX + Math.cos(angle) * radius;
        const radialY = centerY + Math.sin(angle) * radius;
        positions.set(node.id, {
          x: Math.round(radialX - NODE_W / 2),
          y: Math.round(radialY - NODE_H / 2),
        });
      });

      radiusCursor = radius;
    }
  });

  return normalizeLayoutBounds(nodes.map((node) => ({
    ...node,
    position: positions.get(node.id) ?? node.position,
  })));
}

function enforceFlowOrdering(
  nodes: Node<NodeData>[],
  weightedEdges: Array<{ edge: Edge<EdgeData>; weight: number }>,
  direction: LayoutDirection,
): Node<NodeData>[] {
  const positions = new Map(nodes.map((node) => [node.id, { ...node.position }]));
  const axis = direction === 'LR' ? 'x' : 'y';

  for (let pass = 0; pass < 4; pass += 1) {
    for (const { edge, weight } of weightedEdges) {
      const source = positions.get(edge.source);
      const target = positions.get(edge.target);
      if (!source || !target) continue;
      const gap = NODE_W * 0.75 + weight * 10;
      const delta = target[axis] - source[axis];
      if (delta >= gap) continue;
      const correction = (gap - delta) / 2;
      source[axis] -= correction;
      target[axis] += correction;
    }
  }

  return normalizeLayoutBounds(nodes.map((node) => ({
    ...node,
    position: positions.get(node.id) ?? node.position,
  })));
}

function normalizeLayoutBounds(nodes: Node<NodeData>[]): Node<NodeData>[] {
  if (nodes.length === 0) return nodes;
  const minX = Math.min(...nodes.map((node) => node.position.x));
  const minY = Math.min(...nodes.map((node) => node.position.y));
  const margin = 40;
  const shiftX = minX < margin ? margin - minX : 0;
  const shiftY = minY < margin ? margin - minY : 0;
  if (shiftX === 0 && shiftY === 0) return nodes;
  return nodes.map((node) => ({
    ...node,
    position: {
      x: Math.round(node.position.x + shiftX),
      y: Math.round(node.position.y + shiftY),
    },
  }));
}

function computeNodeWeight(node: Node<NodeData>): number {
  const workload = node.data.workload;
  const formulaWeight = workload
    ? workload.totalFormulas + workload.crossFileRefs * 2 + workload.crossSheetRefs * 1.5
    : 0;
  return 1 + Math.log1p(formulaWeight + node.data.outgoingCount + node.data.incomingCount);
}

function computeEdgeWeight(edge: Edge<EdgeData>): number {
  const refCount = edge.data?.refCount ?? 1;
  const kindBoost = edge.data?.edgeKind === 'cross-file'
    ? 1.25
    : edge.data?.edgeKind === 'external'
      ? 0.9
      : 1;
  return Math.max(1, Math.log2(refCount + 1) * kindBoost + 0.75);
}

function average(values: number[]): number {
  return values.reduce((sum, value) => sum + value, 0) / Math.max(values.length, 1);
}
