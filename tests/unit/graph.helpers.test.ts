// tests/unit/graph.helpers.test.ts
// Environment: node (default from vitest.config.ts — no override needed)
// Covers: stripExcelExt, buildOverviewGraph external file path, layout algorithms
import { describe, it, expect } from 'vitest'
import type { Node } from '@xyflow/react'
import type { SheetReference, WorkbookFile, SheetWorkload } from '../../src/types'
import { applyLayoutAlgorithm, stripExcelExt, buildGraph, radialLayout, type NodeData } from '../../src/lib/graph'

// ── Shared factory ────────────────────────────────────────────────────────────

const zeroWorkload: SheetWorkload = {
  totalFormulas: 0, withinSheetRefs: 0, crossSheetRefs: 0, crossFileRefs: 0, brokenRefs: 0, indirectRefs: 0,
}

function makeWorkbook(
  name: string,
  sheets: { sheetName: string; refs?: SheetReference[] }[],
): WorkbookFile {
  return {
    id: name,
    name,
    originalName: name,
    namedRanges: [],
    tables: [],
    sheets: sheets.map(({ sheetName, refs = [] }) => ({
      workbookName: name,
      sheetName,
      references: refs,
      workload: { ...zeroWorkload },
    })),
  }
}

function makeExternalRef(targetWorkbook: string, targetSheet: string): SheetReference {
  return {
    targetWorkbook,
    targetSheet,
    cells: ['A1'],
    formula: `[${targetWorkbook}]${targetSheet}!A1`,
    sourceCell: 'A1',
  }
}

// ── HELPER-01: stripExcelExt ─────────────────────────────────────────────────

describe('HELPER-01: stripExcelExt removes the Excel extension', () => {
  it('strips .xlsx extension', () => {
    expect(stripExcelExt('Report.xlsx')).toBe('Report')
  })

  it('strips .xls extension', () => {
    expect(stripExcelExt('Data.xls')).toBe('Data')
  })

  it('strips .xlsm extension', () => {
    expect(stripExcelExt('Model.xlsm')).toBe('Model')
  })

  it('strips .xlsb extension', () => {
    expect(stripExcelExt('Archive.xlsb')).toBe('Archive')
  })

  it('is case-insensitive when stripping', () => {
    expect(stripExcelExt('File.XLSX')).toBe('File')
    expect(stripExcelExt('File.Xlsx')).toBe('File')
  })

  it('leaves name unchanged when no Excel extension is present', () => {
    expect(stripExcelExt('README')).toBe('README')
    expect(stripExcelExt('report.pdf')).toBe('report.pdf')
  })

  it('strips only the trailing Excel extension, preserving dots in the stem', () => {
    expect(stripExcelExt('my.report.xlsx')).toBe('my.report')
  })
})

// ── HELPER-04: overview mode handles external file refs ───────────────────────

describe('HELPER-04: overview mode — external file reference', () => {
  it('overview with external ref produces an external node for the non-uploaded file', () => {
    const ref = makeExternalRef('External.xlsx', 'Data')
    const wbA = makeWorkbook('FileA.xlsx', [{ sheetName: 'Sheet1', refs: [ref] }])
    const { nodes } = buildGraph([wbA], 'overview')
    const externalNode = nodes.find(n => n.data.isExternal)
    expect(externalNode).toBeDefined()
    expect(externalNode?.data.workbookName).toBe('External.xlsx')
    expect(externalNode?.data.label).toBe('External') // stripExcelExt applied
  })

  it('overview with external ref produces an edge of kind "external"', () => {
    const ref = makeExternalRef('External.xlsx', 'Data')
    const wbA = makeWorkbook('FileA.xlsx', [{ sheetName: 'Sheet1', refs: [ref] }])
    const { edges } = buildGraph([wbA], 'overview')
    const externalEdge = edges.find(e => e.data?.edgeKind === 'external')
    expect(externalEdge).toBeDefined()
  })

  it('overview with cross-file ref to uploaded workbook produces "cross-file" edge', () => {
    const ref = makeExternalRef('FileB.xlsx', 'Sheet1')
    const wbA = makeWorkbook('FileA.xlsx', [{ sheetName: 'Sheet1', refs: [ref] }])
    const wbB = makeWorkbook('FileB.xlsx', [{ sheetName: 'Sheet1' }])
    const { edges } = buildGraph([wbA, wbB], 'overview')
    const crossFileEdge = edges.find(e => e.data?.edgeKind === 'cross-file')
    expect(crossFileEdge).toBeDefined()
  })
})

// ── HELPER-06: cross-file ref to non-existent sheet in uploaded workbook ───────

describe('HELPER-06: cross-file ref to unregistered sheet in uploaded workbook', () => {
  it('creates a node for the missing target sheet when it is in an uploaded workbook', () => {
    // FileA refs a sheet "Phantom" in FileB, but FileB only declares "Sheet1"
    const phantomRef: SheetReference = {
      targetWorkbook: 'FileB.xlsx',
      targetSheet: 'Phantom',
      cells: ['A1'],
      formula: '[FileB.xlsx]Phantom!A1',
      sourceCell: 'A1',
    }
    const wbA = makeWorkbook('FileA.xlsx', [{ sheetName: 'Sheet1', refs: [phantomRef] }])
    const wbB = makeWorkbook('FileB.xlsx', [{ sheetName: 'Sheet1' }])
    const { nodes, edges } = buildGraph([wbA, wbB], 'graph')
    // Node for "Phantom" should be auto-created since FileB is uploaded
    const phantomNode = nodes.find(n => n.data.sheetName === 'Phantom')
    expect(phantomNode).toBeDefined()
    // And there should be an edge connecting it
    expect(edges.length).toBeGreaterThan(0)
  })
})

describe('HELPER-07: classic and organic layouts', () => {
  function makeNode(id: string, workbookName: string, x: number, y: number): Node<NodeData> {
    return {
      id,
      type: 'sheet',
      position: { x, y },
      data: {
        label: id,
        workbookName,
        sheetName: id,
        isExternal: false,
        isFileNode: false,
        isNamedRange: false,
        isTable: false,
        outgoingCount: 0,
        incomingCount: 0,
        workload: null,
      },
    }
  }

  it('returns deterministic positions for the same seed', () => {
    const nodes = [
      makeNode('n1', 'FileA.xlsx', 0, 0),
      makeNode('n2', 'FileA.xlsx', 10, 10),
      makeNode('n3', 'FileB.xlsx', 20, 20),
      makeNode('n4', 'FileB.xlsx', 30, 30),
      makeNode('n5', 'FileB.xlsx', 40, 40),
    ]
    const edges = [
      { id: 'n1->n2', source: 'n1', target: 'n2', data: { references: [], refCount: 0, edgeKind: 'internal' as const }, type: 'weighted' as const },
      { id: 'n1->n3', source: 'n1', target: 'n3', data: { references: [], refCount: 0, edgeKind: 'cross-file' as const }, type: 'weighted' as const },
      { id: 'n1->n4', source: 'n1', target: 'n4', data: { references: [], refCount: 0, edgeKind: 'cross-file' as const }, type: 'weighted' as const },
      { id: 'n1->n5', source: 'n1', target: 'n5', data: { references: [], refCount: 0, edgeKind: 'cross-file' as const }, type: 'weighted' as const },
    ]

    const first = applyLayoutAlgorithm(nodes, edges, 'classic', 'LR', 42)
    const second = applyLayoutAlgorithm(nodes, edges, 'classic', 'LR', 42)

    expect(first.map((node) => node.position)).toEqual(second.map((node) => node.position))
  })

  it('can generate a different layout for a different seed', () => {
    const nodes = [
      makeNode('n1', 'FileA.xlsx', 0, 0),
      makeNode('n2', 'FileA.xlsx', 10, 10),
      makeNode('n3', 'FileB.xlsx', 20, 20),
      makeNode('n4', 'FileB.xlsx', 30, 30),
      makeNode('n5', 'FileB.xlsx', 40, 40),
    ]
    const edges = [
      { id: 'n1->n2', source: 'n1', target: 'n2', data: { references: [], refCount: 0, edgeKind: 'internal' as const }, type: 'weighted' as const },
      { id: 'n1->n3', source: 'n1', target: 'n3', data: { references: [], refCount: 0, edgeKind: 'cross-file' as const }, type: 'weighted' as const },
      { id: 'n1->n4', source: 'n1', target: 'n4', data: { references: [], refCount: 0, edgeKind: 'cross-file' as const }, type: 'weighted' as const },
      { id: 'n1->n5', source: 'n1', target: 'n5', data: { references: [], refCount: 0, edgeKind: 'cross-file' as const }, type: 'weighted' as const },
    ]

    const first = applyLayoutAlgorithm(nodes, edges, 'classic', 'LR', 1)
    const alternatives = [2, 3, 4, 5].map((seed) => applyLayoutAlgorithm(nodes, edges, 'classic', 'LR', seed))

    expect(alternatives.some((candidate) =>
      first.some((node, index) => {
        const other = candidate[index]
        return node.position.x !== other.position.x || node.position.y !== other.position.y
      }))).toBe(true)
  })

  it('preserves a layered left-to-right layout instead of using a grid', () => {
    const { nodes, edges } = buildGraph([
      makeWorkbook('FileA.xlsx', [{ sheetName: 'Source1' }, { sheetName: 'Source2' }]),
      makeWorkbook('FileB.xlsx', [{
        sheetName: 'Consumer',
        refs: [
          { targetWorkbook: 'FileA.xlsx', targetSheet: 'Source1', cells: ['A1'], formula: '[FileA.xlsx]Source1!A1', sourceCell: 'A1' },
          { targetWorkbook: 'FileA.xlsx', targetSheet: 'Source2', cells: ['A1'], formula: '[FileA.xlsx]Source2!A1', sourceCell: 'A2' },
        ],
      }]),
    ], 'graph', new Set(), false, false, 'LR')

    const randomized = applyLayoutAlgorithm(nodes, edges, 'classic', 'LR', 7)
    const byId = new Map(randomized.map((node) => [node.id, node.position]))

    expect(byId.get('FileA.xlsx::Source1')!.x).toBeLessThan(byId.get('FileB.xlsx::Consumer')!.x)
    expect(byId.get('FileA.xlsx::Source2')!.x).toBeLessThan(byId.get('FileB.xlsx::Consumer')!.x)
  })

  it('applyLayoutAlgorithm uses the organic layout for the organic option', () => {
    const { nodes, edges } = buildGraph([
      makeWorkbook('FileA.xlsx', [{ sheetName: 'Source1' }, { sheetName: 'Source2' }]),
      makeWorkbook('FileB.xlsx', [{
        sheetName: 'Consumer',
        refs: [
          { targetWorkbook: 'FileA.xlsx', targetSheet: 'Source1', cells: ['A1'], formula: '[FileA.xlsx]Source1!A1', sourceCell: 'A1' },
          { targetWorkbook: 'FileA.xlsx', targetSheet: 'Source2', cells: ['A1'], formula: '[FileA.xlsx]Source2!A1', sourceCell: 'A2' },
        ],
      }]),
    ], 'graph', new Set(), false, false, 'LR')

    const organic = applyLayoutAlgorithm(nodes, edges, 'organic', 'LR', 11)
    const byId = new Map(organic.map((node) => [node.id, node.position]))
    expect(byId.get('FileA.xlsx::Source1')!.x).toBeLessThan(byId.get('FileB.xlsx::Consumer')!.x)
  })
})

describe('HELPER-08: radialLayout', () => {
  it('places roots closer to the center than downstream nodes', () => {
    const ref1 = makeExternalRef('FileB.xlsx', 'Input1')
    const ref2 = makeExternalRef('FileB.xlsx', 'Input2')
    const source = makeWorkbook('FileA.xlsx', [{ sheetName: 'Consumer', refs: [ref1, ref2] }])
    const upstream = makeWorkbook('FileB.xlsx', [{ sheetName: 'Input1' }, { sheetName: 'Input2' }])
    const { nodes, edges } = buildGraph([source, upstream], 'graph', new Set(), false, false, 'LR')
    const radial = radialLayout(nodes, edges, 'LR', 5)
    const byId = new Map(radial.map((node) => [node.id, node.position]))

    const centerDistance = (position: { x: number; y: number }) => Math.hypot(position.x - 420, position.y - 320)
    expect(centerDistance(byId.get('FileB.xlsx::Input1')!)).toBeLessThan(centerDistance(byId.get('FileA.xlsx::Consumer')!))
  })
})
