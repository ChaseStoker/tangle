// tests/unit/resolver.test.ts
// Covers: dependency graph construction and cycle detection
import { describe, it, expect } from 'vitest'
import type { WorkbookFile, SheetReference, SheetWorkload } from '../../src/types'
import { detectCycles, buildDependencyGraph } from '../../src/lib/resolver'

// ── Helpers ───────────────────────────────────────────────────────────────────

const zeroWorkload: SheetWorkload = {
  totalFormulas: 0, withinSheetRefs: 0, crossSheetRefs: 0, crossFileRefs: 0,
}

function makeRef(targetSheet: string, targetWorkbook: string | null = null): SheetReference {
  return { targetWorkbook, targetSheet, cells: ['A1'], formula: `${targetSheet}!A1`, sourceCell: 'A1' }
}

function makeWorkbook(name: string, sheetsWithRefs: { sheetName: string; refs?: SheetReference[] }[]): WorkbookFile {
  return {
    id: name,
    name,
    namedRanges: [],
    tables: [],
    sheets: sheetsWithRefs.map(({ sheetName, refs = [] }) => ({
      workbookName: name,
      sheetName,
      references: refs,
      workload: { ...zeroWorkload },
    })),
  }
}

// ── detectCycles ──────────────────────────────────────────────────────────────

describe('detectCycles', () => {
  it('returns empty array for an acyclic graph', () => {
    const graph = {
      nodes: ['A', 'B', 'C'],
      edges: [{ from: 'A', to: 'B' }, { from: 'B', to: 'C' }],
    }
    expect(detectCycles(graph)).toHaveLength(0)
  })

  it('detects a simple two-node cycle A → B → A', () => {
    const graph = {
      nodes: ['A', 'B'],
      edges: [{ from: 'A', to: 'B' }, { from: 'B', to: 'A' }],
    }
    const cycles = detectCycles(graph)
    expect(cycles.length).toBeGreaterThan(0)
    // The cycle should contain both nodes
    const flat = cycles.flat()
    expect(flat).toContain('A')
    expect(flat).toContain('B')
  })

  it('detects a three-node cycle A → B → C → A', () => {
    const graph = {
      nodes: ['A', 'B', 'C'],
      edges: [
        { from: 'A', to: 'B' },
        { from: 'B', to: 'C' },
        { from: 'C', to: 'A' },
      ],
    }
    const cycles = detectCycles(graph)
    expect(cycles.length).toBeGreaterThan(0)
    const flat = cycles.flat()
    expect(flat).toContain('A')
    expect(flat).toContain('B')
    expect(flat).toContain('C')
  })

  it('does not detect a cycle in a diamond graph (no back-edge)', () => {
    // A → B, A → C, B → D, C → D
    const graph = {
      nodes: ['A', 'B', 'C', 'D'],
      edges: [
        { from: 'A', to: 'B' },
        { from: 'A', to: 'C' },
        { from: 'B', to: 'D' },
        { from: 'C', to: 'D' },
      ],
    }
    expect(detectCycles(graph)).toHaveLength(0)
  })

  it('handles empty graph gracefully', () => {
    expect(detectCycles({ nodes: [], edges: [] })).toHaveLength(0)
  })

  it('handles a self-loop A → A', () => {
    const graph = {
      nodes: ['A'],
      edges: [{ from: 'A', to: 'A' }],
    }
    const cycles = detectCycles(graph)
    expect(cycles.length).toBeGreaterThan(0)
    expect(cycles[0]).toContain('A')
  })

  it('canonicalizes by rotation so the same cycle found from different entry points is deduplicated', () => {
    // A → B → C → A: regardless of which node DFS starts from, only one cycle reported
    const graph = {
      nodes: ['A', 'B', 'C'],
      edges: [
        { from: 'A', to: 'B' },
        { from: 'B', to: 'C' },
        { from: 'C', to: 'A' },
      ],
    }
    const cycles = detectCycles(graph)
    expect(cycles).toHaveLength(1)
    // The canonical cycle starts at the lexicographically smallest node ('A')
    expect(cycles[0][0]).toBe('A')
    expect(new Set(cycles[0])).toEqual(new Set(['A', 'B', 'C']))
  })

  it('does NOT merge two distinct cycles sharing the same nodes (different edge sets)', () => {
    // Two separate 2-cycles over the same nodes: A→B→A AND A→C→A (both distinct)
    const graph = {
      nodes: ['A', 'B', 'C'],
      edges: [
        { from: 'A', to: 'B' },
        { from: 'B', to: 'A' }, // cycle 1: A → B → A
        { from: 'A', to: 'C' },
        { from: 'C', to: 'A' }, // cycle 2: A → C → A
      ],
    }
    const cycles = detectCycles(graph)
    // Both cycles contain node 'A', but they use different edges — they must not be merged
    expect(cycles).toHaveLength(2)
    const flatCycles = cycles.map((c) => new Set(c))
    // Each cycle should involve a different secondary node
    const hasBCycle = flatCycles.some((s) => s.has('B'))
    const hasCCycle = flatCycles.some((s) => s.has('C'))
    expect(hasBCycle).toBe(true)
    expect(hasCCycle).toBe(true)
  })
})

// ── buildDependencyGraph ──────────────────────────────────────────────────────

describe('buildDependencyGraph', () => {
  it('creates one node per sheet in the workbook', () => {
    const wb = makeWorkbook('FileA.xlsx', [{ sheetName: 'Sheet1' }, { sheetName: 'Sheet2' }])
    const graph = buildDependencyGraph([wb])
    expect(graph.nodes).toContain('FileA.xlsx::Sheet1')
    expect(graph.nodes).toContain('FileA.xlsx::Sheet2')
  })

  it('creates an edge for a cross-sheet reference', () => {
    const wb = makeWorkbook('FileA.xlsx', [
      { sheetName: 'Sheet1', refs: [makeRef('Sheet2')] },
      { sheetName: 'Sheet2' },
    ])
    const graph = buildDependencyGraph([wb])
    expect(graph.edges).toHaveLength(1)
    // Sheet1 consumes Sheet2: edge goes dataSource (Sheet2) → consumer (Sheet1)
    expect(graph.edges[0].from).toBe('FileA.xlsx::Sheet2')
    expect(graph.edges[0].to).toBe('FileA.xlsx::Sheet1')
  })

  it('deduplicates multiple refs between the same sheet pair', () => {
    const wb = makeWorkbook('FileA.xlsx', [
      {
        sheetName: 'Sheet1',
        refs: [makeRef('Sheet2'), makeRef('Sheet2')],
      },
      { sheetName: 'Sheet2' },
    ])
    const graph = buildDependencyGraph([wb])
    expect(graph.edges).toHaveLength(1)
  })

  it('creates nodes for cross-file target sheets', () => {
    const wb = makeWorkbook('FileA.xlsx', [
      { sheetName: 'Sheet1', refs: [makeRef('Prices', 'External.xlsx')] },
    ])
    const graph = buildDependencyGraph([wb])
    expect(graph.nodes).toContain('External.xlsx::Prices')
  })

  it('detects circular refs — Sheet1 ↔ Sheet2', () => {
    const wb = makeWorkbook('FileA.xlsx', [
      { sheetName: 'Sheet1', refs: [makeRef('Sheet2')] },
      { sheetName: 'Sheet2', refs: [makeRef('Sheet1')] },
    ])
    const graph = buildDependencyGraph([wb])
    const cycles = detectCycles(graph)
    expect(cycles.length).toBeGreaterThan(0)
  })
})

// ── Integration ───────────────────────────────────────────────────────────────

describe('Integration: buildDependencyGraph + detectCycles', () => {
  it('full dependency graph from two mutually-dependent workbooks detects cycle', () => {
    const wbA = makeWorkbook('A.xlsx', [
      { sheetName: 'S1', refs: [makeRef('S1', 'B.xlsx')] },
    ])
    const wbB = makeWorkbook('B.xlsx', [
      { sheetName: 'S1', refs: [makeRef('S1', 'A.xlsx')] },
    ])
    const graph = buildDependencyGraph([wbA, wbB])
    const cycles = detectCycles(graph)
    expect(cycles.length).toBeGreaterThan(0)
  })
})
