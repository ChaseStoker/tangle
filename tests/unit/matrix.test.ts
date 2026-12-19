// tests/unit/matrix.test.ts
// Covers the who-reads-whom matrix: cells, circular links, and the three row orders.
import { describe, it, expect } from 'vitest'
import type { SheetReference, WorkbookFile } from '../../src/types'
import { buildGraph, type EdgeData, type NodeData } from '../../src/lib/graph'
import { buildMatrix, cellKey } from '../../src/lib/matrix'

function ref(targetWorkbook: string | null, targetSheet: string): SheetReference {
  return { targetWorkbook, targetSheet, cells: ['A1'], formula: `${targetSheet}!A1`, sourceCell: 'B1' }
}

function workbook(name: string, sheets: Record<string, SheetReference[]>): WorkbookFile {
  return {
    id: name, name, originalName: name, namedRanges: [], tables: [],
    sheets: Object.entries(sheets).map(([sheetName, references]) => ({
      workbookName: name, sheetName, references,
      workload: { totalFormulas: references.length, withinSheetRefs: 0, crossSheetRefs: 0, crossFileRefs: 0, brokenRefs: 0, indirectRefs: 0 },
    })),
  }
}

const model = [
  workbook('Report.xlsx', { Dashboard: [ref('Model.xlsx', 'Summary')] }),
  workbook('Model.xlsx', {
    Inputs: [ref('Drivers.xlsx', 'Macro')],
    Revenue: [ref(null, 'Inputs'), ref(null, 'Inputs')],
    Summary: [ref(null, 'Revenue'), ref(null, 'Inputs')],
    Debt: [ref(null, 'Cash')],
    Cash: [ref(null, 'Debt')],
  }),
  workbook('Drivers.xlsx', { Macro: [ref('Market.xlsx', 'Prices')] }),
]

const { nodes, edges } = buildGraph(model)
const id = (sheet: string) => nodes.find((n) => n.data.sheetName === sheet)!.id
const names = (order: typeof nodes) => order.map((n) => n.data.sheetName)

describe('buildMatrix', () => {
  it('MAT-01: a cell means the row reads from the column, with its reference count and kind', () => {
    const m = buildMatrix(nodes, edges, 'workbook')
    const revenue = m.cells.get(cellKey(id('Revenue'), id('Inputs')))!
    expect(revenue.refCount).toBe(2)
    expect(revenue.kind).toBe('internal')
    expect(m.cells.has(cellKey(id('Inputs'), id('Revenue')))).toBe(false)
    expect(m.cells.get(cellKey(id('Dashboard'), id('Summary')))!.kind).toBe('cross-file')
    expect(m.reads.get(id('Summary'))).toBe(2)
    expect(m.readBy.get(id('Inputs'))).toBe(2)
  })

  it('MAT-02: marks links in a circular reference, and only those', () => {
    const m = buildMatrix(nodes, edges, 'workbook')
    expect(m.cells.get(cellKey(id('Debt'), id('Cash')))!.circular).toBe(true)
    expect(m.cells.get(cellKey(id('Cash'), id('Debt')))!.circular).toBe(true)
    expect(m.cells.get(cellKey(id('Revenue'), id('Inputs')))!.circular).toBe(false)
  })

  it('MAT-03: by workbook, workbooks follow the flow of data and external files come last', () => {
    const m = buildMatrix(nodes, edges, 'workbook')
    expect(m.bands.map((b) => b.workbookName)).toEqual(['Drivers.xlsx', 'Model.xlsx', 'Report.xlsx', 'Market.xlsx'])
    expect(m.bands.at(-1)!.external).toBe(true)
    const model = names(m.order).slice(1, 6)
    expect(model.indexOf('Inputs')).toBeLessThan(model.indexOf('Revenue'))
    expect(model.indexOf('Revenue')).toBeLessThan(model.indexOf('Summary'))
  })

  it('MAT-04: by links puts the busiest sheet first; by depth puts sources first', () => {
    expect(names(buildMatrix(nodes, edges, 'links').order)[0]).toBe('Inputs')
    const depth = names(buildMatrix(nodes, edges, 'depth').order)
    expect(depth.indexOf('Prices')).toBeLessThan(depth.indexOf('Macro'))
    expect(depth.indexOf('Summary')).toBeLessThan(depth.indexOf('Dashboard'))
    expect(buildMatrix(nodes, edges, 'depth').bands).toEqual([])
  })

  it('MAT-05: same output for the same input in any order', () => {
    const a = buildMatrix(nodes, edges, 'workbook')
    const b = buildMatrix([...nodes].reverse(), [...edges].reverse(), 'workbook')
    expect(b.order.map((n) => n.id)).toEqual(a.order.map((n) => n.id))
  })

  it('MAT-09: long chains stay fast; a loop closing the chain marks every link circular', () => {
    const n = 6000
    const big = Array.from({ length: n }, (_, i) => ({
      id: `s${i}`, position: { x: 0, y: 0 },
      data: { label: `S${i}`, workbookName: 'Big.xlsx', sheetName: `S${i}` } as NodeData,
    }))
    const chain = big.slice(1).map((node, i) => ({
      id: `e${i}`, source: big[i].id, target: node.id, data: { refCount: 1, edgeKind: 'internal' } as EdgeData,
    }))
    const t0 = performance.now()
    const open = buildMatrix(big, chain, 'workbook')
    expect(performance.now() - t0).toBeLessThan(1500)
    expect([...open.cells.values()].some((c) => c.circular)).toBe(false)

    const loop = [...chain, { id: 'back', source: big[n - 1].id, target: big[0].id, data: { refCount: 1, edgeKind: 'internal' } as EdgeData }]
    expect([...buildMatrix(big, loop, 'workbook').cells.values()].every((c) => c.circular)).toBe(true)
  })
})

