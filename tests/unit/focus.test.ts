// tests/unit/focus.test.ts
// Covers the focus layout: feeders in columns to the left, readers to the right, the rest parked below.
import { describe, it, expect } from 'vitest'
import type { SheetReference, WorkbookFile } from '../../src/types'
import { buildGraph } from '../../src/lib/graph'
import { FOCUS_CARD_W, focusLayout, longestChainThrough } from '../../src/lib/focus'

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
  workbook('Drivers.xlsx', { Macro: [ref('Market.xlsx', 'Prices')], FX: [] }),
  workbook('Model.xlsx', {
    Inputs: [ref('Drivers.xlsx', 'Macro'), ref('Drivers.xlsx', 'FX')],
    Revenue: [ref(null, 'Inputs')],
    Costs: [ref(null, 'Inputs')],
    Summary: [ref(null, 'Revenue'), ref(null, 'Costs'), ref(null, 'Inputs')],
  }),
  workbook('Report.xlsx', { Dashboard: [ref('Model.xlsx', 'Summary')] }),
  workbook('Notes.xlsx', { Readme: [] }),
]

const { nodes, edges } = buildGraph(model)
const id = (sheet: string) => nodes.find((n) => n.data.sheetName === sheet)!.id

describe('focusLayout', () => {
  it('FOC-01: puts sheets that feed the focused one on the left and sheets that read from it on the right', () => {
    const f = focusLayout(nodes, edges, id('Inputs'), 1)
    const at = (sheet: string) => f.nodes.find((n) => n.id === id(sheet))!.position
    const focusX = at('Inputs').x
    for (const s of ['Macro', 'FX']) {
      expect(f.level.get(id(s))).toBe(-1)
      expect(at(s).x).toBeLessThan(focusX)
    }
    for (const s of ['Revenue', 'Costs', 'Summary']) {
      expect(f.level.get(id(s))).toBe(1)
      expect(at(s).x).toBeGreaterThanOrEqual(focusX + FOCUS_CARD_W)
    }
  })

  it('FOC-02: one step parks sheets two steps away; two steps brings them into a further column', () => {
    const one = focusLayout(nodes, edges, id('Inputs'), 1)
    expect(one.parked.has(id('Dashboard'))).toBe(true)
    const two = focusLayout(nodes, edges, id('Inputs'), 2)
    expect(two.level.get(id('Dashboard'))).toBe(2)
    const x = (sheet: string) => two.nodes.find((n) => n.id === id(sheet))!.position.x
    expect(x('Dashboard')).toBeGreaterThan(x('Summary'))
  })

  it('FOC-03: "all" follows links to the end, and unconnected sheets stay parked below', () => {
    const f = focusLayout(nodes, edges, id('Inputs'), 'all')
    expect(f.parked.has(id('Readme'))).toBe(true)
    expect([...f.parked].every((p) => !f.level.has(p))).toBe(true)
    const lowest = Math.max(...f.nodes.filter((n) => f.level.has(n.id)).map((n) => n.position.y))
    expect(f.nodes.find((n) => n.id === id('Readme'))!.position.y).toBeGreaterThan(lowest)
    expect(f.labels.parkedY).not.toBeNull()
  })

  it('FOC-04: a sheet nothing feeds has no "feeds it" column', () => {
    const f = focusLayout(nodes, edges, id('FX'), 'all')
    expect(f.labels.feedsX).toBeNull()
    expect(f.labels.readsX).not.toBeNull()
  })

  it('FOC-05: keeps every node, and gives the same output twice', () => {
    const a = focusLayout(nodes, edges, id('Revenue'), 2)
    const b = focusLayout([...nodes].reverse(), [...edges].reverse(), id('Revenue'), 2)
    expect(a.nodes).toHaveLength(nodes.length)
    const pos = (l: typeof a) => Object.fromEntries(l.nodes.map((n) => [n.id, n.position]))
    expect(pos(b)).toEqual(pos(a))
  })
})

describe('longestChainThrough', () => {
  const names = (ids: string[]) => ids.map((i) => nodes.find((n) => n.id === i)!.data.sheetName)

  it('FOC-06: runs from the first input to the last output through the sheet, in flow order', () => {
    expect(names(longestChainThrough(nodes, edges, id('Inputs')))).toEqual(['Market', 'Macro', 'Inputs', 'Costs', 'Summary', 'Dashboard'])
  })

  it('FOC-07: a sheet at either end still gets the whole chain', () => {
    expect(names(longestChainThrough(nodes, edges, id('Dashboard')))).toEqual(['Market', 'Macro', 'Inputs', 'Costs', 'Summary', 'Dashboard'])
    expect(names(longestChainThrough(nodes, edges, id('FX')))).toEqual(['FX', 'Inputs', 'Costs', 'Summary', 'Dashboard'])
  })

  it('FOC-08: an unlinked sheet is a chain of one, and an unknown id gives none', () => {
    expect(longestChainThrough(nodes, edges, id('Readme'))).toEqual([id('Readme')])
    expect(longestChainThrough(nodes, edges, 'nope')).toEqual([])
  })

  it('FOC-09: a loop does not stop the walk', () => {
    const loop = buildGraph([workbook('Loop.xlsx', { A: [ref(null, 'B')], B: [ref(null, 'A')], C: [ref(null, 'B')] })])
    const chain = longestChainThrough(loop.nodes, loop.edges, loop.nodes.find((n) => n.data.sheetName === 'C')!.id)
    expect(chain.length).toBeGreaterThanOrEqual(2)
    expect(new Set(chain).size).toBe(chain.length)
  })
})

describe('focus column order', () => {
  it('FOC-10: orders each column so links to the next column do not cross', () => {
    // Hub feeds A and B; A feeds Y and B feeds X. In id order A, B sit above X, Y, which would cross.
    const g = buildGraph([
      workbook('M.xlsx', { Hub: [], A: [ref(null, 'Hub')], B: [ref(null, 'Hub')], X: [ref(null, 'B')], Y: [ref(null, 'A')] }),
    ])
    const at = (sheet: string) => g.nodes.find((n) => n.data.sheetName === sheet)!.id
    const out = focusLayout(g.nodes, g.edges, at('Hub'), 'all')
    const y = (sheet: string) => out.nodes.find((n) => n.id === at(sheet))!.position.y
    expect(Math.sign(y('A') - y('B'))).toBe(Math.sign(y('Y') - y('X')))
  })
})

