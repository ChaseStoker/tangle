// tests/unit/islands.test.ts
// Covers the islands layout: one region per workbook, no overlaps, stable output.
import { describe, it, expect } from 'vitest'
import type { SheetReference, WorkbookFile } from '../../src/types'
import { applyLayoutAlgorithm, buildGraph } from '../../src/lib/graph'
import { ARC_ROOM, CAPSULE_H, CAPSULE_W, ISLAND_PAD, flowDepths, forwardEdges, islandBounds, islandsLayout, layoutScore, packRows } from '../../src/lib/islands'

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
]

const size = () => ({ width: CAPSULE_W, height: CAPSULE_H })

function laidOut() {
  const { nodes, edges } = buildGraph(model)
  return { nodes: islandsLayout(nodes, edges), edges }
}

describe('islandsLayout', () => {
  it('ISL-01: draws one island per workbook, external files included', () => {
    const { nodes, edges } = laidOut()
    const islands = islandBounds(nodes, edges, size)
    expect(islands.map((i) => i.workbookName)).toEqual(['Drivers.xlsx', 'Market.xlsx', 'Model.xlsx', 'Report.xlsx'])
    expect(islands.find((i) => i.workbookName === 'Market.xlsx')!.external).toBe(true)
    expect(islands.find((i) => i.workbookName === 'Model.xlsx')!.external).toBe(false)
    expect(islands.find((i) => i.workbookName === 'Model.xlsx')!.sheetCount).toBe(4)
  })

  it('ISL-02: islands never overlap', () => {
    const { nodes, edges } = laidOut()
    const islands = islandBounds(nodes, edges, size)
    for (const a of islands) {
      for (const b of islands) {
        if (a === b) continue
        const apart = a.x + a.width <= b.x || b.x + b.width <= a.x || a.y + a.height <= b.y || b.y + b.height <= a.y
        expect(apart, `${a.workbookName} overlaps ${b.workbookName}`).toBe(true)
      }
    }
  })

  it('ISL-03: inside an island, a sheet sits right of the sheets it reads', () => {
    const { nodes } = laidOut()
    const at = (sheet: string) => nodes.find((n) => n.data.sheetName === sheet)!.position
    expect(at('Revenue').x).toBeGreaterThan(at('Inputs').x)
    expect(at('Summary').x).toBeGreaterThan(at('Revenue').x)
  })

  it('ISL-04: gives the same positions for the same input, in any order', () => {
    const { nodes, edges } = buildGraph(model)
    const first = islandsLayout(nodes, edges).map((n) => [n.id, n.position])
    const shuffled = islandsLayout([...nodes].reverse(), [...edges].reverse())
    const second = new Map(shuffled.map((n) => [n.id, n.position]))
    for (const [id, position] of first) expect(second.get(id as string)).toEqual(position)
  })

  it('ISL-05: leaves room above an island for links that arc over its sheets', () => {
    // Summary reads Inputs two columns away in the same row, so that link arcs.
    const { nodes, edges } = laidOut()
    const island = islandBounds(nodes, edges, size).find((i) => i.workbookName === 'Model.xlsx')!
    const top = Math.min(...nodes.filter((n) => n.data.workbookName === 'Model.xlsx').map((n) => n.position.y))
    expect(top - island.y).toBe(ISLAND_PAD.top + ARC_ROOM)
  })

  it('ISL-06: survives a circular reference', () => {
    const loop = [workbook('Loop.xlsx', { A: [ref(null, 'B')], B: [ref(null, 'A')] })]
    const { nodes, edges } = buildGraph(loop)
    const placed = applyLayoutAlgorithm(nodes, edges, 'islands')
    expect(placed.every((n) => Number.isFinite(n.position.x) && Number.isFinite(n.position.y))).toBe(true)
    expect(placed[0].position).not.toEqual(placed[1].position)
  })

  it('ISL-07: top to bottom stacks an island\'s chain downwards', () => {
    const { nodes, edges } = buildGraph(model)
    const placed = islandsLayout(nodes, edges, 'TB')
    const at = (sheet: string) => placed.find((n) => n.data.sheetName === sheet)!.position
    expect(at('Revenue').y).toBeGreaterThan(at('Inputs').y)
  })

  it('ISL-08: a cycle lays out the same whatever order its edges come in', () => {
    // A feeds B and C; B and C read each other.
    const { nodes, edges } = buildGraph([
      workbook('Loop.xlsx', { A: [], B: [ref(null, 'A'), ref(null, 'C')], C: [ref(null, 'A'), ref(null, 'B')] }),
    ])
    const pos = (es: typeof edges) =>
      Object.fromEntries(islandsLayout(nodes, es).map((n) => [n.id, n.position]))
    expect(pos([...edges].reverse())).toEqual(pos(edges))
  })

  it('ISL-09: the biggest workbook leads, and an external file sits just before the workbook that reads it', () => {
    const { nodes, edges } = buildGraph([
      workbook('a-small.xlsx', { One: [], Two: [ref(null, 'One')] }),
      workbook('z-main.xlsx', { In: [], Calc: [ref(null, 'In')], Out: [ref(null, 'Calc')], Notes: [] }),
      workbook('m-reader.xlsx', { Sheet1: [ref('Ext.xlsx', 'Data')] }),
    ])
    const islands = islandBounds(islandsLayout(nodes, edges), edges, size)
    const at = (name: string) => islands.find((i) => i.workbookName === name)!
    // Reading order: left to right along a row, rows top to bottom.
    const order = [...islands].sort((p, q) => p.y - q.y || p.x - q.x).map((i) => i.workbookName)
    expect(order[0]).toBe('z-main.xlsx')
    expect(order.indexOf('Ext.xlsx')).toBe(order.indexOf('m-reader.xlsx') - 1)
    expect(at('Ext.xlsx').external).toBe(true)
  })

  it('ISL-12: a loop is cut at its weakest link, not at the sheet whose name sorts first', () => {
    // Income reads Balance once (the interest loop); Balance reads Income ten times.
    const heavy = Array.from({ length: 10 }, (_, i) => ({ ...ref(null, 'Income'), sourceCell: `B${i + 1}` }))
    const { nodes, edges } = buildGraph([
      workbook('Model.xlsx', { Balance: heavy, Income: [ref(null, 'Balance')] }),
    ])
    const depth = flowDepths(nodes, edges)
    const at = (sheet: string) => depth.get(nodes.find((n) => n.data.sheetName === sheet)!.id)!
    expect(at('Income')).toBeLessThan(at('Balance'))
  })

  it('ISL-14: a one-way link between two loops is never treated as closing a loop', () => {
    const e = (source: string, target: string, refCount = 1) =>
      ({ id: `${source}->${target}`, source, target, data: { refCount } }) as unknown as Parameters<typeof forwardEdges>[1][number]
    const nodes = ['A', 'B', 'C', 'D'].map((id) => ({ id, position: { x: 0, y: 0 }, data: { workbookName: 'W' } })) as unknown as Parameters<typeof forwardEdges>[0]
    const edges = [e('A', 'B'), e('B', 'A'), e('B', 'C'), e('D', 'C'), e('C', 'D', 10)]
    expect(forwardEdges(nodes, edges).map((x) => x.id)).toContain('B->C')
  })

  it('ISL-15: a sheet that reads itself does not stop the chain after it', () => {
    const e = (source: string, target: string) =>
      ({ id: `${source}->${target}`, source, target, data: { refCount: 1 } }) as unknown as Parameters<typeof forwardEdges>[1][number]
    const nodes = ['Z', 'Y', 'A'].map((id) => ({ id, position: { x: 0, y: 0 }, data: { workbookName: id } })) as unknown as Parameters<typeof forwardEdges>[0]
    const depth = flowDepths(nodes, [e('Z', 'Z'), e('Z', 'Y'), e('Y', 'A')])
    expect([depth.get('Z'), depth.get('Y'), depth.get('A')]).toEqual([0, 1, 2])
  })

  it('ISL-16: a long chain with no loops lays out quickly', () => {
    const ids = Array.from({ length: 10000 }, (_, i) => `n${String((i * 7919) % 10000).padStart(5, '0')}`)
    const nodes = ids.map((id) => ({ id, position: { x: 0, y: 0 }, data: { workbookName: 'W' } })) as unknown as Parameters<typeof forwardEdges>[0]
    const edges = ids.slice(1).map((id, i) => ({ id: `e${i}`, source: ids[i], target: id, data: { refCount: 1 } })) as unknown as Parameters<typeof forwardEdges>[1]
    const t = performance.now()
    const depth = flowDepths(nodes, edges)
    expect(performance.now() - t).toBeLessThan(500)
    expect(depth.get(ids[9999])).toBe(9999)
  })

  it('ISL-17: many small loops in a chain lay out quickly', () => {
    // 5000 two-sheet loops a <-> b, each b feeding the next a: 10,000 links inside loops.
    const ids: string[] = []
    for (let i = 0; i < 5000; i++) ids.push(`a${String(i).padStart(4, '0')}`, `b${String(i).padStart(4, '0')}`)
    const nodes = ids.map((id) => ({ id, position: { x: 0, y: 0 }, data: { workbookName: 'W' } })) as unknown as Parameters<typeof forwardEdges>[0]
    const raw: [string, string][] = []
    for (let i = 0; i < 5000; i++) {
      raw.push([ids[2 * i], ids[2 * i + 1]], [ids[2 * i + 1], ids[2 * i]])
      if (i < 4999) raw.push([ids[2 * i + 1], ids[2 * i + 2]])
    }
    const edges = raw.map(([source, target], i) => ({ id: `e${i}`, source, target, data: { refCount: 1 } })) as unknown as Parameters<typeof forwardEdges>[1]
    const t = performance.now()
    const depth = flowDepths(nodes, edges)
    expect(performance.now() - t).toBeLessThan(500)
    // Each loop is cut once, so every loop adds two columns.
    expect(depth.get(ids[9999])).toBe(9999)
  })

  it('ISL-18: many sheets feeding one summary sheet lay out quickly', () => {
    const nodes = Array.from({ length: 20001 }, (_, i) => ({ id: `n${i}`, position: { x: 0, y: 0 }, data: { workbookName: 'W', sheetName: `S${i}` } })) as unknown as Parameters<typeof islandsLayout>[0]
    const edges = Array.from({ length: 20000 }, (_, i) => ({ id: `e${i}`, source: `n${i + 1}`, target: 'n0', data: { refCount: 1 } })) as unknown as Parameters<typeof islandsLayout>[1]
    const t = performance.now()
    const placed = islandsLayout(nodes, edges)
    expect(performance.now() - t).toBeLessThan(3000)
    expect(placed).toHaveLength(20001)
  })

  it('ISL-19: one big loop of shuffled sheets lays out quickly', () => {
    const ids = Array.from({ length: 20000 }, (_, i) => `n${String((i * 7919) % 20000).padStart(5, '0')}`)
    const nodes = ids.map((id) => ({ id, position: { x: 0, y: 0 }, data: { workbookName: 'W' } })) as unknown as Parameters<typeof forwardEdges>[0]
    const edges = ids.map((id, i) => ({ id: `e${i}`, source: id, target: ids[(i + 1) % ids.length], data: { refCount: 1 } })) as unknown as Parameters<typeof forwardEdges>[1]
    const t = performance.now()
    const depth = flowDepths(nodes, edges)
    expect(performance.now() - t).toBeLessThan(3000)
    // Cut once, the ring becomes one chain 20,000 sheets deep.
    expect(Math.max(...depth.values())).toBe(19999)
  })

  it('ISL-20: hundreds of workbooks lay out quickly', () => {
    const raw: { id: string; wb: string }[] = []
    const links: [string, string][] = []
    for (let w = 0; w < 600; w++) {
      const n = 5 + (w % 3)
      for (let i = 0; i < n; i++) raw.push({ id: `w${w}s${i}`, wb: `W${w}` })
      for (let i = 1; i < n - 1; i++) links.push([`w${w}s${i}`, `w${w}s${i + 1}`])
    }
    const nodes = raw.map(({ id, wb }) => ({ id, position: { x: 0, y: 0 }, data: { workbookName: wb, sheetName: id } })) as unknown as Parameters<typeof islandsLayout>[0]
    const edges = links.map(([source, target], i) => ({ id: `e${i}`, source, target, data: { refCount: 1 } })) as unknown as Parameters<typeof islandsLayout>[1]
    const t = performance.now()
    const placed = islandsLayout(nodes, edges)
    expect(performance.now() - t).toBeLessThan(3000)
    expect(placed).toHaveLength(raw.length)
  })

  it('ISL-13: sheets in a column are ordered so their links do not cross', () => {
    // In id order, A sits above B and C above D, so A -> D and B -> C would cross.
    const { nodes, edges } = buildGraph([
      workbook('Model.xlsx', { A: [], B: [], C: [ref(null, 'B')], D: [ref(null, 'A')] }),
    ])
    const placed = islandsLayout(nodes, edges)
    const position = new Map(placed.map((n) => [n.id, n.position]))
    expect(layoutScore(position, edges)).toBe(0)
  })
})

describe('packRows', () => {
  it('ISL-10: islands go side by side when one tall stack would be drawn smaller', () => {
    const boxes = [{ width: 400, height: 200 }, { width: 700, height: 150 }, { width: 400, height: 120 }, { width: 900, height: 300 }]
    const packed = packRows(boxes, 1.45)
    // Stacking all four would be 900 wide and over 800 tall; rows that share width come out nearer the canvas's shape.
    expect(new Set(packed.rowOf).size).toBeLessThan(boxes.length)
    expect(packed.width / packed.height).toBeGreaterThan(1)
    // Order is kept: rows only ever move forward.
    expect(packed.rowOf).toEqual([...packed.rowOf].sort((a, b) => a - b))
  })

  it('ISL-11: a long run of small islands wraps instead of making one thin strip', () => {
    const boxes = Array.from({ length: 8 }, () => ({ width: 300, height: 120 }))
    const packed = packRows(boxes, 1.45)
    expect(new Set(packed.rowOf).size).toBeGreaterThan(1)
    expect(packed.width / packed.height).toBeLessThan(4)
  })
})
