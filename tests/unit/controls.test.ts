import { describe, it, expect } from 'vitest'
import type { WorkbookFile, SheetReference, SheetWorkload } from '../../src/types'
import { buildGraph } from '../../src/lib/graph'
import { parseUrlState, withUrlState } from '../../src/components/Graph/urlState'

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

const crossFileRef: SheetReference = {
  targetWorkbook: 'FileB.xlsx',
  targetSheet: 'Sheet1',
  cells: ['A1'],
  formula: '[FileB.xlsx]Sheet1!A1',
  sourceCell: 'A1',
}

const wbA = makeWorkbook('FileA.xlsx', [{ sheetName: 'Sheet1', refs: [crossFileRef] }])
const wbB = makeWorkbook('FileB.xlsx', [{ sheetName: 'Sheet1' }])

describe('CTRL-02: layout stays deterministic', () => {
  it('graph mode produces identical positions across runs', () => {
    const { nodes: first } = buildGraph([wbA, wbB], 'graph')
    const { nodes: second } = buildGraph([wbA, wbB], 'graph')
    const secondById = new Map(second.map((n) => [n.id, n.position]))

    for (const node of first) {
      expect(secondById.get(node.id)).toEqual(node.position)
    }
  })

  it('TB direction stays deterministic across runs', () => {
    const { nodes: first } = buildGraph([wbA, wbB], 'graph', new Set(), false, false, 'TB')
    const { nodes: second } = buildGraph([wbA, wbB], 'graph', new Set(), false, false, 'TB')
    const secondById = new Map(second.map((n) => [n.id, n.position]))

    for (const node of first) {
      expect(secondById.get(node.id)).toEqual(node.position)
    }
  })
})

describe('CTRL-03: legacy grouping URL state is ignored', () => {
  it('ignores old by-type/by-table values when restoring control state', () => {
    expect(parseUrlState('?group=by-type')).toEqual({ viewMode: 'graph', dir: 'LR', fit: true })
    expect(parseUrlState('?group=by-table&view=matrix&dir=TB&fit=false')).toEqual({ viewMode: 'matrix', dir: 'TB', fit: false })
  })

  it('opens the retired Overview view as Graph', () => {
    expect(parseUrlState('?view=overview').viewMode).toBe('graph')
  })

  it('removes stale group params when persisting URL state', () => {
    const params = new URLSearchParams(withUrlState('?group=by-type&view=overview&x=1', { viewMode: 'graph', dir: 'TB', fit: true }))
    expect(params.get('view')).toBe('graph')
    expect(params.get('dir')).toBe('TB')
    expect(params.get('fit')).toBe('true')
    expect(params.get('x')).toBe('1')
    expect(params.has('group')).toBe(false)
  })
})
