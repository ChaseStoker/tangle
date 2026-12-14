import { describe, it, expect } from 'vitest'
import { nodeKind } from '../../src/components/Graph/constants'
import { EDGE_KINDS, EDGE_KIND_ORDER, kindRecord } from '../../src/components/Graph/edge-helpers'
import type { NodeData } from '../../src/lib/graph'

const base: NodeData = {
  label: 'x', workbookName: 'a.xlsx', sheetName: 'x',
  isExternal: false, isFileNode: false, isNamedRange: false, isTable: false,
  outgoingCount: 0, incomingCount: 0, workload: null,
}

describe('nodeKind (one rule for canvas, detail panel and minimap)', () => {
  it('KIND-01: a loaded workbook is a workbook; one only named in formulas is an external file', () => {
    // Overview draws loaded workbooks as file nodes; they must not look external.
    expect(nodeKind({ ...base, isFileNode: true })).toBe('workbook')
    expect(nodeKind({ ...base, isFileNode: true, isExternal: true })).toBe('file')
  })

  it('KIND-02: a sheet that was not uploaded is still drawn as a sheet', () => {
    expect(nodeKind({ ...base, isExternal: true })).toBe('sheet')
  })

  it('KIND-03: tables and named ranges win over other flags', () => {
    expect(nodeKind({ ...base, isTable: true, isExternal: true })).toBe('table')
    expect(nodeKind({ ...base, isNamedRange: true, isExternal: true })).toBe('named-range')
  })
})

describe('EDGE_KINDS', () => {
  it('KIND-04: kindRecord covers every edge kind', () => {
    expect(Object.keys(kindRecord(0))).toEqual(EDGE_KIND_ORDER)
    expect(EDGE_KIND_ORDER).toEqual(['internal', 'cross-file', 'external', 'named-range', 'table', 'query', 'writes'])
    for (const kind of EDGE_KIND_ORDER) {
      expect(EDGE_KINDS[kind].label).not.toBe('')
      expect(EDGE_KINDS[kind].color).toMatch(/^var\(--tg-edge-/)
    }
  })
})
