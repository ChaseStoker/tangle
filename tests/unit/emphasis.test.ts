import { describe, it, expect } from 'vitest'
import { emphasisFor, isEdgeEmphasized } from '../../src/components/Graph/emphasis'

const edge = (source: string, target: string) => ({ id: `${source}->${target}`, source, target })

describe('emphasisFor: nodes and edges share one highlight', () => {
  it('EMPH-01: nothing active means nothing is dimmed', () => {
    expect(emphasisFor(null, null, null, null)).toBeNull()
  })

  it('EMPH-02: priority is path, search, cycle, focus', () => {
    const search = new Set(['a'])
    const cycle = new Set(['b'])
    const focus = new Set(['c'])
    expect(emphasisFor(null, search, cycle, focus)!.nodeIds).toBe(search)
    expect(emphasisFor(null, null, cycle, focus)!.nodeIds).toBe(cycle)
    expect(emphasisFor(null, null, null, focus)!.nodeIds).toBe(focus)
    const path = { pathNodeIds: new Set(['x']), pathEdgeIds: new Set(['x->y']) }
    expect(emphasisFor(path, search, cycle, focus)!.nodeIds).toBe(path.pathNodeIds)
  })

  it('EMPH-05: a selected sheet\'s neighbours come last, after focus', () => {
    const focus = new Set(['c'])
    const selection = new Set(['s', 't'])
    expect(emphasisFor(null, null, null, focus, selection)!.nodeIds).toBe(focus)
    expect(emphasisFor(null, null, null, null, selection)!.nodeIds).toBe(selection)
    expect(emphasisFor(null, new Set(['a']), null, null, selection)!.nodeIds).toEqual(new Set(['a']))
  })

  it('EMPH-03: with search and cycle both active, an edge follows the search like its nodes do', () => {
    const e = emphasisFor(null, new Set(['a', 'b']), new Set(['c', 'd']), null)!
    expect(isEdgeEmphasized(e, edge('a', 'b'))).toBe(true)
    expect(isEdgeEmphasized(e, edge('c', 'd'))).toBe(false)
  })

  it('EMPH-04: a path keeps only its own edges, not every edge between path nodes', () => {
    const e = emphasisFor({ pathNodeIds: new Set(['a', 'b', 'c']), pathEdgeIds: new Set(['a->b', 'b->c']) }, null, null, null)!
    expect(isEdgeEmphasized(e, edge('a', 'b'))).toBe(true)
    expect(isEdgeEmphasized(e, edge('a', 'c'))).toBe(false)
  })
})
