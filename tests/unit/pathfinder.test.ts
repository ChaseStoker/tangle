import { describe, it, expect } from 'vitest';
import { findAllPaths } from '../../src/lib/pathfinder';
import type { Edge } from '@xyflow/react';

function makeEdge(id: string, source: string, target: string): Edge {
  return { id, source, target } as Edge;
}

describe('findAllPaths', () => {
  it('finds a direct path between two connected nodes', () => {
    const edges = [makeEdge('e1', 'A', 'B')];
    const result = findAllPaths('A', 'B', edges, 5);
    expect(result.pathNodeIds).toEqual(new Set(['A', 'B']));
    expect(result.pathEdgeIds).toEqual(new Set(['e1']));
  });

  it('finds paths through intermediate nodes', () => {
    const edges = [
      makeEdge('e1', 'A', 'B'),
      makeEdge('e2', 'B', 'C'),
    ];
    const result = findAllPaths('A', 'C', edges, 5);
    expect(result.pathNodeIds).toEqual(new Set(['A', 'B', 'C']));
    expect(result.pathEdgeIds).toEqual(new Set(['e1', 'e2']));
  });

  it('finds multiple parallel paths', () => {
    const edges = [
      makeEdge('e1', 'A', 'B'),
      makeEdge('e2', 'B', 'D'),
      makeEdge('e3', 'A', 'C'),
      makeEdge('e4', 'C', 'D'),
    ];
    const result = findAllPaths('A', 'D', edges, 5);
    expect(result.pathNodeIds).toEqual(new Set(['A', 'B', 'C', 'D']));
    expect(result.pathEdgeIds).toEqual(new Set(['e1', 'e2', 'e3', 'e4']));
  });

  it('returns empty sets when no path exists', () => {
    const edges = [
      makeEdge('e1', 'A', 'B'),
      makeEdge('e2', 'C', 'D'),
    ];
    const result = findAllPaths('A', 'D', edges, 5);
    expect(result.pathNodeIds.size).toBe(0);
    expect(result.pathEdgeIds.size).toBe(0);
  });

  it('respects maxDepth limit', () => {
    // Chain: A -> B -> C -> D -> E (4 hops)
    const edges = [
      makeEdge('e1', 'A', 'B'),
      makeEdge('e2', 'B', 'C'),
      makeEdge('e3', 'C', 'D'),
      makeEdge('e4', 'D', 'E'),
    ];
    // maxDepth=3 means path length <= 3 hops => max 4 nodes in path
    const result = findAllPaths('A', 'E', edges, 3);
    // Path A->B->C->D->E has length 5 nodes (4 edges), which exceeds maxDepth=3
    expect(result.pathNodeIds.size).toBe(0);
    expect(result.pathEdgeIds.size).toBe(0);
  });

  it('finds paths within maxDepth', () => {
    const edges = [
      makeEdge('e1', 'A', 'B'),
      makeEdge('e2', 'B', 'C'),
      makeEdge('e3', 'C', 'D'),
      makeEdge('e4', 'D', 'E'),
    ];
    const result = findAllPaths('A', 'E', edges, 5);
    expect(result.pathNodeIds).toEqual(new Set(['A', 'B', 'C', 'D', 'E']));
    expect(result.pathEdgeIds).toEqual(new Set(['e1', 'e2', 'e3', 'e4']));
  });

  it('handles same start and end node', () => {
    const edges = [makeEdge('e1', 'A', 'B')];
    const result = findAllPaths('A', 'A', edges, 5);
    // Start === end, so we find it immediately with just the start node
    expect(result.pathNodeIds).toEqual(new Set(['A']));
    expect(result.pathEdgeIds.size).toBe(0);
  });

  it('follows links through a loop without hanging', () => {
    const edges = [
      makeEdge('e1', 'A', 'B'),
      makeEdge('e2', 'B', 'C'),
      makeEdge('e3', 'C', 'A'),
      makeEdge('e4', 'B', 'D'),
    ];
    const result = findAllPaths('A', 'D', edges);
    expect(result.pathNodeIds).toEqual(new Set(['A', 'B', 'D']));
    expect(result.pathEdgeIds).toEqual(new Set(['e1', 'e4']));
  });

  it('finds the path the other way when the second sheet feeds the first', () => {
    // Edge goes B->A in the data; selecting A then B still shows how B feeds A.
    const edges = [makeEdge('e1', 'B', 'A')];
    const result = findAllPaths('A', 'B', edges);
    expect(result.pathNodeIds).toEqual(new Set(['A', 'B']));
    expect(result.pathEdgeIds).toEqual(new Set(['e1']));
  });

  it('PATH-01: ignores sheets that only share an input (no undirected detours)', () => {
    // A and C both read from S, and both feed T. A -> B is the only real path.
    const edges = [
      makeEdge('e1', 'S', 'A'),
      makeEdge('e2', 'S', 'C'),
      makeEdge('e3', 'A', 'B'),
      makeEdge('e4', 'C', 'T'),
      makeEdge('e5', 'A', 'T'),
    ];
    const result = findAllPaths('A', 'B', edges);
    expect(result.pathNodeIds).toEqual(new Set(['A', 'B']));
    expect(result.pathEdgeIds).toEqual(new Set(['e3']));
  });

  it('PATH-02: two sheets that only share an input have no path', () => {
    const edges = [makeEdge('e1', 'S', 'A'), makeEdge('e2', 'S', 'B')];
    expect(findAllPaths('A', 'B', edges).pathNodeIds.size).toBe(0);
  });

  it('PATH-04: leaves out a loop hanging off a sheet on the way', () => {
    // A -> X -> B, with X <-> Y: reaching B through Y would visit X twice.
    const edges = [
      makeEdge('ax', 'A', 'X'),
      makeEdge('xy', 'X', 'Y'),
      makeEdge('yx', 'Y', 'X'),
      makeEdge('xb', 'X', 'B'),
    ];
    const result = findAllPaths('A', 'B', edges);
    expect(result.pathNodeIds).toEqual(new Set(['A', 'X', 'B']));
    expect(result.pathEdgeIds).toEqual(new Set(['ax', 'xb']));
  });

  it('PATH-05: keeps both sides of a loop that the way runs through', () => {
    // A -> X -> Y -> B and Y -> X: X and Y are both on the simple path A, X, Y, B.
    const edges = [
      makeEdge('ax', 'A', 'X'),
      makeEdge('xy', 'X', 'Y'),
      makeEdge('yx', 'Y', 'X'),
      makeEdge('yb', 'Y', 'B'),
    ];
    const result = findAllPaths('A', 'B', edges);
    expect(result.pathNodeIds).toEqual(new Set(['A', 'X', 'Y', 'B']));
    expect(result.pathEdgeIds).toEqual(new Set(['ax', 'xy', 'yb']));
  });

  it('PATH-06: a small loop on a long chain stays fast', () => {
    const edges: Edge[] = [];
    for (let i = 0; i < 1000; i++) edges.push(makeEdge(`c${i}`, `N${i}`, `N${i + 1}`));
    edges.push(makeEdge('out', 'N500', 'D'), makeEdge('back', 'D', 'N500'));
    const t = performance.now();
    const result = findAllPaths('N0', 'N1000', edges);
    expect(performance.now() - t).toBeLessThan(200);
    expect(result.pathNodeIds.size).toBe(1001);
    expect(result.pathNodeIds.has('D')).toBe(false);
  });

  it('PATH-07: many small loops along a long chain stay fast', () => {
    const edges: Edge[] = [];
    for (let i = 0; i < 5000; i++) {
      edges.push(makeEdge(`c${i}`, `N${i}`, `N${i + 1}`));
      edges.push(makeEdge(`o${i}`, `N${i}`, `D${i}`), makeEdge(`b${i}`, `D${i}`, `N${i}`));
    }
    const t = performance.now();
    const result = findAllPaths('N0', 'N5000', edges);
    expect(performance.now() - t).toBeLessThan(500);
    expect(result.pathNodeIds.size).toBe(5001);
  });

  it('PATH-03: stays fast on a dense model (36 linked months, three hubs)', () => {
    // The shape of tests/fixtures/models/large, where the old search took over 10 s per query.
    const edges: Edge[] = [];
    for (let m = 1; m <= 36; m++) {
      for (const hub of ['Assumptions', 'Loan Tape']) edges.push(makeEdge(`${hub}-${m}`, hub, `M${m}`));
      edges.push(makeEdge(`sum-${m}`, `M${m}`, 'Summary'));
      if (m > 1) edges.push(makeEdge(`chain-${m}`, `M${m - 1}`, `M${m}`));
    }
    const t = performance.now();
    const result = findAllPaths('Assumptions', 'Summary', edges);
    expect(performance.now() - t).toBeLessThan(50);
    expect(result.pathNodeIds.size).toBe(38);
    expect(result.pathNodeIds.has('Loan Tape')).toBe(false);
  });

  it('handles disconnected nodes gracefully', () => {
    const result = findAllPaths('X', 'Y', [], 5);
    expect(result.pathNodeIds.size).toBe(0);
    expect(result.pathEdgeIds.size).toBe(0);
  });
});
