// @vitest-environment jsdom
// tests/unit/link-panels.test.tsx
// Covers the selected-link summary: loops of any length, and write links kept out of the read facts.
(globalThis as unknown as { IS_REACT_ACT_ENVIRONMENT: boolean }).IS_REACT_ACT_ENVIRONMENT = true;

import { describe, it, expect, afterEach, beforeEach } from 'vitest';
import { act } from 'react';
import { createRoot, type Root } from 'react-dom/client';
import type { Edge, Node } from '@xyflow/react';
import type { EdgeData, NodeData } from '../../src/lib/graph';
import { DetailPanel } from '../../src/components/Graph/DetailPanel';
import { LinkFacts } from '../../src/components/Graph/StatsPanel';

function sheet(id: string): Node<NodeData> {
  return {
    id, position: { x: 0, y: 0 }, type: 'sheet',
    data: { label: id, workbookName: 'Book.xlsx', sheetName: id, isExternal: false, isFileNode: false, isNamedRange: false, isTable: false, sheetCount: 0, outgoingCount: 0, incomingCount: 0, workload: null },
  };
}

function link(source: string, target: string, edgeKind: EdgeData['edgeKind'] = 'internal', refCount = 1): Edge<EdgeData> {
  return { id: `${source}->${target}`, source, target, data: { references: [], refCount, edgeKind } as EdgeData };
}

let root: Root;
let host: HTMLDivElement;
beforeEach(() => { host = document.createElement('div'); document.body.appendChild(host); root = createRoot(host); });
afterEach(() => { act(() => root.unmount()); host.remove(); });

function showLink(nodes: Node<NodeData>[], edges: Edge<EdgeData>[], selected: Edge<EdgeData>) {
  act(() => root.render(<DetailPanel selectedNodes={[]} selectedEdge={selected} onClose={() => {}} allEdges={edges} allNodes={nodes} />));
  return host.textContent ?? '';
}

describe('selected link', () => {
  it('LINK-01: a link in a three-sheet loop is marked as in a sheet loop', () => {
    const nodes = ['A', 'B', 'C'].map(sheet);
    const edges = [link('A', 'B'), link('B', 'C'), link('C', 'A')];
    expect(showLink(nodes, edges, edges[0])).toContain('Kind, in a sheet loop');
  });

  it('LINK-02: a link in no loop is not', () => {
    const nodes = ['A', 'B', 'C'].map(sheet);
    const edges = [link('A', 'B'), link('B', 'C')];
    const text = showLink(nodes, edges, edges[0]);
    expect(text).toContain('B reads A');
    expect(text).not.toContain('in a sheet loop');
  });
});

describe('LinkFacts', () => {
  it('LINK-03: write links count for the heaviest link but not as reads', () => {
    const nodes = ['Q', 'T', 'R', 'S'].map(sheet);
    // Q writes T heavily; S reads R; nothing reads Q.
    const edges = [link('Q', 'T', 'writes', 9), link('R', 'S', 'internal', 2)];
    act(() => root.render(<LinkFacts nodes={nodes} edges={edges} />));
    const text = host.textContent ?? '';
    expect(text).toContain('Reads the mostS, 1 sheet');
    expect(text).toContain('Heaviest linkQ writes T, 9');
    expect(text).toContain('Read by nothingQ, T +1');
  });
});
