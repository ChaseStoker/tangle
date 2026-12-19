import { useMemo, type CSSProperties, type ReactNode } from 'react';
import type { Node, Edge } from '@xyflow/react';
import type { NodeData, EdgeData, EdgeKind } from '../../lib/graph';
import type { ParsedSheet, WorkbookFile } from '../../types';
import { maskStringLiterals } from '../../lib/parser';
import { C } from './constants';
import { EDGE_KINDS, EDGE_KIND_ORDER, kindRecord } from './edge-helpers';

interface StatsPanelProps {
  workbooks: WorkbookFile[];
  nodes: Node<NodeData>[];
  edges: Edge<EdgeData>[];
  /** Circular references found, for the count. */
  cycleCount?: number;
  /** Sheets that read each other on different cells. */
  sheetLoopCount?: number;
  /** Workbooks too big to check for circular references cell by cell. */
  circularUnchecked?: string[];
  /** Workbooks the user has hidden. */
  hiddenCount?: number;
  onClose: () => void;
  /** Select a sheet, from the busiest or most depended on row. */
  onNavigateToNode?: (nodeId: string) => void;
  /** Add the link facts card (the Matrix view). */
  showLinkFacts?: boolean;
}

const tileStyle: CSSProperties = { padding: 10, borderRadius: 14, background: C.surface, minWidth: 0 };
const cardStyle: CSSProperties = { borderRadius: 14, background: C.surface, padding: '0 12px', fontSize: 12 };
const headingStyle: CSSProperties = { fontSize: 12, fontWeight: 600, color: C.textSecondary, margin: '0 0 8px 4px' };

export function Tile({ value, label }: { value: ReactNode; label: string }) {
  return (
    <div style={tileStyle}>
      <div style={{ fontSize: 20, fontWeight: 600, color: C.textPrimary, fontVariantNumeric: 'tabular-nums', overflow: 'hidden', textOverflow: 'ellipsis' }}>{value}</div>
      <div style={{ fontSize: 11, color: C.textSecondary }}>{label}</div>
    </div>
  );
}

/** One line of a rows card: a label on the left, its value on the right; a link when it has onClick. */
export function Row({ label, value, first, onClick, valueColor }: { label: string; value: ReactNode; first?: boolean; onClick?: () => void; valueColor?: string }) {
  const style: CSSProperties = {
    display: 'flex', width: '100%', justifyContent: 'space-between', gap: 10, padding: '9px 0',
    borderTop: first ? 'none' : `1px solid ${C.border}`, fontSize: 12, color: C.textPrimary, textAlign: 'left',
  };
  const shown = <span style={{ color: valueColor ?? (onClick ? C.accent : C.textSecondary), textAlign: 'right', minWidth: 0, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{value}</span>;
  if (onClick) {
    return (
      <button type="button" onClick={onClick} style={{ ...style, border: 0, borderTop: style.borderTop, background: 'transparent', cursor: 'pointer', font: 'inherit' }}>
        <span style={{ flexShrink: 0 }}>{label}</span>{shown}
      </button>
    );
  }
  return <div style={style}><span style={{ flexShrink: 0 }}>{label}</span>{shown}</div>;
}

export function StatsPanel({ workbooks, nodes, edges, cycleCount = 0, sheetLoopCount = 0, circularUnchecked = [], hiddenCount = 0, onClose, onNavigateToNode, showLinkFacts = false }: StatsPanelProps) {
  const stats = useMemo(() => {
    const totalWorkbooks = workbooks.length;
    const totalSheets = workbooks.reduce((sum, wb) => sum + wb.sheets.length, 0);
    const totalFormulas = workbooks.reduce(
      (sum, wb) => sum + wb.sheets.reduce((s, sh) => s + sh.workload.totalFormulas, 0),
      0,
    );

    const edgeCounts: Record<EdgeKind, number> = kindRecord(0);
    for (const edge of edges) {
      const kind = (edge.data as EdgeData | undefined)?.edgeKind ?? 'internal';
      edgeCounts[kind]++;
    }

    const sheets = nodes.filter((n) => !n.data.isFileNode && !n.data.isNamedRange && !n.data.isTable);
    // Busiest: the sheet with the most formulas. Most depended on: the one the most sheets read.
    let busiest: Node<NodeData> | null = null;
    let mostRead: Node<NodeData> | null = null;
    for (const n of sheets) {
      if (n.data.isExternal) continue;
      const f = n.data.workload?.totalFormulas ?? 0;
      if (f > 0 && (!busiest || f > (busiest.data.workload?.totalFormulas ?? 0))) busiest = n;
    }
    for (const n of sheets) {
      if (n.data.outgoingCount > 0 && (!mostRead || n.data.outgoingCount > mostRead.data.outgoingCount)) mostRead = n;
    }
    const externalFiles = new Set(nodes.filter((n) => n.data.isExternal).map((n) => n.data.workbookName)).size;
    const named = workbooks.flatMap((wb) => wb.namedRanges.map((r) => r.name));

    // References Tangle cannot follow: #REF! errors (in formulas and names) and INDIRECT built at run time
    const firstSheet = (has: (s: ParsedSheet) => boolean) => {
      for (const wb of workbooks) {
        const sheet = wb.sheets.find(has);
        if (sheet) return sheets.find((n) => n.data.workbookName === wb.name && n.data.sheetName === sheet.sheetName && !n.data.isExternal) ?? null;
      }
      return null;
    };
    const allSheets = workbooks.flatMap((wb) => wb.sheets);
    const brokenNames = workbooks.reduce((sum, wb) => sum + wb.namedRanges.filter((r) => maskStringLiterals(r.ref).includes('#REF!')).length, 0);
    const broken = {
      count: allSheets.reduce((sum, s) => sum + s.workload.brokenRefs, 0) + brokenNames,
      first: firstSheet((s) => s.workload.brokenRefs > 0),
    };
    const indirect = {
      count: allSheets.reduce((sum, s) => sum + s.workload.indirectRefs, 0),
      first: firstSheet((s) => s.workload.indirectRefs > 0),
    };

    return { totalWorkbooks, totalSheets, totalFormulas, edgeCounts, busiest, mostRead, externalFiles, named, broken, indirect };
  }, [workbooks, nodes, edges]);

  const totalEdges = Object.values(stats.edgeCounts).reduce((a, b) => a + b, 0);
  const kinds = EDGE_KIND_ORDER.filter((kind) => stats.edgeCounts[kind] > 0 || kind === 'internal' || kind === 'cross-file' || kind === 'external');
  const go = (n: Node<NodeData> | null) => (n && onNavigateToNode ? () => onNavigateToNode(n.id) : undefined);

  return (
    <div data-testid="stats-panel" style={{ fontSize: 13, padding: '18px 16px 16px', display: 'flex', flexDirection: 'column', gap: 16 }}>
      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', padding: '0 4px' }}>
        <span style={{ fontSize: 20, fontWeight: 700, letterSpacing: '-0.02em', color: C.textPrimary }}>Statistics</span>
        <button
          type="button"
          onClick={onClose}
          aria-label="Hide statistics"
          title="Hide statistics"
          style={{ height: 26, padding: '0 10px', border: 0, borderRadius: 13, background: C.surface, color: C.textSecondary, fontSize: 11, fontWeight: 600, cursor: 'pointer' }}
        >
          Hide
        </button>
      </div>

      <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, minmax(0, 1fr))', gap: 6 }}>
        <Tile value={stats.totalWorkbooks} label="Workbooks" />
        <Tile value={stats.totalSheets} label="Sheets" />
        <Tile value={stats.totalFormulas.toLocaleString()} label="Formulas" />
      </div>

      <div>
        <div style={headingStyle}>Links by kind ({totalEdges})</div>
        <div style={{ display: 'flex', flexDirection: 'column', gap: 8, padding: 12, borderRadius: 14, background: C.surface }}>
          {kinds.map((kind) => {
            const { label, color } = EDGE_KINDS[kind];
            const count = stats.edgeCounts[kind];
            const pct = totalEdges > 0 ? (count / totalEdges) * 100 : 0;
            return (
              <div key={kind} style={{ display: 'flex', alignItems: 'center', gap: 10, fontSize: 12 }}>
                <span style={{ width: 84, flexShrink: 0, color: C.textPrimary }}>{label}</span>
                <div style={{ flex: 1, height: 4, borderRadius: 2, background: C.border, overflow: 'hidden' }}>
                  <div style={{ width: `${pct}%`, height: '100%', borderRadius: 2, background: color, transition: 'width 0.3s ease' }} />
                </div>
                <span style={{ width: 28, textAlign: 'right', color: C.textSecondary, fontVariantNumeric: 'tabular-nums' }}>{count}</span>
              </div>
            );
          })}
        </div>
      </div>

      <div style={cardStyle}>
        <Row
          first
          label="Busiest sheet"
          value={stats.busiest ? `${stats.busiest.data.sheetName} (${(stats.busiest.data.workload?.totalFormulas ?? 0).toLocaleString()})` : 'None'}
          onClick={go(stats.busiest)}
        />
        <Row
          label="Most depended on"
          value={stats.mostRead ? `${stats.mostRead.data.sheetName} (${stats.mostRead.data.outgoingCount})` : 'None'}
          onClick={go(stats.mostRead)}
        />
        <Row label="External files" value={stats.externalFiles ? `${stats.externalFiles}, not loaded` : 'None'} />
        <Row label="Named ranges" value={stats.named.length ? `${stats.named.length} (${stats.named.join(', ')})` : 'None found'} />
        {stats.broken.count > 0 && (
          <Row label="Broken references (#REF!)" value={stats.broken.count.toLocaleString()} valueColor={C.edgeCrossSheet} onClick={go(stats.broken.first)} />
        )}
        {stats.indirect.count > 0 && (
          <Row label="INDIRECT, not followed" value={stats.indirect.count.toLocaleString()} onClick={go(stats.indirect.first)} />
        )}
        <Row label="Circular references" value={cycleCount ? cycleCount.toLocaleString() : circularUnchecked.length ? 'None found' : 'None'} valueColor={cycleCount ? C.edgeCrossSheet : undefined} />
        {circularUnchecked.length > 0 && <Row label="Too big to check cell by cell" value={circularUnchecked.join(', ')} />}
        {sheetLoopCount > 0 && <Row label="Sheets that read each other" value={`${sheetLoopCount} loop${sheetLoopCount === 1 ? '' : 's'}`} />}
        <Row label="Hidden workbooks" value={hiddenCount || 'None'} />
      </div>

      {showLinkFacts && <LinkFacts nodes={nodes} edges={edges} onNavigateToNode={onNavigateToNode} />}
    </div>
  );
}

/** A link in words: the target reads the source, or a query writes a table. */
function linkPhrase(edge: Edge<EdgeData>, name: (id: string) => string): string {
  return edge.data?.edgeKind === 'writes'
    ? `${name(edge.source)} writes ${name(edge.target)}`
    : `${name(edge.target)} reads ${name(edge.source)}`;
}

/**
 * Facts about the links as a whole: the sheet that reads the most others, the
 * link with the most references, and the sheets nothing reads.
 */
export function LinkFacts({ nodes, edges, onNavigateToNode }: { nodes: Node<NodeData>[]; edges: Edge<EdgeData>[]; onNavigateToNode?: (nodeId: string) => void }) {
  const facts = useMemo(() => {
    const byId = new Map(nodes.map((n) => [n.id, n]));
    const sources = new Map<string, Set<string>>();
    let heaviest: Edge<EdgeData> | null = null;
    // A write runs from a query to the table it changes: it counts as a link, not as a read.
    const reads = edges.filter((e) => e.source !== e.target && e.data?.edgeKind !== 'writes');
    for (const e of reads) {
      let set = sources.get(e.target);
      if (!set) sources.set(e.target, (set = new Set()));
      set.add(e.source);
    }
    for (const e of edges) {
      if (e.source === e.target) continue;
      if (!heaviest || (e.data?.refCount ?? 0) > (heaviest.data?.refCount ?? 0)) heaviest = e;
    }
    let readsMost: { id: string; count: number } | null = null;
    for (const [id, set] of [...sources].sort(([a], [b]) => a.localeCompare(b))) {
      if (!readsMost || set.size > readsMost.count) readsMost = { id, count: set.size };
    }
    const fed = new Set(reads.map((e) => e.source));
    const unread = nodes
      .filter((n) => !n.data.isFileNode && !n.data.isNamedRange && !n.data.isTable && !n.data.isExternal && !fed.has(n.id))
      .map((n) => n.data.sheetName);
    return { byId, readsMost, heaviest, unread };
  }, [nodes, edges]);

  const name = (id: string) => facts.byId.get(id)?.data.sheetName ?? id;
  const go = (id: string | undefined) => (id && onNavigateToNode ? () => onNavigateToNode(id) : undefined);
  const { readsMost, heaviest, unread } = facts;
  return (
    <div data-testid="link-facts">
      <div style={headingStyle}>Across all links</div>
      <div style={cardStyle}>
        <Row
          first
          label="Reads the most"
          value={readsMost ? `${name(readsMost.id)}, ${readsMost.count} sheet${readsMost.count === 1 ? '' : 's'}` : 'None'}
          onClick={go(readsMost?.id)}
        />
        <Row
          label="Heaviest link"
          value={heaviest ? `${linkPhrase(heaviest, name)}, ${heaviest.data?.refCount ?? 0}` : 'None'}
          onClick={go(heaviest?.target)}
        />
        <Row label="Read by nothing" value={unread.length === 0 ? 'None' : unread.length <= 2 ? unread.join(', ') : `${unread.slice(0, 2).join(', ')} +${unread.length - 2}`} />
      </div>
    </div>
  );
}
