import { useMemo } from 'react';
import type { Node, Edge } from '@xyflow/react';
import type { EdgeReference } from '../../types';
import type { NodeData, EdgeData } from '../../lib/graph';
import { C, accessColor, accessLabel, alpha, nodeAccent } from './constants';
import { EDGE_KINDS } from './edge-helpers';
import { LinkFacts, Row, Tile } from './StatsPanel';

interface DetailPanelProps {
  selectedNodes: Node<NodeData>[];
  selectedEdge: Edge<EdgeData> | null;
  onClose: () => void;
  onToggleHidden?: (workbookName: string) => void;
  hiddenFiles?: Set<string>;
  allEdges: Edge<EdgeData>[];
  allNodes: Node<NodeData>[];
  onNavigateToNode?: (nodeId: string) => void;
  pathActive?: boolean;
  onShowPaths?: () => void;
  onClearPaths?: () => void;
}

/** Style for clickable sheet-name links in the detail panel */
const navLinkStyle: React.CSSProperties = {
  cursor: 'pointer',
  color: C.accent,
  textDecoration: 'underline',
  textDecorationColor: `${alpha(C.accent, 33)}`,
  textUnderlineOffset: 2,
  transition: 'color 0.15s, text-decoration-color 0.15s',
};

export function DetailPanel({ selectedNodes, selectedEdge, onClose, onToggleHidden, hiddenFiles, allEdges, allNodes, onNavigateToNode, pathActive, onShowPaths, onClearPaths }: DetailPanelProps) {
  const node = selectedNodes.length === 1 ? selectedNodes[0] : null;

  // Build a lookup map from node ID to display info
  const nodeDisplayMap = useMemo(() => {
    const map = new Map<string, { sheetName: string; workbookName: string; nameHint?: string }>();
    for (const n of allNodes) {
      map.set(n.id, { sheetName: n.data.sheetName, workbookName: n.data.workbookName, nameHint: n.data.nameHint });
    }
    return map;
  }, [allNodes]);

  // For a single sheet: the links into it and out of it, one row per other sheet.
  const neighbours = useMemo(() => {
    if (!node) return null;
    const row = (otherId: string, edge: Edge<EdgeData>): Neighbour => {
      const info = nodeDisplayMap.get(otherId);
      const data = edge.data as EdgeData | undefined;
      const kind = data?.edgeKind ?? 'internal';
      return {
        id: otherId,
        name: info ? info.sheetName : otherId,
        workbook: info && info.workbookName !== node.data.workbookName ? info.workbookName : null,
        hint: info?.nameHint ?? null,
        count: data?.refCount ?? 1,
        color: EDGE_KINDS[kind].color,
        kind: EDGE_KINDS[kind].label,
      };
    };
    const reads: Neighbour[] = [];
    const feeds: Neighbour[] = [];
    for (const edge of allEdges) {
      if (edge.target === node.id && edge.source !== node.id) reads.push(row(edge.source, edge));
      if (edge.source === node.id && edge.target !== node.id) feeds.push(row(edge.target, edge));
    }
    return { reads, feeds };
  }, [node, allEdges, nodeDisplayMap]);

  // Compute connected sheets for named range / table nodes (with node IDs for navigation)
  const connectedSheets = useMemo(() => {
    if (!node || (!node.data.isNamedRange && !node.data.isTable)) return null;
    const incomingSeen = new Set<string>();
    const outgoingSeen = new Set<string>();
    const incoming: { id: string; label: string }[] = [];
    const outgoing: { id: string; label: string }[] = [];
    const labelFor = (id: string) => {
      const info = nodeDisplayMap.get(id);
      return info ? `${info.workbookName} \u203A ${info.sheetName}` : id;
    };
    for (const edge of allEdges) {
      if (edge.target === node.id && edge.source !== node.id) {
        if (!incomingSeen.has(edge.source)) {
          incomingSeen.add(edge.source);
          incoming.push({ id: edge.source, label: labelFor(edge.source) });
        }
      }
      if (edge.source === node.id && edge.target !== node.id) {
        if (!outgoingSeen.has(edge.target)) {
          outgoingSeen.add(edge.target);
          outgoing.push({ id: edge.target, label: labelFor(edge.target) });
        }
      }
    }
    return { incoming, outgoing };
  }, [node, allEdges, nodeDisplayMap]);

  if (selectedNodes.length === 0 && !selectedEdge) return null;
  const isMulti = selectedNodes.length > 1;

  const panelStyle: React.CSSProperties = { fontSize: 13 };

  const actionBtnStyle = (active: boolean): React.CSSProperties => ({
    display: 'flex', alignItems: 'center', gap: 5,
    padding: '6px 12px', borderRadius: 8, border: 'none', cursor: active ? 'default' : 'pointer',
    fontSize: 11, fontWeight: 600,
    background: active ? `${alpha(C.accent, 13)}` : C.surface,
    color: active ? C.accent : C.textSecondary,
    transition: 'all 0.15s',
    opacity: active ? 0.6 : 1,
    flex: 1, justifyContent: 'center',
  });

  return (
    <div data-testid="detail-panel" style={panelStyle}>
      {/* Header: what is selected, and Close to go back to Statistics */}
      <div style={{ display: 'flex', alignItems: 'center', justifyContent: 'space-between', padding: '16px 16px 4px 20px' }}>
        <span data-testid="detail-panel-title" style={{ fontSize: 12, fontWeight: 600, color: C.textSecondary }}>
          {isMulti ? `${selectedNodes.length} selected` : node ? (node.data.access ? accessLabel(node.data.access) : node.data.isTable ? 'Table' : node.data.isNamedRange ? 'Named range' : node.data.isExternal ? 'Sheet in an external file' : 'Sheet') : 'Selected link'}
        </span>
        <button
          type="button"
          data-testid="detail-panel-close"
          onClick={(e) => {
            e.stopPropagation();
            onClose();
          }}
          aria-label="Close"
          title="Back to statistics"
          style={{ height: 26, padding: '0 10px', border: 0, borderRadius: 13, background: C.surface, color: C.textSecondary, fontSize: 11, fontWeight: 600, cursor: 'pointer', pointerEvents: 'auto' }}
        >
          Close
        </button>
      </div>

      <div style={{ padding: '10px 16px 16px' }}>
        {/* Multi-select */}
        {isMulti && (
          <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
            {selectedNodes.map((n) => (
              <div
                key={n.id}
                role="link"
                tabIndex={0}
                onClick={() => onNavigateToNode?.(n.id)}
                onKeyDown={(e) => { if (e.key === 'Enter') onNavigateToNode?.(n.id); }}
                style={{
                  display: 'flex', alignItems: 'center', gap: 10,
                  background: C.surface,
                  border: `1px solid ${C.border}`,
                  borderRadius: 10, padding: '8px 10px',
                  cursor: onNavigateToNode ? 'pointer' : 'default',
                  transition: 'border-color 0.15s',
                }}
                onMouseEnter={(e) => { if (onNavigateToNode) (e.currentTarget as HTMLElement).style.borderColor = C.accent; }}
                onMouseLeave={(e) => { if (onNavigateToNode) (e.currentTarget as HTMLElement).style.borderColor = C.border; }}
              >
                <div style={{
                  width: 6, height: 6, borderRadius: 99, flexShrink: 0,
                  background: nodeAccent(n.data).color,
                  boxShadow: `0 0 6px ${nodeAccent(n.data).glow}`,
                }} />
                <div style={{ minWidth: 0 }}>
                  <div style={{ fontWeight: 600, color: onNavigateToNode ? C.accent : C.textPrimary, fontSize: 12, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                    {n.data.sheetName}
                  </div>
                  <div style={{ fontSize: 10, color: C.textMuted, overflowWrap: 'anywhere' }}>{n.data.workbookName}</div>
                </div>
              </div>
            ))}
            {selectedNodes.length === 2 && onShowPaths && onClearPaths && (
              <button
                data-testid="show-paths-btn"
                onClick={pathActive ? onClearPaths : onShowPaths}
                style={{
                  display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 6,
                  padding: '8px 12px', borderRadius: 8, border: 'none', cursor: 'pointer',
                  fontSize: 11, fontWeight: 600,
                  background: pathActive ? `${alpha(C.accent, 13)}` : C.surface,
                  color: pathActive ? C.accent : C.textSecondary,
                  transition: 'all 0.15s',
                }}
                onMouseEnter={(e) => { if (!pathActive) (e.currentTarget as HTMLElement).style.color = C.textPrimary; }}
                onMouseLeave={(e) => { if (!pathActive) (e.currentTarget as HTMLElement).style.color = C.textSecondary; }}
              >
                <svg width="12" height="12" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
                  <path strokeLinecap="round" strokeLinejoin="round" d="M13 7h8m0 0v8m0-8l-8 8-4-4-6 6" />
                </svg>
                {pathActive ? 'Clear Paths' : 'Show Paths'}
              </button>
            )}
          </div>
        )}

        {/* Single node */}
        {node && (
          <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
            {/* Name */}
            <div style={{ padding: '0 4px' }}>
              <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
                <span aria-hidden="true" style={{ width: 8, height: 8, borderRadius: '50%', flexShrink: 0, background: nodeAccent(node.data).color }} />
                <span style={{ fontSize: 20, fontWeight: 700, letterSpacing: '-0.02em', color: C.textPrimary, overflowWrap: 'anywhere' }}>{node.data.sheetName}</span>
              </div>
              <div style={{ fontSize: 12, color: C.textSecondary, marginTop: 2, paddingLeft: 16, overflowWrap: 'anywhere' }}>{node.data.workbookName}</div>
            </div>

            {/* Named range details */}
            {node.data.isNamedRange && node.data.namedRangeRef && (
              <div style={{
                background: `${alpha(C.emerald, 4)}`, border: `1px solid ${alpha(C.emerald, 20)}`,
                borderRadius: 8, padding: '8px 10px',
                fontSize: 11, color: C.emerald,
                display: 'flex', alignItems: 'center', gap: 7,
              }}>
                <svg width="12" height="12" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
                  <path strokeLinecap="round" strokeLinejoin="round" d="M9.568 3H5.25A2.25 2.25 0 003 5.25v4.318c0 .597.237 1.17.659 1.591l9.581 9.581c.699.699 1.78.872 2.607.33a18.095 18.095 0 005.223-5.223c.542-.827.369-1.908-.33-2.607L11.16 3.66A2.25 2.25 0 009.568 3z" />
                  <path strokeLinecap="round" strokeLinejoin="round" d="M6 6h.008v.008H6V6z" />
                </svg>
                <span style={{ fontFamily: 'var(--tg-font-mono)', fontSize: 11 }}>{node.data.namedRangeRef}</span>
              </div>
            )}

            {/* Named range enhanced details */}
            {node.data.isNamedRange && (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
                {/* Scope indicator */}
                <div style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 10, color: C.textMuted }}>
                  <span style={{
                    background: `${alpha(C.emerald, 8)}`, border: `1px solid ${alpha(C.emerald, 20)}`,
                    borderRadius: 4, padding: '2px 6px', fontSize: 10, fontWeight: 600, color: C.emerald,
                  }}>
                    {node.data.namedRangeScope === 'sheet' ? 'Sheet-scoped' : 'Workbook-scoped'}
                  </span>
                  {node.data.namedRangeScope === 'sheet' && node.data.namedRangeScopeSheet && (
                    <span style={{ fontFamily: 'var(--tg-font-mono)', fontSize: 10, color: C.textSecondary }}>
                      {node.data.namedRangeScopeSheet}
                    </span>
                  )}
                </div>
                {/* Address breakdown; a name defined by a formula (=OFFSET(...)) has none */}
                {node.data.namedRangeRef && !node.data.namedRangeRef.startsWith('=') && (() => {
                  const bangIdx = node.data.namedRangeRef!.indexOf('!');
                  const sheet = bangIdx >= 0 ? node.data.namedRangeRef!.slice(0, bangIdx) : undefined;
                  const range = bangIdx >= 0 ? node.data.namedRangeRef!.slice(bangIdx + 1) : node.data.namedRangeRef!;
                  return (
                    <div style={{ display: 'flex', gap: 6, fontSize: 10, color: C.textMuted }}>
                      {sheet && (
                        <span>Sheet: <span style={{ fontFamily: 'var(--tg-font-mono)', color: C.textSecondary }}>{sheet}</span></span>
                      )}
                      <span>Range: <span style={{ fontFamily: 'var(--tg-font-mono)', color: C.textSecondary }}>{range}</span></span>
                    </div>
                  );
                })()}
              </div>
            )}

            {/* Table enhanced details */}
            {node.data.isTable && (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
                {/* Table reference */}
                {node.data.tableRef && (
                  <div style={{
                    background: `${alpha(C.violet, 4)}`, border: `1px solid ${alpha(C.violet, 20)}`,
                    borderRadius: 8, padding: '8px 10px',
                    fontSize: 11, color: C.violet,
                    display: 'flex', alignItems: 'center', gap: 7,
                  }}>
                    <svg width="12" height="12" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
                      <path strokeLinecap="round" strokeLinejoin="round" d="M3.375 19.5h17.25m-17.25 0a1.125 1.125 0 01-1.125-1.125M3.375 19.5h7.5c.621 0 1.125-.504 1.125-1.125m-9.75 0V5.625m0 12.75v-1.5c0-.621.504-1.125 1.125-1.125m18.375 2.625V5.625m0 12.75c0 .621-.504 1.125-1.125 1.125m1.125-1.125v-1.5c0-.621-.504-1.125-1.125-1.125m0 3.75h-7.5A1.125 1.125 0 0112 18.375m9.75-12.75c0-.621-.504-1.125-1.125-1.125H3.375c-.621 0-1.125.504-1.125 1.125m19.5 0v1.5c0 .621-.504 1.125-1.125 1.125M2.25 5.625v1.5c0 .621.504 1.125 1.125 1.125m0 0h17.25m-17.25 0h7.5c.621 0 1.125.504 1.125 1.125M3.375 8.25c-.621 0-1.125.504-1.125 1.125v1.5c0 .621.504 1.125 1.125 1.125m17.25-3.75h-7.5c-.621 0-1.125.504-1.125 1.125m8.625-1.125c.621 0 1.125.504 1.125 1.125v1.5c0 .621-.504 1.125-1.125 1.125m-17.25 0h7.5m-7.5 0c-.621 0-1.125.504-1.125 1.125v1.5c0 .621.504 1.125 1.125 1.125M12 10.875v-1.5m0 1.5c0 .621-.504 1.125-1.125 1.125M12 10.875c0 .621.504 1.125 1.125 1.125m-2.25 0c.621 0 1.125.504 1.125 1.125M10.875 12h-7.5c-.621 0-1.125.504-1.125 1.125" />
                    </svg>
                    <span style={{ fontFamily: 'var(--tg-font-mono)', fontSize: 11 }}>{node.data.tableRef}</span>
                  </div>
                )}
                {/* Data range breakdown */}
                {node.data.tableRef && (() => {
                  const bangIdx = node.data.tableRef!.indexOf('!');
                  const sheet = bangIdx >= 0 ? node.data.tableRef!.slice(0, bangIdx) : undefined;
                  const range = bangIdx >= 0 ? node.data.tableRef!.slice(bangIdx + 1) : node.data.tableRef!;
                  return (
                    <div style={{ display: 'flex', gap: 6, fontSize: 10, color: C.textMuted }}>
                      {sheet && (
                        <span>Sheet: <span style={{ fontFamily: 'var(--tg-font-mono)', color: C.textSecondary }}>{sheet}</span></span>
                      )}
                      <span>Range: <span style={{ fontFamily: 'var(--tg-font-mono)', color: C.textSecondary }}>{range}</span></span>
                    </div>
                  );
                })()}
                {/* Columns list */}
                {node.data.tableColumns && node.data.tableColumns.length > 0 && (
                  <>
                    <div style={{ fontSize: 9, fontWeight: 700, textTransform: 'uppercase', letterSpacing: '0.1em', color: C.textMuted }}>
                      Columns ({node.data.tableColumns.length})
                    </div>
                    <div style={{ display: 'flex', gap: 4, flexWrap: 'wrap' }}>
                      {node.data.tableColumns.map((col: string) => (
                        <span key={col} style={{
                          background: `${alpha(C.violet, 8)}`, border: `1px solid ${alpha(C.violet, 20)}`,
                          borderRadius: 4, padding: '2px 6px',
                          fontSize: 10, fontFamily: 'var(--tg-font-mono)', color: C.violet,
                        }}>
                          {col}
                        </span>
                      ))}
                    </div>
                  </>
                )}
              </div>
            )}

            {/* Connected sheets for named range / table nodes */}
            {connectedSheets && (connectedSheets.incoming.length > 0 || connectedSheets.outgoing.length > 0) && (
              <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                <div style={{ fontSize: 9, fontWeight: 700, textTransform: 'uppercase', letterSpacing: '0.1em', color: C.textMuted }}>
                  Connected sheets
                </div>
                {connectedSheets.incoming.length > 0 && (
                  <div style={{ fontSize: 10, color: C.textMuted }}>
                    <span style={{ fontWeight: 600 }}>From: </span>
                    {connectedSheets.incoming.map((item, idx) => (
                      <span key={item.id}>
                        {idx > 0 && ', '}
                        <span
                          role="link"
                          tabIndex={0}
                          style={{ ...navLinkStyle, fontSize: 10 }}
                          onClick={() => onNavigateToNode?.(item.id)}
                          onKeyDown={(e) => { if (e.key === 'Enter') onNavigateToNode?.(item.id); }}
                          onMouseEnter={(e) => { (e.currentTarget as HTMLElement).style.textDecorationColor = C.accent; }}
                          onMouseLeave={(e) => { (e.currentTarget as HTMLElement).style.textDecorationColor = `${alpha(C.accent, 33)}`; }}
                        >
                          {item.label}
                        </span>
                      </span>
                    ))}
                  </div>
                )}
                {connectedSheets.outgoing.length > 0 && (
                  <div style={{ fontSize: 10, color: C.textMuted }}>
                    <span style={{ fontWeight: 600 }}>To: </span>
                    {connectedSheets.outgoing.map((item, idx) => (
                      <span key={item.id}>
                        {idx > 0 && ', '}
                        <span
                          role="link"
                          tabIndex={0}
                          style={{ ...navLinkStyle, fontSize: 10 }}
                          onClick={() => onNavigateToNode?.(item.id)}
                          onKeyDown={(e) => { if (e.key === 'Enter') onNavigateToNode?.(item.id); }}
                          onMouseEnter={(e) => { (e.currentTarget as HTMLElement).style.textDecorationColor = C.accent; }}
                          onMouseLeave={(e) => { (e.currentTarget as HTMLElement).style.textDecorationColor = `${alpha(C.accent, 33)}`; }}
                        >
                          {item.label}
                        </span>
                      </span>
                    ))}
                  </div>
                )}
              </div>
            )}

            {/* Headline numbers */}
            <div style={{ display: 'grid', gridTemplateColumns: `repeat(${node.data.workload && !node.data.access ? 3 : 2}, minmax(0, 1fr))`, gap: 6 }}>
              {node.data.workload && !node.data.access && <Tile value={node.data.workload.totalFormulas.toLocaleString()} label="Formulas" />}
              <Tile value={node.data.outgoingCount} label="Feeds" />
              <Tile value={node.data.incomingCount} label="Reads from" />
            </div>

            {/* Access object: what it is, where a link points, a query's SQL */}
            {node.data.access && (
              <div data-testid="access-details" style={{ display: 'flex', flexDirection: 'column', gap: 6 }}>
                <div style={{ fontSize: 9, fontWeight: 700, textTransform: 'uppercase', letterSpacing: '0.1em', color: C.textMuted }}>
                  {accessLabel(node.data.access)}
                </div>
                {node.data.access.linkedTo && (
                  <div style={{ fontSize: 11, color: C.textSecondary, wordBreak: 'break-all' }}>
                    Linked to {node.data.access.linkedTo}
                  </div>
                )}
                {node.data.access.sql && (
                  <pre data-testid="access-sql" style={{
                    margin: 0, fontSize: 11, lineHeight: 1.5, whiteSpace: 'pre-wrap', wordBreak: 'break-word',
                    fontFamily: 'var(--tg-font-mono)', color: C.textPrimary,
                    background: C.surface, border: `1px solid ${alpha(accessColor(node.data.access), 27)}`,
                    borderRadius: 10, padding: '8px 10px', maxHeight: 260, overflow: 'auto',
                  }}>
                    {node.data.access.sql}
                  </pre>
                )}
              </div>
            )}

            {/* Where this sheet's formulas point */}
            {node.data.workload && !node.data.access && (
              <div data-testid="workload-metrics" style={{ borderRadius: 14, background: C.surface, padding: '0 12px' }}>
                <Row first label="Total formulas" value={node.data.workload.totalFormulas.toLocaleString()} />
                <Row label="Refs within the sheet" value={node.data.workload.withinSheetRefs.toLocaleString()} />
                <Row label="Refs to other sheets" value={node.data.workload.crossSheetRefs.toLocaleString()} />
                <Row label="Refs to other files" value={node.data.workload.crossFileRefs.toLocaleString()} />
                {node.data.workload.brokenRefs > 0 && (
                  <Row label="Broken refs (#REF!)" value={node.data.workload.brokenRefs.toLocaleString()} valueColor={C.edgeCrossSheet} />
                )}
                {node.data.workload.indirectRefs > 0 && (
                  <Row label="INDIRECT, not followed" value={node.data.workload.indirectRefs.toLocaleString()} />
                )}
              </div>
            )}

            {/* The sheets it reads from and the ones it feeds, each a link to that sheet */}
            {neighbours && !node.data.isNamedRange && !node.data.isTable && (
              <>
                <NeighbourList
                  title={`Reads from (${neighbours.reads.length})`}
                  items={neighbours.reads}
                  empty={node.data.isExternal
                    ? 'Not loaded, so Tangle cannot see inside it.'
                    : node.data.workload?.totalFormulas ? 'No other sheet found in its formulas.' : 'Nothing. This sheet is an input.'}
                  onPick={onNavigateToNode}
                />
                <NeighbourList
                  title={`Feeds (${neighbours.feeds.length})`}
                  items={neighbours.feeds}
                  empty="Nothing reads this sheet."
                  onPick={onNavigateToNode}
                />
              </>
            )}

            {/* Quick actions */}
            <div style={{ display: 'flex', gap: 8, marginTop: 2 }}>
              {onToggleHidden && (() => {
                const isHidden = !!hiddenFiles?.has(node.data.workbookName);
                return (
                  <button
                    onClick={() => onToggleHidden(node.data.workbookName)}
                    style={actionBtnStyle(false)}
                    onMouseEnter={(e) => ((e.currentTarget as HTMLElement).style.color = C.textPrimary)}
                    onMouseLeave={(e) => ((e.currentTarget as HTMLElement).style.color = C.textSecondary)}
                  >
                    {isHidden ? (
                      <svg width="12" height="12" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
                        <path strokeLinecap="round" strokeLinejoin="round" d="M2.036 12.322a1.012 1.012 0 010-.639C3.423 7.51 7.36 4.5 12 4.5c4.638 0 8.573 3.007 9.963 7.178.07.207.07.431 0 .639C20.577 16.49 16.64 19.5 12 19.5c-4.638 0-8.573-3.007-9.963-7.178z" />
                        <path strokeLinecap="round" strokeLinejoin="round" d="M15 12a3 3 0 11-6 0 3 3 0 016 0z" />
                      </svg>
                    ) : (
                      <svg width="12" height="12" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
                        <path strokeLinecap="round" strokeLinejoin="round" d="M3.98 8.223A10.477 10.477 0 001.934 12C3.226 16.338 7.244 19.5 12 19.5c.993 0 1.953-.138 2.863-.395M6.228 6.228A10.45 10.45 0 0112 4.5c4.756 0 8.773 3.162 10.065 7.498a10.523 10.523 0 01-4.293 5.774M6.228 6.228L3 3m3.228 3.228l3.65 3.65m7.894 7.894L21 21m-3.228-3.228l-3.65-3.65m0 0a3 3 0 10-4.243-4.243m4.242 4.242L9.88 9.88" />
                      </svg>
                    )}
                    {isHidden ? 'Show workbook' : 'Hide workbook'}
                  </button>
                );
              })()}
            </div>

            {node.data.isExternal && (
              <div style={{
                display: 'flex', alignItems: 'center', gap: 7,
                background: alpha(C.amber, 8),
                border: `1px solid ${alpha(C.amber, 20)}`,
                borderRadius: 8, padding: '8px 10px',
                fontSize: 11, color: C.amber,
              }}>
                <svg className="w-3.5 h-3.5 shrink-0" fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={2}>
                  <path strokeLinecap="round" strokeLinejoin="round" d="M12 9v2m0 4h.01M21 12a9 9 0 11-18 0 9 9 0 0118 0z" />
                </svg>
                External file — not uploaded
              </div>
            )}
          </div>
        )}

        {/* Edge: the link in words, its size and kind, and what else each end links with */}
        {selectedEdge && selectedEdge.data && (() => {
          const srcInfo = nodeDisplayMap.get(selectedEdge.source);
          const tgtInfo = nodeDisplayMap.get(selectedEdge.target);
          const kind = EDGE_KINDS[selectedEdge.data.edgeKind];
          const nameOf = (id: string) => nodeDisplayMap.get(id)?.sheetName ?? id;
          const sheetLink = (id: string) => (
            <span
              role="link"
              tabIndex={0}
              style={navLinkStyle}
              onClick={() => onNavigateToNode?.(id)}
              onKeyDown={(e) => { if (e.key === 'Enter') onNavigateToNode?.(id); }}
            >
              {nameOf(id)}
            </span>
          );
          const writes = selectedEdge.data.edgeKind === 'writes';
          const [first, second] = writes ? [selectedEdge.source, selectedEdge.target] : [selectedEdge.target, selectedEdge.source];
          const circular = reaches(allEdges, selectedEdge.target, selectedEdge.source);
          const count = selectedEdge.data.references.length;
          return (
          <div style={{ display: 'flex', flexDirection: 'column', gap: 10 }}>
            <div data-testid="edge-title" style={{ fontSize: 18, fontWeight: 700, letterSpacing: '-0.01em', color: C.textPrimary, lineHeight: 1.3, overflowWrap: 'anywhere' }}>
              {sheetLink(first)} <span style={{ color: C.textSecondary, fontWeight: 500 }}>{writes ? 'writes' : 'reads'}</span> {sheetLink(second)}
            </div>
            {srcInfo && tgtInfo && (
              <div style={{ fontSize: 11, color: C.textMuted, marginTop: -6, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
                {srcInfo.workbookName === tgtInfo.workbookName ? srcInfo.workbookName : `${srcInfo.workbookName} → ${tgtInfo.workbookName}`}
              </div>
            )}
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(2, minmax(0, 1fr))', gap: 6 }}>
              <Tile value={count.toLocaleString()} label={count === 1 ? 'Reference' : 'References'} />
              <Tile value={<span style={{ fontSize: 14, color: kind.color }}>{kind.label}</span>} label={circular ? 'Kind, in a sheet loop' : 'Kind'} />
            </div>
            <div style={{ fontSize: 12, fontWeight: 600, color: C.textSecondary, margin: '4px 0 0 4px' }}>
              Formulas
            </div>
            <div style={{ maxHeight: 220, overflowY: 'auto', display: 'flex', flexDirection: 'column', gap: 6 }}>
              {selectedEdge.data.references.map((ref: EdgeReference, i: number) => (
                <div key={i} style={{
                  background: C.surface, border: `1px solid ${C.border}`,
                  borderRadius: 10, padding: '10px 12px',
                }}>
                  <div style={{
                    fontFamily: 'var(--tg-font-mono)', fontSize: 11,
                    color: C.accent, wordBreak: 'break-all', lineHeight: 1.5,
                    marginBottom: 6,
                  }}>
                    {ref.formula}
                  </div>
                  <div style={{ display: 'flex', alignItems: 'center', gap: 6, fontSize: 10, color: C.textMuted }}>
                    {[ref.sourceCell, '→', ref.targetCells.join(', ')].map((seg, j) =>
                      seg === '→' ? (
                        <span key={j}>{seg}</span>
                      ) : (
                        <span key={j} style={{
                          fontFamily: 'var(--tg-font-mono)',
                          background: C.surfaceHi, borderRadius: 4,
                          padding: '2px 5px', color: C.textSecondary,
                        }}>
                          {seg}
                        </span>
                      ),
                    )}
                  </div>
                </div>
              ))}
            </div>
            <LinkFacts nodes={allNodes} edges={allEdges} onNavigateToNode={onNavigateToNode} />
          </div>
          );
        })()}
      </div>
    </div>
  );
}

/** Whether a chain of links leads from one node to another: a link back from its target closes a loop. */
function reaches(edges: Edge<EdgeData>[], from: string, to: string): boolean {
  const out = new Map<string, string[]>();
  for (const e of edges) {
    const list = out.get(e.source);
    if (list) list.push(e.target);
    else out.set(e.source, [e.target]);
  }
  const seen = new Set([from]);
  const queue = [from];
  while (queue.length) {
    const n = queue.shift()!;
    if (n === to) return true;
    for (const t of out.get(n) ?? []) {
      if (!seen.has(t)) {
        seen.add(t);
        queue.push(t);
      }
    }
  }
  return false;
}

interface Neighbour {
  id: string;
  name: string;
  /** Set when the other sheet is in another workbook. */
  workbook: string | null;
  /** What tells the other sheet's workbook apart, when sheets of other workbooks share its name. */
  hint: string | null;
  count: number;
  color: string;
  kind: string;
}

/** A titled card of linked sheets; each row selects that sheet. */
function NeighbourList({ title, items, empty, onPick }: { title: string; items: Neighbour[]; empty: string; onPick?: (id: string) => void }) {
  return (
    <div>
      <div style={{ fontSize: 12, fontWeight: 600, color: C.textSecondary, margin: '4px 0 8px 4px' }}>{title}</div>
      <div style={{ borderRadius: 14, background: C.surface, padding: '2px 6px', fontSize: 12 }}>
        {items.length === 0 && <div style={{ padding: '8px 6px', color: C.textMuted }}>{empty}</div>}
        {items.map((item, i) => (
          <button
            type="button"
            key={`${item.id}-${i}`}
            onClick={() => onPick?.(item.id)}
            title={`${item.kind}, ${item.count} reference${item.count === 1 ? '' : 's'}`}
            style={{
              display: 'flex', alignItems: 'center', gap: 8, width: '100%', padding: '7px 6px', border: 0,
              borderTop: i === 0 ? 'none' : `1px solid ${C.border}`, background: 'transparent',
              cursor: onPick ? 'pointer' : 'default', font: 'inherit', fontSize: 12, color: C.textPrimary, textAlign: 'left',
            }}
          >
            <span aria-hidden="true" style={{ width: 7, height: 7, borderRadius: '50%', flexShrink: 0, background: item.color }} />
            <span style={{ flex: 1, minWidth: 0 }}>
              <span style={{ display: 'block', overflowWrap: 'anywhere' }}>
                {item.name}
                {item.hint && <span style={{ color: C.textMuted }}> · {item.hint}</span>}
              </span>
              {item.workbook && <span style={{ display: 'block', fontSize: 11, color: C.textMuted, overflowWrap: 'anywhere' }}>{item.workbook}</span>}
            </span>
            {item.count > 1 && <span style={{ color: C.textMuted, fontVariantNumeric: 'tabular-nums' }}>×{item.count}</span>}
          </button>
        ))}
      </div>
    </div>
  );
}
