import { memo, useContext, useState, type CSSProperties, type MouseEvent } from 'react';
import { Handle, Position, type Node, type NodeProps } from '@xyflow/react';
import type { NodeData } from '../../lib/graph';
import { CAPSULE_H, CAPSULE_W } from '../../lib/islands';
import { C, accessColor, accessLabel, compactCount, nodeAccent, nodeKind } from './constants';
import { CARD_W, SheetCardContext } from './sheetCard';


function plural(n: number, one: string, many = `${one}s`): string {
  return `${n} ${n === 1 ? one : many}`;
}

/** Title, the number shown at the right of the capsule, and the lines under it when it opens. */
function describe(data: NodeData) {
  const kind = nodeKind(data);
  const links = `reads ${data.incomingCount} · feeds ${data.outgoingCount}`;
  switch (kind) {
    case 'table':
      return { title: data.tableName ?? data.label, badge: '', where: `Table in ${data.workbookName}`, meta: `${data.tableRef ?? ''} · ${links}` };
    case 'named-range':
      return { title: data.namedRangeName ?? data.label, badge: '', where: `Named range in ${data.workbookName}`, meta: `${data.namedRangeRef ?? ''} · ${links}` };
    case 'file':
      return { title: data.label, badge: '', where: data.workbookName, meta: `Not loaded · feeds ${data.outgoingCount}` };
    case 'workbook':
      return { title: data.label, badge: String(data.sheetCount ?? ''), where: data.workbookName, meta: `${plural(data.sheetCount ?? 0, 'sheet')} · ${links}` };
    default: {
      if (data.access) {
        return { title: data.sheetName, badge: '', where: data.workbookName, meta: links };
      }
      const formulas = data.workload?.totalFormulas ?? 0;
      return {
        title: data.sheetName,
        badge: formulas > 0 ? compactCount(formulas) : '',
        where: data.workbookName,
        meta: `${data.isExternal ? 'Not loaded' : formulas > 0 ? `${formulas.toLocaleString()} formula${formulas === 1 ? '' : 's'}` : 'No formulas'} · ${links}`,
      };
    }
  }
}

const hiddenHandle: CSSProperties = { opacity: 0, width: 1, height: 1, minWidth: 0, minHeight: 0, border: 0, pointerEvents: 'none' };

/** A sheet as a capsule. Hovering peeks at its details; selecting it alone opens a compact card. */
function SheetNodeImpl({ id, data, selected }: NodeProps<Node<NodeData>>) {
  const [hovered, setHovered] = useState(false);
  const card = useContext(SheetCardContext);
  const kind = nodeKind(data);
  const accent = data.access ? accessColor(data.access) : nodeAccent(data).color;
  const { title, badge, where, meta } = describe(data);
  const open = card.cardNodeId === id;
  const peek = hovered && !open;
  const focused = card.focusNodeId === id;

  const row = (
    <div style={{ display: 'flex', alignItems: 'center', gap: 8, height: CAPSULE_H, padding: '0 14px', boxSizing: 'border-box' }}>
      <span aria-hidden="true" style={{ width: 7, height: 7, borderRadius: kind === 'table' || kind === 'named-range' ? 2 : '50%', flexShrink: 0, background: accent }} />
      <span title={data.nameHint ? `${title} · ${data.workbookName}` : title} style={{ flex: 1, minWidth: 0, display: 'flex', gap: 5, alignItems: 'baseline', whiteSpace: 'nowrap', overflow: 'hidden' }}>
        <span style={{ minWidth: 0, overflow: 'hidden', textOverflow: 'ellipsis', fontSize: 13, fontWeight: 600, color: C.textPrimary }}>{title}</span>
        {data.nameHint && (
          <span data-testid="name-hint" style={{ minWidth: 24, flexShrink: 3, overflow: 'hidden', textOverflow: 'ellipsis', fontSize: 11, fontWeight: 500, color: C.textMuted }}>{data.nameHint}</span>
        )}
      </span>
      {badge && <span style={{ fontSize: 12, color: C.textMuted, fontVariantNumeric: 'tabular-nums' }}>{badge}</span>}
    </div>
  );

  const stop = (e: MouseEvent) => e.stopPropagation();

  return (
    <div
      data-testid="sheet-node"
      data-kind={kind}
      onMouseEnter={() => setHovered(true)}
      onMouseLeave={() => setHovered(false)}
      style={{
        position: 'relative',
        width: CAPSULE_W,
        height: CAPSULE_H,
        boxSizing: 'border-box',
        borderRadius: CAPSULE_H / 2,
        background: C.surface,
        border: kind === 'file' ? `1.5px dashed ${accent}` : 'none',
        boxShadow: selected ? `0 0 0 2px ${C.accent}, var(--tg-card-shadow)` : 'var(--tg-card-shadow)',
        cursor: 'pointer',
        transition: 'box-shadow 0.2s',
      }}
    >
      <Handle type="target" position={Position.Left} style={hiddenHandle} />
      {row}
      <Handle type="source" position={Position.Right} style={hiddenHandle} />

      {(peek || open) && (
        <div
          data-testid={open ? 'sheet-card' : 'sheet-peek'}
          className={open ? 'nodrag nopan' : undefined}
          onClick={open ? stop : undefined}
          style={{
            position: 'absolute', left: 0, top: 0, width: CARD_W, zIndex: 2,
            boxSizing: 'border-box', borderRadius: open ? 22 : CAPSULE_H / 2,
            background: C.surface,
            boxShadow: open
              ? `0 0 0 2px ${C.accent}, 0 24px 60px rgba(0,0,0,0.18)`
              : `0 0 0 1.5px ${C.accent}, 0 12px 32px rgba(0,0,0,0.14)`,
            // The peek takes clicks too: it says "Click for details", and a click on it selects the sheet.
            pointerEvents: 'auto',
            cursor: 'default',
          }}
        >
          {row}
          <div style={{ padding: '0 14px 12px 29px', marginTop: -4, display: 'flex', flexDirection: 'column', gap: 3, fontSize: 11, color: C.textSecondary }}>
            <span style={{ overflowWrap: 'anywhere' }}>{where}</span>
            {data.access && (
              <span data-testid="access-chip" style={{ fontWeight: 600, color: accessColor(data.access) }}>{accessLabel(data.access)}</span>
            )}
            <span>{meta}</span>
            {peek && <span style={{ color: C.accent }}>Click for details</span>}
          </div>
          {open && (
            <div style={{ display: 'flex', gap: 6, padding: '0 14px 12px' }}>
              {!focused && (
                <button
                  type="button"
                  onClick={(e) => { stop(e); card.onFocus(id); }}
                  style={{
                    flex: 1.3, height: 30, border: 0, borderRadius: 15, cursor: 'pointer',
                    display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 6,
                    fontSize: 12, fontWeight: 600, background: C.accent, color: 'var(--tg-on-accent)',
                  }}
                >
                  <svg width="12" height="12" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={2.2} aria-hidden="true">
                    <circle cx="12" cy="12" r="3.5" /><path d="M2 12h5M17 12h5M4 6l4 3M4 18l4-3M20 6l-4 3M20 18l-4-3" />
                  </svg>
                  Focus
                </button>
              )}
              <button
                type="button"
                onClick={(e) => { stop(e); card.onClose(); }}
                style={{ flex: 1, height: 30, border: 0, borderRadius: 15, cursor: 'pointer', fontSize: 12, fontWeight: 600, background: C.surfaceHi, color: C.textPrimary }}
              >
                Close
              </button>
            </div>
          )}
        </div>
      )}
    </div>
  );
}

// Memoized so unchanged nodes skip re-render on selection events.
export const SheetNode = memo(SheetNodeImpl);
