import type { CSSProperties } from 'react';
import type { EdgeKind } from '../../lib/graph';
import { C } from './constants';
import { EDGE_KINDS, EDGE_KIND_ORDER } from './edge-helpers';
import { glassStyle } from './toolbarStyles';

function Swatch({ color, label }: { color: string; label: string }) {
  return (
    <span style={{ display: 'flex', alignItems: 'center', gap: 6, whiteSpace: 'nowrap' }}>
      <span aria-hidden="true" style={{ width: 14, height: 2, borderRadius: 1, background: color }} />
      {label}
    </span>
  );
}

const separator: CSSProperties = { width: 1, height: 14, background: C.border };

/**
 * A one-line hint and key along the bottom of the canvas: how to explore, and
 * the colour of each kind of link these files actually have.
 */
export function Legend({ counts, left }: { counts: Partial<Record<EdgeKind, number>>; left: number }) {
  const kinds = EDGE_KIND_ORDER.filter((kind) => (counts[kind] ?? 0) > 0);
  return (
    <div
      className="tg-legend"
      style={{
        ...glassStyle,
        position: 'absolute', bottom: 16, left, zIndex: 10,
        display: 'flex', alignItems: 'center', gap: 14,
        height: 32, padding: '0 14px', borderRadius: 16,
        fontSize: 11, color: C.textSecondary,
        transition: 'left 0.35s cubic-bezier(0.2,0.8,0.2,1)',
      }}
    >
      <span style={{ whiteSpace: 'nowrap' }}>Hover a sheet to peek, click for details</span>
      {kinds.length > 0 && <span aria-hidden="true" style={separator} />}
      {kinds.map((kind) => <Swatch key={kind} color={EDGE_KINDS[kind].color} label={EDGE_KINDS[kind].label} />)}
    </div>
  );
}
