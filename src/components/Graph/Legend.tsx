import type { CSSProperties } from 'react';
import { C } from './constants';
import { EDGE_KINDS, EDGE_KIND_ORDER } from './edge-helpers';
import { glassStyle } from './toolbarStyles';

function Swatch({ color, label, isEdge = false }: { color: string; label: string; isEdge?: boolean }) {
  return (
    <span style={{ display: 'flex', alignItems: 'center', gap: 6, whiteSpace: 'nowrap' }}>
      <span
        aria-hidden="true"
        style={isEdge
          ? { width: 14, height: 2, borderRadius: 1, background: color }
          : { width: 7, height: 7, borderRadius: '50%', background: color }}
      />
      {label}
    </span>
  );
}

const separator: CSSProperties = { width: 1, height: 14, background: C.border };

/** A one-line key along the bottom of the canvas. */
export function Legend({ showNamedRanges, showTables, left }: { showNamedRanges?: boolean; showTables?: boolean; left: number }) {
  return (
    <div
      className="tg-legend"
      style={{
        ...glassStyle,
        position: 'absolute', bottom: 16, left, zIndex: 10,
        display: 'flex', alignItems: 'center', gap: 12,
        height: 32, padding: '0 14px', borderRadius: 16,
        fontSize: 11, color: C.textSecondary,
        transition: 'left 0.35s cubic-bezier(0.2,0.8,0.2,1)',
      }}
    >
      <Swatch color={C.accent} label="Sheet" />
      <Swatch color={C.amber} label="External file" />
      {showNamedRanges && <Swatch color={C.emerald} label="Named range" />}
      {showTables && <Swatch color={C.violet} label="Table" />}
      <span aria-hidden="true" style={separator} />
      {EDGE_KIND_ORDER.map((kind) => {
        if (kind === 'named-range' && !showNamedRanges) return null;
        if (kind === 'table' && !showTables) return null;
        return <Swatch key={kind} color={EDGE_KINDS[kind].color} label={EDGE_KINDS[kind].label} isEdge />;
      })}
      <span aria-hidden="true" style={separator} />
      <span>Shift+click to select several</span>
    </div>
  );
}
