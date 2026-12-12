import type { EdgeKind } from '../../lib/graph';
import { C, alpha } from './constants';
import { EDGE_KINDS, EDGE_KIND_ORDER, edgeAccentColor, kindRecord } from './edge-helpers';
import { toolbarButtonBaseStyle, toolbarDividerStyle, toolbarRowStyle } from './toolbarStyles';

export type EdgeKindFilterState = Record<EdgeKind, boolean>;

export function EdgeKindFilterBar({ filter, onFilterChange, showNamedRanges, showTables }: {
  filter: EdgeKindFilterState;
  onFilterChange: (f: EdgeKindFilterState) => void;
  showNamedRanges?: boolean;
  showTables?: boolean;
}) {
  const crossOnly = !filter.internal && filter['cross-file'] && !filter.external;
  const visibleKinds = EDGE_KIND_ORDER.filter((kind) => {
    if (kind === 'named-range' && !showNamedRanges) return false;
    if (kind === 'table' && !showTables) return false;
    return true;
  });

  function toggleKind(kind: EdgeKind) {
    onFilterChange({ ...filter, [kind]: !filter[kind] });
  }

  function setCrossFileOnly() {
    onFilterChange({ ...kindRecord(false), 'cross-file': true });
  }

  function setAll() {
    onFilterChange({ ...kindRecord(true), 'named-range': filter['named-range'], table: filter.table });
  }

  return (
    <div style={toolbarRowStyle}>
      {/* Per-kind toggles */}
      {visibleKinds.map((kind) => {
        const { label, color } = EDGE_KINDS[kind];
        const on = filter[kind];
        return (
          <button
            data-testid={`edge-filter-${kind}`}
            key={kind}
            onClick={() => toggleKind(kind)}
            style={{
              ...toolbarButtonBaseStyle,
              background: on ? alpha(color, 13) : 'transparent',
              color: on ? color : C.textMuted,
            }}
            onMouseEnter={(e) => { if (!on) (e.currentTarget as HTMLElement).style.color = C.textSecondary; }}
            onMouseLeave={(e) => { if (!on) (e.currentTarget as HTMLElement).style.color = C.textMuted; }}
          >
            <div style={{
              width: 7, height: 7, borderRadius: 2,
              background: on ? color : 'transparent',
              border: `1.5px solid ${on ? color : C.textMuted}`,
              transition: 'all 0.15s',
            }} />
            {label}
          </button>
        );
      })}

      {/* Divider */}
      <div aria-hidden="true" style={toolbarDividerStyle} />

      {/* Presets */}
      <button
        onClick={crossOnly ? setAll : setCrossFileOnly}
        style={{
          ...toolbarButtonBaseStyle,
          background: crossOnly ? alpha(edgeAccentColor('cross-file'), 13) : 'transparent',
          color: crossOnly ? edgeAccentColor('cross-file') : C.textMuted,
        }}
        onMouseEnter={(e) => { if (!crossOnly) (e.currentTarget as HTMLElement).style.color = C.textSecondary; }}
        onMouseLeave={(e) => { if (!crossOnly) (e.currentTarget as HTMLElement).style.color = C.textMuted; }}
      >
        {crossOnly ? 'Show All' : 'Cross-File Only'}
      </button>
    </div>
  );
}
