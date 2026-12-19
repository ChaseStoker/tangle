import { useMemo, useState, type CSSProperties, type MouseEvent } from 'react';
import type { Edge, Node } from '@xyflow/react';
import type { EdgeData, NodeData } from '../../lib/graph';
import { buildMatrix, cellKey, type MatrixSort } from '../../lib/matrix';
import { C, displayName } from './constants';
import { EDGE_KINDS, edgeAccentColor } from './edge-helpers';
import { isEdgeEmphasized, type Emphasis } from './emphasis';
import { glassStyle, pressedStyle, toolbarButtonBaseStyle, toolbarRowStyle } from './toolbarStyles';

const SORTS: { sort: MatrixSort; label: string }[] = [
  { sort: 'workbook', label: 'Workbook' },
  { sort: 'links', label: 'Most links' },
  { sort: 'depth', label: 'Depth' },
];

const ROW_HEAD = 190;
const COL_HEAD = 112;
const BAND_STRIP = 18;

interface MatrixViewProps {
  nodes: Node<NodeData>[];
  /** Links to draw, already filtered by kind. */
  edges: Edge<EdgeData>[];
  selectedEdgeId: string | null;
  onSelectEdge: (edgeId: string) => void;
  /** The graph's active highlight (path, search, cycle or focus); what it leaves out fades. */
  emphasis: Emphasis | null;
  style: CSSProperties;
}

/** How a cell reads: a query's write edge runs from the query (column) into the table (row). */
function relation(kind: EdgeData['edgeKind'] | undefined, row: string, col: string): string {
  return kind === 'writes' ? `${col} writes ${row}` : `${row} reads ${col}`;
}

/** Who reads whom: one row and one column per sheet; a filled cell means the row reads from the column. */
export function MatrixView({ nodes, edges, selectedEdgeId, onSelectEdge, emphasis, style }: MatrixViewProps) {
  const [sort, setSort] = useState<MatrixSort>('workbook');
  const [hoverAt, setHover] = useState<{ row: number; col: number } | null>(null);
  const matrix = useMemo(() => buildMatrix(nodes, edges, sort), [nodes, edges, sort]);
  const { order, cells, bands, reads, readBy } = matrix;
  const n = order.length;
  // A hover kept from a larger matrix (a filter just removed sheets) is dropped, not looked up.
  const hover = hoverAt && hoverAt.row < n && hoverAt.col < n ? hoverAt : null;
  const S = Math.max(18, Math.min(44, Math.floor(560 / Math.max(n, 1))));
  const inset = S > 30 ? 3 : 1.5;
  const gridW = n * S;
  const left = BAND_STRIP + ROW_HEAD;

  const onGridMove = (e: MouseEvent<HTMLDivElement>) => {
    const box = e.currentTarget.getBoundingClientRect();
    const col = Math.floor((e.clientX - box.left) / S);
    const row = Math.floor((e.clientY - box.top) / S);
    if (row < 0 || col < 0 || row >= n || col >= n) return setHover(null);
    if (hover?.row !== row || hover?.col !== col) setHover({ row, col });
  };

  const faded = (id: string) => emphasis !== null && !emphasis.nodeIds.has(id);
  const hoverCell = hover ? cells.get(cellKey(order[hover.row].id, order[hover.col].id)) : undefined;

  // Only filled cells are drawn, from an id-to-position index, and not again on every hover move.
  const grid = useMemo(() => {
    const at = new Map(order.map((node, i) => [node.id, i]));
    const out = [];
    for (const cell of cells.values()) {
      const i = at.get(cell.reader);
      const j = at.get(cell.source);
      if (i === undefined || j === undefined) continue;
      const on = cell.edgeId === selectedEdgeId;
      const dimmed = emphasis !== null && !isEdgeEmphasized(emphasis, { id: cell.edgeId, source: cell.source, target: cell.reader });
      const label = `${relation(cell.kind, displayName(order[i].data), displayName(order[j].data))}, ${cell.refCount} reference${cell.refCount === 1 ? '' : 's'}`;
      out.push(
        <button
          type="button"
          key={cell.edgeId}
          data-testid="matrix-cell"
          aria-label={label}
          aria-pressed={on}
          onClick={() => onSelectEdge(cell.edgeId)}
          style={{
            position: 'absolute', left: j * S + inset, top: i * S + inset, width: S - 2 * inset, height: S - 2 * inset,
            padding: 0, border: 0, borderRadius: S > 30 ? 10 : 4, cursor: 'pointer',
            background: edgeAccentColor(cell.kind), color: '#fff', fontSize: S > 30 ? 13 : 10, fontWeight: 700,
            outline: cell.circular ? `2px dashed ${C.amber}` : 'none', outlineOffset: 2,
            boxShadow: on ? `0 0 0 2px ${C.bg}, 0 0 0 4px ${C.accent}` : '0 2px 6px rgba(0,0,0,0.12)',
            opacity: dimmed ? 0.3 : 1,
          }}
        >
          {S >= 24 ? cell.refCount : ''}
        </button>,
      );
    }
    return out;
  }, [cells, order, S, inset, selectedEdgeId, emphasis, onSelectEdge]);

  return (
    <div data-testid="matrix-view" style={{ ...glassStyle, borderRadius: 24, overflow: 'auto', ...style }}>
      <div style={{ padding: '20px 24px 0' }}>
        <div style={{ display: 'flex', alignItems: 'center', gap: 16, flexWrap: 'wrap' }}>
          <div style={{ flex: '1 1 320px', minWidth: 0 }}>
            <h2 style={{ margin: 0, fontSize: 20, fontWeight: 700, letterSpacing: '-0.01em', color: C.textPrimary }}>Who reads whom</h2>
            <p style={{ margin: '4px 0 0', fontSize: 12, color: C.textSecondary }}>
              Each row is a sheet. A filled cell means that row's formulas read from the column's sheet.
            </p>
          </div>
          <div role="group" aria-label="Sort rows" style={{ ...toolbarRowStyle, padding: 3 }}>
            {SORTS.map((s) => (
              <button
                type="button"
                key={s.sort}
                aria-pressed={sort === s.sort}
                onClick={() => setSort(s.sort)}
                style={{ ...toolbarButtonBaseStyle, ...(sort === s.sort ? pressedStyle : { background: 'transparent', color: C.textSecondary }) }}
              >
                {s.label}
              </button>
            ))}
          </div>
        </div>
      </div>

      <div style={{ position: 'relative', margin: '8px 24px 24px', width: left + gridW + 56, height: COL_HEAD + n * S + 28 }}>
        {/* Workbook bands */}
        {bands.map((b, i) => (
          <div key={b.workbookName}>
            <div
              aria-hidden="true"
              style={{
                position: 'absolute', left: 0, top: COL_HEAD + b.start * S, width: left + gridW, height: b.count * S,
                borderRadius: 10, background: i % 2 ? 'transparent' : 'var(--tg-island, rgba(0,0,0,0.03))',
              }}
            />
            <div
              title={b.workbookName}
              style={{
                position: 'absolute', left: 0, top: COL_HEAD + b.start * S, width: BAND_STRIP, height: b.count * S,
                writingMode: 'vertical-rl', transform: 'rotate(180deg)', textAlign: 'center', overflow: 'hidden',
                whiteSpace: 'nowrap', textOverflow: 'ellipsis', fontSize: 9, fontWeight: 600, letterSpacing: 0.4,
                textTransform: 'uppercase', color: b.external ? C.amber : C.textMuted,
              }}
            >
              {b.workbookName.replace(/\.xls[xmb]?$/i, '')}
            </div>
          </div>
        ))}

        {/* Hover cross-hair */}
        {hover && (
          <>
            <div aria-hidden="true" style={{ position: 'absolute', left: BAND_STRIP, top: COL_HEAD + hover.row * S, width: ROW_HEAD + gridW, height: S, borderRadius: 8, background: C.accentDim, pointerEvents: 'none' }} />
            <div aria-hidden="true" style={{ position: 'absolute', left: left + hover.col * S, top: 0, width: S, height: COL_HEAD + n * S, borderRadius: 8, background: C.accentDim, pointerEvents: 'none' }} />
          </>
        )}

        {/* Column heads */}
        {order.map((c, i) => {
          const on = hover?.col === i;
          return (
            <div
              key={c.id}
              data-testid="matrix-col"
              style={{
                position: 'absolute', left: left + i * S + S / 2 - 6, top: COL_HEAD - 14, width: COL_HEAD + 20, height: 14,
                transformOrigin: '0 100%', transform: 'rotate(-55deg)', fontSize: S >= 30 ? 12 : 10,
                fontWeight: on ? 700 : 500, color: on ? C.textPrimary : C.textSecondary, whiteSpace: 'nowrap',
                overflow: 'hidden', textOverflow: 'ellipsis', opacity: faded(c.id) ? 0.35 : 1, pointerEvents: 'none',
              }}
            >
              {displayName(c.data)}
            </div>
          );
        })}
        <div style={{ position: 'absolute', left: left + gridW + 6, top: COL_HEAD - 18, width: 44, textAlign: 'center', fontSize: 11, color: C.textMuted }}>Reads</div>

        {/* Row heads and totals */}
        {order.map((r, i) => {
          const on = hover?.row === i;
          return (
            <div key={r.id} style={{ opacity: faded(r.id) ? 0.35 : 1 }}>
              <div
                data-testid="matrix-row"
                title={`${r.data.label} · ${r.data.workbookName}`}
                style={{
                  position: 'absolute', left: BAND_STRIP, top: COL_HEAD + i * S, width: ROW_HEAD - 12, height: S,
                  display: 'flex', flexDirection: 'column', justifyContent: 'center', alignItems: 'flex-end', overflow: 'hidden',
                }}
              >
                <span style={{ maxWidth: '100%', fontSize: S >= 30 ? 13 : 11, fontWeight: on ? 700 : 600, color: on ? C.textPrimary : C.textSecondary, whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>
                  {displayName(r.data)}
                </span>
                {S >= 40 && (
                  <span style={{ maxWidth: '100%', fontSize: 11, color: C.textMuted, whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>{r.data.workbookName}</span>
                )}
              </div>
              <div style={{ position: 'absolute', left: left + gridW + 6, top: COL_HEAD + i * S, width: 44, height: S, display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: 10, color: C.textSecondary }}>
                {reads.get(r.id) ?? '·'}
              </div>
            </div>
          );
        })}

        {/* Grid: empty cells are a background pattern, so a big model stays light */}
        <div
          onMouseMove={onGridMove}
          onMouseLeave={() => setHover(null)}
          style={{
            position: 'absolute', left, top: COL_HEAD, width: gridW, height: n * S, borderRadius: 6,
            backgroundImage: `linear-gradient(to right, ${C.border} 1px, transparent 1px), linear-gradient(to bottom, ${C.border} 1px, transparent 1px)`,
            backgroundSize: `${S}px ${S}px`,
            boxShadow: `inset 0 0 0 1px ${C.border}`,
          }}
        >
          {grid}
        </div>

        {/* Column totals */}
        <div style={{ position: 'absolute', left: BAND_STRIP, top: COL_HEAD + n * S + 6, width: ROW_HEAD - 12, textAlign: 'right', fontSize: 11, color: C.textMuted }}>Read by</div>
        {order.map((c, i) => (
          <div key={c.id} style={{ position: 'absolute', left: left + i * S, top: COL_HEAD + n * S + 6, width: S, textAlign: 'center', fontSize: 10, color: C.textSecondary }}>
            {readBy.get(c.id) ?? '·'}
          </div>
        ))}

        {/* Tooltip */}
        {hover && (
          <div
            role="status"
            style={{
              ...glassStyle, position: 'absolute', zIndex: 2, pointerEvents: 'none', width: 220, padding: '9px 12px', borderRadius: 12,
              left: Math.min(left + (hover.col + 1) * S + 8, left + gridW - 100), top: COL_HEAD + hover.row * S - 4,
              display: 'flex', flexDirection: 'column', gap: 2,
            }}
          >
            <span style={{ fontSize: 12, fontWeight: 600, color: C.textPrimary }}>
              {relation(hoverCell?.kind, displayName(order[hover.row].data), displayName(order[hover.col].data))}
            </span>
            <span style={{ fontSize: 11, color: C.textSecondary }}>
              {hoverCell
                ? `${hoverCell.refCount} reference${hoverCell.refCount === 1 ? '' : 's'} · ${EDGE_KINDS[hoverCell.kind].label}${hoverCell.circular ? ' · sheet loop' : ''}`
                : hover.row === hover.col ? 'Same sheet' : 'No link'}
            </span>
          </div>
        )}
      </div>

      <p style={{ margin: '0 24px 20px', fontSize: 12, color: C.textMuted }}>
        Hover a cell to trace its row and column. Click a filled cell to see its formulas. Dashed rings mark sheets that read each other in a loop.
      </p>
    </div>
  );
}
