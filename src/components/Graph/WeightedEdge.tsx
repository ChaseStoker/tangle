import { memo, useEffect, useState, useCallback } from 'react';
import {
  EdgeLabelRenderer,
  getBezierPath,
  useInternalNode,
  type EdgeProps,
  type InternalNode,
} from '@xyflow/react';
import type { EdgeData, NodeData } from '../../lib/graph';
import { C, alpha } from './constants';
import { EDGE_KINDS, getNodeIntersection, getEdgePosition, edgeAccentColor } from './edge-helpers';

const FLOW_STYLE_ID = 'tangle-edge-flow';

function ensureFlowStyles() {
  if (document.getElementById(FLOW_STYLE_ID)) return;
  const style = document.createElement('style');
  style.id = FLOW_STYLE_ID;
  style.textContent = `
    @keyframes tangle-flow-fwd {
      from { stroke-dashoffset: 24; }
      to   { stroke-dashoffset: 0; }
    }
    @keyframes tangle-flow-rev {
      from { stroke-dashoffset: -24; }
      to   { stroke-dashoffset: 0; }
    }
  `;
  document.head.appendChild(style);
}

type Box = { x: number; y: number; w: number; h: number };

function boxOf(node: InternalNode): Box {
  return {
    x: node.internals.positionAbsolute.x,
    y: node.internals.positionAbsolute.y,
    w: node.measured?.width ?? 0,
    h: node.measured?.height ?? 0,
  };
}

/**
 * A link between two sheets in the same row, or the same column, that are not
 * neighbours would run straight through the sheets between them. It arcs over
 * the row (or beside the column) instead. Returns [path, labelX, labelY].
 */
function skipArc(sourceNode: InternalNode, targetNode: InternalNode): [string, number, number] | null {
  const a = boxOf(sourceNode);
  const b = boxOf(targetNode);
  if (!a.w || !b.w) return null;
  const ay = a.y + a.h / 2, by = b.y + b.h / 2;
  const ax = a.x + a.w / 2, bx = b.x + b.w / 2;
  // Only sheets in one workbook share an island row; between islands a plain curve is shorter and crosses no labels.
  const sameBook = (sourceNode.data as { workbookName?: string }).workbookName === (targetNode.data as { workbookName?: string }).workbookName;
  if (sameBook && Math.abs(ay - by) < 4 && Math.abs(bx - ax) > a.w * 1.5) {
    const top = Math.min(a.y, b.y) - 26 - Math.min(Math.abs(bx - ax) / 7, 60);
    const dir = Math.sign(bx - ax);
    const path = `M${ax} ${a.y} C${ax + dir * 30} ${top} ${bx - dir * 30} ${top} ${bx} ${b.y - 3}`;
    return [path, (ax + bx) / 2, top + (Math.min(a.y, b.y) - top) * 0.25];
  }
  if (Math.abs(ax - bx) < 4 && Math.abs(by - ay) > a.h * 1.5) {
    const right = Math.max(a.x + a.w, b.x + b.w);
    const bend = 34 + Math.abs(by - ay) / 6;
    const path = `M${right} ${ay} C${right + bend} ${ay} ${right + bend} ${by} ${right + 3} ${by}`;
    return [path, right + bend * 0.75, (ay + by) / 2];
  }
  return null;
}

function WeightedEdgeImpl({
  id,
  source, target,
  sourceX, sourceY, targetX, targetY,
  sourcePosition, targetPosition,
  data, style, markerEnd, animated,
}: EdgeProps) {
  const sourceNode = useInternalNode(source);
  const targetNode = useInternalNode(target);
  const edgeData = data as EdgeData | undefined;
  const refCount = edgeData?.refCount ?? 1;
  const [hovered, setHovered] = useState(false);
  const onEnter = useCallback(() => setHovered(true), []);
  const onLeave = useCallback(() => setHovered(false), []);

  useEffect(() => { ensureFlowStyles(); }, []);

  // Compute floating intersection points when both nodes are available.
  let sx = sourceX, sy = sourceY, sp = sourcePosition;
  let tx = targetX, ty = targetY, tp = targetPosition;
  if (sourceNode && targetNode) {
    const srcPt = getNodeIntersection(sourceNode, targetNode);
    const tgtPt = getNodeIntersection(targetNode, sourceNode);
    sx = srcPt.x; sy = srcPt.y; sp = getEdgePosition(sourceNode, srcPt);
    tx = tgtPt.x; ty = tgtPt.y; tp = getEdgePosition(targetNode, tgtPt);
  }

  const [edgePath, labelX, labelY] = (sourceNode && targetNode && skipArc(sourceNode, targetNode)) || getBezierPath({
    sourceX: sx, sourceY: sy, sourcePosition: sp,
    targetX: tx, targetY: ty, targetPosition: tp,
  });

  const strokeColor = (style?.stroke as string) ?? C.border;
  const strokeWidth = (style?.strokeWidth as number) ?? 1.5;

  return (
    <>
      {/* Invisible wide hit area for hover + click. `pointer-events="stroke"`
          makes the transparent stroke hit-testable across browsers — without
          it, Chromium/Firefox on Linux occasionally drop clicks on the edge. */}
      <path
        d={edgePath}
        fill="none"
        stroke="transparent"
        strokeWidth={20}
        pointerEvents="stroke"
        onMouseEnter={onEnter}
        onMouseLeave={onLeave}
        style={{ cursor: 'default' }}
      />

      {/* Base visible edge */}
      <path
        id={id}
        className="react-flow__edge-path"
        d={edgePath}
        style={{ ...style, pointerEvents: 'none' }}
        markerEnd={markerEnd as string}
        fill="none"
      />

      {/* Bidirectional flow animation overlay */}
      {animated && (
        <>
          <path
            d={edgePath}
            fill="none"
            stroke={strokeColor}
            strokeWidth={strokeWidth}
            strokeDasharray="12 12"
            style={{
              animation: 'tangle-flow-fwd 0.6s linear infinite',
              opacity: 0.45,
            }}
          />
          <path
            d={edgePath}
            fill="none"
            stroke={strokeColor}
            strokeWidth={strokeWidth}
            strokeDasharray="12 12"
            style={{
              animation: 'tangle-flow-rev 0.6s linear infinite',
              opacity: 0.3,
            }}
          />
        </>
      )}

      {/* Count badge: on highlighted or hovered links with more than one reference */}
      {refCount > 1 && (edgeData?.highlighted === true || animated || hovered) && (
        <EdgeLabelRenderer>
          <div
            className="nodrag nopan"
            style={{
              position: 'absolute',
              transform: `translate(-50%, -50%) translate(${labelX}px, ${labelY}px)`,
              pointerEvents: 'all',
              zIndex: 10,
            }}
          >
            <div style={{
              background: C.bgPanel,
              border: `1px solid ${strokeColor}`,
              borderRadius: 99,
              padding: '2px 8px',
              fontSize: 10,
              fontWeight: 700,
              color: strokeColor,
              letterSpacing: '0.03em',
              boxShadow: `0 2px 8px rgba(0,0,0,0.6), 0 0 8px ${alpha(strokeColor, 27)}`,
              whiteSpace: 'nowrap',
            }}>
              {refCount}
            </div>
          </div>
        </EdgeLabelRenderer>
      )}

      {/* Hover tooltip */}
      {hovered && edgeData && (
        <EdgeLabelRenderer>
          <EdgeTooltip
            labelX={labelX}
            labelY={labelY}
            edgeData={edgeData}
            sourceNode={sourceNode}
            targetNode={targetNode}
            strokeColor={strokeColor}
          />
        </EdgeLabelRenderer>
      )}
    </>
  );
}

// Memoized so unaffected edges skip re-render on every selection change.
// React Flow rebuilds the edge array per selection but most edges' inputs are
// referentially equal, so shallow compare cheaply skips them.
export const WeightedEdge = memo(WeightedEdgeImpl);

/* ── Tooltip sub-component ─────────────────────────────────────────────────── */

function EdgeTooltip({
  labelX, labelY, edgeData, sourceNode, targetNode, strokeColor,
}: {
  labelX: number;
  labelY: number;
  edgeData: EdgeData;
  sourceNode: ReturnType<typeof useInternalNode>;
  targetNode: ReturnType<typeof useInternalNode>;
  strokeColor: string;
}) {
  const srcData = sourceNode?.internals?.userNode?.data as NodeData | undefined;
  const tgtData = targetNode?.internals?.userNode?.data as NodeData | undefined;
  const srcLabel = srcData?.sheetName ?? 'Unknown';
  const tgtLabel = tgtData?.sheetName ?? 'Unknown';
  const kindColor = edgeAccentColor(edgeData.edgeKind);

  // Collect first 3 unique cell references
  const cellRanges: string[] = [];
  for (const ref of edgeData.references) {
    for (const cell of ref.targetCells) {
      if (!cellRanges.includes(cell)) cellRanges.push(cell);
      if (cellRanges.length >= 3) break;
    }
    if (cellRanges.length >= 3) break;
  }
  const totalCells = edgeData.references.reduce((n, r) => n + r.targetCells.length, 0);
  const hasMore = totalCells > 3;

  // First formula, truncated
  const firstFormula = edgeData.references[0]?.formula ?? '';
  const formulaTruncated = firstFormula.length > 60
    ? firstFormula.slice(0, 57) + '...'
    : firstFormula;

  const kindLabel = EDGE_KINDS[edgeData.edgeKind].label;

  return (
    <div
      className="nodrag nopan"
      style={{
        position: 'absolute',
        transform: `translate(-50%, calc(-100% - 12px)) translate(${labelX}px, ${labelY}px)`,
        pointerEvents: 'none',
        zIndex: 200,
      }}
    >
      <div style={{
        background: C.bgPanel,
        border: `1px solid ${C.border}`,
        borderRadius: 12,
        padding: '10px 14px',
        minWidth: 200,
        maxWidth: 320,
        boxShadow: '0 16px 48px rgba(0,0,0,0.8)',
      }}>
        {/* Source -> Target header */}
        <div style={{
          fontWeight: 700,
          fontSize: 13,
          color: C.textPrimary,
          marginBottom: 6,
          display: 'flex',
          alignItems: 'center',
          gap: 6,
        }}>
          <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{srcLabel}</span>
          <span style={{ color: strokeColor, flexShrink: 0 }}>→</span>
          <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>{tgtLabel}</span>
        </div>

        {/* Kind badge + ref count */}
        <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 6 }}>
          <span style={{
            fontSize: 10,
            fontWeight: 600,
            color: kindColor,
            background: alpha(kindColor, 9),
            border: `1px solid ${alpha(kindColor, 20)}`,
            borderRadius: 6,
            padding: '1px 7px',
            letterSpacing: '0.02em',
          }}>
            {kindLabel}
          </span>
          <span style={{ fontSize: 11, color: C.textSecondary }}>
            {edgeData.refCount} ref{edgeData.refCount !== 1 ? 's' : ''}
          </span>
        </div>

        {/* Cell ranges */}
        {cellRanges.length > 0 && (
          <div style={{ fontSize: 11, color: C.textSecondary, marginBottom: 4 }}>
            <span style={{ color: C.textMuted, marginRight: 4 }}>Cells:</span>
            {cellRanges.join(', ')}{hasMore ? ', ...' : ''}
          </div>
        )}

        {/* First formula */}
        {formulaTruncated && (
          <div style={{
            fontSize: 10,
            color: C.textMuted,
            fontFamily: 'var(--tg-font-mono)',
            overflow: 'hidden',
            textOverflow: 'ellipsis',
            whiteSpace: 'nowrap',
          }}>
            {formulaTruncated}
          </div>
        )}
      </div>
    </div>
  );
}
