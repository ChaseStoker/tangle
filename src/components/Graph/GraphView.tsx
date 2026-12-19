import { useCallback, useEffect, useMemo, useRef, useState, type CSSProperties, type ChangeEvent, type KeyboardEvent as ReactKeyboardEvent } from 'react';
import {
  ReactFlow,
  ReactFlowProvider,
  Background,
  BackgroundVariant,
  Controls,
  useNodesState,
  useEdgesState,
  useReactFlow,
  MarkerType,
  type Node,
  type Edge,
  type OnSelectionChangeParams,
  ViewportPortal,
} from '@xyflow/react';
import '@xyflow/react/dist/style.css';
import { toPng } from 'html-to-image';

import type { WorkbookFile } from '../../types';
import { ARC_ROOM, CAPSULE_H, CAPSULE_W, ISLAND_PAD, islandBounds } from '../../lib/islands';
import { CARD_H, CARD_W, SheetCardContext, type SheetCardContextValue } from './sheetCard';
import { focusLayout, longestChainThrough, type FocusDepth, type FocusLayout } from '../../lib/focus';
import { applyLayoutAlgorithm, buildGraph, type NodeData, type EdgeData, type LayoutDirection, type LayoutAlgorithm } from '../../lib/graph';
import { cycleLinkKeys, detectCycles, findAllPaths, type PathResult } from '../../lib/pathfinder';
import { findCircularReferences, groupCircular, loopPathIds } from '../../lib/circular';
import { C, alpha, displayName } from './constants';
import { edgeStrokeWidth, edgeAccentColor, kindRecord } from './edge-helpers';
import { WeightedEdge } from './WeightedEdge';
import { SheetNode } from './SheetNode';
import { DetailPanel } from './DetailPanel';
import { Toolbar, ViewTabs, type LoopEntry, type ViewMode } from './Toolbar';
import { EdgeKindFilterBar, type EdgeKindFilterState } from './EdgeKindFilterBar';
import { Legend } from './Legend';
import { FocusChain } from './FocusChain';
import { StatsPanel } from './StatsPanel';
import { EmptyState } from './EmptyState';
import { MatrixView } from './MatrixView';
import { glassStyle, pressedStyle, toolbarButtonBaseStyle, toolbarRowStyle } from './toolbarStyles';
import { parseUrlState, withUrlState } from './urlState';
import { emphasisFor, isEdgeEmphasized } from './emphasis';

const nodeTypes = { sheet: SheetNode };
const edgeTypes = { weighted: WeightedEdge };
// Module-level, so React Flow never sees a new options object.
const defaultEdgeOptions = {
  type: 'default',
  style: { stroke: C.border, strokeWidth: 1.5 },
  markerEnd: { type: MarkerType.ArrowClosed, color: C.border },
};

// ── Main Component ────────────────────────────────────────────────────────────

interface GraphViewProps {
  workbooks: WorkbookFile[];
  highlightedFile?: string | null;
  onHighlightClear?: () => void;
  hiddenFiles?: Set<string>;
  onToggleHidden?: (workbookName: string) => void;
  /** The workbook sidebar floats over the left of the canvas while it is open. */
  sidebarOpen?: boolean;
}

/** The right-hand pane: the selection's details, or Statistics when nothing is selected. */
const PANE_WIDTH = 300;
/** The sidebar's right edge, and the right edge of the button that opens it. */
const SIDEBAR_EDGE = 272;
const SIDEBAR_BUTTON_EDGE = 112;
/** The bottom of the header and the link-kind pills below it. */
const HEADER_BOTTOM = 104;
/** Fitting a small graph stops at a little over actual size instead of filling the window. */
const FIT_MAX_ZOOM = 1.25;
/** Past this many links the graph counts as busy: links rest thin and light until a sheet is hovered or picked. */
const BUSY_LINKS = 24;
const BUSY_REST_WIDTH = 1.3;
const BUSY_REST_OPACITY = 0.7;

type Px = `${number}px`;

const EXPORT_PADDING = 40;
const MAX_EXPORT_SIDE = 16000;
const MAX_EXPORT_PIXELS = 120_000_000;

/**
 * What Export PNG draws, in canvas coordinates: every node, island and label
 * on the canvas, measured on screen so island titles wider than their island
 * and focus headings are kept.
 */
function exportArea(viewport: HTMLElement, zoom: number): { x: number; y: number; width: number; height: number } | null {
  const origin = viewport.getBoundingClientRect();
  let x0 = Infinity, y0 = Infinity, x1 = -Infinity, y1 = -Infinity;
  for (const el of viewport.querySelectorAll<HTMLElement>('.react-flow__node, .react-flow__viewport-portal *')) {
    const r = el.getBoundingClientRect();
    if (r.width === 0 && r.height === 0) continue;
    x0 = Math.min(x0, r.left); y0 = Math.min(y0, r.top);
    x1 = Math.max(x1, r.right); y1 = Math.max(y1, r.bottom);
  }
  if (x0 === Infinity) return null;
  // The viewport's own box sits at canvas (0, 0) under its transform
  const toCanvas = (px: number, o: number) => (px - o) / zoom;
  return {
    x: toCanvas(x0, origin.left) - EXPORT_PADDING,
    y: toCanvas(y0, origin.top) - EXPORT_PADDING,
    width: (x1 - x0) / zoom + EXPORT_PADDING * 2,
    height: (y1 - y0) / zoom + EXPORT_PADDING * 2,
  };
}

/** Workbook islands drawn under the nodes, in canvas coordinates. */
function IslandLayer({ nodes, edges, dimmed }: { nodes: Node<NodeData>[]; edges: Edge<EdgeData>[]; dimmed: Set<string> | null }) {
  const islands = useMemo(
    () => islandBounds(nodes, edges, (n) => ({ width: n.measured?.width ?? CAPSULE_W, height: n.measured?.height ?? CAPSULE_H })),
    [nodes, edges],
  );
  return (
    <ViewportPortal>
      {islands.map((island) => (
        <section
          key={island.workbookName}
          data-testid="island"
          aria-label={island.workbookName}
          style={{
            position: 'absolute', left: island.x, top: island.y, width: island.width, height: island.height, zIndex: -1,
            boxSizing: 'border-box', borderRadius: 30, pointerEvents: 'none',
            background: 'var(--tg-island)',
            border: island.external ? `1.5px dashed ${alpha(C.amber, 50)}` : `1px solid ${C.border}`,
            boxShadow: '0 20px 50px rgba(0,0,0,0.05)',
            opacity: dimmed && dimmed.has(island.workbookName) ? 0.45 : 1,
            transition: 'opacity 0.25s',
          }}
        >
          <div style={{ position: 'absolute', left: 20, top: 15, display: 'flex', alignItems: 'center', gap: 7, fontSize: 12, fontWeight: 600, color: C.textSecondary, whiteSpace: 'nowrap' }}>
            <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke={island.external ? C.amber : C.accent} strokeWidth={1.7} strokeLinejoin="round" aria-hidden="true">
              <path d="M7 3h7l5 5v12a1 1 0 0 1-1 1H7a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1z" /><path d="M14 3v5h5" />
            </svg>
            {island.workbookName}
            <span style={{ fontWeight: 400, color: C.textMuted }}>
              {island.external ? 'not loaded' : `${island.sheetCount} sheet${island.sheetCount === 1 ? '' : 's'}`}
            </span>
          </div>
        </section>
      ))}
    </ViewportPortal>
  );
}
/** Column headings for Focus: what feeds the sheet, what reads from it, and the rest. */
function FocusLabels({ labels }: { labels: FocusLayout['labels'] }) {
  const style = (x: number, y: number): CSSProperties => ({
    position: 'absolute', transform: `translate(${x}px, ${y}px)`, zIndex: -1, pointerEvents: 'none',
    fontSize: 11, fontWeight: 600, letterSpacing: 0.4, textTransform: 'uppercase', color: C.textMuted, whiteSpace: 'nowrap',
  });
  return (
    <ViewportPortal>
      {labels.feedsX !== null && <div data-testid="focus-label" style={style(labels.feedsX, labels.top)}>Feeds it</div>}
      {labels.readsX !== null && <div data-testid="focus-label" style={style(labels.readsX, labels.top)}>Reads from it</div>}
      {labels.parkedY !== null && <div data-testid="focus-label" style={style(0, labels.parkedY)}>Not connected</div>}
    </ViewportPortal>
  );
}

type ViewPadding = { top: Px; right: Px; bottom: Px; left: Px };

function GraphViewInner({ workbooks, highlightedFile, onHighlightClear, hiddenFiles, onToggleHidden, sidebarOpen = false }: GraphViewProps) {
  const [nodes, setNodes, onNodesChange] = useNodesState<Node<NodeData>>([]);
  const [edges, setEdges, onEdgesChange] = useEdgesState<Edge<EdgeData>>([]);
  const [selectedNodes, setSelectedNodes] = useState<Node<NodeData>[]>([]);
  const [selectedEdge, setSelectedEdge] = useState<Edge<EdgeData> | null>(null);
  // Derived — kept as a Set so styledEdges/styledNodes can do O(1) hit-tests.
  const selectedNodeIds = useMemo(() => new Set(selectedNodes.map((n) => n.id)), [selectedNodes]);

  // ── Persistent control state (synced to URL) ────────────────────────────────
  const initialParams = useMemo(() => parseUrlState(window.location.search), []);
  const [viewMode, setViewMode] = useState<ViewMode>(initialParams.viewMode);
  const [layoutDirection, setLayoutDirection] = useState<LayoutDirection>(initialParams.dir);
  const [fitEnabled, setFitEnabled] = useState<boolean>(initialParams.fit);
  const toggleFit = useCallback(() => setFitEnabled((f) => !f), []);

  const [edgeKindFilter, setEdgeKindFilter] = useState<EdgeKindFilterState>(() => kindRecord(true));
  const [showNamedRanges, setShowNamedRanges] = useState(false);
  const [showTables, setShowTables] = useState(false);
  const [focusNodeId, setFocusNodeId] = useState<string | null>(null);
  const [focusDepth, setFocusDepth] = useState<FocusDepth>(1);
  // Sheets focused before the current one, for Back.
  const [focusTrail, setFocusTrail] = useState<string[]>([]);
  const wasFocusedRef = useRef(false);
  const [searchQuery, setSearchQuery] = useState('');
  const searchInputRef = useRef<HTMLInputElement>(null);
  const [selectedCycleIndex, setSelectedCycleIndex] = useState<number | null>(null);
  const [pathResult, setPathResult] = useState<PathResult | null>(null);
  const [statsOpen, setStatsOpen] = useState(true);
  const [layoutAlgorithm, setLayoutAlgorithm] = useState<LayoutAlgorithm>('islands');
  const { fitView, getViewport, setViewport, getInternalNode } = useReactFlow();
  const canvasRef = useRef<HTMLDivElement>(null);
  // The filter row wraps on a narrow window; the matrix starts below wherever it ends.
  const [filterRowBottom, setFilterRowBottom] = useState(HEADER_BOTTOM);
  const filterRowRef = useCallback((row: HTMLDivElement | null) => {
    if (!row || typeof ResizeObserver === 'undefined') return;
    const observer = new ResizeObserver(() => setFilterRowBottom(row.offsetTop + row.offsetHeight));
    observer.observe(row);
    return () => observer.disconnect();
  }, []);

  // What the floating chrome leaves of the canvas: fitting and panning keep nodes inside it.
  const paneOpen = statsOpen || selectedNodes.length > 0 || selectedEdge !== null;
  const canvasLeft = sidebarOpen ? SIDEBAR_EDGE : 24;
  // Islands reach past their sheets: room for the label above and a margin around.
  const islandsShown = layoutAlgorithm === 'islands' && focusNodeId === null;
  const islandTop = islandsShown ? ISLAND_PAD.top + ARC_ROOM : 0;
  const islandSide = islandsShown ? ISLAND_PAD.x : 0;
  const viewPadding = useMemo<ViewPadding>(() => ({
    top: `${HEADER_BOTTOM + 24 + islandTop}px`,
    right: `${(paneOpen ? PANE_WIDTH + 40 : 40) + islandSide}px`,
    bottom: `${72 + islandSide}px`,
    left: `${canvasLeft + 16 + islandSide}px`,
  }), [paneOpen, canvasLeft, islandTop, islandSide]);
  const paddingRef = useRef(viewPadding);
  useEffect(() => { paddingRef.current = viewPadding; }, [viewPadding]);
  const highlightTimerRef = useRef<ReturnType<typeof setTimeout>>(undefined);
  const reorganizeTimerRef = useRef<ReturnType<typeof setTimeout>>(undefined);
  // The algorithm drives the toolbar; the ref also holds the seed so a rebuilt
  // graph (new files, filters, direction) keeps the layout the user picked.
  const layoutRef = useRef<{ algorithm: LayoutAlgorithm; seed: number }>({ algorithm: 'islands', seed: 1 });

  // The graph for the current inputs, before any alternative layout.
  const base = useMemo(
    () => buildGraph(workbooks, 'graph', hiddenFiles, showNamedRanges, showTables, layoutDirection),
    [workbooks, hiddenFiles, showNamedRanges, showTables, layoutDirection],
  );

  // Check if any loaded workbook has named ranges / Excel tables (for showing toggles)
  const hasNamedRanges = useMemo(() => workbooks.some((wb) => wb.namedRanges.length > 0), [workbooks]);
  const hasTables = useMemo(() => workbooks.some((wb) => wb.tables.length > 0), [workbooks]);

  // ── Cycle detection ─────────────────────────────────────────────────────────
  // Circular references (a cell that depends on itself) come from the
  // workbooks' cells; sheet loops from the graph as drawn, so their IDs match
  // nodes on the canvas. The menu lists circular references first.
  const circularResult = useMemo(
    () => findCircularReferences(workbooks.filter((wb) => !hiddenFiles?.has(wb.name))),
    [workbooks, hiddenFiles],
  );
  const circularUnchecked = circularResult.unchecked;
  // Each loop's sheets, plus the name and table nodes drawn between them, so
  // selecting it lights the whole path
  const circularGroups = useMemo(() => {
    const between = new Set(base.nodes.filter((n) => n.data.isNamedRange || n.data.isTable).map((n) => n.id));
    return groupCircular(circularResult.circular).map((g) => ({ ...g, pathIds: loopPathIds(g.nodeIds, base.edges, between) }));
  }, [base, circularResult]);
  // A sheet loop that a circular reference already runs through is listed once, as that
  const sheetLoops = useMemo(() => {
    // Compared by sheets only: with Names on, the drawn loop also runs through name nodes
    const between = new Set(base.nodes.filter((n) => n.data.isNamedRange || n.data.isTable).map((n) => n.id));
    const key = (ids: string[]) => ids.filter((id) => !between.has(id)).sort().join('\u0000');
    const covered = new Set(circularGroups.map((g) => key(g.nodeIds)));
    return detectCycles(base.edges).filter((loop) => !covered.has(key(loop)));
  }, [base, circularGroups]);
  const cycles = useMemo(() => [...circularGroups.map((g) => g.pathIds), ...sheetLoops], [circularGroups, sheetLoops]);
  const loopEntries = useMemo<LoopEntry[]>(() => {
    const labelById = new Map(base.nodes.map((n) => [n.id, displayName(n.data)]));
    return [
      ...circularGroups.map((g) => ({ kind: 'circular' as const, label: g.label, more: g.more })),
      ...sheetLoops.map((loop) => ({ kind: 'sheets' as const, label: [...loop, loop[0]].map((id) => labelById.get(id) ?? id).join(' → ') })),
    ];
  }, [base, circularGroups, sheetLoops]);
  const circularCount = circularGroups.reduce((sum, g) => sum + 1 + g.more, 0);

  // A new graph has new cycles — intentional synchronization
  useEffect(() => {
    // eslint-disable-next-line react-hooks/set-state-in-effect
    setSelectedCycleIndex(null);
  }, [cycles]);

  // Compute the set of node IDs in the currently selected cycle for highlighting
  const cycleHighlightIds = useMemo<Set<string> | null>(() => {
    if (selectedCycleIndex === null || !cycles[selectedCycleIndex]) return null;
    return new Set(cycles[selectedCycleIndex]);
  }, [selectedCycleIndex, cycles]);
  // Only the loop's own links light up, not every link between two of its sheets.
  const cycleLinks = useMemo<Set<string> | null>(() => {
    if (selectedCycleIndex === null || !cycles[selectedCycleIndex]) return null;
    const loop = cycles[selectedCycleIndex];
    // A sheet loop is an ordered ring: only its own links. A cell-level circular
    // reference lists its sheets and the sheets between them, unordered: every link among them.
    if (selectedCycleIndex >= circularGroups.length) return cycleLinkKeys(loop);
    const ids = new Set(loop);
    return new Set(base.edges.filter((e) => ids.has(e.source) && ids.has(e.target)).map((e) => `${e.source}|${e.target}`));
  }, [selectedCycleIndex, cycles, circularGroups, base]);
  const cycleEdgeIds = useMemo<Set<string> | null>(
    () => (cycleLinks ? new Set(base.edges.filter((e) => cycleLinks.has(`${e.source}|${e.target}`)).map((e) => e.id)) : null),
    [cycleLinks, base],
  );

  const handleSelectCycle = useCallback((index: number | null) => {
    setSelectedCycleIndex(index);
    if (index !== null && cycles[index]) {
      const cycle = cycles[index];
      // Try to fit view to the cycle's nodes
      const cycleNodeIds = new Set(cycle);
      const matchingNodes = nodes.filter((n) => cycleNodeIds.has(n.id));
      if (matchingNodes.length > 0) {
        requestAnimationFrame(() => {
          fitView({
            nodes: matchingNodes.map((n) => ({ id: n.id })),
            padding: paddingRef.current,
            maxZoom: 1.25, // one sheet would otherwise fill the window
            duration: 400,
          });
        });
      }
    }
  }, [cycles, nodes, fitView]);

  const clearSelection = useCallback(() => {
    setSelectedNodes([]);
    setSelectedEdge(null);
    setNodes((currentNodes) => {
      let changed = false;
      const nextNodes = currentNodes.map((node) => {
        if (!node.selected) return node;
        changed = true;
        return { ...node, selected: false };
      });
      return changed ? nextNodes : currentNodes;
    });
    setEdges((currentEdges) => {
      let changed = false;
      const nextEdges = currentEdges.map((edge) => {
        if (!edge.selected) return edge;
        changed = true;
        return { ...edge, selected: false };
      });
      return changed ? nextEdges : currentEdges;
    });
  }, [setEdges, setNodes]);

  // Switching between Graph and Matrix starts from a clean slate: nothing selected, no focus.
  const changeView = useCallback((mode: ViewMode) => {
    clearSelection();
    setFocusNodeId(null);
    setFocusTrail([]);
    setPathResult(null);
    setViewMode(mode);
  }, [clearSelection]);

  const selectEdgeById = useCallback((edgeId: string) => {
    setSelectedNodes([]);
    setSelectedEdge(edges.find((e) => e.id === edgeId) ?? null);
  }, [edges]);

  // ── Path finding handlers ────────────────────────────────────────────────────
  const handleShowPaths = useCallback(() => {
    if (selectedNodes.length !== 2) return;
    const result = findAllPaths(selectedNodes[0].id, selectedNodes[1].id, edges);
    setPathResult(result.pathNodeIds.size > 0 ? result : null);
  }, [selectedNodes, edges]);

  const handleClearPaths = useCallback(() => {
    setPathResult(null);
  }, []);

  // Navigate to a node from the detail panel: select it, pan to it, update detail panel
  const handleNavigateToNode = useCallback((nodeId: string) => {
    const targetNode = nodes.find((n) => n.id === nodeId);
    if (!targetNode) return;

    // Select the target node (deselect everything else)
    setNodes((current) =>
      current.map((n) => ({
        ...n,
        selected: n.id === nodeId,
      })),
    );
    setEdges((current) =>
      current.map((e) => ({ ...e, selected: false })),
    );
    setSelectedNodes([targetNode]);
    setSelectedEdge(null);
    setViewMode('graph');

    // Pan to the node
    requestAnimationFrame(() => {
      fitView({ nodes: [{ id: nodeId }], padding: paddingRef.current, maxZoom: Math.max(getViewport().zoom, 1), duration: 400 });
    });
  }, [nodes, setNodes, setEdges, fitView, getViewport]);

  // Clear paths when selection changes
  useEffect(() => {
    // eslint-disable-next-line react-hooks/set-state-in-effect
    setPathResult(null);
  }, [selectedNodeIds]);

  // Clear paths on Escape key
  useEffect(() => {
    if (!pathResult) return;
    function onKeyDown(e: KeyboardEvent) {
      if (e.key === 'Escape') {
        setPathResult(null);
      }
    }
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [pathResult]);

  // Auto-fit when a new layout is built or fit is switched on. Not on selection
  // or drag: those also change `nodes`, and refitting would move the canvas
  // under the pointer. React Flow queues fitView until nodes are measured.
  const fitEnabledRef = useRef(fitEnabled);
  useEffect(() => {
    fitEnabledRef.current = fitEnabled;
    if (fitEnabled) fitView({ padding: paddingRef.current, maxZoom: FIT_MAX_ZOOM, duration: 300 });
  }, [fitEnabled, fitView]);

  // Opening or closing the sidebar changes the free canvas; refit to it when auto-fit is on.
  useEffect(() => {
    if (fitEnabledRef.current) fitView({ padding: paddingRef.current, maxZoom: FIT_MAX_ZOOM, duration: 300 });
  }, [canvasLeft, fitView]);

  // New graph data replaces the canvas. Picking a layout only moves nodes (applyLayout).
  useEffect(() => {
    const { algorithm, seed } = layoutRef.current;
    setNodes(applyLayoutAlgorithm(base.nodes, base.edges, algorithm, layoutDirection, seed));
    setEdges(base.edges);
    if (fitEnabledRef.current) fitView({ padding: paddingRef.current, maxZoom: FIT_MAX_ZOOM, duration: 300 });
    // Reset selection & focus when graph data changes — intentional synchronization
    // eslint-disable-next-line react-hooks/set-state-in-effect
    setSelectedNodes([]);
    setSelectedEdge(null);
    setFocusNodeId(null);
    setFocusTrail([]);
    setPathResult(null);
  }, [base, layoutDirection, setNodes, setEdges, fitView]);

  useEffect(() => {
    const search = withUrlState(window.location.search, { viewMode, dir: layoutDirection, fit: fitEnabled });
    window.history.replaceState(null, '', `${window.location.pathname}?${search}${window.location.hash}`);
  }, [viewMode, layoutDirection, fitEnabled]);

  // Locating a file shows it on the canvas, so leave Matrix for it.
  useEffect(() => {
    // eslint-disable-next-line react-hooks/set-state-in-effect
    if (highlightedFile) setViewMode('graph');
  }, [highlightedFile]);

  // Highlight file: select its nodes and fit view to them, once per request.
  // Selecting changes `nodes`, so without this guard the effect re-ran forever.
  const locatedFileRef = useRef<string | null>(null);
  useEffect(() => {
    if (!highlightedFile) {
      locatedFileRef.current = null;
      return;
    }
    if (locatedFileRef.current === highlightedFile) return;
    const matchIds = nodes
      .filter((n) => n.data.workbookName === highlightedFile)
      .map((n) => n.id);
    if (matchIds.length === 0) return;
    locatedFileRef.current = highlightedFile;

    // Sync selection to highlighted file — also flip RF's per-node selected
    // flag so the canvas halo matches what styledEdges sees.
    // eslint-disable-next-line react-hooks/set-state-in-effect
    setSelectedNodes(nodes.filter((n) => matchIds.includes(n.id)));
    setSelectedEdge(null);
    setNodes((current) => current.map((n) => ({ ...n, selected: matchIds.includes(n.id) })));

    // fitView after a frame so React Flow has updated
    requestAnimationFrame(() => {
      fitView({ nodes: matchIds.map((id) => ({ id })), padding: paddingRef.current, duration: 400 });
    });

    // Auto-clear highlight after 3 seconds
    clearTimeout(highlightTimerRef.current);
    highlightTimerRef.current = setTimeout(() => {
      onHighlightClear?.();
    }, 3000);
  }, [highlightedFile, nodes, fitView, onHighlightClear, setNodes]);
  useEffect(() => () => clearTimeout(highlightTimerRef.current), []);

  // ── Keyboard shortcuts ────────────────────────────────────────────────────
  useEffect(() => {
    function onKeyDown(e: KeyboardEvent) {
      // Skip when focus is in an input/textarea/select
      const tag = (e.target as HTMLElement).tagName;
      if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return;

      const nextView: ViewMode = viewMode === 'graph' ? 'matrix' : 'graph';
      const nextDir: LayoutDirection = layoutDirection === 'LR' ? 'TB' : 'LR';

      // Ctrl+F or / opens search
      if ((e.key === 'f' && (e.ctrlKey || e.metaKey)) || e.key === '/') {
        e.preventDefault();
        searchInputRef.current?.focus();
        return;
      }

      switch (e.key) {
        case 'g': case 'G':
          changeView(nextView);
          break;
        case 'l': case 'L':
          setLayoutDirection(nextDir);
          break;
        case 'f': case 'F':
          toggleFit();
          break;
      }
    }
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [viewMode, layoutDirection, fitEnabled, toggleFit, changeView]);

  // Search: compute matching node IDs (declared before handlers that reference it)
  const searchMatchIds = useMemo<Set<string> | null>(() => {
    if (!searchQuery.trim()) return null;
    const q = searchQuery.trim().toLowerCase();
    const ids = new Set<string>();
    for (const node of nodes) {
      const d = node.data as NodeData;
      const label = (d.label ?? '').toLowerCase();
      const sheet = (d.sheetName ?? '').toLowerCase();
      const workbook = (d.workbookName ?? '').toLowerCase();
      const namedRange = (d.namedRangeName ?? '').toLowerCase();
      const table = (d.tableName ?? '').toLowerCase();
      if (label.includes(q) || sheet.includes(q) || workbook.includes(q) || namedRange.includes(q) || table.includes(q)) {
        ids.add(node.id);
      }
    }
    return ids;
  }, [searchQuery, nodes]);

  // ── Search handlers ──────────────────────────────────────────────────────────
  const closeSearch = useCallback(() => {
    setSearchQuery('');
    searchInputRef.current?.blur();
  }, []);

  const handleSearchChange = useCallback((e: ChangeEvent<HTMLInputElement>) => {
    setSearchQuery(e.target.value);
  }, []);

  const handleSearchKeyDown = useCallback((e: ReactKeyboardEvent<HTMLInputElement>) => {
    if (e.key === 'Escape') {
      closeSearch();
      return;
    }
    if (e.key === 'Enter' && searchMatchIds && searchMatchIds.size > 0) {
      const firstMatchId = Array.from(searchMatchIds)[0];
      fitView({ nodes: [{ id: firstMatchId }], padding: paddingRef.current, maxZoom: Math.max(getViewport().zoom, 1), duration: 400 });
    }
  }, [closeSearch, searchMatchIds, fitView, getViewport]);


  const animateLayoutUpdate = useCallback((nextNodes: Node<NodeData>[], fitIds?: string[]) => {
    setNodes((current) => {
      const nextById = new Map(nextNodes.map((node) => [node.id, node]));
      return current.map((node) => {
        const next = nextById.get(node.id) ?? node;
        return {
          ...next,
          selected: node.selected,
          style: { ...next.style, transition: 'transform 350ms ease-in-out' },
        };
      });
    });
    clearTimeout(reorganizeTimerRef.current);
    reorganizeTimerRef.current = setTimeout(() => {
      fitView({ nodes: fitIds?.map((id) => ({ id })), padding: paddingRef.current, maxZoom: FIT_MAX_ZOOM, duration: 350 });
      setNodes((current) =>
        current.map((n) => {
          const s = { ...(n.style ?? {}) } as Record<string, unknown>;
          delete s.transition;
          return { ...n, style: s as CSSProperties };
        }),
      );
    }, 400);
  }, [fitView, setNodes]);

  const applyLayout = useCallback((algorithm: LayoutAlgorithm, seed: number) => {
    // A new layout ends focus; the layout below replaces the focus columns, so nothing animates back.
    wasFocusedRef.current = false;
    setFocusNodeId(null);
    setFocusTrail([]);
    layoutRef.current = { algorithm, seed };
    setLayoutAlgorithm(algorithm);
    animateLayoutUpdate(applyLayoutAlgorithm(base.nodes, base.edges, algorithm, layoutDirection, seed));
  }, [animateLayoutUpdate, base, layoutDirection]);

  const nextSeed = () => Date.now() + layoutRef.current.seed + 1;
  const handleResetLayout = useCallback(() => applyLayout('islands', 1), [applyLayout]);
  const handleRandomizeLayout = useCallback(
    () => applyLayout(layoutAlgorithm === 'structured' || layoutAlgorithm === 'islands' ? 'classic' : layoutAlgorithm, nextSeed()),
    [applyLayout, layoutAlgorithm],
  );
  const handleApplyLayoutAlgorithm = useCallback(
    (algorithm: LayoutAlgorithm) => applyLayout(algorithm, algorithm === 'structured' || algorithm === 'islands' ? 1 : nextSeed()),
    [applyLayout],
  );

  // ── Export graph as PNG ──────────────────────────────────────────────────────
  const handleExportPng = useCallback(() => {
    const viewport = document.querySelector('.react-flow__viewport') as HTMLElement | null;
    if (!viewport || nodes.length === 0) return;
    const area = exportArea(viewport, getViewport().zoom);
    if (!area) return;
    // Twice the screen resolution, unless that would pass what a canvas can hold
    const pixelRatio = Math.min(2, MAX_EXPORT_SIDE / Math.max(area.width, area.height), Math.sqrt(MAX_EXPORT_PIXELS / (area.width * area.height)));
    // The theme's colour, not var(--tg-bg): a canvas can't read CSS variables and would paint black
    const background = getComputedStyle(viewport).getPropertyValue('--tg-bg').trim() || '#ffffff';

    toPng(viewport, {
      backgroundColor: background,
      width: area.width,
      height: area.height,
      pixelRatio,
      style: {
        width: `${area.width}px`,
        height: `${area.height}px`,
        transform: `translate(${-area.x}px, ${-area.y}px) scale(1)`,
      },
    }).then((dataUrl) => {
      const a = document.createElement('a');
      a.href = dataUrl;
      const ts = new Date().toISOString().replace(/[:.]/g, '-').slice(0, 19);
      a.download = `tangle-export-${ts}.png`;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
    }).catch((err) => {
      console.error('Failed to export PNG:', err);
    });
  }, [nodes, getViewport]);

  // Clean up any pending reorganize timer on unmount
  useEffect(() => {
    return () => clearTimeout(reorganizeTimerRef.current);
  }, []);

  // Focus: the focused sheet's feeders and readers move into columns around it,
  // everything else parks below. Leaving focus puts the chosen layout back.
  const focus = useMemo<FocusLayout | null>(() => {
    if (!focusNodeId || !base.nodes.some((n) => n.id === focusNodeId)) return null;
    return focusLayout(base.nodes, base.edges, focusNodeId, focusDepth);
  }, [base, focusNodeId, focusDepth]);
  useEffect(() => {
    if (focus) {
      wasFocusedRef.current = true;
      animateLayoutUpdate(focus.nodes, [...focus.level.keys()]);
    } else if (wasFocusedRef.current) {
      wasFocusedRef.current = false;
      const { algorithm, seed } = layoutRef.current;
      animateLayoutUpdate(applyLayoutAlgorithm(base.nodes, base.edges, algorithm, layoutDirection, seed));
    }
  }, [focus, animateLayoutUpdate, base, layoutDirection]);

  const focusOn = useCallback((id: string) => {
    if (focusNodeId === id) return;
    if (focusNodeId) setFocusTrail((trail) => [...trail, focusNodeId]);
    setFocusNodeId(id);
  }, [focusNodeId]);
  const focusBack = useCallback(() => {
    setFocusNodeId(focusTrail.length > 0 ? focusTrail[focusTrail.length - 1] : null);
    setFocusTrail(focusTrail.slice(0, -1));
  }, [focusTrail]);
  const exitFocus = useCallback(() => {
    setFocusNodeId(null);
    setFocusTrail([]);
  }, []);
  // The longest chain of links through the focused sheet, for the strip at the bottom.
  const focusChain = useMemo(() => {
    if (!focus || !focusNodeId) return [];
    const labels = new Map(base.nodes.map((n) => [n.id, displayName(n.data)]));
    return longestChainThrough(base.nodes, base.edges, focusNodeId).map((id) => ({ id, label: labels.get(id) ?? id }));
  }, [focus, focusNodeId, base]);
  const focusNeighborIds = useMemo(() => (focus ? new Set(focus.level.keys()) : null), [focus]);

  // Escape leaves focus, unless it is clearing a path or the search field first.
  useEffect(() => {
    if (!focusNodeId || pathResult) return;
    function onKeyDown(e: KeyboardEvent) {
      const tag = (e.target as HTMLElement | null)?.tagName;
      if (e.key === 'Escape' && tag !== 'INPUT' && tag !== 'TEXTAREA') exitFocus();
    }
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [focusNodeId, pathResult, exitFocus]);

  // One selected sheet lights itself and the sheets it links with; the rest fade back.
  const selectionNeighborIds = useMemo(() => {
    if (selectedNodes.length !== 1 || focus) return null;
    const id = selectedNodes[0].id;
    const lit = new Set([id]);
    for (const e of edges) {
      if (e.source === id) lit.add(e.target);
      else if (e.target === id) lit.add(e.source);
    }
    return lit;
  }, [selectedNodes, focus, edges]);

  // Hovering a sheet, with nothing else picked out, lights its own links and fades the rest.
  const [hoveredNodeId, setHoveredNodeId] = useState<string | null>(null);
  const onNodeMouseEnter = useCallback((_: unknown, node: Node) => setHoveredNodeId(node.id), []);
  const onNodeMouseLeave = useCallback(() => setHoveredNodeId(null), []);

  const emphasis = useMemo(
    () => emphasisFor(pathResult, searchMatchIds, cycleHighlightIds, focusNeighborIds, selectionNeighborIds, cycleEdgeIds),
    [pathResult, searchMatchIds, cycleHighlightIds, focusNeighborIds, selectionNeighborIds, cycleEdgeIds],
  );
  const softEmphasis = emphasis !== null && (emphasis.nodeIds === focusNeighborIds || emphasis.nodeIds === selectionNeighborIds);

  // Apply edge filter + styles
  const styledEdges = useMemo(() => {
    const hasSelection = selectedNodeIds.size > 0 || selectedEdge !== null;
    const peekId = !hasSelection && !emphasis && hoveredNodeId ? hoveredNodeId : null;
    // A busy graph draws its links thin and light at rest, so the sheets stay readable;
    // a link lights up, at its full weight, once its sheet is hovered or picked.
    const busy = edges.length > BUSY_LINKS;
    return edges.filter((edge) => {
      // Focus hides links to parked sheets, unless a path, cycle or search being shown needs them.
      if (focus && (focus.parked.has(edge.source) || focus.parked.has(edge.target))) {
        const onPath = pathResult?.pathEdgeIds.has(edge.id) ?? false;
        const inCycle = cycleLinks !== null && cycleLinks.has(`${edge.source}|${edge.target}`);
        const searched = searchMatchIds !== null && searchMatchIds.has(edge.source) && searchMatchIds.has(edge.target);
        if (!onPath && !inCycle && !searched) return false;
      }
      const kind = (edge.data as EdgeData | undefined)?.edgeKind ?? 'internal';
      return edgeKindFilter[kind];
    }).map((edge) => {
      const adjacent = selectedNodeIds.has(edge.source) || selectedNodeIds.has(edge.target);
      const isSelectedEdge = selectedEdge?.id === edge.id;
      const peeked = peekId !== null && (edge.source === peekId || edge.target === peekId);
      const highlight = adjacent || isSelectedEdge || peeked;

      const edgeData = edge.data as EdgeData | undefined;
      const refCount = edgeData?.refCount ?? 1;
      const kind = edgeData?.edgeKind ?? 'internal';
      const dimmed = emphasis !== null && !isEdgeEmphasized(emphasis, edge);
      const inCycle = cycleLinks !== null && cycleLinks.has(`${edge.source}|${edge.target}`);
      const inPath = pathResult !== null && pathResult.pathEdgeIds.has(edge.id);
      // Links a path, cycle, search or focus picks out keep their full weight too.
      const emphasized = emphasis !== null && !dimmed;
      const fullWidth = edgeStrokeWidth(refCount);
      const resting = busy && !highlight && !emphasized && !inCycle && !inPath;
      const baseWidth = resting ? Math.min(fullWidth, BUSY_REST_WIDTH) : fullWidth;
      const strokeColor = highlight ? edgeAccentColor(kind) : 'var(--tg-link)';
      const glowColor = edgeAccentColor(kind);
      const arrowSize = Math.max(6, Math.min(6 + (baseWidth - 1.2) * 0.3, 8));

      const dimmedBySelection = (hasSelection || peekId !== null) && !highlight;
      return {
        ...edge,
        type: 'weighted',
        style: {
          stroke: inPath ? edgeAccentColor(kind) : inCycle ? C.amber : strokeColor,
          strokeWidth: inPath ? baseWidth + 1.5 : inCycle ? baseWidth + 1.5 : highlight ? baseWidth + 1 : baseWidth,
          opacity: dimmed ? (softEmphasis ? 0.2 : 0.06) : dimmedBySelection ? (busy ? 0.12 : 0.2) : resting ? BUSY_REST_OPACITY : 1,
          filter: inPath ? `drop-shadow(0 0 ${baseWidth + 3}px ${alpha(glowColor, 53)})` : inCycle ? `drop-shadow(0 0 ${baseWidth + 3}px ${C.amberGlow})` : 'none',
          transition: 'stroke 0.2s, stroke-width 0.2s, opacity 0.2s, filter 0.2s',
        },
        // A selected sheet's links stay solid; only a path or a cycle being traced moves.
        animated: inCycle || inPath,
        data: { ...edgeData, highlighted: highlight || inCycle || inPath } as EdgeData,
        markerEnd: {
          type: MarkerType.ArrowClosed,
          color: inCycle ? C.amber : strokeColor,
          width: arrowSize,
          height: arrowSize,
        },
      };
    });
  }, [edges, selectedNodeIds, selectedEdge, edgeKindFilter, emphasis, softEmphasis, cycleLinks, pathResult, focus, searchMatchIds, hoveredNodeId]);

  // Dim nodes outside the active emphasis
  const styledNodes = useMemo((): Node<NodeData>[] => {
    if (!emphasis) return nodes;
    return nodes.map((node) => {
      const existingTransition = (node.style as Record<string, unknown> | undefined)?.transition as string | undefined;
      return {
        ...node,
        style: {
          ...node.style,
          opacity: emphasis.nodeIds.has(node.id) ? 1 : emphasis.nodeIds === focusNeighborIds ? 0.45 : emphasis.nodeIds === selectionNeighborIds ? 0.4 : 0.08,
          transition: existingTransition ? `${existingTransition}, opacity 0.2s` : 'opacity 0.2s',
        },
      };
    });
  }, [nodes, emphasis, focusNeighborIds, selectionNeighborIds]);

  // Skip the no-op selection events React Flow fires during hover passes —
  // saves a styledEdges/styledNodes recompute on every hovered edge.
  const onSelectionChange = useCallback(
    ({ nodes: sNodes, edges: sEdges }: OnSelectionChangeParams) => {
      const typedNodes = sNodes as Node<NodeData>[];
      const typedEdges = sEdges as Edge<EdgeData>[];
      setSelectedNodes((prev) => {
        if (prev.length !== typedNodes.length) return typedNodes;
        for (let i = 0; i < prev.length; i++) {
          if (prev[i].id !== typedNodes[i].id) return typedNodes;
        }
        return prev;
      });
      const nextEdge = typedNodes.length === 0 && typedEdges.length > 0 ? typedEdges[0] : null;
      setSelectedEdge((prev) => (prev?.id === nextEdge?.id ? prev : nextEdge));
    },
    [],
  );

  const onPaneClick = useCallback(() => {
    clearSelection();
    setSelectedCycleIndex(null);
    setPathResult(null);
  }, [clearSelection]);


  // A selected sheet slides into view, with its opened card, when the pane or the header would cover it.
  useEffect(() => {
    if (selectedNodes.length !== 1) return;
    const node = getInternalNode(selectedNodes[0].id);
    const box = canvasRef.current?.getBoundingClientRect();
    if (!node || !box) return;
    const vp = getViewport();
    const x0 = node.internals.positionAbsolute.x * vp.zoom + vp.x;
    const y0 = node.internals.positionAbsolute.y * vp.zoom + vp.y;
    const x1 = x0 + Math.max(node.measured.width ?? 0, CARD_W) * vp.zoom;
    const y1 = y0 + Math.max(node.measured.height ?? 0, CARD_H) * vp.zoom;
    const left = canvasLeft + 8, right = box.width - PANE_WIDTH - 24;
    const top = HEADER_BOTTOM + 8, bottom = box.height - 56;
    const dx = x1 > right ? right - x1 : x0 < left ? left - x0 : 0;
    const dy = y1 > bottom ? bottom - y1 : y0 < top ? top - y0 : 0;
    if (dx !== 0 || dy !== 0) setViewport({ x: vp.x + dx, y: vp.y + dy, zoom: vp.zoom }, { duration: 300 });
  }, [selectedNodes, getInternalNode, getViewport, setViewport, canvasLeft]);

  const kindCounts = useMemo(() => {
    const counts: Partial<Record<EdgeData['edgeKind'], number>> = {};
    for (const edge of edges) {
      const kind = (edge.data as EdgeData | undefined)?.edgeKind ?? 'internal';
      counts[kind] = (counts[kind] ?? 0) + 1;
    }
    return counts;
  }, [edges]);

  const sheetCard = useMemo<SheetCardContextValue>(() => ({
    cardNodeId: selectedNodes.length === 1 ? selectedNodes[0].id : null,
    focusNodeId,
    onFocus: focusOn,
    onClose: clearSelection,
  }), [selectedNodes, focusNodeId, clearSelection, focusOn]);

  // Islands whose sheets are all dimmed fade with them.
  const dimmedIslands = useMemo(() => {
    if (!emphasis) return null;
    const lit = new Set(nodes.filter((n) => emphasis.nodeIds.has(n.id)).map((n) => n.data.workbookName));
    return new Set(nodes.map((n) => n.data.workbookName).filter((name) => !lit.has(name)));
  }, [nodes, emphasis]);

  if (workbooks.length === 0) return <EmptyState />;

  const visibleBooks = workbooks.filter((wb) => !hiddenFiles?.has(wb.name));
  const shownWorkbooks = visibleBooks.length;
  const sheetCount = visibleBooks.reduce((sum, wb) => sum + wb.sheets.length, 0);
  const subtitle = `${shownWorkbooks} workbook${shownWorkbooks === 1 ? '' : 's'}, ${sheetCount} sheet${sheetCount === 1 ? '' : 's'}, ${styledEdges.length} of ${edges.length} links shown`;
  const headerLeft = sidebarOpen ? SIDEBAR_EDGE : SIDEBAR_BUTTON_EDGE;
  const slide = 'left 0.35s cubic-bezier(0.2,0.8,0.2,1)';
  const hasSelection = selectedNodes.length > 0 || selectedEdge !== null;

  const nodeToggle = (on: boolean, color: string, label: string, onClick: () => void) => (
    <button
      type="button"
      aria-pressed={on}
      onClick={onClick}
      style={{ ...toolbarButtonBaseStyle, ...(on ? pressedStyle : { background: 'transparent', color: C.textMuted }) }}
    >
      <span aria-hidden="true" style={{ width: 7, height: 7, borderRadius: 2, background: color, opacity: on ? 1 : 0.3 }} />
      {label}
    </button>
  );

  return (
    <SheetCardContext.Provider value={sheetCard}>
    <div ref={canvasRef} style={{ flex: 1, position: 'relative', width: '100%', height: '100%', minWidth: 0, minHeight: 0 }}>
      <ReactFlow
        // Under the matrix the canvas is out of reach: no tabbing into hidden nodes.
        inert={viewMode === 'matrix'}
        aria-hidden={viewMode === 'matrix' || undefined}
        nodes={styledNodes}
        edges={styledEdges}
        nodeTypes={nodeTypes}
        edgeTypes={edgeTypes}
        onNodesChange={onNodesChange}
        onEdgesChange={onEdgesChange}
        nodesConnectable={false}
        onSelectionChange={onSelectionChange}
        onPaneClick={onPaneClick}
        onNodeMouseEnter={onNodeMouseEnter}
        onNodeMouseLeave={onNodeMouseLeave}
        multiSelectionKeyCode="Shift"
        fitView
        fitViewOptions={{ padding: viewPadding, maxZoom: FIT_MAX_ZOOM }}
        minZoom={0.15}
        maxZoom={2.5}
        style={{ width: '100%', height: '100%', background: C.bg }}
        defaultEdgeOptions={defaultEdgeOptions}
      >
        <Background variant={BackgroundVariant.Dots} color={'var(--tg-canvas-pattern)'} gap={22} size={1} />
        {islandsShown && <IslandLayer nodes={nodes} edges={edges} dimmed={dimmedIslands} />}
        {focus && <FocusLabels labels={focus.labels} />}
        <Controls
          position="bottom-right"
          showInteractive={false}
          fitViewOptions={{ padding: viewPadding, maxZoom: FIT_MAX_ZOOM }}
          style={{ right: paneOpen ? PANE_WIDTH + 12 : 4, bottom: 4, transition: 'right 0.3s' }}
        />
      </ReactFlow>
      {viewMode === 'matrix' && (
        <div style={{ position: 'absolute', inset: 0, zIndex: 5, background: C.bg }}>
          <MatrixView
            nodes={base.nodes}
            edges={styledEdges}
            selectedEdgeId={selectedEdge?.id ?? null}
            onSelectEdge={selectEdgeById}
            emphasis={emphasis}
            style={{
              position: 'absolute', top: Math.max(HEADER_BOTTOM, filterRowBottom + 8), bottom: 16, left: canvasLeft,
              right: paneOpen ? PANE_WIDTH + 32 : 16, transition: slide,
            }}
          />
        </div>
      )}


      {/* Header: title, tools, statistics, search */}
      <header style={{ position: 'absolute', left: headerLeft, right: 8, top: 8, height: 48, display: 'flex', alignItems: 'center', gap: 8, zIndex: 40, pointerEvents: 'none', transition: slide }}>
        <div style={{ paddingLeft: 6, minWidth: 0, overflow: 'hidden', pointerEvents: 'auto' }}>
          <div style={{ fontSize: 15, fontWeight: 700, letterSpacing: '-0.015em', color: C.textPrimary }}>Tangle</div>
          <div data-testid="graph-subtitle" style={{ fontSize: 11, color: C.textSecondary, whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>{subtitle}</div>
        </div>
        {/* Graph | Overview, in the header's flow so it never covers the toolbar on a narrow window */}
        <div style={{ flex: 1 }} />
        <div style={{ pointerEvents: 'auto', flexShrink: 0 }}>
          <ViewTabs viewMode={viewMode} onViewModeChange={changeView} />
        </div>
        <div style={{ flex: 1 }} />
        <Toolbar
          viewMode={viewMode}
          layoutDirection={layoutDirection}
          onDirectionChange={setLayoutDirection}
          fitEnabled={fitEnabled}
          onFitToggle={toggleFit}
          layoutAlgorithm={layoutAlgorithm}
          onApplyLayoutAlgorithm={handleApplyLayoutAlgorithm}
          onResetLayout={handleResetLayout}
          onRandomizeLayout={handleRandomizeLayout}
          onExportPng={handleExportPng}
          loops={loopEntries}
          circularUnchecked={circularUnchecked.length}
          onSelectCycle={handleSelectCycle}
          selectedCycleIndex={selectedCycleIndex}
        />
        <button
          type="button"
          data-testid="stats-toggle"
          onClick={() => {
            if (hasSelection) { clearSelection(); setStatsOpen(true); } else setStatsOpen((o) => !o);
          }}
          aria-pressed={statsOpen && !hasSelection}
          aria-label="Statistics"
          title={statsOpen && !hasSelection ? 'Hide statistics' : 'Show statistics'}
          style={{
            ...glassStyle, width: 42, height: 36, border: 0, borderRadius: 18, padding: 0, cursor: 'pointer', pointerEvents: 'auto',
            display: 'flex', alignItems: 'center', justifyContent: 'center',
            color: statsOpen && !hasSelection ? C.accent : C.textPrimary,
          }}
        >
          <svg width="17" height="17" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={1.7} strokeLinecap="round" strokeLinejoin="round" aria-hidden="true"><path d="M4 5h16v14H4zM15 5v14" /></svg>
        </button>
        <label
          data-testid="search-bar"
          style={{ ...glassStyle, display: 'flex', alignItems: 'center', gap: 6, width: 210, minWidth: 36, flexShrink: 1, height: 36, padding: '0 12px', boxSizing: 'border-box', borderRadius: 18, color: C.textSecondary, pointerEvents: 'auto' }}
        >
          <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={2} strokeLinecap="round" aria-hidden="true"><circle cx="11" cy="11" r="6.5" /><path d="M20 20l-4-4" /></svg>
          <input
            ref={searchInputRef}
            type="search"
            value={searchQuery}
            onChange={handleSearchChange}
            onKeyDown={handleSearchKeyDown}
            placeholder="Search sheets"
            aria-label="Search sheets"
            style={{ flex: 1, minWidth: 0, border: 0, outline: 0, background: 'transparent', fontSize: 13, color: C.textPrimary, caretColor: C.accent }}
          />
          {searchMatchIds !== null && (
            <span style={{ fontSize: 11, fontWeight: 600, color: searchMatchIds.size > 0 ? C.accent : C.textMuted, whiteSpace: 'nowrap' }}>
              {searchMatchIds.size}
            </span>
          )}
        </label>
      </header>


      {/* Link kinds, and the named range and table toggles */}
      {/* Stops short of the right-hand pane and wraps, so the pane never covers a filter. */}
      <div ref={filterRowRef} style={{ position: 'absolute', left: canvasLeft, right: paneOpen ? PANE_WIDTH + 16 : 8, top: 66, display: 'flex', flexWrap: 'wrap', alignItems: 'flex-start', gap: 8, zIndex: 30, pointerEvents: 'none', transition: slide }}>
        <EdgeKindFilterBar filter={edgeKindFilter} onFilterChange={setEdgeKindFilter} showNamedRanges={showNamedRanges} showTables={showTables} counts={kindCounts} />
        {(hasNamedRanges || hasTables) && (
          <div role="group" aria-label="Show as nodes" style={toolbarRowStyle}>
            {hasNamedRanges && nodeToggle(showNamedRanges, C.emerald, 'Named ranges', () => setShowNamedRanges((v) => !v))}
            {hasTables && nodeToggle(showTables, C.violet, 'Tables', () => setShowTables((v) => !v))}
          </div>
        )}
        {/* Focus controls flow with the filters, so neither covers the other on a narrow window */}
        {focusNodeId && (
          <div data-testid="focus-panel" role="toolbar" aria-label="Focus" style={{
            ...glassStyle,
            display: 'flex', flexWrap: 'wrap', alignItems: 'center', gap: 2,
            padding: '3px 3px 3px 6px', borderRadius: 17, fontSize: 12, pointerEvents: 'auto',
          }}>
            <button
              type="button"
              data-testid="focus-back"
              onClick={focusBack}
              aria-label={focusTrail.length > 0 ? 'Back to the previous sheet' : 'Back to the whole graph'}
              style={{ ...toolbarButtonBaseStyle, background: 'transparent', color: C.textSecondary }}
            >
              ‹ Back
            </button>
            <span style={{ color: C.textSecondary, margin: '0 8px 0 4px', minWidth: 0, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }}>
              Focused on <strong style={{ color: C.textPrimary }}>{(() => { const n = base.nodes.find((x) => x.id === focusNodeId); return n ? displayName(n.data) : focusNodeId; })()}</strong>
            </span>
            {([[1, 'Neighbours'], [2, 'Two steps'], ['all', 'Everything']] as const).map(([d, label]) => (
              <button
                type="button"
                key={label}
                aria-pressed={focusDepth === d}
                onClick={() => setFocusDepth(d)}
                style={{ ...toolbarButtonBaseStyle, ...(focusDepth === d ? pressedStyle : { background: 'transparent', color: C.textSecondary }) }}
              >
                {label}
              </button>
            ))}
            <button
              type="button"
              onClick={exitFocus}
              style={{ ...toolbarButtonBaseStyle, marginLeft: 4, background: C.surfaceHi, color: C.textPrimary, fontWeight: 600 }}
            >
              Exit focus
            </button>
          </div>
        )}
      </div>

      {viewMode === 'graph' && (focus && focusNodeId ? (
        <FocusChain
          steps={focusChain}
          currentId={focusNodeId}
          focusName={focusChain.find((s) => s.id === focusNodeId)?.label ?? focusNodeId}
          left={canvasLeft}
          right={paneOpen ? PANE_WIDTH + 72 : 64}
          onJump={focusOn}
        />
      ) : <Legend counts={kindCounts} left={canvasLeft} />)}


      {/* Right pane */}
      {paneOpen && (
        <aside
          aria-label={hasSelection ? 'Selection details' : 'Statistics'}
          style={{
            ...glassStyle,
            position: 'absolute', right: 8, top: 64, bottom: 8, width: PANE_WIDTH, zIndex: 30,
            boxSizing: 'border-box', borderRadius: 20, overflowY: 'auto',
          }}
        >
          {hasSelection ? (
            <DetailPanel
              selectedNodes={selectedNodes}
              selectedEdge={selectedEdge}
              onClose={clearSelection}
              onToggleHidden={onToggleHidden}
              hiddenFiles={hiddenFiles}
              allEdges={edges}
              allNodes={nodes}
              onNavigateToNode={handleNavigateToNode}
              pathActive={pathResult !== null}
              onShowPaths={handleShowPaths}
              onClearPaths={handleClearPaths}
            />
          ) : (
            <StatsPanel
              workbooks={workbooks}
              nodes={nodes}
              edges={edges}
              cycleCount={circularCount}
              circularUnchecked={circularUnchecked}
              sheetLoopCount={sheetLoops.length}
              hiddenCount={workbooks.filter((wb) => hiddenFiles?.has(wb.name)).length}
              onClose={() => setStatsOpen(false)}
              onNavigateToNode={handleNavigateToNode}
              showLinkFacts={viewMode === 'matrix'}
            />
          )}
        </aside>
      )}
    </div>
    </SheetCardContext.Provider>
  );
}

export function GraphView(props: GraphViewProps) {
  return (
    <ReactFlowProvider>
      <GraphViewInner {...props} />
    </ReactFlowProvider>
  );
}
