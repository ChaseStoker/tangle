import { useCallback, useEffect, useMemo, useRef, useState, type CSSProperties, type ChangeEvent, type KeyboardEvent as ReactKeyboardEvent } from 'react';
import {
  ReactFlow,
  ReactFlowProvider,
  Background,
  BackgroundVariant,
  Controls,
  MiniMap,
  useNodesState,
  useEdgesState,
  useReactFlow,
  MarkerType,
  type Node,
  type Edge,
  type OnSelectionChangeParams,
  getNodesBounds,
  getViewportForBounds,
} from '@xyflow/react';
import '@xyflow/react/dist/style.css';
import { toPng } from 'html-to-image';

import type { WorkbookFile } from '../../types';
import { applyLayoutAlgorithm, buildGraph, type NodeData, type EdgeData, type LayoutMode, type LayoutDirection, type LayoutAlgorithm } from '../../lib/graph';
import { buildDependencyGraph, detectCycles } from '../../lib/resolver';
import { findAllPaths, type PathResult } from '../../lib/pathfinder';
import { C, alpha } from './constants';
import { useTheme } from '../../themes/useTheme';
import { edgeStrokeWidth, edgeAccentColor, edgeRestColor } from './edge-helpers';
import { WeightedEdge } from './WeightedEdge';
import { SheetNode } from './SheetNode';
import { ClusterNode } from './ClusterNode';
import { DetailPanel } from './DetailPanel';
import { Toolbar, type ViewMode } from './Toolbar';
import { EdgeKindFilterBar, type EdgeKindFilterState } from './EdgeKindFilterBar';
import { Legend } from './Legend';
import { StatsPanel } from './StatsPanel';
import { EmptyState } from './EmptyState';
import { toolbarButtonBaseStyle, toolbarRowStyle, toolbarStackStyle } from './toolbarStyles';

// ── URL state helpers ─────────────────────────────────────────────────────────

function readUrlParams(): { viewMode: ViewMode; dir: LayoutDirection; fit: boolean } {
  const p = new URLSearchParams(window.location.search);
  const viewMode = (p.get('view') === 'overview' ? 'overview' : 'graph') as ViewMode;
  const dir = (p.get('dir') === 'TB' ? 'TB' : 'LR') as LayoutDirection;
  const fit = p.get('fit') !== 'false';
  return { viewMode, dir, fit };
}

function writeUrlParams(viewMode: ViewMode, dir: LayoutDirection, fit: boolean) {
  const p = new URLSearchParams(window.location.search);
  p.set('view', viewMode);
  p.set('dir', dir);
  p.delete('group');
  p.set('fit', String(fit));
  const newUrl = `${window.location.pathname}?${p.toString()}${window.location.hash}`;
  window.history.replaceState(null, '', newUrl);
}

// ── Node & edge type registries ──────────────────────────────────────────────

const nodeTypes = { sheet: SheetNode, cluster: ClusterNode };
const edgeTypes = { weighted: WeightedEdge };

// React Flow background variant per non-stars theme pattern.
const RF_BG_VARIANT: Record<'dots' | 'lines' | 'cross', BackgroundVariant> = {
  dots:  BackgroundVariant.Dots,
  lines: BackgroundVariant.Lines,
  cross: BackgroundVariant.Cross,
};

// ── Cinematic starfield (static SVG overlay behind the canvas) ───────────────

function StarfieldBackground() {
  const stars = useMemo(() => {
    const out: { x: number; y: number; r: number; o: number }[] = [];
    // Seeded LCG (not Math.random) so the starfield is identical across users,
    // sessions, snapshots, and PNG exports. Reproducibility, not just stability.
    let seed = 42;
    const rand = () => {
      seed = (seed * 9301 + 49297) % 233280;
      return seed / 233280;
    };
    for (let i = 0; i < 140; i++) {
      out.push({
        x: rand() * 100,
        y: rand() * 100,
        r: rand() * 1.2 + 0.2,
        o: rand() * 0.6 + 0.2,
      });
    }
    return out;
  }, []);
  return (
    <svg
      width="100%"
      height="100%"
      style={{ position: 'absolute', inset: 0, pointerEvents: 'none', zIndex: 0 }}
      preserveAspectRatio="none"
      viewBox="0 0 100 100"
    >
      {stars.map((s, i) => (
        <circle key={i} cx={s.x} cy={s.y} r={s.r * 0.15} fill="#fff" opacity={s.o} />
      ))}
    </svg>
  );
}

// ── Dense theme chrome — ruler gutter + bottom hotkey strip ──────────────────

function RulerGutter() {
  // Tick density: major every 100px, minor every 20px. Decorative, not tied to
  // canvas coordinates — they signal "precision tool" without the cost of
  // tracking viewport transforms.
  const ticks = Array.from({ length: 60 }, (_, i) => i);
  return (
    <>
      <div className="tg-ruler tg-ruler-top" aria-hidden="true">
        {ticks.map((i) => (
          <div key={i} className={i % 5 === 0 ? 'tg-tick tg-tick-major' : 'tg-tick'}>
            {i % 5 === 0 ? <span className="tg-tick-label">{i * 100}</span> : null}
          </div>
        ))}
      </div>
      <div className="tg-ruler tg-ruler-left" aria-hidden="true">
        {ticks.map((i) => (
          <div key={i} className={i % 5 === 0 ? 'tg-tick tg-tick-major' : 'tg-tick'}>
            {i % 5 === 0 ? <span className="tg-tick-label">{i * 100}</span> : null}
          </div>
        ))}
      </div>
    </>
  );
}

function HotkeyStrip() {
  // Keys + actions match the keyboard handler in GraphViewInner below. Keep in
  // sync with the switch on `e.key` so the strip never lies.
  const items: { key: string; label: string }[] = [
    { key: 'G', label: 'view' },
    { key: 'L', label: 'layout' },
    { key: 'F', label: 'fit' },
    { key: 'Ctrl+F', label: 'search' },
    { key: 'Shift+click', label: 'multi-select' },
    { key: 'Ctrl+\\', label: 'theme' },
    { key: 'Esc', label: 'clear' },
  ];
  return (
    <div className="tg-hotkey-strip" aria-hidden="true">
      {items.map(({ key, label }) => (
        <span key={key} className="tg-hotkey-item">
          <kbd className="tg-hotkey-key">{key}</kbd>
          <span className="tg-hotkey-label">{label}</span>
        </span>
      ))}
    </div>
  );
}

// ── Main Component ────────────────────────────────────────────────────────────

interface GraphViewProps {
  workbooks: WorkbookFile[];
  highlightedFile?: string | null;
  onHighlightClear?: () => void;
  hiddenFiles?: Set<string>;
  onToggleHidden?: (workbookName: string) => void;
}

function GraphViewInner({ workbooks, highlightedFile, onHighlightClear, hiddenFiles, onToggleHidden }: GraphViewProps) {
  const { theme } = useTheme();
  const [nodes, setNodes, onNodesChange] = useNodesState<Node<NodeData>>([]);
  const [edges, setEdges, onEdgesChange] = useEdgesState<Edge<EdgeData>>([]);
  const [selectedNodes, setSelectedNodes] = useState<Node<NodeData>[]>([]);
  const [selectedEdge, setSelectedEdge] = useState<Edge<EdgeData> | null>(null);
  // Derived — kept as a Set so styledEdges/styledNodes can do O(1) hit-tests.
  const selectedNodeIds = useMemo(() => new Set(selectedNodes.map((n) => n.id)), [selectedNodes]);

  // ── Persistent control state (synced to URL) ────────────────────────────────
  const initialParams = useMemo(() => readUrlParams(), []);
  const [viewMode, setViewModeRaw] = useState<ViewMode>(initialParams.viewMode);
  const [layoutDirection, setLayoutDirectionRaw] = useState<LayoutDirection>(initialParams.dir);
  const [fitEnabled, setFitEnabledRaw] = useState<boolean>(initialParams.fit);
  const [layoutAlgorithm, setLayoutAlgorithm] = useState<LayoutAlgorithm>('structured');

  // URL is synced via the useEffect below — these wrappers exist only because
  // the keyboard handler bypasses them and uses setViewModeRaw / etc directly.
  const setViewMode = useCallback((m: ViewMode) => setViewModeRaw(m), []);
  const setLayoutDirection = useCallback((d: LayoutDirection) => setLayoutDirectionRaw(d), []);
  const toggleFit = useCallback(() => setFitEnabledRaw((f) => !f), []);

  // ── Derived layout mode for buildGraph ─────────────────────────────────────
  const layoutMode: LayoutMode = viewMode === 'overview' ? 'overview' : 'graph';

  const [edgeKindFilter, setEdgeKindFilter] = useState<EdgeKindFilterState>({
    internal: true, 'cross-file': true, external: true, 'named-range': true, table: true,
  });
  const [showNamedRanges, setShowNamedRanges] = useState(false);
  const [showTables, setShowTables] = useState(false);
  const [focusNodeId, setFocusNodeId] = useState<string | null>(null);
  const [focusDepth, setFocusDepth] = useState(1);
  const [focusDirection, setFocusDirection] = useState<'both' | 'upstream' | 'downstream'>('both');
  const [searchOpen, setSearchOpen] = useState(false);
  const [searchQuery, setSearchQuery] = useState('');
  const searchInputRef = useRef<HTMLInputElement>(null);
  const [selectedCycleIndex, setSelectedCycleIndex] = useState<number | null>(null);
  const [pathResult, setPathResult] = useState<PathResult | null>(null);
  const [statsOpen, setStatsOpen] = useState(false);
  const { fitView } = useReactFlow();
  const highlightTimerRef = useRef<ReturnType<typeof setTimeout>>(undefined);
  const reorganizeTimerRef = useRef<ReturnType<typeof setTimeout>>(undefined);
  const layoutSeedRef = useRef(1);

  // Check if any loaded workbook has named ranges / Excel tables (for showing toggles)
  const hasNamedRanges = useMemo(() => workbooks.some((wb) => wb.namedRanges.length > 0), [workbooks]);
  const hasTables = useMemo(() => workbooks.some((wb) => wb.tables.length > 0), [workbooks]);

  // ── Cycle detection ─────────────────────────────────────────────────────────
  const cycles = useMemo(() => {
    if (workbooks.length === 0) return [];
    const depGraph = buildDependencyGraph(workbooks);
    return detectCycles(depGraph);
  }, [workbooks]);

  // Reset selected cycle when workbooks change — intentional synchronization
  useEffect(() => {
    // eslint-disable-next-line react-hooks/set-state-in-effect
    setSelectedCycleIndex(null);
  }, [workbooks]);

  // Compute the set of node IDs in the currently selected cycle for highlighting
  const cycleHighlightIds = useMemo<Set<string> | null>(() => {
    if (selectedCycleIndex === null || !cycles[selectedCycleIndex]) return null;
    const cycle = cycles[selectedCycleIndex];
    // Cycle node IDs are "Workbook::Sheet" from resolver — need to match graph node IDs
    // Graph node IDs use the same "Workbook::Sheet" format
    return new Set(cycle);
  }, [selectedCycleIndex, cycles]);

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
            padding: 0.4,
            duration: 400,
          });
        });
      }
    }
  }, [cycles, nodes, fitView]);

  const computeLayoutNodes = useCallback((
    baseNodes: Node<NodeData>[],
    baseEdges: Edge<EdgeData>[],
    algorithm: LayoutAlgorithm,
    seed: number,
  ) => applyLayoutAlgorithm(baseNodes, baseEdges, algorithm, layoutMode, layoutDirection, seed), [layoutDirection, layoutMode]);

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

  // ── Path finding handlers ────────────────────────────────────────────────────
  const handleShowPaths = useCallback(() => {
    if (selectedNodes.length !== 2) return;
    const result = findAllPaths(selectedNodes[0].id, selectedNodes[1].id, edges, 5);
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

    // Pan to the node
    requestAnimationFrame(() => {
      fitView({ nodes: [{ id: nodeId }], padding: 0.5, duration: 400 });
    });
  }, [nodes, setNodes, setEdges, fitView]);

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
    if (fitEnabled) fitView({ padding: 0.25, duration: 300 });
  }, [fitEnabled, fitView]);

  useEffect(() => {
    const { nodes: n, edges: e } = buildGraph(
      workbooks, layoutMode, hiddenFiles, showNamedRanges, showTables, layoutDirection,
    );
    setNodes(computeLayoutNodes(n, e, layoutAlgorithm, layoutSeedRef.current));
    setEdges(e);
    if (fitEnabledRef.current) fitView({ padding: 0.25, duration: 300 });
    // Reset selection & focus when graph data changes — intentional synchronization
    // eslint-disable-next-line react-hooks/set-state-in-effect
    setSelectedNodes([]);
    setSelectedEdge(null);
    setFocusNodeId(null);
    setPathResult(null);
  }, [workbooks, layoutMode, layoutDirection, hiddenFiles, showNamedRanges, showTables, setNodes, setEdges, computeLayoutNodes, layoutAlgorithm, fitView]);

  useEffect(() => {
    writeUrlParams(viewMode, layoutDirection, fitEnabled);
  }, [viewMode, layoutDirection, fitEnabled]);

  // Highlight file: select its nodes and fit view to them
  useEffect(() => {
    if (!highlightedFile) return;
    const matchIds = nodes
      .filter((n) => n.data.workbookName === highlightedFile)
      .map((n) => n.id);
    if (matchIds.length === 0) return;

    // Sync selection to highlighted file — also flip RF's per-node selected
    // flag so the canvas halo matches what styledEdges sees.
    // eslint-disable-next-line react-hooks/set-state-in-effect
    setSelectedNodes(nodes.filter((n) => matchIds.includes(n.id)));
    setSelectedEdge(null);
    setNodes((current) => current.map((n) => ({ ...n, selected: matchIds.includes(n.id) })));

    // fitView after a frame so React Flow has updated
    requestAnimationFrame(() => {
      fitView({ nodes: matchIds.map((id) => ({ id })), padding: 0.4, duration: 400 });
    });

    // Auto-clear highlight after 3 seconds
    clearTimeout(highlightTimerRef.current);
    highlightTimerRef.current = setTimeout(() => {
      onHighlightClear?.();
    }, 3000);

    return () => clearTimeout(highlightTimerRef.current);
  }, [highlightedFile, nodes, fitView, onHighlightClear, setNodes]);

  // ── Keyboard shortcuts ────────────────────────────────────────────────────
  useEffect(() => {
    function onKeyDown(e: KeyboardEvent) {
      // Skip when focus is in an input/textarea/select
      const tag = (e.target as HTMLElement).tagName;
      if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return;

      const nextView: ViewMode = viewMode === 'graph' ? 'overview' : 'graph';
      const nextDir: LayoutDirection = layoutDirection === 'LR' ? 'TB' : 'LR';

      // Ctrl+F or / opens search
      if ((e.key === 'f' && (e.ctrlKey || e.metaKey)) || e.key === '/') {
        e.preventDefault();
        setSearchOpen(true);
        requestAnimationFrame(() => searchInputRef.current?.focus());
        return;
      }

      switch (e.key) {
        case 'g': case 'G':
          setViewModeRaw(nextView);
          break;
        case 'l': case 'L':
          setLayoutDirectionRaw(nextDir);
          break;
        case 'f': case 'F':
          toggleFit();
          break;
      }
    }
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [viewMode, layoutDirection, fitEnabled, toggleFit]);

  // Search: compute matching node IDs (declared before handlers that reference it)
  const searchMatchIds = useMemo<Set<string> | null>(() => {
    if (!searchOpen || !searchQuery.trim()) return null;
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
  }, [searchOpen, searchQuery, nodes]);

  // ── Search handlers ──────────────────────────────────────────────────────────
  const closeSearch = useCallback(() => {
    setSearchOpen(false);
    setSearchQuery('');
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
      fitView({ nodes: [{ id: firstMatchId }], padding: 0.5, duration: 400 });
    }
  }, [closeSearch, searchMatchIds, fitView]);

  const handleSearchBlur = useCallback(() => {
    if (!searchQuery.trim()) {
      closeSearch();
    }
  }, [searchQuery, closeSearch]);

  const animateLayoutUpdate = useCallback((nextNodes: Node<NodeData>[]) => {
    setNodes((current) => {
      const nextById = new Map(nextNodes.map((node) => [node.id, node]));
      return current.map((node) => {
        const next = nextById.get(node.id) ?? node;
        return {
          ...next,
          style: { ...next.style, transition: 'transform 350ms ease-in-out' },
        };
      });
    });
    clearTimeout(reorganizeTimerRef.current);
    reorganizeTimerRef.current = setTimeout(() => {
      fitView({ padding: 0.25, duration: 350 });
      setNodes((current) =>
        current.map((n) => {
          const s = { ...(n.style ?? {}) } as Record<string, unknown>;
          delete s.transition;
          return { ...n, style: s as CSSProperties };
        }),
      );
    }, 400);
  }, [fitView, setNodes]);

  const handleResetLayout = useCallback(() => {
    layoutSeedRef.current = 1;
    setLayoutAlgorithm('structured');
    const { nodes: resetNodes, edges: resetEdges } = buildGraph(
      workbooks,
      layoutMode,
      hiddenFiles,
      showNamedRanges,
      showTables,
      layoutDirection,
    );
    setEdges(resetEdges);
    animateLayoutUpdate(resetNodes);
  }, [animateLayoutUpdate, hiddenFiles, layoutDirection, layoutMode, setEdges, showNamedRanges, showTables, workbooks]);

  const handleRandomizeLayout = useCallback(() => {
    const nextAlgorithm = layoutAlgorithm === 'structured' ? 'classic' : layoutAlgorithm;
    layoutSeedRef.current = Date.now() + layoutSeedRef.current + 1;
    setLayoutAlgorithm(nextAlgorithm);
    const { nodes: baseNodes, edges: baseEdges } = buildGraph(
      workbooks,
      layoutMode,
      hiddenFiles,
      showNamedRanges,
      showTables,
      layoutDirection,
    );
    setEdges(baseEdges);
    animateLayoutUpdate(computeLayoutNodes(baseNodes, baseEdges, nextAlgorithm, layoutSeedRef.current));
  }, [animateLayoutUpdate, computeLayoutNodes, hiddenFiles, layoutAlgorithm, layoutDirection, layoutMode, setEdges, showNamedRanges, showTables, workbooks]);

  const handleApplyLayoutAlgorithm = useCallback((algorithm: LayoutAlgorithm) => {
    if (algorithm === 'structured') {
      handleResetLayout();
      return;
    }

    layoutSeedRef.current = Date.now() + layoutSeedRef.current + 1;
    setLayoutAlgorithm(algorithm);
    const { nodes: baseNodes, edges: baseEdges } = buildGraph(
      workbooks,
      layoutMode,
      hiddenFiles,
      showNamedRanges,
      showTables,
      layoutDirection,
    );
    setEdges(baseEdges);
    animateLayoutUpdate(computeLayoutNodes(baseNodes, baseEdges, algorithm, layoutSeedRef.current));
  }, [animateLayoutUpdate, computeLayoutNodes, hiddenFiles, layoutDirection, layoutMode, setEdges, showNamedRanges, showTables, workbooks, handleResetLayout]);

  // ── Export graph as PNG ──────────────────────────────────────────────────────
  const handleExportPng = useCallback(() => {
    const viewport = document.querySelector('.react-flow__viewport') as HTMLElement | null;
    if (!viewport || nodes.length === 0) return;

    const nodesBounds = getNodesBounds(nodes);
    const IMAGE_SCALE = 2; // 2x resolution
    const PADDING = 50;
    const imageWidth = nodesBounds.width + PADDING * 2;
    const imageHeight = nodesBounds.height + PADDING * 2;
    const transform = getViewportForBounds(nodesBounds, imageWidth, imageHeight, 0.5, 2, PADDING);

    toPng(viewport, {
      backgroundColor: C.bg,
      width: imageWidth * IMAGE_SCALE,
      height: imageHeight * IMAGE_SCALE,
      style: {
        width: `${imageWidth}px`,
        height: `${imageHeight}px`,
        transform: `translate(${transform.x}px, ${transform.y}px) scale(${transform.zoom})`,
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
  }, [nodes]);

  // Clean up any pending reorganize timer on unmount
  useEffect(() => {
    return () => clearTimeout(reorganizeTimerRef.current);
  }, []);

  // Focus mode: directional BFS to find N-hop neighbors
  const focusNeighborIds = useMemo(() => {
    if (!focusNodeId) return null;
    const neighbors = new Set<string>([focusNodeId]);
    let frontier = [focusNodeId];
    const dir = focusDirection;
    for (let hop = 0; hop < focusDepth; hop++) {
      const next: string[] = [];
      for (const nid of frontier) {
        for (const edge of edges) {
          if ((dir === 'both' || dir === 'downstream') && edge.source === nid && !neighbors.has(edge.target)) {
            neighbors.add(edge.target);
            next.push(edge.target);
          }
          if ((dir === 'both' || dir === 'upstream') && edge.target === nid && !neighbors.has(edge.source)) {
            neighbors.add(edge.source);
            next.push(edge.source);
          }
        }
      }
      frontier = next;
    }
    return neighbors;
  }, [focusNodeId, focusDepth, focusDirection, edges]);

  // Apply edge filter + styles
  const styledEdges = useMemo(() => {
    return edges.filter((edge) => {
      const kind = (edge.data as EdgeData | undefined)?.edgeKind ?? 'internal';
      return edgeKindFilter[kind];
    }).map((edge) => {
      const adjacent = selectedNodeIds.has(edge.source) || selectedNodeIds.has(edge.target);
      const isSelectedEdge = selectedEdge?.id === edge.id;
      const highlight = adjacent || isSelectedEdge;
      const hasSelection = selectedNodeIds.size > 0 || selectedEdge !== null;
      const inFocus = !focusNeighborIds || (focusNeighborIds.has(edge.source) && focusNeighborIds.has(edge.target));

      const edgeData = edge.data as EdgeData | undefined;
      const refCount = edgeData?.refCount ?? 1;
      const kind = edgeData?.edgeKind ?? 'internal';
      const baseWidth = edgeStrokeWidth(refCount);
      const strokeColor = highlight ? edgeAccentColor(kind) : edgeRestColor(kind, refCount);
      const glowColor = edgeAccentColor(kind);
      const arrowSize = Math.max(6, Math.min(6 + (baseWidth - 1.2) * 0.3, 8));

      const dimmedBySelection = hasSelection && !highlight;
      const dimmedByFocus = !inFocus;
      const dimmedBySearch = searchMatchIds !== null && !(searchMatchIds.has(edge.source) && searchMatchIds.has(edge.target));
      const dimmedByCycle = cycleHighlightIds !== null && !(cycleHighlightIds.has(edge.source) && cycleHighlightIds.has(edge.target));
      const inCycle = cycleHighlightIds !== null && cycleHighlightIds.has(edge.source) && cycleHighlightIds.has(edge.target);
      const inPath = pathResult !== null && pathResult.pathEdgeIds.has(edge.id);
      const dimmedByPath = pathResult !== null && !inPath;

      return {
        ...edge,
        type: 'weighted',
        style: {
          stroke: inPath ? edgeAccentColor(kind) : inCycle ? C.amber : strokeColor,
          strokeWidth: inPath ? baseWidth + 1.5 : inCycle ? baseWidth + 1.5 : highlight ? baseWidth + 1 : baseWidth,
          opacity: dimmedByPath ? 0.06 : dimmedBySearch ? 0.06 : dimmedByCycle ? 0.06 : dimmedByFocus ? 0.04 : dimmedBySelection ? 0.12 : 1,
          filter: inPath ? `drop-shadow(0 0 ${baseWidth + 3}px ${alpha(glowColor, 53)})` : inCycle ? `drop-shadow(0 0 ${baseWidth + 3}px ${C.amberGlow})` : highlight ? `drop-shadow(0 0 ${baseWidth + 2}px ${alpha(glowColor, 53)})` : 'none',
          transition: 'stroke 0.2s, stroke-width 0.2s, opacity 0.2s, filter 0.2s',
        },
        animated: highlight || inCycle || inPath,
        markerEnd: {
          type: MarkerType.ArrowClosed,
          color: inCycle ? C.amber : strokeColor,
          width: arrowSize,
          height: arrowSize,
        },
      };
    });
  }, [edges, selectedNodeIds, selectedEdge, edgeKindFilter, focusNeighborIds, searchMatchIds, cycleHighlightIds, pathResult]);

  // Apply focus + search + cycle + path dimming to nodes
  const styledNodes = useMemo((): Node<NodeData>[] => {
    const needsDimming = focusNeighborIds !== null || searchMatchIds !== null || cycleHighlightIds !== null || pathResult !== null;
    if (!needsDimming) return nodes;

    return nodes.map((node) => {
      const existingTransition = (node.style as Record<string, unknown> | undefined)?.transition as string | undefined;
      const composedTransition = existingTransition
        ? `${existingTransition}, opacity 0.2s`
        : 'opacity 0.2s';

      let opacity = 1;
      if (pathResult !== null) {
        opacity = pathResult.pathNodeIds.has(node.id) ? 1 : 0.08;
      } else if (searchMatchIds !== null) {
        opacity = searchMatchIds.has(node.id) ? 1 : 0.08;
      } else if (cycleHighlightIds !== null) {
        opacity = cycleHighlightIds.has(node.id) ? 1 : 0.08;
      } else if (focusNeighborIds !== null) {
        opacity = focusNeighborIds.has(node.id) ? 1 : 0.08;
      }

      return {
        ...node,
        style: {
          ...node.style,
          opacity,
          transition: composedTransition,
        },
      };
    });
  }, [nodes, focusNeighborIds, searchMatchIds, cycleHighlightIds, pathResult]);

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
    setFocusNodeId(null);
    setSelectedCycleIndex(null);
    setPathResult(null);
  }, [clearSelection]);

  // Memoize so React Flow doesn't see a new options ref every render.
  const defaultEdgeOptions = useMemo(() => ({
    type: theme.edge.type,
    style: { stroke: C.border, strokeWidth: 1.5 },
    markerEnd: { type: MarkerType.ArrowClosed, color: C.border },
  }), [theme.edge.type]);

  if (workbooks.length === 0) return <EmptyState />;

  return (
    <div style={{ flex: 1, position: 'relative', width: '100%', height: '100%', minWidth: 0, minHeight: 0 }}>
      <ReactFlow
        nodes={styledNodes}
        edges={styledEdges}
        nodeTypes={nodeTypes}
        edgeTypes={edgeTypes}
        onNodesChange={onNodesChange}
        onEdgesChange={onEdgesChange}
        nodesConnectable={false}
        onSelectionChange={onSelectionChange}
        onPaneClick={onPaneClick}
        multiSelectionKeyCode="Shift"
        fitView
        fitViewOptions={{ padding: 0.25 }}
        minZoom={0.15}
        maxZoom={2.5}
        style={{ width: '100%', height: '100%', background: C.bg }}
        defaultEdgeOptions={defaultEdgeOptions}
      >
        {theme.canvas.pattern === 'stars' ? (
          <StarfieldBackground />
        ) : (
          <Background
            variant={RF_BG_VARIANT[theme.canvas.pattern]}
            color={C.border}
            gap={theme.canvas.gap}
            size={theme.canvas.size}
          />
        )}
        <Controls />
        <MiniMap
          nodeColor={(n) => {
            const d = n.data as NodeData;
            if (d.isTable) return C.violet;
            if (d.isNamedRange) return C.emerald;
            return d.isExternal ? C.amber : C.accent;
          }}
          maskColor={alpha(C.bg, 80)}
          nodeStrokeWidth={0}
        />
      </ReactFlow>

      {theme.chrome.gutter && <RulerGutter />}
      {theme.chrome.statusStrip && <HotkeyStrip />}

      <div style={toolbarStackStyle}>
        <Toolbar
          viewMode={viewMode}
          onViewModeChange={setViewMode}
          layoutDirection={layoutDirection}
          onDirectionChange={setLayoutDirection}
          fitEnabled={fitEnabled}
          onFitToggle={toggleFit}
          layoutAlgorithm={layoutAlgorithm}
          onApplyLayoutAlgorithm={handleApplyLayoutAlgorithm}
          onResetLayout={handleResetLayout}
          onRandomizeLayout={handleRandomizeLayout}
          onExportPng={handleExportPng}
          cycles={cycles}
          onSelectCycle={handleSelectCycle}
          selectedCycleIndex={selectedCycleIndex}
          statsOpen={statsOpen}
          onStatsToggle={() => setStatsOpen((o) => !o)}
        />
        <EdgeKindFilterBar filter={edgeKindFilter} onFilterChange={setEdgeKindFilter} showNamedRanges={showNamedRanges} showTables={showTables} />

        {(hasNamedRanges || hasTables) && viewMode !== 'overview' && (
          <div style={toolbarRowStyle}>
            {hasNamedRanges && (
              <button
                onClick={() => setShowNamedRanges((v) => !v)}
                style={{
                  ...toolbarButtonBaseStyle,
                  background: showNamedRanges ? `${alpha(C.emerald, 13)}` : 'transparent',
                  color: showNamedRanges ? C.emerald : C.textMuted,
                  boxShadow: showNamedRanges ? `0 0 8px ${C.emeraldGlow}` : 'none',
                }}
                onMouseEnter={(e) => { if (!showNamedRanges) (e.currentTarget as HTMLButtonElement).style.color = C.textSecondary; }}
                onMouseLeave={(e) => { if (!showNamedRanges) (e.currentTarget as HTMLButtonElement).style.color = C.textMuted; }}
              >
                <svg width="12" height="12" fill="none" viewBox="0 0 24 24" stroke={showNamedRanges ? C.emerald : C.textMuted} strokeWidth={1.5}>
                  <path strokeLinecap="round" strokeLinejoin="round" d="M9.568 3H5.25A2.25 2.25 0 003 5.25v4.318c0 .597.237 1.17.659 1.591l9.581 9.581c.699.699 1.78.872 2.607.33a18.095 18.095 0 005.223-5.223c.542-.827.369-1.908-.33-2.607L11.16 3.66A2.25 2.25 0 009.568 3z" />
                  <path strokeLinecap="round" strokeLinejoin="round" d="M6 6h.008v.008H6V6z" />
                </svg>
                <span style={{ fontSize: 11, fontWeight: 600, color: showNamedRanges ? C.emerald : C.textMuted }}>
                  Named Ranges
                </span>
              </button>
            )}

            {hasTables && (
              <button
                onClick={() => setShowTables((v) => !v)}
                style={{
                  ...toolbarButtonBaseStyle,
                  background: showTables ? C.violetDim : 'transparent',
                  color: showTables ? C.violet : C.textMuted,
                  boxShadow: showTables ? `0 0 8px ${C.violetGlow}` : 'none',
                }}
                onMouseEnter={(e) => { if (!showTables) (e.currentTarget as HTMLButtonElement).style.color = C.textSecondary; }}
                onMouseLeave={(e) => { if (!showTables) (e.currentTarget as HTMLButtonElement).style.color = C.textMuted; }}
              >
                <svg width="12" height="12" fill="none" viewBox="0 0 24 24" stroke={showTables ? C.violet : C.textMuted} strokeWidth={1.5}>
                  <path strokeLinecap="round" strokeLinejoin="round" d="M3 6h18M3 12h18M3 18h18M9 3v18M15 3v18" />
                </svg>
                <span style={{ fontSize: 11, fontWeight: 600, color: showTables ? C.violet : C.textMuted }}>
                  Tables
                </span>
              </button>
            )}
          </div>
        )}
      </div>

      <Legend showNamedRanges={showNamedRanges} showTables={showTables} />

      {/* Search Bar */}
      {searchOpen && (
        <div data-testid="search-bar" style={{
          position: 'absolute',
          top: 12,
          left: 16,
          zIndex: 15,
          display: 'flex',
          alignItems: 'center',
          gap: 8,
          padding: '5px 10px',
          background: C.bgPanel,
          border: `1px solid ${C.border}`,
          borderRadius: 10,
          boxShadow: '0 4px 20px rgba(0,0,0,0.6)',
          minWidth: 220,
        }}>
          <svg width="14" height="14" fill="none" viewBox="0 0 24 24" stroke={C.textMuted} strokeWidth={1.5} style={{ flexShrink: 0 }}>
            <path strokeLinecap="round" strokeLinejoin="round" d="M21 21l-5.197-5.197m0 0A7.5 7.5 0 105.196 5.196a7.5 7.5 0 0010.607 10.607z" />
          </svg>
          <input
            ref={searchInputRef}
            type="text"
            value={searchQuery}
            onChange={handleSearchChange}
            onKeyDown={handleSearchKeyDown}
            onBlur={handleSearchBlur}
            placeholder="Search nodes..."
            style={{
              background: 'transparent',
              border: 'none',
              outline: 'none',
              color: C.textPrimary,
              fontSize: 12,
              fontWeight: 500,
              width: 160,
              caretColor: C.accent,
            }}
          />
          {searchMatchIds !== null && (
            <span style={{
              fontSize: 10,
              fontWeight: 600,
              color: searchMatchIds.size > 0 ? C.accent : C.textMuted,
              whiteSpace: 'nowrap',
            }}>
              {searchMatchIds.size} match{searchMatchIds.size !== 1 ? 'es' : ''}
            </span>
          )}
          <button
            onClick={closeSearch}
            style={{
              background: 'transparent',
              border: 'none',
              cursor: 'pointer',
              color: C.textMuted,
              fontSize: 14,
              lineHeight: 1,
              padding: '2px 4px',
              borderRadius: 4,
              transition: 'color 0.15s',
            }}
            onMouseEnter={(e) => ((e.currentTarget as HTMLElement).style.color = C.textPrimary)}
            onMouseLeave={(e) => ((e.currentTarget as HTMLElement).style.color = C.textMuted)}
          >
            ×
          </button>
        </div>
      )}

      {/* Focus Mode Controls */}
      {focusNodeId && (
        <div data-testid="focus-panel" style={{
          position: 'absolute', top: 12, right: 16, zIndex: 10,
          display: 'flex', alignItems: 'center', gap: 8, padding: '6px 10px',
          background: C.bgPanel,
          border: `1px solid ${alpha(C.accent, 27)}`,
          borderRadius: 10,
          boxShadow: `0 4px 20px rgba(0,0,0,0.6), 0 0 12px ${C.accentGlow}`,
        }}>
          <span style={{ fontSize: 10, fontWeight: 700, color: C.accent, textTransform: 'uppercase', letterSpacing: '0.08em' }}>
            Focus
          </span>
          <div style={{ width: 1, height: 16, background: C.border }} />
          <span style={{ fontSize: 11, color: C.textSecondary }}>Hops:</span>
          {[1, 2, 3].map((d) => (
            <button
              key={d}
              onClick={() => setFocusDepth(d)}
              style={{
                width: 24, height: 24, borderRadius: 6,
                border: 'none', cursor: 'pointer',
                fontSize: 11, fontWeight: 700,
                background: focusDepth === d ? C.accent : 'transparent',
                color: focusDepth === d ? C.textPrimary : C.textMuted,
                transition: 'all 0.15s',
              }}
            >
              {d}
            </button>
          ))}
          <div style={{ width: 1, height: 16, background: C.border }} />
          {(['upstream', 'both', 'downstream'] as const).map((dir) => {
            const active = focusDirection === dir;
            const labels = { upstream: '↑ Up', both: '↕ Both', downstream: '↓ Down' };
            return (
              <button
                key={dir}
                onClick={() => setFocusDirection(dir)}
                style={{
                  padding: '4px 8px', borderRadius: 6, border: 'none', cursor: 'pointer',
                  fontSize: 10, fontWeight: 600,
                  background: active ? C.accent : 'transparent',
                  color: active ? C.textPrimary : C.textMuted,
                  transition: 'all 0.15s',
                }}
              >
                {labels[dir]}
              </button>
            );
          })}
          <div style={{ width: 1, height: 16, background: C.border }} />
          <button
            onClick={() => setFocusNodeId(null)}
            style={{
              padding: '4px 8px', borderRadius: 6, border: 'none', cursor: 'pointer',
              fontSize: 10, fontWeight: 600,
              background: 'transparent', color: C.textMuted,
              transition: 'all 0.15s',
            }}
            onMouseEnter={(e) => ((e.currentTarget as HTMLElement).style.color = C.textPrimary)}
            onMouseLeave={(e) => ((e.currentTarget as HTMLElement).style.color = C.textMuted)}
          >
            Exit
          </button>
        </div>
      )}

      {statsOpen && (
        <StatsPanel
          workbooks={workbooks}
          nodes={nodes}
          edges={edges}
          onClose={() => setStatsOpen(false)}
        />
      )}

      <DetailPanel
        selectedNodes={selectedNodes}
        selectedEdge={selectedEdge}
        onClose={clearSelection}
        onFocus={setFocusNodeId}
        focusNodeId={focusNodeId}
        onToggleHidden={onToggleHidden}
        hiddenFiles={hiddenFiles}
        allEdges={edges}
        allNodes={nodes}
        onNavigateToNode={handleNavigateToNode}
        pathActive={pathResult !== null}
        onShowPaths={handleShowPaths}
        onClearPaths={handleClearPaths}
      />
    </div>
  );
}

export function GraphView(props: GraphViewProps) {
  return (
    <ReactFlowProvider>
      <GraphViewInner {...props} />
    </ReactFlowProvider>
  );
}
