import { useEffect, useRef, useState, type ReactNode, type RefObject } from 'react';
import type { LayoutAlgorithm, LayoutDirection } from '../../lib/graph';
import { C } from './constants';
import { useTheme } from '../../themes/useTheme';
import { menuStyle, pressedStyle, toolbarButtonBaseStyle, toolbarDividerStyle, toolbarGroupStyle, toolbarRowStyle } from './toolbarStyles';

/** Closes a dropdown on a click outside `ref` or on Escape. */
function useDismiss(open: boolean, ref: RefObject<HTMLElement | null>, close: () => void) {
  useEffect(() => {
    if (!open) return;
    function handlePointerDown(event: MouseEvent) {
      if (!ref.current?.contains(event.target as Node)) close();
    }
    function handleKeyDown(event: KeyboardEvent) {
      if (event.key === 'Escape') close();
    }
    window.addEventListener('mousedown', handlePointerDown);
    window.addEventListener('keydown', handleKeyDown);
    return () => {
      window.removeEventListener('mousedown', handlePointerDown);
      window.removeEventListener('keydown', handleKeyDown);
    };
  }, [open, ref, close]);
}

function Icon({ d, size = 15 }: { d: string; size?: number }) {
  return (
    <svg width={size} height={size} fill="none" viewBox="0 0 24 24" stroke="currentColor" strokeWidth={1.7} strokeLinecap="round" strokeLinejoin="round" aria-hidden="true">
      <path d={d} />
    </svg>
  );
}

const ICONS = {
  layout: 'M4 5h6v6H4zM14 13h6v6h-6zM10 8h4a2 2 0 0 1 2 2v3',
  warning: 'M12 9v3.75m-9.303 3.376c-.866 1.5.217 3.374 1.948 3.374h14.71c1.73 0 2.813-1.874 1.948-3.374L13.949 3.378c-.866-1.5-3.032-1.5-3.898 0L2.697 16.126zM12 15.75h.007v.008H12v-.008z',
  export: 'M3 16.5v2.25A2.25 2.25 0 005.25 21h13.5A2.25 2.25 0 0021 18.75V16.5M16.5 12L12 16.5m0 0L7.5 12m4.5 4.5V3',
  theme: 'M21.752 15.002A9.718 9.718 0 0118 15.75c-5.385 0-9.75-4.365-9.75-9.75 0-1.33.266-2.597.748-3.752A9.753 9.753 0 003 11.25C3 16.635 7.365 21 12.75 21a9.753 9.753 0 009.002-5.998z',
  fit: 'M4 9V5h4M20 9V5h-4M4 15v4h4M20 15v4h-4',
};

// ── Circular Reference Warning Badge ─────────────────────────────────────────

function CycleWarningBadge({
  cycles,
  onSelectCycle,
  selectedCycleIndex,
}: {
  /** Each cycle as node labels, in order. */
  cycles: string[][];
  onSelectCycle: (index: number | null) => void;
  selectedCycleIndex: number | null;
}) {
  const [open, setOpen] = useState(false);
  const ref = useRef<HTMLDivElement | null>(null);
  useDismiss(open, ref, () => setOpen(false));

  if (cycles.length === 0) return null;

  return (
    <div ref={ref} style={{ position: 'relative', display: 'flex', alignItems: 'center' }}>
      <button
        type="button"
        data-testid="cycle-warning-badge"
        onClick={() => setOpen((o) => !o)}
        aria-expanded={open}
        aria-label={`${cycles.length} circular reference${cycles.length !== 1 ? 's' : ''}`}
        title={`${cycles.length} circular reference${cycles.length !== 1 ? 's' : ''} detected`}
        style={{
          ...toolbarButtonBaseStyle,
          ...(open ? pressedStyle : { background: 'transparent' }),
          color: C.amber,
          fontWeight: 600,
        }}
      >
        <Icon d={ICONS.warning} size={14} />
        {cycles.length}
      </button>

      {open && (
        <div
          data-testid="cycle-warning-panel"
          role="menu"
          aria-label="Circular references"
          style={{
            ...menuStyle,
            minWidth: 280,
            maxWidth: 420,
            maxHeight: 320,
            overflowY: 'auto',
            display: 'flex',
            flexDirection: 'column',
            gap: 2,
            padding: 8,
          }}
        >
          <div style={{ fontSize: 12, fontWeight: 600, color: C.textSecondary, padding: '4px 8px 6px' }}>
            Circular references ({cycles.length})
          </div>
          {cycles.map((cycle, i) => {
            const isActive = selectedCycleIndex === i;
            const chain = [...cycle, cycle[0]].join(' → ');
            return (
              <button
                type="button"
                key={i}
                role="menuitem"
                data-testid={`cycle-item-${i}`}
                onClick={() => onSelectCycle(isActive ? null : i)}
                style={{
                  ...toolbarButtonBaseStyle,
                  height: 'auto',
                  width: '100%',
                  textAlign: 'left',
                  justifyContent: 'flex-start',
                  alignItems: 'flex-start',
                  padding: '7px 8px',
                  borderRadius: 10,
                  background: isActive ? C.amberDim : 'transparent',
                  color: isActive ? C.amber : C.textPrimary,
                  lineHeight: 1.4,
                  whiteSpace: 'normal',
                  wordBreak: 'break-word',
                }}
              >
                <span style={{ color: C.amber, fontWeight: 600, flexShrink: 0 }}>{i + 1}.</span>
                {chain}
              </button>
            );
          })}
        </div>
      )}
    </div>
  );
}

export type ViewMode = 'graph' | 'matrix';

const VIEW_OPTIONS: { mode: ViewMode; label: string }[] = [
  { mode: 'graph', label: 'Graph' },
  { mode: 'matrix', label: 'Matrix' },
];

const DIRECTION_OPTIONS: { dir: LayoutDirection; label: string; title: string }[] = [
  { dir: 'LR', label: 'LR', title: 'Left to right' },
  { dir: 'TB', label: 'TB', title: 'Top to bottom' },
];

const ADVANCED_LAYOUT_OPTIONS: { algorithm: LayoutAlgorithm; label: string; description: string }[] = [
  { algorithm: 'islands', label: 'Islands', description: 'Sheets grouped by workbook' },
  { algorithm: 'classic', label: 'Classic', description: 'The earlier layered random layout' },
  { algorithm: 'structured', label: 'Layered', description: 'Clean hierarchical flow layout' },
  { algorithm: 'organic', label: 'Fruchterman-Reingold', description: 'Force-directed' },
  { algorithm: 'radial', label: 'Radial', description: 'Breadth / concentric' },
];

function ToolbarDivider() {
  return <div aria-hidden="true" style={toolbarDividerStyle} />;
}

function ToolbarBtn({
  active, onClick, title, children, testId, ariaExpanded, ariaLabel, iconOnly,
}: {
  active: boolean;
  onClick: () => void;
  title?: string;
  children: ReactNode;
  testId?: string;
  ariaExpanded?: boolean;
  ariaLabel?: string;
  iconOnly?: boolean;
}) {
  return (
    <button
      type="button"
      data-testid={testId}
      onClick={onClick}
      title={title}
      aria-label={ariaLabel}
      aria-pressed={active}
      aria-expanded={ariaExpanded}
      style={{
        ...toolbarButtonBaseStyle,
        ...(iconOnly ? { width: 32, padding: 0, justifyContent: 'center' } : {}),
        ...(active ? pressedStyle : { background: 'transparent', color: C.textSecondary }),
      }}
    >
      {children}
    </button>
  );
}

/** Graph and Matrix, as tabs centred at the top of the window. */
export function ViewTabs({ viewMode, onViewModeChange }: { viewMode: ViewMode; onViewModeChange: (m: ViewMode) => void }) {
  return (
    <div role="tablist" aria-label="View" style={{ ...toolbarRowStyle, padding: 3 }}>
      {VIEW_OPTIONS.map(({ mode, label }) => {
        const on = viewMode === mode;
        return (
          <button
            type="button"
            key={mode}
            role="tab"
            data-testid={`view-${mode}`}
            aria-selected={on}
            onClick={() => onViewModeChange(mode)}
            style={{
              ...toolbarButtonBaseStyle,
              height: 30,
              padding: '0 18px',
              borderRadius: 15,
              fontSize: 13,
              ...(on ? pressedStyle : { background: 'transparent', color: C.textSecondary }),
            }}
          >
            {label}
          </button>
        );
      })}
    </div>
  );
}

export function Toolbar({
  viewMode,
  layoutDirection, onDirectionChange,
  fitEnabled, onFitToggle,
  layoutAlgorithm,
  onApplyLayoutAlgorithm,
  onResetLayout,
  onRandomizeLayout,
  onExportPng,
  cycles = [],
  onSelectCycle,
  selectedCycleIndex = null,
}: {
  viewMode: ViewMode;
  layoutDirection: LayoutDirection;
  onDirectionChange: (d: LayoutDirection) => void;
  fitEnabled: boolean;
  onFitToggle: () => void;
  layoutAlgorithm: LayoutAlgorithm;
  onApplyLayoutAlgorithm?: (algorithm: LayoutAlgorithm) => void;
  onResetLayout?: () => void;
  onRandomizeLayout?: () => void;
  onExportPng?: () => void;
  /** Each cycle as node labels, in order. */
  cycles?: string[][];
  onSelectCycle?: (index: number | null) => void;
  selectedCycleIndex?: number | null;
}) {
  const [reorganizeOpen, setReorganizeOpen] = useState(false);
  const [menuMode, setMenuMode] = useState<'simple' | 'advanced'>('simple');
  const showReorganizeMenu = !!onResetLayout || !!onRandomizeLayout || !!onApplyLayoutAlgorithm;
  const reorganizeRef = useRef<HTMLDivElement | null>(null);
  const { theme, cycleTheme } = useTheme();
  useDismiss(reorganizeOpen, reorganizeRef, () => setReorganizeOpen(false));

  const menuItemStyle = {
    ...toolbarButtonBaseStyle,
    width: '100%',
    justifyContent: 'space-between',
    borderRadius: 10,
    background: 'transparent',
    color: C.textPrimary,
  };

  const graph = viewMode === 'graph';
  return (
    <div role="toolbar" aria-label="Graph controls" style={toolbarRowStyle}>
      {/* Canvas tools — the matrix has no canvas to lay out, fit or export */}
      {graph && (
        <>
          <div role="group" aria-label="Layout direction" style={toolbarGroupStyle}>
            {DIRECTION_OPTIONS.map(({ dir, label, title }) => (
              <ToolbarBtn
                key={dir}
                testId={`direction-${dir}`}
                active={layoutDirection === dir}
                onClick={() => onDirectionChange(dir)}
                title={title}
              >
                {label}
              </ToolbarBtn>
            ))}
          </div>
          <ToolbarDivider />
        </>
      )}

      {graph && <ToolbarBtn
        testId="fit-toggle"
        active={fitEnabled}
        onClick={onFitToggle}
        title={fitEnabled ? 'Auto-fit is on' : 'Auto-fit is off'}
        ariaLabel="Auto-fit"
        iconOnly
      >
        <Icon d={ICONS.fit} />
      </ToolbarBtn>}

      {showReorganizeMenu && graph && (
        <div ref={reorganizeRef} style={{ position: 'relative', display: 'flex', alignItems: 'center' }}>
          <ToolbarBtn
            testId="reorganize"
            active={reorganizeOpen}
            onClick={() => {
              setReorganizeOpen((open) => {
                const next = !open;
                if (next) setMenuMode('simple');
                return next;
              });
            }}
            title="Layout"
            ariaLabel="Layout"
            ariaExpanded={reorganizeOpen}
            iconOnly
          >
            <Icon d={ICONS.layout} />
          </ToolbarBtn>
          {reorganizeOpen && (
            <div
              role="menu"
              aria-label="Reorganize layout"
              style={{
                ...menuStyle,
                minWidth: menuMode === 'advanced' ? 420 : 200,
                display: 'flex',
                flexDirection: 'column',
                gap: 2,
                padding: 6,
              }}
            >
              {menuMode === 'simple' ? (
                <>
                  {onResetLayout && (
                    <button
                      type="button"
                      data-testid="layout-reset"
                      aria-pressed={layoutAlgorithm === 'islands'}
                      onClick={() => { onResetLayout(); setReorganizeOpen(false); }}
                      title="Reset to the default layout: sheets grouped by workbook"
                      style={menuItemStyle}
                    >
                      Reset
                      {layoutAlgorithm === 'islands' && <span style={{ color: C.accent }}>✓</span>}
                    </button>
                  )}
                  {onRandomizeLayout && (
                    <button
                      type="button"
                      data-testid="layout-randomize"
                      aria-pressed={layoutAlgorithm === 'classic'}
                      onClick={() => { onRandomizeLayout(); setReorganizeOpen(false); }}
                      title="Generate a fresh randomized layout"
                      style={menuItemStyle}
                    >
                      Randomize
                      {layoutAlgorithm === 'classic' && <span style={{ color: C.accent }}>✓</span>}
                    </button>
                  )}
                  {onApplyLayoutAlgorithm && (
                    <button type="button" onClick={() => setMenuMode('advanced')} style={menuItemStyle}>
                      <span>Advanced</span>
                      <span style={{ color: C.textMuted }}>›</span>
                    </button>
                  )}
                </>
              ) : (
                <>
                  <button type="button" onClick={() => setMenuMode('simple')} style={menuItemStyle}>
                    <span>‹ Simple</span>
                    <span style={{ fontSize: 11, color: C.textMuted }}>Choose algorithm</span>
                  </button>
                  {onApplyLayoutAlgorithm && (
                    <div style={{ display: 'grid', gridTemplateColumns: 'repeat(2, minmax(0, 1fr))', gap: 6, padding: 4 }}>
                      {ADVANCED_LAYOUT_OPTIONS.map(({ algorithm, label, description }) => {
                        const on = layoutAlgorithm === algorithm;
                        return (
                          <button
                            key={label}
                            type="button"
                            onClick={() => { onApplyLayoutAlgorithm(algorithm); setReorganizeOpen(false); }}
                            title={description}
                            aria-pressed={on}
                            style={{
                              ...toolbarButtonBaseStyle,
                              height: 'auto',
                              flexDirection: 'column',
                              alignItems: 'flex-start',
                              gap: 2,
                              minWidth: 0,
                              padding: '8px 10px',
                              borderRadius: 12,
                              whiteSpace: 'normal',
                              textAlign: 'left',
                              background: on ? C.accentDim : C.surface,
                              color: C.textPrimary,
                              boxShadow: on ? `inset 0 0 0 1.5px ${C.accent}` : 'none',
                            }}
                          >
                            <span style={{ fontSize: 12, fontWeight: 600 }}>{label}</span>
                            <span style={{ fontSize: 11, color: C.textSecondary }}>{description}</span>
                          </button>
                        );
                      })}
                    </div>
                  )}
                </>
              )}
            </div>
          )}
        </div>
      )}

      {graph && cycles.length > 0 && onSelectCycle && (
        <CycleWarningBadge cycles={cycles} onSelectCycle={onSelectCycle} selectedCycleIndex={selectedCycleIndex ?? null} />
      )}

      {graph && onExportPng && (
        <ToolbarBtn testId="export-png" active={false} onClick={onExportPng} title="Export graph as PNG image" ariaLabel="Export PNG" iconOnly>
          <Icon d={ICONS.export} />
        </ToolbarBtn>
      )}

      <ToolbarBtn
        testId="theme-cycle"
        active={false}
        onClick={cycleTheme}
        title={`Theme: ${theme.label}. Click or press Ctrl+\\ for the next theme.`}
        ariaLabel={`Theme: ${theme.label}`}
        iconOnly
      >
        <Icon d={ICONS.theme} />
      </ToolbarBtn>
    </div>
  );
}
