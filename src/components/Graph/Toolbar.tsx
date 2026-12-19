import { useEffect, useRef, useState, type ReactNode, type RefObject } from 'react';
import type { LayoutAlgorithm, LayoutDirection } from '../../lib/graph';
import { C } from './constants';
import { useTheme } from '../../themes/useTheme';
import { menuStyle, pressedStyle, toolbarButtonBaseStyle, toolbarGroupStyle, toolbarRowStyle } from './toolbarStyles';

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
  warning: 'M12 9v3.75m-9.303 3.376c-.866 1.5.217 3.374 1.948 3.374h14.71c1.73 0 2.813-1.874 1.948-3.374L13.949 3.378c-.866-1.5-3.032-1.5-3.898 0L2.697 16.126zM12 15.75h.007v.008H12v-.008z',
  export: 'M3 16.5v2.25A2.25 2.25 0 005.25 21h13.5A2.25 2.25 0 0021 18.75V16.5M16.5 12L12 16.5m0 0L7.5 12m4.5 4.5V3',
  theme: 'M21.752 15.002A9.718 9.718 0 0118 15.75c-5.385 0-9.75-4.365-9.75-9.75 0-1.33.266-2.597.748-3.752A9.753 9.753 0 003 11.25C3 16.635 7.365 21 12.75 21a9.753 9.753 0 009.002-5.998z',
  options: 'M4 7h10M18 7h2M4 17h4M12 17h8M16 5v4M10 15v4',
};

// ── Circular Reference Warning Badge ─────────────────────────────────────────

/** One entry of the loops menu: a circular reference, or sheets that read each other. */
export interface LoopEntry {
  kind: 'circular' | 'sheets';
  label: string;
  /** Other circular references through the same sheets. */
  more?: number;
}

function CycleWarningBadge({
  loops,
  unchecked = 0,
  onSelectCycle,
  selectedCycleIndex,
}: {
  /** Circular references first, then sheet loops; the index selects one. */
  loops: LoopEntry[];
  /** Workbooks too big to check cell by cell. */
  unchecked?: number;
  onSelectCycle: (index: number | null) => void;
  selectedCycleIndex: number | null;
}) {
  const [open, setOpen] = useState(false);
  const ref = useRef<HTMLDivElement | null>(null);
  useDismiss(open, ref, () => setOpen(false));

  if (loops.length === 0) return null;
  const circular = loops.filter((l) => l.kind === 'circular').reduce((sum, l) => sum + 1 + (l.more ?? 0), 0);
  const sheetLoops = loops.filter((l) => l.kind === 'sheets').length;
  const plural = (n: number, word: string) => `${n} ${word}${n === 1 ? '' : 's'}`;
  const summary = circular
    ? `${plural(circular, 'circular reference')}${sheetLoops ? `, ${plural(sheetLoops, 'sheet loop')}` : ''}`
    : `${plural(sheetLoops, 'sheet loop')}, ${unchecked ? 'circular references not fully checked' : 'no circular references'}`;
  const uncheckedNote = unchecked ? ` ${plural(unchecked, 'file')} too big to check cell by cell, so a loop through ${unchecked === 1 ? 'it' : 'them'} may be missing.` : '';

  const section = (title: string, note: string) => (
    <div style={{ padding: '6px 8px 4px' }}>
      <div style={{ fontSize: 12, fontWeight: 600, color: C.textSecondary }}>{title}</div>
      <div style={{ fontSize: 11, color: C.textMuted, marginTop: 2, lineHeight: 1.4 }}>{note}</div>
    </div>
  );

  return (
    <div ref={ref} style={{ position: 'relative', display: 'flex', alignItems: 'center' }}>
      <button
        type="button"
        data-testid="cycle-warning-badge"
        onClick={() => setOpen((o) => !o)}
        aria-expanded={open}
        aria-label={summary}
        title={summary}
        style={{
          ...toolbarButtonBaseStyle,
          ...(open ? pressedStyle : { background: 'transparent' }),
          color: circular ? C.amber : C.textSecondary,
          fontWeight: 600,
        }}
      >
        {circular ? <Icon d={ICONS.warning} size={14} /> : <span aria-hidden="true" style={{ fontSize: 14 }}>↻</span>}
        {circular || sheetLoops}
      </button>

      {open && (
        <div
          data-testid="cycle-warning-panel"
          role="menu"
          aria-label="Circular references and sheet loops"
          style={{
            ...menuStyle,
            minWidth: 280,
            maxWidth: 420,
            maxHeight: 360,
            overflowY: 'auto',
            display: 'flex',
            flexDirection: 'column',
            gap: 2,
            padding: 8,
          }}
        >
          {section(
            `Circular references (${circular})`,
            (circular ? 'A cell depends on itself. Excel warns about these.' : unchecked ? 'None found.' : 'None. No cell depends on itself.') + uncheckedNote,
          )}
          {loops.map((loop, i) => {
            const isActive = selectedCycleIndex === i;
            const isCircular = loop.kind === 'circular';
            const first = i === 0 || loops[i - 1].kind !== loop.kind;
            return (
              <div key={i} style={{ display: 'contents' }}>
                {!isCircular && first && section(
                  `Sheets that read each other (${sheetLoops})`,
                  'Each sheet reads the next, but on different cells, so Excel calculates them normally.',
                )}
                <button
                  type="button"
                  role="menuitem"
                  data-testid={`cycle-item-${i}`}
                  data-kind={loop.kind}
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
                  <span style={{ color: isCircular ? C.amber : C.textMuted, fontWeight: 600, flexShrink: 0 }}>{isCircular ? '⚠' : '↻'}</span>
                  <span>
                    {loop.label}
                    {loop.more ? <span style={{ color: C.textMuted }}>{` and ${loop.more} more like it`}</span> : null}
                  </span>
                </button>
              </div>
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
  onExportCsv,
  loops = [],
  circularUnchecked = 0,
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
  onExportCsv?: () => void;
  /** Circular references, then sheet loops. */
  loops?: LoopEntry[];
  /** Workbooks too big to check for circular references cell by cell. */
  circularUnchecked?: number;
  onSelectCycle?: (index: number | null) => void;
  selectedCycleIndex?: number | null;
}) {
  const [menuOpen, setMenuOpen] = useState(false);
  const [showAdvanced, setShowAdvanced] = useState(false);
  const menuRef = useRef<HTMLDivElement | null>(null);
  const { theme, cycleTheme } = useTheme();
  useDismiss(menuOpen, menuRef, () => setMenuOpen(false));

  const menuItemStyle = {
    ...toolbarButtonBaseStyle,
    width: '100%',
    justifyContent: 'space-between',
    borderRadius: 10,
    background: 'transparent',
    color: C.textPrimary,
  };
  const sectionStyle = { padding: '8px 10px 4px', fontSize: 11, fontWeight: 600, color: C.textMuted } as const;
  const tick = (on: boolean) => (on ? <span style={{ color: C.accent }}>✓</span> : null);

  const graph = viewMode === 'graph';
  return (
    <div role="toolbar" aria-label="Graph controls" style={toolbarRowStyle}>
      {/* Layout, direction, auto-fit and export live in one menu, so the header stays calm.
          The matrix has no canvas to lay out, fit or export. */}
      {graph && (
        <div ref={menuRef} style={{ position: 'relative', display: 'flex', alignItems: 'center' }}>
          <ToolbarBtn
            testId="reorganize"
            active={menuOpen}
            onClick={() => {
              setMenuOpen((open) => !open);
              setShowAdvanced(false);
            }}
            title="View options"
            ariaLabel="View options"
            ariaExpanded={menuOpen}
            iconOnly
          >
            <Icon d={ICONS.options} />
          </ToolbarBtn>
          {menuOpen && (
            <div
              role="menu"
              aria-label="View options"
              style={{ ...menuStyle, minWidth: showAdvanced ? 420 : 230, display: 'flex', flexDirection: 'column', gap: 2, padding: 6 }}
            >
              {!showAdvanced ? (
                <>
                  <div style={sectionStyle}>Layout</div>
                  {onResetLayout && (
                    <button
                      type="button"
                      data-testid="layout-reset"
                      aria-pressed={layoutAlgorithm === 'islands'}
                      onClick={() => { onResetLayout(); setMenuOpen(false); }}
                      title="Reset to the default layout: sheets grouped by workbook"
                      style={menuItemStyle}
                    >
                      Islands (default){tick(layoutAlgorithm === 'islands')}
                    </button>
                  )}
                  {onRandomizeLayout && (
                    <button
                      type="button"
                      data-testid="layout-randomize"
                      aria-pressed={layoutAlgorithm === 'classic'}
                      onClick={() => { onRandomizeLayout(); setMenuOpen(false); }}
                      title="Generate a fresh randomized layout"
                      style={menuItemStyle}
                    >
                      Randomize{tick(layoutAlgorithm === 'classic')}
                    </button>
                  )}
                  {onApplyLayoutAlgorithm && (
                    <button type="button" onClick={() => setShowAdvanced(true)} style={menuItemStyle}>
                      <span>Other layouts</span>
                      <span style={{ color: C.textMuted }}>›</span>
                    </button>
                  )}
                  <div aria-hidden="true" style={{ height: 1, background: C.border, margin: '4px 8px' }} />
                  <div style={{ ...menuItemStyle, cursor: 'default' }}>
                    <span>Direction</span>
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
                  </div>
                  <button
                    type="button"
                    data-testid="fit-toggle"
                    aria-pressed={fitEnabled}
                    aria-label="Auto-fit"
                    onClick={onFitToggle}
                    title={fitEnabled ? 'Auto-fit is on' : 'Auto-fit is off'}
                    style={menuItemStyle}
                  >
                    Fit to window on changes{tick(fitEnabled)}
                  </button>
                  {onExportPng && (
                    <button
                      type="button"
                      data-testid="export-png"
                      aria-label="Export PNG"
                      onClick={() => { onExportPng(); setMenuOpen(false); }}
                      title="Export graph as PNG image"
                      style={menuItemStyle}
                    >
                      Export as PNG
                      <Icon d={ICONS.export} size={14} />
                    </button>
                  )}
                  {onExportCsv && (
                    <button
                      type="button"
                      data-testid="export-csv"
                      aria-label="Export links as CSV"
                      onClick={() => { onExportCsv(); setMenuOpen(false); }}
                      title="Download the links shown, one row per formula, as a CSV file"
                      style={menuItemStyle}
                    >
                      Export links as CSV
                      <Icon d={ICONS.export} size={14} />
                    </button>
                  )}
                </>
              ) : (
                <>
                  <button type="button" onClick={() => setShowAdvanced(false)} style={menuItemStyle}>
                    <span>‹ Back</span>
                    <span style={{ fontSize: 11, color: C.textMuted }}>Choose a layout</span>
                  </button>
                  {onApplyLayoutAlgorithm && (
                    <div style={{ display: 'grid', gridTemplateColumns: 'repeat(2, minmax(0, 1fr))', gap: 6, padding: 4 }}>
                      {ADVANCED_LAYOUT_OPTIONS.map(({ algorithm, label, description }) => {
                        const on = layoutAlgorithm === algorithm;
                        return (
                          <button
                            key={label}
                            type="button"
                            onClick={() => { onApplyLayoutAlgorithm(algorithm); setMenuOpen(false); }}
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

      {graph && loops.length > 0 && onSelectCycle && (
        <CycleWarningBadge loops={loops} unchecked={circularUnchecked} onSelectCycle={onSelectCycle} selectedCycleIndex={selectedCycleIndex ?? null} />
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
