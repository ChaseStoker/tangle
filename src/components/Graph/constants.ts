import type { NodeData } from '../../lib/graph';
import type { AccessObject } from '../../types';

// Design tokens — CSS custom properties defined in src/index.css and swapped
// per theme via `:root[data-theme="..."]`. Values are var() strings (not hex)
// so consumers re-theme automatically when the data-theme attribute flips, with
// no React re-render needed.

export const C = {
  accent: 'var(--tg-accent)',
  accentDim: 'var(--tg-accent-dim)',
  accentGlow: 'var(--tg-accent-glow)',
  accentGlowFaint: 'var(--tg-accent-glow-faint)',

  amber: 'var(--tg-amber)',
  amberDim: 'var(--tg-amber-dim)',
  amberGlow: 'var(--tg-amber-glow)',
  amberGlowFaint: 'var(--tg-amber-glow-faint)',

  emerald: 'var(--tg-emerald)',
  emeraldDim: 'var(--tg-emerald-dim)',
  emeraldGlow: 'var(--tg-emerald-glow)',
  emeraldGlowFaint: 'var(--tg-emerald-glow-faint)',

  violet: 'var(--tg-violet)',
  violetDim: 'var(--tg-violet-dim)',
  violetGlow: 'var(--tg-violet-glow)',
  violetGlowFaint: 'var(--tg-violet-glow-faint)',

  indigo: 'var(--tg-indigo)',

  surface: 'var(--tg-surface)',
  surfaceRaised: 'var(--tg-surface-raised)',
  surfaceHi: 'var(--tg-surface-hi)',
  border: 'var(--tg-border)',
  borderHover: 'var(--tg-border-hover)',
  borderStrong: 'var(--tg-border-strong)',

  textPrimary: 'var(--tg-text-primary)',
  textSecondary: 'var(--tg-text-secondary)',
  textMuted: 'var(--tg-text-muted)',
  textFaint: 'var(--tg-text-faint)',

  bg: 'var(--tg-bg)',
  bgDeep: 'var(--tg-bg-deep)',
  bgPanel: 'var(--tg-bg-panel)',

  edgeCrossSheet: 'var(--tg-edge-cross-sheet)',
  edgeCrossFile: 'var(--tg-edge-cross-file)',
  edgeExternal: 'var(--tg-edge-external)',
  edgeNamed: 'var(--tg-edge-named)',
  edgeTable: 'var(--tg-edge-table)',
  edgeQuery: 'var(--tg-edge-query)',
  edgeWrites: 'var(--tg-edge-writes)',
} as const;

/** `workbook` is a loaded workbook drawn as one node (Overview); `file` is one Tangle only knows from formulas. */
export type NodeKind = 'sheet' | 'table' | 'named-range' | 'workbook' | 'file';

/** What a node is drawn as. The canvas, detail panel and minimap all use this. */
/** The node's name, with the part of its workbook's name that tells it apart when other workbooks use the same name. */
export function displayName(data: NodeData): string {
  return data.nameHint ? `${data.label} · ${data.nameHint}` : data.label;
}

export function nodeKind(data: NodeData): NodeKind {
  if (data.isTable) return 'table';
  if (data.isNamedRange) return 'named-range';
  if (data.isFileNode) return data.isExternal ? 'file' : 'workbook';
  return 'sheet';
}

const NODE_ACCENTS: Record<NodeKind, { color: string; dim: string; glow: string; glowFaint: string }> = {
  sheet:         { color: C.accent,  dim: C.accentDim,  glow: C.accentGlow,  glowFaint: C.accentGlowFaint  },
  table:         { color: C.violet,  dim: C.violetDim,  glow: C.violetGlow,  glowFaint: C.violetGlowFaint  },
  'named-range': { color: C.emerald, dim: C.emeraldDim, glow: C.emeraldGlow, glowFaint: C.emeraldGlowFaint },
  workbook:      { color: C.accent,  dim: C.accentDim,  glow: C.accentGlow,  glowFaint: C.accentGlowFaint  },
  file:          { color: C.amber,   dim: C.amberDim,   glow: C.amberGlow,   glowFaint: C.amberGlowFaint   },
};

const QUERY_TYPE_LABELS: Record<NonNullable<AccessObject['queryType']>, string> = {
  select: 'Select query',
  crosstab: 'Crosstab query',
  union: 'Union query',
  append: 'Append query',
  update: 'Update query',
  delete: 'Delete query',
  'make-table': 'Make-table query',
  'pass-through': 'Pass-through query',
  'data-definition': 'Data-definition query',
};

/** What an Access object is, for its node chip and the detail panel: "Append query", "Linked table". */
export function accessLabel(access: AccessObject): string {
  if (access.kind === 'query') return QUERY_TYPE_LABELS[access.queryType ?? 'select'];
  return access.kind === 'linked-table' ? 'Linked table' : 'Table';
}

/** Queries that change tables take the writes color; other queries the reads color. */
export function accessColor(access: AccessObject): string {
  if (access.kind !== 'query') return C.textSecondary;
  const changes = ['append', 'update', 'delete', 'make-table', 'data-definition'].includes(access.queryType ?? 'select');
  return changes ? C.edgeWrites : C.edgeQuery;
}

export function nodeAccent(data: NodeData) {
  return NODE_ACCENTS[nodeKind(data)];
}

/**
 * Mix `color` with transparent at `pct`%. Uses `color-mix` because rgb()/hsla
 * cannot consume CSS var() inputs and string-concat (`${C.accent}33`) produces
 * `var(--tg-accent)33` — invalid CSS that browsers silently drop.
 */
export function alpha(color: string, pct: number): string {
  return `color-mix(in srgb, ${color} ${pct}%, transparent)`;
}

/** A formula count short enough to leave the sheet name room: 980, 9.8k, 69.7k, 1.2M. */
export function compactCount(n: number): string {
  if (n < 1000) return String(n);
  if (n < 999_500) return `${Number((n / 1000).toFixed(n < 100_000 ? 1 : 0))}k`;
  return `${Number((n / 1_000_000).toFixed(1))}M`;
}
