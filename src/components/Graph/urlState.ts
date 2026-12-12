import type { LayoutDirection } from '../../lib/graph';
import type { ViewMode } from './Toolbar';

export interface UrlState {
  viewMode: ViewMode;
  dir: LayoutDirection;
  fit: boolean;
}

/** Read view controls from a query string. Unknown or missing values fall back to defaults. */
export function parseUrlState(search: string): UrlState {
  const p = new URLSearchParams(search);
  return {
    viewMode: p.get('view') === 'overview' ? 'overview' : 'graph',
    dir: p.get('dir') === 'TB' ? 'TB' : 'LR',
    fit: p.get('fit') !== 'false',
  };
}

/** Return `search` with the view controls written in, keeping unrelated params. */
export function withUrlState(search: string, { viewMode, dir, fit }: UrlState): string {
  const p = new URLSearchParams(search);
  p.set('view', viewMode);
  p.set('dir', dir);
  p.delete('group'); // retired grouping control
  p.set('fit', String(fit));
  return p.toString();
}
