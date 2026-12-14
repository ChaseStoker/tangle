import type { Theme, ThemeId } from './types';

export const THEMES: Record<ThemeId, Theme> = {
  light: { id: 'light', label: 'Light', description: 'Light glass panels floating over a full-bleed canvas.' },
  dark: { id: 'dark', label: 'Dark', description: 'Dark glass panels floating over a full-bleed canvas.' },
};

export const DEFAULT_THEME: ThemeId = 'light';

/** Light or Dark, following the system setting. Used until the user picks a theme. */
export function systemTheme(): ThemeId {
  if (typeof window === 'undefined' || typeof window.matchMedia !== 'function') return DEFAULT_THEME;
  return window.matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light';
}
