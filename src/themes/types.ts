/** Theme ids. The look itself is CSS custom properties on `:root[data-theme="..."]` in `src/index.css`. */
export const THEME_IDS = ['light', 'dark'] as const;
export type ThemeId = (typeof THEME_IDS)[number];

export interface Theme {
  id: ThemeId;
  label: string;
  description: string;
}
