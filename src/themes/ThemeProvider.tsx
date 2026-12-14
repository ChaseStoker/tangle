import { useEffect, useMemo, useState, useCallback, type ReactNode } from 'react';
import { THEMES, systemTheme } from './themes';
import type { ThemeId } from './types';
import { THEME_IDS } from './types';
import { ThemeContext, type ThemeContextValue } from './ThemeContext';

const STORAGE_KEY = 'tangle.theme';

function readStored(): ThemeId {
  if (typeof window === 'undefined') return systemTheme();
  try {
    const raw = window.localStorage.getItem(STORAGE_KEY);
    // Validate against THEME_IDS so hand-edited localStorage and pre-v2
    // leftover values fall back to the default instead of crashing the app.
    if (raw && (THEME_IDS as readonly string[]).includes(raw)) return raw as ThemeId;
  } catch {
    // localStorage blocked (private browsing, sandboxed iframe) — fall through.
  }
  return systemTheme();
}

interface ThemeProviderProps {
  children: ReactNode;
  initial?: ThemeId;
}

export function ThemeProvider({ children, initial }: ThemeProviderProps) {
  const [themeId, setThemeId] = useState<ThemeId>(() => initial ?? readStored());

  useEffect(() => {
    if (typeof document === 'undefined') return;
    document.documentElement.setAttribute('data-theme', themeId);
  }, [themeId]);

  // Only a theme the user picks is saved; until then Light or Dark follows the system on every visit.
  const chooseTheme = useCallback((id: ThemeId) => {
    setThemeId(id);
    try {
      window.localStorage.setItem(STORAGE_KEY, id);
    } catch (err) {
      console.warn('[tangle] theme persistence failed — choice will not survive refresh:', err);
    }
  }, []);

  const cycleTheme = useCallback(() => {
    chooseTheme(THEME_IDS[(THEME_IDS.indexOf(themeId) + 1) % THEME_IDS.length]);
  }, [chooseTheme, themeId]);

  // Ctrl+\ (or Cmd+\) cycles themes globally
  useEffect(() => {
    if (typeof window === 'undefined') return;
    const handler = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key === '\\') {
        e.preventDefault();
        cycleTheme();
      }
    };
    window.addEventListener('keydown', handler);
    return () => window.removeEventListener('keydown', handler);
  }, [cycleTheme]);

  const value = useMemo<ThemeContextValue>(() => ({
    theme: THEMES[themeId],
    themeId,
    setTheme: chooseTheme,
    cycleTheme,
    themes: THEMES,
  }), [themeId, chooseTheme, cycleTheme]);

  return <ThemeContext.Provider value={value}>{children}</ThemeContext.Provider>;
}
