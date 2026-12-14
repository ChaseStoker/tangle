import type { CSSProperties } from 'react';
import { C } from './constants';

/** A floating translucent panel: the glass look in Light and Dark, a solid panel in the other themes. */
export const glassStyle: CSSProperties = {
  background: 'var(--tg-glass)',
  WebkitBackdropFilter: 'var(--tg-glass-blur)',
  backdropFilter: 'var(--tg-glass-blur)',
  boxShadow: 'var(--tg-glass-shadow)',
};

/** A pill-shaped row of buttons. */
export const toolbarRowStyle: CSSProperties = {
  ...glassStyle,
  display: 'flex',
  alignItems: 'center',
  gap: 2,
  padding: 3,
  borderRadius: 18,
  pointerEvents: 'auto',
};

/** A dropdown that opens below a toolbar button. */
export const menuStyle: CSSProperties = {
  ...glassStyle,
  position: 'absolute',
  top: 'calc(100% + 8px)',
  right: 0,
  zIndex: 50,
  borderRadius: 16,
  pointerEvents: 'auto',
};

export const toolbarGroupStyle: CSSProperties = {
  display: 'flex',
  alignItems: 'center',
  gap: 2,
};

export const toolbarDividerStyle: CSSProperties = {
  width: 1,
  height: 16,
  alignSelf: 'center',
  background: C.border,
  margin: '0 4px',
};

export const toolbarButtonBaseStyle: CSSProperties = {
  display: 'flex',
  alignItems: 'center',
  gap: 6,
  height: 28,
  padding: '0 11px',
  borderRadius: 14,
  border: 'none',
  cursor: 'pointer',
  fontSize: 12,
  fontWeight: 500,
  lineHeight: 1.2,
  whiteSpace: 'nowrap',
  transition: 'background 0.15s, color 0.15s, box-shadow 0.15s',
};

/** The look of a pressed segment in a pill row. */
export const pressedStyle: CSSProperties = {
  background: 'var(--tg-pressed)',
  color: C.textPrimary,
  boxShadow: '0 1px 3px rgba(0,0,0,0.12)',
};
