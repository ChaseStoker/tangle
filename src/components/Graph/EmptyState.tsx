import { C } from './constants';
import { FILE_INPUT_ID } from '../FilePanel/FilePanel';

/** The welcome screen shown before any workbook is loaded. */
export function EmptyState() {
  return (
    <div style={{ flex: 1, display: 'flex', alignItems: 'center', justifyContent: 'center', padding: 40, background: C.bg }}>
      <div style={{ maxWidth: 520, display: 'flex', flexDirection: 'column', alignItems: 'center', textAlign: 'center', gap: 18 }}>
        <svg width="88" height="88" viewBox="0 0 88 88" role="img" aria-label="Linked sheets">
          <rect x="4" y="4" width="80" height="80" rx="20" fill={C.surface} stroke={C.border} />
          <path d="M28 34 C44 34 44 54 60 54" fill="none" stroke={C.edgeCrossSheet} strokeWidth="2.5" strokeLinecap="round" />
          <path d="M28 54 C44 54 44 34 60 34" fill="none" stroke={C.edgeCrossFile} strokeWidth="2.5" strokeLinecap="round" />
          <circle cx="26" cy="34" r="5" fill={C.edgeCrossSheet} /><circle cx="62" cy="54" r="5" fill={C.edgeCrossSheet} />
          <circle cx="26" cy="54" r="5" fill={C.edgeCrossFile} /><circle cx="62" cy="34" r="5" fill={C.edgeCrossFile} />
        </svg>
        <h1 style={{ margin: 0, fontSize: 32, fontWeight: 700, letterSpacing: '-0.02em', color: C.textPrimary }}>
          See how your workbooks connect.
        </h1>
        <p style={{ margin: 0, fontSize: 15, lineHeight: 1.5, color: C.textSecondary }}>
          No files loaded. Add Excel files or Access databases and Tangle maps every formula that reaches into another sheet or file, and every query that reads or writes a table.
        </p>
        <button
          type="button"
          onClick={() => document.getElementById(FILE_INPUT_ID)?.click()}
          style={{ height: 34, padding: '0 20px', border: 0, borderRadius: 17, background: C.accent, color: 'var(--tg-on-accent)', fontSize: 13, fontWeight: 600, cursor: 'pointer' }}
        >
          Choose files…
        </button>
        <p style={{ margin: 0, fontSize: 12, color: C.textSecondary }}>
          Or drop them anywhere in this window. Files are read on this device and never uploaded.
        </p>
      </div>
    </div>
  );
}
