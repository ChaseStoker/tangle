import { Fragment } from 'react';
import { C } from './constants';
import { glassStyle } from './toolbarStyles';

export interface ChainStep {
  id: string;
  label: string;
}

/**
 * A strip along the bottom of the canvas while a sheet is focused: the longest
 * chain of links that runs through it, from first input to last output.
 * Clicking a step focuses that sheet.
 */
export function FocusChain({ steps, currentId, focusName, left, right, onJump }: {
  steps: ChainStep[];
  currentId: string;
  focusName: string;
  left: number;
  right: number;
  onJump: (id: string) => void;
}) {
  const hops = steps.length - 1;
  return (
    <div
      data-testid="focus-chain"
      role="navigation"
      aria-label="Longest chain"
      style={{
        ...glassStyle,
        position: 'absolute', bottom: 16, left, maxWidth: `calc(100% - ${left + right}px)`, zIndex: 10,
        display: 'flex', flexDirection: 'column', gap: 6,
        padding: '8px 12px', borderRadius: 14,
        fontSize: 11, color: C.textSecondary,
        transition: 'left 0.35s cubic-bezier(0.2,0.8,0.2,1)',
      }}
    >
      <span style={{ whiteSpace: 'nowrap', overflow: 'hidden', textOverflow: 'ellipsis' }}>
        Longest chain through <strong style={{ color: C.textPrimary }}>{focusName}</strong>
      </span>
      {hops > 0 ? (
        <>
          <div style={{ display: 'flex', alignItems: 'center', gap: 4, overflowX: 'auto', paddingBottom: 2 }}>
            {steps.map((step, i) => {
              const current = step.id === currentId;
              return (
                <Fragment key={step.id}>
                  {i > 0 && <span aria-hidden="true" style={{ color: C.textMuted }}>→</span>}
                  <button
                    type="button"
                    data-testid="focus-chain-step"
                    aria-current={current ? 'step' : undefined}
                    title={step.label}
                    onClick={() => onJump(step.id)}
                    style={{
                      flex: '0 0 auto', maxWidth: 160, overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap',
                      border: `1px solid ${current ? C.accent : C.border}`,
                      background: current ? C.accent : 'transparent',
                      color: current ? '#fff' : C.textPrimary,
                      borderRadius: 11, padding: '3px 9px', fontSize: 11, fontWeight: current ? 600 : 500,
                      cursor: current ? 'default' : 'pointer', fontFamily: 'inherit',
                    }}
                  >
                    {step.label}
                  </button>
                </Fragment>
              );
            })}
          </div>
          <span style={{ color: C.textMuted }}>
            {hops} {hops === 1 ? 'step' : 'steps'} from first input to last output. Click any step to jump to it.
          </span>
        </>
      ) : (
        <span style={{ color: C.textMuted }}>No chain runs through this sheet.</span>
      )}
    </div>
  );
}
