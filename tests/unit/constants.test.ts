// tests/unit/constants.test.ts
// Covers `alpha(color, pct)` from src/components/Graph/constants.ts.
// The exact `color-mix` syntax is load-bearing — a typo here produces strings
// browsers silently reject, which manifests as invisible glow effects in v2.
import { describe, it, expect } from 'vitest';
import { alpha, C, compactCount } from '../../src/components/Graph/constants';

describe('CONST-01: alpha() — color-mix output shape', () => {
  it('emits the exact color-mix(in srgb, <color> <pct>%, transparent) form', () => {
    expect(alpha('var(--tg-accent)', 33)).toBe('color-mix(in srgb, var(--tg-accent) 33%, transparent)');
  });

  it('passes the color argument through unchanged (CSS var)', () => {
    expect(alpha(C.amber, 50)).toContain('var(--tg-amber)');
  });

  it('passes the color argument through unchanged (hex)', () => {
    expect(alpha('#ff0000', 25)).toBe('color-mix(in srgb, #ff0000 25%, transparent)');
  });

  it('inserts the integer percentage as written', () => {
    expect(alpha('var(--x)', 0)).toContain(' 0%');
    expect(alpha('var(--x)', 100)).toContain(' 100%');
  });
});

describe('CONST-02: C tokens — every entry resolves to a CSS var', () => {
  it('every C entry is a var() reference', () => {
    for (const [key, value] of Object.entries(C)) {
      expect(value, `C.${key}`).toMatch(/^var\(--tg-/);
    }
  });
});

describe('CONST-03: compactCount() — short formula counts for capsule badges', () => {
  it('keeps small numbers whole and shortens thousands and millions', () => {
    expect(compactCount(0)).toBe('0');
    expect(compactCount(999)).toBe('999');
    expect(compactCount(1000)).toBe('1k');
    expect(compactCount(1250)).toBe('1.3k');
    expect(compactCount(45_360)).toBe('45.4k');
    expect(compactCount(453_600)).toBe('454k');
    expect(compactCount(999_499)).toBe('999k');
    expect(compactCount(999_500)).toBe('1M');
    expect(compactCount(1_250_000)).toBe('1.3M');
  });
});
