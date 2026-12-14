import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';

// src/lib is the pure core: it parses workbooks and builds graphs without React,
// so it can be tested in Node and reused. These tests keep it that way.

const LIB = join(__dirname, '../../src/lib');

/** Every import in src/lib as { file, from, typeOnly }. */
function libImports() {
  return readdirSync(LIB)
    .filter((f) => f.endsWith('.ts'))
    .flatMap((file) => {
      const text = readFileSync(join(LIB, file), 'utf8');
      return [...text.matchAll(/^import\s+(type\s+)?[^'"]*?from\s+['"]([^'"]+)['"]/gm)].map((m) => ({
        file,
        from: m[2],
        typeOnly: Boolean(m[1]),
      }));
    });
}

/** Modules src/lib may load at runtime. */
const RUNTIME_ALLOWED = ['xlsx', 'mdb-reader', 'buffer', '@dagrejs/dagre', '../types'];

describe('src/lib layer', () => {
  it('finds the imports it checks', () => {
    expect(libImports().length).toBeGreaterThan(3);
  });

  it('loads only its own files, the shared types, SheetJS, mdb-reader and dagre at runtime', () => {
    const bad = libImports()
      .filter((i) => !i.typeOnly)
      .filter((i) => !i.from.startsWith('./') && !RUNTIME_ALLOWED.includes(i.from))
      .map((i) => `${i.file} imports ${i.from}`);
    expect(bad).toEqual([]);
  });

  it('never imports React, components or themes, even for types', () => {
    const bad = libImports()
      .filter((i) => /^react(-dom)?(\/|$)|\/components\/|\/themes\//.test(i.from))
      .map((i) => `${i.file} imports ${i.from}`);
    expect(bad).toEqual([]);
  });
});
