import { createHash } from 'node:crypto';
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { buildGraph, type LayoutDirection, type LayoutMode } from '../../src/lib/graph';
import { parseWorkbookFromBuffer } from '../../src/lib/parser';

// Refactors keep the graph identical. This test builds the fixture workbooks in
// every mode and writes the result to tests/golden/graph.txt: one line per node
// and edge, plus a digest of everything else each graph holds. A change to that
// file is a change users see, so it must be on purpose. Re-record with
// `npx vitest run tests/unit/graph.golden.test.ts -u` and say why in the commit.

const FIXTURES = join(__dirname, '../fixtures');

function load(dir: string, files: string[]) {
  return files.map((file, i) => {
    const bytes = readFileSync(join(dir, file));
    const buffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
    return parseWorkbookFromBuffer(buffer, file, `id${i}`);
  });
}

const SETS = {
  acme: load(
    join(FIXTURES, 'acme-corp'),
    readdirSync(join(FIXTURES, 'acme-corp')).filter((f) => f.endsWith('.xlsx')).sort(),
  ),
  mixed: load(FIXTURES, [
    'cross-sheet.xlsx',
    'circular.xlsx',
    'external-ref.xlsx',
    'named-ranges.xlsx',
    'structured-ref.xlsx',
    'mixed-refs.xlsx',
    'finance-model.xlsx',
  ]),
};

/** JSON with sorted keys and no undefined values, so equal graphs give equal text. */
function stable(value: unknown): unknown {
  if (Array.isArray(value)) return value.map(stable);
  if (value && typeof value === 'object') {
    const obj = value as Record<string, unknown>;
    return Object.fromEntries(
      Object.keys(obj)
        .sort()
        .filter((k) => obj[k] !== undefined)
        .map((k) => [k, stable(obj[k])]),
    );
  }
  return value;
}

function render(): string {
  const out: string[] = [];
  for (const [set, workbooks] of Object.entries(SETS)) {
    const hiddenSets = set === 'acme' ? [new Set<string>(), new Set([workbooks[0].name])] : [new Set<string>()];
    for (const mode of ['graph', 'overview'] as LayoutMode[]) {
      for (const extras of [false, true]) {
        for (const dir of ['LR', 'TB'] as LayoutDirection[]) {
          for (const hidden of hiddenSets) {
            const { nodes, edges } = buildGraph(workbooks, mode, hidden, extras, extras, dir);
            const digest = createHash('sha256').update(JSON.stringify(stable({ nodes, edges }))).digest('hex');
            out.push(
              `## ${set} ${mode} ${dir} namedRanges+tables=${extras} hidden=[${[...hidden].join(',')}]`,
              `digest ${digest.slice(0, 16)}`,
            );
            for (const n of nodes) {
              const d = n.data;
              out.push(`node ${n.id} @${n.position.x},${n.position.y} in=${d.incomingCount} out=${d.outgoingCount}`);
            }
            for (const e of edges) {
              out.push(`edge ${e.source} -> ${e.target} ${e.data?.edgeKind} refs=${e.data?.refCount}`);
            }
            out.push('');
          }
        }
      }
    }
  }
  return out.join('\n');
}

describe('graph golden', () => {
  it('builds the same graph for every fixture set and mode', async () => {
    await expect(render()).toMatchFileSnapshot('../golden/graph.txt');
  });
});
