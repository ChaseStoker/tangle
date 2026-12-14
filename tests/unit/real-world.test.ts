import { readdirSync, readFileSync } from 'node:fs';
import { basename, join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { buildGraph } from '../../src/lib/graph';
import { parseWorkbookFromBuffer } from '../../src/lib/parser';
import { detectCycles } from '../../src/lib/pathfinder';
import type { WorkbookFile } from '../../src/types';

// Published actuarial models from lifelib (see tests/fixtures/real-world/README.md).

const DIR = join(__dirname, '../fixtures/real-world');

function parse(path: string): WorkbookFile {
  const bytes = readFileSync(path);
  const name = basename(path);
  return parseWorkbookFromBuffer(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength), name, name);
}

function loadSet(folder: string): WorkbookFile[] {
  return readdirSync(join(DIR, folder))
    .filter((f) => f.endsWith('.xlsx'))
    .sort()
    .map((f) => parse(join(DIR, folder, f)));
}

const formulas = (wb: WorkbookFile) => wb.sheets.reduce((n, s) => n + s.workload.totalFormulas, 0);
const sheetOf = (wb: WorkbookFile, name: string) => wb.sheets.find((s) => s.sheetName === name)!;

describe('lifelib models as published', () => {
  it.each([
    ['basic_term_sample.xlsx', 20_705],
    ['cash_value_sample.xlsx', 83_645],
    ['Smith-Wilson-example.xlsx', 7_526],
    ['PolicyData.xlsx', 453_600],
  ])('%s: every formula is read', (file, expected) => {
    expect(formulas(parse(join(DIR, file)))).toBe(expected);
  }, 60_000);

  it('links the Smith-Wilson calculation sheets to each other', () => {
    const g = buildGraph([parse(join(DIR, 'Smith-Wilson-example.xlsx'))], 'graph');
    const edges = new Set(g.edges.map((e) => `${e.source.split('::')[1]} -> ${e.target.split('::')[1]}`));
    expect(edges).toContain('SWHeart -> SWCalibrate');
    expect(edges).toContain('SWCalibrate -> SWExtrapolate');
  });
});

describe('split into linked workbooks', () => {
  it('basic term: the model reads mortality and discount rates from their own files', () => {
    const set = loadSet('basic-term-split');
    const model = set.find((w) => w.name === 'BasicTerm-Model.xlsx')!;
    const prot = sheetOf(model, 'prot_model');
    expect(prot.workload.crossFileRefs).toBe(1_510);
    expect(new Set(prot.references.filter((r) => r.targetWorkbook).map((r) => `${r.targetWorkbook}!${r.targetSheet}`))).toEqual(
      new Set(['BasicTerm-Mortality.xlsx!mortality', 'BasicTerm-Discount.xlsx!discount_curve']),
    );
    const kinds = buildGraph(set, 'graph').edges.filter((e) => e.target === 'BasicTerm-Model.xlsx::prot_model').map((e) => e.data?.edgeKind);
    expect(kinds).toEqual(['cross-file', 'cross-file']);
  });

  it('cash value: every formula survives the split', () => {
    expect(loadSet('cash-value-split').reduce((n, wb) => n + formulas(wb), 0)).toBe(83_645);
  }, 60_000);

  it('cash value: finds the loop between the model and the economic file', () => {
    const set = loadSet('cash-value-split');
    const cycles = detectCycles(buildGraph(set, 'graph').edges);
    expect(
      cycles.some((c) => c.includes('CashValue-Model.xlsx::saving_model') && c.includes('CashValue-Economic.xlsx::return')),
    ).toBe(true);
  }, 60_000);
});
