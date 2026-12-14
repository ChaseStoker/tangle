import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { buildGraph } from '../../src/lib/graph';
import { parseWorkbookFromBuffer } from '../../src/lib/parser';
import { detectCycles } from '../../src/lib/pathfinder';
import type { WorkbookFile } from '../../src/types';
import { Book, toXlsx } from '../fixtures/models/xlsx-writer';

// The realistic model sets in tests/fixtures/models (see README.md there).
// tests/golden/models.txt records what the parser and graph make of each set:
// re-record with `npx vitest run tests/unit/models.test.ts -u` and read the diff.
// Known parser gaps are `it.fails` tests that state the correct behaviour:
// when a fix lands the test starts passing, vitest reports it, and the fix
// turns it into a plain `it`.

const MODELS = join(__dirname, '../fixtures/models');
const manifest: Record<string, Record<string, { formulas: number; tables: number }>> = JSON.parse(
  readFileSync(join(MODELS, 'manifest.json'), 'utf8'),
);
const SETS = Object.keys(manifest);

const cache = new Map<string, WorkbookFile[]>();
function load(set: string): WorkbookFile[] {
  let wbs = cache.get(set);
  if (!wbs) {
    const files = readdirSync(join(MODELS, set)).filter((f) => f.endsWith('.xlsx')).sort();
    wbs = files.map((file, i) => {
      const bytes = readFileSync(join(MODELS, set, file));
      return parseWorkbookFromBuffer(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength), file, `${set}-${i}`);
    });
    cache.set(set, wbs);
  }
  return wbs;
}

function book(set: string, name: string): WorkbookFile {
  const wb = load(set).find((w) => w.name === name);
  if (!wb) throw new Error(`${set}/${name} not found`);
  return wb;
}

function sheet(set: string, name: string, sheetName: string) {
  const s = book(set, name).sheets.find((x) => x.sheetName === sheetName);
  if (!s) throw new Error(`${set}/${name}!${sheetName} not found`);
  return s;
}

/** Distinct "workbook!sheet" targets a sheet refers to ("" workbook = same file). */
function targets(set: string, name: string, sheetName: string): Set<string> {
  return new Set(sheet(set, name, sheetName).references.map((r) => `${r.targetWorkbook ?? ''}!${r.targetSheet}`));
}

function graph(set: string) {
  return buildGraph(load(set), 'graph', new Set(), true, true, 'LR');
}

function render(): string {
  const out: string[] = [];
  for (const set of SETS) {
    const wbs = load(set);
    const g = graph(set);
    out.push(`## ${set}: ${wbs.length} workbooks, graph ${g.nodes.length} nodes / ${g.edges.length} edges`);
    for (const wb of wbs) {
      out.push(`file ${wb.name} sheets=${wb.sheets.length} names=${wb.namedRanges.length} tables=${wb.tables.length}`);
      for (const nr of wb.namedRanges) {
        out.push(`  name ${nr.name}${nr.scopeSheet ? `@${nr.scopeSheet}` : ''} -> ${nr.targetWorkbook ?? ''}!${nr.targetSheet} ${nr.cells}`);
      }
      for (const s of wb.sheets) {
        const w = s.workload;
        out.push(`  sheet ${s.sheetName} formulas=${w.totalFormulas} within=${w.withinSheetRefs} cross=${w.crossSheetRefs} file=${w.crossFileRefs}`);
        const byTarget = new Map<string, number>();
        for (const r of s.references) {
          const via = r.namedRangeName ? ` via ${r.namedRangeName}` : r.tableName ? ` via table ${r.tableName}` : '';
          const key = `${r.targetWorkbook ?? ''}!${r.targetSheet}${via}`;
          byTarget.set(key, (byTarget.get(key) ?? 0) + 1);
        }
        for (const [key, n] of [...byTarget].sort((a, b) => a[0].localeCompare(b[0]))) out.push(`    -> ${key} x${n}`);
      }
    }
    for (const e of [...g.edges].sort((a, b) => a.id.localeCompare(b.id))) {
      out.push(`edge ${e.source} -> ${e.target} ${e.data?.edgeKind} refs=${e.data?.refCount}`);
    }
    out.push('');
  }
  return out.join('\n');
}

describe('model sets', () => {
  it('records what the parser and graph find in every set', async () => {
    await expect(render()).toMatchFileSnapshot('../golden/models.txt');
  }, 60_000);

  it.each(SETS)('%s: every formula cell in every workbook is read', (set) => {
    for (const wb of load(set)) {
      const total = wb.sheets.reduce((n, s) => n + s.workload.totalFormulas, 0);
      expect(total, wb.name).toBe(manifest[set][wb.name].formulas);
    }
  }, 60_000);
});

describe('actuarial reserving', () => {
  it('resolves numbered external links to the claims file', () => {
    const paid = sheet('actuarial-reserving', 'Reserving-Model.xlsx', 'Paid Data');
    expect(paid.workload.crossFileRefs).toBe(100);
    expect(targets('actuarial-reserving', 'Reserving-Model.xlsx', 'Paid Data')).toEqual(new Set(['Claims-Data.xlsx!Paid Triangle']));
    const edge = graph('actuarial-reserving').edges.find(
      (e) => e.source === 'Claims-Data.xlsx::Paid Triangle' && e.target === 'Reserving-Model.xlsx::Paid Data',
    );
    expect(edge?.data?.edgeKind).toBe('cross-file');
  });

  it('follows the method chain from data to the board exhibits', () => {
    expect(targets('actuarial-reserving', 'Reserving-Model.xlsx', 'Selected Ultimates')).toEqual(
      new Set(['!Chain Ladder', '!BF', '!Cape Cod']),
    );
    expect(targets('actuarial-reserving', 'Board-Exhibits.xlsx', 'Exhibit 1 - Summary')).toContain('Reserving-Model.xlsx!IBNR Summary');
  });

  it('reads workbook names used across sheets', () => {
    const ibnr = sheet('actuarial-reserving', 'Reserving-Model.xlsx', 'IBNR Summary');
    expect(ibnr.references.some((r) => r.namedRangeName === 'SelectedUlt' && r.targetSheet === 'Selected Ultimates')).toBe(true);
  });

  it('B9: an external defined name ([1]!TotalIBNR) gives a cross-file reference', () => {
    const e1 = sheet('actuarial-reserving', 'Board-Exhibits.xlsx', 'Exhibit 1 - Summary');
    expect(e1.references.some((r) => r.sourceCell === 'B16')).toBe(true);
  });

  it('B6: a name that points into another workbook targets that workbook', () => {
    const lob = book('actuarial-reserving', 'Reserving-Model.xlsx').namedRanges.find((n) => n.name === 'LOB');
    expect(lob).toMatchObject({ targetWorkbook: 'Assumptions.xlsx', targetSheet: 'Control' });
  });

  it.fails('B2: names defined by formulas do not invent sheets', () => {
    const ids = graph('actuarial-reserving').nodes.map((n) => n.id);
    expect(ids.filter((id) => id.includes('('))).toEqual([]);
  });

  it('B5: Excel tables are read', () => {
    expect(book('actuarial-reserving', 'Claims-Data.xlsx').tables.map((t) => t.name)).toEqual(['ClaimsLedger']);
  });
});

describe('life pricing', () => {
  it('links decrements to both assumption files', () => {
    const t = targets('life-pricing', 'Term-Pricing.xlsx', 'Decrements');
    for (const target of ['Mortality-Tables.xlsx!Male NS', 'Mortality-Tables.xlsx!Female NS', 'Mortality-Tables.xlsx!Select Factors', 'Lapse-Expense.xlsx!Lapse']) {
      expect(t).toContain(target);
    }
  });

  it('keeps LAMBDA, LET and dynamic-array formulas without inventing references', () => {
    const sens = sheet('life-pricing', 'Term-Pricing.xlsx', 'Sensitivities');
    expect(targets('life-pricing', 'Term-Pricing.xlsx', 'Sensitivities')).toEqual(new Set(['!Profit Test', '!Decrements', '!Inputs']));
    expect(sens.workload.totalFormulas).toBe(7);
  });
});

describe('three-statement model', () => {
  it('finds the interest circularity inside the operating model', () => {
    const cycles = detectCycles(graph('three-statement').edges);
    const sheets = (c: string[]) => c.map((id) => id.split('::')[1]);
    // revolver draw needs cash, cash needs interest, interest needs the revolver
    expect(cycles.some((c) => ['Debt Schedule', 'Cash Flow'].every((s) => sheets(c).includes(s)))).toBe(true);
  });

  it('finds the cycle between the operating model and the board pack', () => {
    const cycles = detectCycles(graph('three-statement').edges);
    expect(cycles.some((c) => c.some((id) => id.startsWith('Board-Pack.xlsx')) && c.some((id) => id.startsWith('Operating-Model.xlsx')))).toBe(true);
  });

  it("reads a sheet name with an escaped apostrophe", () => {
    expect(targets('three-statement', 'Operating-Model.xlsx', 'Balance Sheet')).toContain("!Shareholders' Equity");
  });
});

describe('annual budget', () => {
  it('expands Jan:Dec to all twelve month sheets', () => {
    const t = targets('annual-budget', 'Budget-FY2026.xlsx', 'Full Year');
    for (const m of ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']) expect(t).toContain(`!${m}`);
  });

  it('expands each quarter to its three months', () => {
    expect(targets('annual-budget', 'Budget-FY2026.xlsx', 'Q2')).toEqual(new Set(['!Apr', '!May', '!Jun']));
  });

  it('records both ends of an external 3D reference', () => {
    expect(targets('annual-budget', 'Variance-Report.xlsx', 'YTD Variance')).toEqual(
      new Set(['Budget-FY2026.xlsx!Jan', 'Budget-FY2026.xlsx!Dec', 'Actuals-FY2026.xlsx!YTD']),
    );
  });

  it('ignores sheet references inside text', () => {
    expect(targets('annual-budget', 'Variance-Report.xlsx', 'Commentary')).toEqual(new Set(['!YTD Variance']));
  });

  it.fails('B3: a sheet-scoped name resolves to its own sheet', () => {
    const jan = sheet('annual-budget', 'Budget-FY2026.xlsx', 'Jan');
    const monthNum = jan.references.filter((r) => r.namedRangeName === 'MonthNum');
    expect(monthNum.length).toBe(0); // MonthNum on Jan points at Jan!$B$2, a within-sheet reference
  });

  it('B7: sheets named like cells (Q1..Q4) survive shared formulas', () => {
    const t = targets('annual-budget', 'Budget-FY2026.xlsx', 'Full Year');
    expect([...t].filter((x) => /^!([R-V])\d$/.test(x))).toEqual([]);
  });

  it('B5: structured references to the GL table reach the GL sheet', () => {
    expect(targets('annual-budget', 'Actuals-FY2026.xlsx', 'Jan')).toContain('!GL Export');
  });
});

describe('group consolidation', () => {
  it('links the consolidation to the first twenty external workbooks', () => {
    const tb = targets('group-consolidation', 'Group-Consolidation.xlsx', 'Consolidated TB');
    expect(tb).toContain('Entity-01 UK Ltd.xlsx!Trial Balance');
    expect(tb).toContain('Entity-19 India Pvt.xlsx!Trial Balance');
    expect(targets('group-consolidation', 'Group-Consolidation.xlsx', 'FX')).toEqual(new Set(['FX-Rates.xlsx!Rates']));
  });

  it('B4: links past the twentieth resolve to their files', () => {
    const tb = targets('group-consolidation', 'Group-Consolidation.xlsx', 'Consolidated TB');
    expect(tb).toContain('Entity-24 UAE FZE.xlsx!Trial Balance');
  });
});

describe('large loan portfolio (#31)', () => {
  it('rolls each month forward from the month before', () => {
    expect(targets('large', 'Loan-Portfolio-Large.xlsx', 'Month 12')).toEqual(
      new Set(['!Month 11', '!Loan Tape', '!Assumptions']),
    );
  }, 60_000);

  it("B8: a quoted 3D span ('Month 01:Month 36'!C5) covers every sheet in it", () => {
    expect(targets('large', 'Loan-Portfolio-Large.xlsx', 'Summary')).not.toContain('!Month 01:Month 36');
  }, 60_000);

  it('B7: 36 monthly sheets named M01..M36 graph quickly without phantom sheets', () => {
    // Each month rolls forward from the one before through shared formulas,
    // which SheetJS used to rewrite as M02!, N01!, O01!... inventing sheets.
    const b = new Book('Monthly.xlsx');
    const mname = (m: number) => `M${String(m).padStart(2, '0')}`;
    for (let m = 1; m <= 36; m++) {
      b.sheet(mname(m)).fill('B2:H200', m === 1 ? '=A2' : `=${mname(m - 1)}!H2+B1`);
    }
    b.sheet('Summary').fill('B5:H5', '=SUM(M01:M36!B201)');
    const bytes = toXlsx(b).bytes;
    const wb = parseWorkbookFromBuffer(new Uint8Array(bytes).buffer, 'Monthly.xlsx', 'monthly');
    const sheetNames = new Set(wb.sheets.map((s) => s.sheetName));
    const phantom = wb.sheets.flatMap((s) => s.references.map((r) => r.targetSheet)).filter((t) => !sheetNames.has(t));
    expect([...new Set(phantom)]).toEqual([]);
    const start = performance.now();
    const g = buildGraph([wb], 'graph', new Set(), true, true, 'LR');
    expect(g.nodes).toHaveLength(37);
    expect(performance.now() - start).toBeLessThan(10_000);
  }, 60_000);
});
