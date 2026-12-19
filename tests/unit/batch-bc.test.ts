import { describe, expect, it } from 'vitest';
import { buildGraph } from '../../src/lib/graph';
import { distinguishingNames } from '../../src/lib/names';
import { parseWorkbookFromBuffer } from '../../src/lib/parser';
import { Book, toXlsx } from '../fixtures/models/xlsx-writer';

function parse(b: Book) {
  return parseWorkbookFromBuffer(new Uint8Array(toXlsx(b).bytes).buffer, b.file, b.file);
}

describe('names that tell apart files', () => {
  it('drops the words most names share', () => {
    const m = distinguishingNames(['TB_DE01_Q3.xlsx', 'TB_UK01_Q3.xlsx', 'TB_ES01_Q2.xlsx', 'TB_DE01_Q3 (1).xlsx', 'Consolidation_Q3.xlsx']);
    expect([...m.values()]).toEqual(['DE01', 'UK01', 'ES01_Q2', 'DE01_Q3 (1)', 'Consolidation']);
    const recon = distinguishingNames(['BS Recon - Accruals Oct 2026 v2.xlsx', 'BS Recon - Accruals Nov 2026 v2.xlsx']);
    expect([...recon.values()]).toEqual(['Oct', 'Nov']);
  });

  it('keeps the whole name when nothing of its own is left', () => {
    const m = distinguishingNames(['Model.xlsx', 'Model (2).xlsx']);
    expect(m.get('Model.xlsx')).toBe('Model');
    expect(m.get('Model (2).xlsx')).toBe('(2)');
    expect([...distinguishingNames(['Budget.xlsx', 'Forecast.xlsx']).values()]).toEqual(['Budget', 'Forecast']);
  });
});

describe('graph of several files', () => {
  const entity = (code: string) => {
    const b = new Book(`TB_${code}_Q3.xlsx`);
    b.sheet('TB').set('A1', 1);
    return parse(b);
  };
  const consol = new Book('Consolidation.xlsx');
  consol.sheet('Input').set('A1', '=[TB_DE01_Q3.xlsx]TB!A1+[TB_UK01_Q3.xlsx]TB!A1+[Missing Prior Year.xlsx]TB!A1').set('A2', '=Rate');
  consol.sheet('Control').set('B1', 0.1);
  consol.name('Rate', 'Control!$B$1');
  const books = [parse(consol), entity('DE01'), entity('UK01')];

  it('marks sheets whose name another workbook uses', () => {
    const nodes = buildGraph(books, 'graph', new Set(), false, false, 'LR').nodes;
    const hint = (id: string) => nodes.find((n) => n.id === id)?.data.nameHint;
    expect(hint('TB_DE01_Q3.xlsx::TB')).toBe('DE01');
    expect(hint('Consolidation.xlsx::Input')).toBeUndefined();
  });

  it('counts a name of a loaded workbook as loaded, not as an external file', () => {
    const nodes = buildGraph(books, 'graph', new Set(), true, true, 'LR').nodes;
    expect(nodes.find((n) => n.data.isNamedRange)?.data.isExternal).toBe(false);
    const external = new Set(nodes.filter((n) => n.data.isExternal).map((n) => n.data.workbookName));
    expect([...external]).toEqual(['Missing Prior Year.xlsx']);
  });

  it('shows link formulas with the file name instead of the link number', () => {
    const input = books[0].sheets.find((s) => s.sheetName === 'Input')!;
    const formulas = input.references.map((r) => r.formula);
    expect(formulas.some((f) => f.includes('[TB_DE01_Q3.xlsx]TB!A1'))).toBe(true);
    expect(formulas.some((f) => f.includes("'[Missing Prior Year.xlsx]TB'!A1"))).toBe(true);
    expect(formulas.every((f) => !/\[\d+\]/.test(f))).toBe(true);
  });
});
