// Export links as CSV: one row per formula, quoted where Excel needs it.
import { describe, expect, it } from 'vitest';
import { buildGraph } from '../../src/lib/graph';
import { linksToCsv } from '../../src/lib/linksCsv';
import { parseWorkbookFromBuffer } from '../../src/lib/parser';
import { Book, toXlsx } from '../fixtures/models/xlsx-writer';

function parse(b: Book) {
  return parseWorkbookFromBuffer(new Uint8Array(toXlsx(b).bytes).buffer, b.file, b.file);
}

describe('linksToCsv', () => {
  it('writes one row per formula with both ends and the formula', () => {
    const model = new Book('Model.xlsx');
    model.sheet('Inputs').set('B2', 5);
    model.sheet('Calc').set('C3', '=Inputs!B2*2').set('C4', '=SUM(Inputs!B2:B9)');
    const { nodes, edges } = buildGraph([parse(model)], 'graph', new Set(), false, false, 'LR');
    const lines = linksToCsv(nodes, edges, (k) => k).trimEnd().split('\r\n');
    expect(lines[0]).toBe('Link kind,From workbook,From sheet,Cells read,To workbook,To sheet,Formula cell,Formula');
    expect(lines.slice(1).sort()).toEqual([
      "internal,Model.xlsx,Inputs,B2,Model.xlsx,Calc,C3,Inputs!B2*2",
      "internal,Model.xlsx,Inputs,B2:B9,Model.xlsx,Calc,C4,SUM(Inputs!B2:B9)",
    ]);
  });

  it('quotes commas and quotes, and keeps formulas from running when opened', () => {
    const model = new Book('Model.xlsx');
    model.sheet('Rates, 2026').set('A1', 1).set('A2', 2);
    model.sheet('Out').set('B1', '=IF(\'Rates, 2026\'!A1>0,"yes","no")');
    const { nodes, edges } = buildGraph([parse(model)], 'graph', new Set(), false, false, 'LR');
    const row = linksToCsv(nodes, edges, () => 'Cross-sheet').trimEnd().split('\r\n')[1];
    expect(row).toBe('Cross-sheet,Model.xlsx,"Rates, 2026",A1,Model.xlsx,Out,B1,"IF(\'Rates, 2026\'!A1>0,""yes"",""no"")"');
  });

  it('leaves out hidden workbooks, as the graph does', () => {
    const a = new Book('A.xlsx');
    a.sheet('S').set('A1', '=[B.xlsx]T!A1');
    const b = new Book('B.xlsx');
    b.sheet('T').set('A1', 1).set('A2', '=A1');
    const { nodes, edges } = buildGraph([parse(a), parse(b)], 'graph', new Set(['A.xlsx']), false, false, 'LR');
    expect(linksToCsv(nodes, edges, (k) => k).trimEnd().split('\r\n')).toHaveLength(1);
  });
});

describe('linksToCsv field safety', () => {
  it('keeps a formula that starts with - or + from running when opened', () => {
    const model = new Book('Model.xlsx');
    model.sheet('In').set('A1', 1);
    model.sheet('Out').set('B1', '=-In!A1');
    const { nodes, edges } = buildGraph([parse(model)], 'graph', new Set(), false, false, 'LR');
    expect(linksToCsv(nodes, edges, (k) => k).trimEnd().split('\r\n')[1].endsWith(",B1,'-In!A1")).toBe(true);
  });
});

describe('linksToCsv with a workbook that is not loaded', () => {
  it('leaves the sheet empty rather than naming the file as a sheet', () => {
    const a = new Book('A.xlsx');
    a.sheet('S').set('A1', '=[Rates.xlsx]Inputs!B2');
    const { nodes, edges } = buildGraph([parse(a)], 'graph', new Set(), false, false, 'LR');
    const row = linksToCsv(nodes, edges, (k) => k).trimEnd().split('\r\n')[1].split(',');
    expect(row.slice(1, 3)).toEqual(['Rates.xlsx', '']);
  });
});
