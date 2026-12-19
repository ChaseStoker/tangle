// Circular references as Excel means them: a cell that depends on itself.
// Sheets that read each other on different cells are only a sheet loop.
import { describe, expect, it } from 'vitest';
import { findCircularReferences, groupCircular } from '../../src/lib/circular';
import { buildGraph } from '../../src/lib/graph';
import { detectCycles } from '../../src/lib/pathfinder';
import { parseWorkbookFromBuffer } from '../../src/lib/parser';
import { Book, toXlsx } from '../fixtures/models/xlsx-writer';

function parse(b: Book) {
  return parseWorkbookFromBuffer(new Uint8Array(toXlsx(b).bytes).buffer, b.file, b.file);
}

function loops(...books: Book[]) {
  return findCircularReferences(books.map(parse)).circular.map((c) =>
    c.cells.map((x) => `${x.workbook === books[0].file ? '' : `[${x.workbook}]`}${x.sheet}!${x.cell}`).join(' > '));
}

function sheetLoops(...books: Book[]) {
  return detectCycles(buildGraph(books.map(parse), 'graph', new Set(), false, false, 'LR').edges).length;
}

describe('cell-level circular references', () => {
  it('finds a loop of cells on one sheet, which no sheet loop shows', () => {
    const b = new Book('Payroll.xlsx');
    b.sheet('Mike').set('D4', 1).set('B5', 2).set('D5', '=D4+B5+D6').set('D6', '=D5');
    expect(loops(b)).toEqual(['Mike!D5 > Mike!D6']);
    expect(sheetLoops(b)).toBe(0);
  });

  it('does not call two sheets that read different cells of each other circular', () => {
    const b = new Book('Pack.xlsx');
    b.sheet('Summary').set('B3', '=SUM(S001!B5:B9)').set('B4', 7);
    b.sheet('S001').set('B5', 1).set('B6', '=B5/Summary!$B$4');
    expect(loops(b)).toEqual([]);
    expect(sheetLoops(b)).toBe(1);
  });

  it('finds a loop across sheets', () => {
    const b = new Book('Model.xlsx');
    b.sheet('Debt').set('E12', '=Model!C20*0.05');
    b.sheet('Model').set('C18', 100).set('C19', '=Debt!E12').set('C20', '=C18-C19');
    expect(loops(b)).toEqual(['Debt!E12 > Model!C20 > Model!C19']);
  });

  it('follows names and ranges, including a total that sums itself', () => {
    const b = new Book('Totals.xlsx');
    b.sheet('S').set('A1', 1).set('A2', 2).set('A10', '=SUM(Block)');
    b.name('Block', 'S!$A$1:$A$10');
    expect(loops(b)).toEqual(['S!A10']);
  });

  it('finds a loop across workbooks, and only when cells close it', () => {
    const merger = new Book('Merger.xlsx');
    merger.sheet('Deal').set('B4', '=[LBO.xlsx]Returns!C9*2').set('B5', 3);
    const lbo = new Book('LBO.xlsx');
    lbo.sheet('Returns').set('C8', '=C9+1').set('C9', '=[Merger.xlsx]Deal!B4/3');
    expect(loops(merger, lbo)).toEqual(['Deal!B4 > [LBO.xlsx]Returns!C9']);
    expect(findCircularReferences([merger, lbo].map(parse)).circular[0].crossFile).toBe(true);

    const lbo2 = new Book('LBO.xlsx');
    lbo2.sheet('Returns').set('C9', 5).set('C10', '=[Merger.xlsx]Deal!B4/3');
    expect(loops(merger, lbo2)).toEqual([]);
    expect(sheetLoops(merger, lbo2)).toBe(1);
  });

  it('reads a structured reference as the cells it names', () => {
    const b = new Book('Loans.xlsx');
    b.sheet('Tape').table({
      name: 'Loans', topLeft: 'A1', columns: ['Balance', 'Rate', 'Payment', 'Share'],
      rows: [[100, 0.05, null, null], [200, 0.06, null, null]],
      calculated: { Payment: '=Loans[[#This Row],[Balance]]*[@Rate]', Share: '=[@Payment]/SUM(Loans[Payment])' },
    });
    b.sheet('Report').set('A1', '=SUM(Loans[Payment])');
    expect(loops(b)).toEqual([]);

    const c = new Book('Self.xlsx');
    c.sheet('Tape').table({ name: 'T', topLeft: 'A1', columns: ['X', 'Total'], rows: [[1, '=SUM(T[Total])']] });
    expect(loops(c)).toEqual(['Tape!B2']);
  });
});

describe('circular reference labels', () => {
  it('names a sheet or workbook only where it changes, and groups loops through the same sheets', () => {
    const b = new Book('LBO.xlsx');
    b.sheet('Debt Schedule')
      .set('E6', '=E9*0.05').set('E9', '=E8').set('E8', '=E6+1')
      .set('F6', '=F9*0.05').set('F9', '=F8').set('F8', '=F6+1');
    const groups = groupCircular(findCircularReferences([parse(b)]).circular);
    expect(groups).toEqual([{ label: "'Debt Schedule'!E6 → E9 → E8 → E6", nodeIds: ['LBO.xlsx::Debt Schedule'], crossFile: false, more: 1 }]);
  });
});
