// Circular references as Excel means them: a cell that depends on itself.
// Sheets that read each other on different cells are only a sheet loop.
import { describe, expect, it } from 'vitest';
import { findCircularReferences, groupCircular } from '../../src/lib/circular';
import { buildGraph } from '../../src/lib/graph';
import { detectCycles } from '../../src/lib/pathfinder';
import { parseWorkbookFromBuffer } from '../../src/lib/parser';
import { Book, toXlsx } from '../fixtures/models/xlsx-writer';
import type { WorkbookFile } from '../../src/types';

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

describe('edge cases found in review', () => {
  it('follows a reference that names its own workbook', () => {
    const b = new Book('Self.xlsx');
    b.sheet('A').set('A1', '=[Self.xlsx]B!A1');
    b.sheet('B').set('A1', '=A!A1');
    expect(loops(b)).toHaveLength(1);
  });

  it('leaves a table’s totals row out of its column', () => {
    const b = new Book('Totals.xlsx');
    b.sheet('S').table({ name: 'T', topLeft: 'A1', columns: ['X', 'Y'], rows: [[1, 2], [3, 4]], totalsRow: true }).set('B4', '=SUBTOTAL(109,T[Y])');
    expect(loops(b)).toEqual([]);
  });

  it('reads whole-row ranges', () => {
    const b = new Book('Rows.xlsx');
    b.sheet('S').set('A1', '=SUM(2:2)').set('B2', '=A1');
    expect(loops(b)).toEqual(['S!A1 > S!B2']);
  });

  it('reads only the selected column of another workbook’s table', () => {
    const a = new Book('A.xlsx');
    a.sheet('S').set('A1', '=SUM([B.xlsx]!T[X])').set('A2', '=SUM([B.xlsx]!T[Y])');
    const b = new Book('B.xlsx');
    b.sheet('Data').table({ name: 'T', topLeft: 'A1', columns: ['X', 'Y'], rows: [[1, 0], [2, 0]], calculated: { Y: '=[A.xlsx]S!$A$1' } });
    expect(loops(a, b)).toEqual([]);
  });

  it('gives up on the cross-file check, not the circular list, when reach grows too large', async () => {
    const { MAX_REACH } = await import('../../src/lib/cellGraph');
    const b = new Book('Running.xlsx');
    const n = Math.ceil(Math.sqrt(2 * MAX_REACH)) + 10;
    const s = b.sheet('S');
    s.set('A1', '=[Other.xlsx]X!A1');
    for (let i = 2; i <= n; i++) s.set(`A${i}`, `=A${i - 1}+[Other.xlsx]X!A${i}`);
    s.set('B1', '=B2').set('B2', '=B1');
    const check = parse(b).cellCheck!;
    expect(check.complete).toBe(false);
    expect(check.externalReach.size).toBe(0);
    expect(check.circular).toHaveLength(1);
    expect(findCircularReferences([parse(b)]).unchecked).toEqual(['Running.xlsx']);
  });
});

describe('loopPathIds', () => {
  it('adds the name nodes a loop runs through when names are shown', async () => {
    const { loopPathIds } = await import('../../src/lib/circular');
    const b = new Book('Names.xlsx');
    b.sheet('S').set('A1', '=Other');
    b.sheet('T').set('A1', '=Start');
    b.name('Other', 'T!$A$1');
    b.name('Start', 'S!$A$1');
    const { nodes, edges } = buildGraph([parse(b)], 'graph', new Set(), true, false, 'LR');
    const between = new Set(nodes.filter((n) => n.data.isNamedRange).map((n) => n.id));
    const [group] = groupCircular(findCircularReferences([parse(b)]).circular);
    const ids = loopPathIds(group.nodeIds, edges, between);
    expect(ids.length).toBe(4);
    expect(edges.filter((e) => ids.includes(e.source) && ids.includes(e.target))).toHaveLength(4);
  });
});

describe('more edge cases found in review', () => {
  it('reads a table column named without its table, inside the table', () => {
    const b = new Book('Inside.xlsx');
    b.sheet('S').table({ name: 'T', topLeft: 'A1', columns: ['X'], rows: [[1]] }).set('A2', '=SUM([X])');
    expect(loops(b)).toEqual(['S!A2']);
  });

  it('does not treat ROW(A1) or COLUMN(A1) as reading the cell', () => {
    const b = new Book('Row.xlsx');
    b.sheet('S').set('A1', '=ROW(A1)').set('B1', '=COLUMN(B1)+ROWS(B1:B9)');
    expect(loops(b)).toEqual([]);
  });

  it('follows every target of another workbook’s name', () => {
    const a = new Book('A.xlsx');
    a.sheet('S').set('A1', '=SUM([B.xlsx]!Both)');
    const b = new Book('B.xlsx');
    b.sheet('First').set('A1', 1);
    b.sheet('Second').set('A1', '=[A.xlsx]S!A1');
    b.name('Both', 'First!$A$1,Second!$A$1');
    expect(loops(a, b)).toHaveLength(1);
  });

  it('links an array formula’s output cells to the formula', () => {
    const b = new Book('Array.xlsx');
    b.sheet('S').set('B1', 1).set('B2', '=A2');
    const wb = parse(b);
    // An array formula over A1:A2, as SheetJS reads one: the formula and its range on the first cell
    const deps = [
      { sheet: 'S', cell: 'A1', reads: [{ sheet: 'S', range: 'B1:B2' }], external: [], output: 'A1:A2' },
      { sheet: 'S', cell: 'B2', reads: [{ sheet: 'S', range: 'A2' }], external: [] },
    ];
    return import('../../src/lib/cellGraph').then(({ analyzeCells }) => {
      expect(analyzeCells(deps).circular).toHaveLength(1);
      expect(wb.cellCheck).toBeDefined();
    });
  });

  it('indexes reads between workbooks instead of scanning every cell', () => {
    const n = 4000;
    const a = new Book('A.xlsx');
    const b = new Book('B.xlsx');
    const sa = a.sheet('S');
    const sb = b.sheet('S');
    for (let i = 1; i <= n; i++) {
      sa.set(`A${i}`, `=[B.xlsx]S!C${i}`).set(`C${i}`, i);
      sb.set(`A${i}`, `=[A.xlsx]S!C${i}`).set(`C${i}`, i);
    }
    const books = [parse(a), parse(b)];
    const start = performance.now();
    expect(findCircularReferences(books).circular).toEqual([]);
    expect(performance.now() - start).toBeLessThan(2000);
  });
});

describe('3D references into another workbook', () => {
  it('reads every sheet of the span in the loaded workbook, not just its two ends', () => {
    const summary = new Book('Summary.xlsx');
    summary.sheet('S').set('B2', '=SUM([Data.xlsx]Jan:Mar!A1)');
    const data = new Book('Data.xlsx');
    data.sheet('Jan').set('A1', 1);
    data.sheet('Feb').set('A1', '=[Summary.xlsx]S!B2/12');
    data.sheet('Mar').set('A1', 3);
    expect(loops(summary, data)).toEqual(['S!B2 > [Data.xlsx]Feb!A1']);
  });
});

describe('large cross-file reads', () => {
  it('handles a whole-column read over 140,000 cells that read another file', () => {
    const n = 140_000;
    const book = (name: string, cellCheck: NonNullable<WorkbookFile['cellCheck']>): WorkbookFile =>
      ({ id: name, name, originalName: name, sheets: [], namedRanges: [], tables: [], cellCheck });
    const reads = Array.from({ length: n }, (_, i) => ({ sheet: 'S', cell: `A${i + 1}`, workbook: 'C.xlsx', targetSheet: 'S', range: 'A1' }));
    const b = book('B.xlsx', { circular: [], externalReads: reads, externalReach: new Map(reads.map((r, i) => [`s\u0000${r.cell}`, [i]])), complete: true });
    const a = book('A.xlsx', { circular: [], externalReads: [{ sheet: 'S', cell: 'A1', workbook: 'B.xlsx', targetSheet: 'S', range: 'A:A' }], externalReach: new Map(), complete: true });
    expect(() => findCircularReferences([a, b])).not.toThrow();
  });
});

describe('wide sheets', () => {
  it('looks up a one-cell read without walking every column', async () => {
    const { analyzeCells } = await import('../../src/lib/cellGraph');
    const { colLetters } = { colLetters: (n: number) => { let s = ''; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; } };
    const deps = Array.from({ length: 16_000 }, (_, i) => ({ sheet: 'S', cell: `${colLetters(i + 1)}1`, reads: [{ sheet: 'S', range: `${colLetters(i + 1)}2` }], external: [] }));
    const start = performance.now();
    expect(analyzeCells(deps).complete).toBe(true);
    expect(performance.now() - start).toBeLessThan(500);
  });
});

describe('oversized array formulas', () => {
  it('marks the check incomplete when an output is too big to place', async () => {
    const { analyzeCells } = await import('../../src/lib/cellGraph');
    const check = analyzeCells([{ sheet: 'S', cell: 'A1', reads: [{ sheet: 'S', range: 'B1:B10001' }], external: [], output: 'A1:A10001' }]);
    expect(check.complete).toBe(false);
  });
});

describe('names that point into a third workbook', () => {
  it('follows another workbook’s name to the workbook it points at', () => {
    const plan = new Book('Plan.xlsx');
    plan.sheet('P').set('B2', '=[Hub.xlsx]!Rate*2');
    const hub = new Book('Hub.xlsx');
    hub.sheet('H').set('A1', 1);
    hub.name('Rate', '[Rates.xlsx]R!$C$3');
    const rates = new Book('Rates.xlsx');
    rates.sheet('R').set('C3', '=[Plan.xlsx]P!B2/2');
    expect(loops(plan, hub, rates)).toEqual(['P!B2 > [Rates.xlsx]R!C3']);

    const flat = new Book('Rates.xlsx');
    flat.sheet('R').set('C3', 0.05).set('C4', '=[Plan.xlsx]P!B2/2');
    expect(loops(plan, hub, flat)).toEqual([]);
  });
});
