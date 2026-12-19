// Links the user review (2026-12-18) found missing or invented: tables in
// other workbooks, names built on names, INDIRECT, #REF! and in-sheet counts.
import { describe, expect, it } from 'vitest';
import { buildGraph } from '../../src/lib/graph';
import { parseWorkbookFromBuffer } from '../../src/lib/parser';
import { Book, toXlsx } from '../fixtures/models/xlsx-writer';

function parse(b: Book) {
  return parseWorkbookFromBuffer(new Uint8Array(toXlsx(b).bytes).buffer, b.file, b.file);
}

function sheetOf(wb: ReturnType<typeof parse>, name: string) {
  return wb.sheets.find((s) => s.sheetName === name)!;
}

/** Sheet-to-sheet links of the built graph, as "source -> target". */
function links(books: Book[], names = false, tables = false) {
  const { edges } = buildGraph(books.map(parse), 'graph', new Set(), names, tables, 'LR');
  return edges.map((e) => `${e.source} -> ${e.target}`).sort();
}

describe('tables in another workbook: [1]!Table[Col]', () => {
  const dim = new Book('Dim.xlsx');
  dim.sheet('Stores').table({ name: 'Stores', topLeft: 'A1', columns: ['Id', 'Region'], rows: [[1, 'N'], [2, 'S']] });
  const report = new Book('Report.xlsx');
  report.sheet('Summary')
    .set('A1', '=COUNTA([Dim.xlsx]!Stores[Id])')
    .set('A2', '=XLOOKUP(1,[Dim.xlsx]!Stores[Id],[Dim.xlsx]!Stores[[#Data],[Region]])');

  it('records the reference against the other workbook', () => {
    const refs = sheetOf(parse(report), 'Summary').references;
    expect(refs.map((r) => `${r.targetWorkbook}|${r.tableName}`)).toEqual(['Dim.xlsx|Stores', 'Dim.xlsx|Stores']);
    expect(sheetOf(parse(report), 'Summary').workload.crossFileRefs).toBe(2);
  });

  it('links the table’s sheet when that workbook is loaded', () => {
    expect(links([dim, report])).toEqual(['Dim.xlsx::Stores -> Report.xlsx::Summary']);
  });

  it('puts the table node in the workbook that owns it', () => {
    const { nodes } = buildGraph([dim, report].map(parse), 'graph', new Set(), false, true, 'LR');
    expect(nodes.map((n) => n.id)).toContain('[table]Dim.xlsx::Stores');
    expect(nodes.map((n) => n.id)).not.toContain('[table]Report.xlsx::Stores');
  });
});

describe('names built on other names', () => {
  const rates = new Book('Rates.xlsx');
  rates.sheet('Base').set('B2', 500);
  rates.name('BaseRate_Total', 'Base!$B$2');
  const engine = new Book('Engine.xlsx');
  engine.sheet('Control').set('B1', 0.05).set('B2', 0.1);
  engine.sheet('Calc')
    .set('A1', '=Base*2')
    .set('A2', '=TotalLoad')
    .set('A3', '=RatePremium(1,2)');
  engine.name('Base', '[Rates.xlsx]!BaseRate_Total');
  engine.name('OffBal', 'Control!$B$1');
  engine.name('ExpenseLoad', 'Control!$B$2');
  engine.name('TotalLoad', 'OffBal*(1+ExpenseLoad)');
  engine.name('RatePremium', '_xlfn.LAMBDA(_xlpm.x,_xlpm.y,_xlpm.x*Base*TotalLoad)');

  it('follows a name defined as another workbook’s name', () => {
    expect(links([rates, engine])).toContain('Rates.xlsx::Base -> Engine.xlsx::Calc');
  });

  it('follows names defined through other names', () => {
    const calc = sheetOf(parse(engine), 'Calc').references.filter((r) => r.sourceCell === 'A2');
    expect(calc.map((r) => r.targetSheet)).toEqual(['Control']);
  });

  it('follows a LAMBDA name called like a function', () => {
    const calc = sheetOf(parse(engine), 'Calc').references.filter((r) => r.sourceCell === 'A3');
    expect(calc.map((r) => `${r.targetWorkbook ?? ''}|${r.targetSheet || r.remoteName}`).sort()).toEqual(['Rates.xlsx|BaseRate_Total', '|Control']);
  });

  it('stops at a name that refers to itself', () => {
    const b = new Book('Loop.xlsx');
    b.sheet('S').set('A1', 1).set('A2', '=A');
    b.sheet('T').set('A1', 1);
    b.name('A', 'B+T!$A$1');
    b.name('B', 'A+1');
    expect(sheetOf(parse(b), 'S').references.map((r) => r.targetSheet)).toEqual(['T']);
  });
});

describe('INDIRECT', () => {
  const b = new Book('Plan.xlsx');
  b.sheet('Plant 1').set('B4', 1);
  b.sheet('Control').set('A1', 'Plant 1');
  b.sheet('View')
    .set('A1', '=INDIRECT("\'Plant 1\'!B4")')
    .set('A2', '=INDIRECT("\'"&Control!A1&"\'!B4")')
    .set('A3', '=INDIRECT("\'[Forecast.xlsx]Demand\'!E2:E9")');
  const view = sheetOf(parse(b), 'View');

  it('links a fixed text address', () => {
    expect(view.references.filter((r) => r.sourceCell === 'A1').map((r) => r.targetSheet)).toEqual(['Plant 1']);
    expect(view.references.filter((r) => r.sourceCell === 'A3').map((r) => `${r.targetWorkbook}|${r.targetSheet}`)).toEqual(['Forecast.xlsx|Demand']);
  });

  it('counts an address built at run time as untraced', () => {
    expect(view.workload.indirectRefs).toBe(1);
  });
});

describe('#REF!', () => {
  const b = new Book('Books.xlsx');
  b.sheet('Mar').set('B15', '=300+#REF!B4').set('B16', '=#REF!').set('B17', "='Summary'!#REF!");
  b.sheet('Summary').set('A1', 1);
  b.name('Broken', '#REF!$A$1');
  const wb = parse(b);

  it('is not a sheet called REF', () => {
    expect(sheetOf(wb, 'Mar').references.map((r) => r.targetSheet)).not.toContain('REF');
    expect(buildGraph([wb], 'graph', new Set(), true, true, 'LR').nodes.map((n) => n.id).join()).not.toMatch(/REF/);
  });

  it('is counted as a broken reference on the sheet', () => {
    expect(sheetOf(wb, 'Mar').workload.brokenRefs).toBe(3);
  });
});

describe('references within the sheet', () => {
  it('counts plain A1 references', () => {
    const b = new Book('Plain.xlsx');
    b.sheet('BS').set('B3', 1).set('B4', 2).set('B6', '=SUM(B3:B5)').set('B7', '=B6*$C$1+Other!A1').set('B8', '=ROUND(B7,2)');
    b.sheet('Other').set('A1', 1);
    expect(sheetOf(parse(b), 'BS').workload.withinSheetRefs).toBe(4);
  });

  it('does not count names, functions or text that look like cells', () => {
    const b = new Book('Names.xlsx');
    b.sheet('S').set('A1', 1).set('A2', '=LOG10(A1)+"B2"+ATAN2(1,1)+Tbl[Col]');
    b.sheet('T').table({ name: 'Tbl', topLeft: 'A1', columns: ['Col'], rows: [[1]] });
    expect(sheetOf(parse(b), 'S').workload.withinSheetRefs).toBe(1);
  });
});

describe('edge cases found in review', () => {
  it('follows a name built on a name whose target is a range', () => {
    const b = new Book('Chain.xlsx');
    b.sheet('Data').set('A1', 1);
    b.sheet('Out').set('A1', '=Total');
    b.name('Subtotal', 'SUM(Data!$A$1:$A$10)');
    b.name('Total', 'Subtotal*2');
    expect(sheetOf(parse(b), 'Out').references.map((r) => r.targetSheet)).toEqual(['Data']);
  });

  it('links another workbook’s table whatever its casing', () => {
    const dim = new Book('Dim.xlsx');
    dim.sheet('Stores').table({ name: 'Stores', topLeft: 'A1', columns: ['Id'], rows: [[1]] });
    const report = new Book('Report.xlsx');
    report.sheet('Summary').set('A1', '=COUNTA([Dim.xlsx]!stores[Id])');
    const { nodes } = buildGraph([dim, report].map(parse), 'graph', new Set(), false, true, 'LR');
    expect(nodes.map((n) => n.id).filter((id) => id.startsWith('[table]'))).toEqual(['[table]Dim.xlsx::Stores']);
  });

  it('does not read a LAMBDA parameter as a workbook name', () => {
    const b = new Book('Lambda.xlsx');
    b.sheet('Inputs').set('A1', 0.05);
    b.sheet('Calc').set('A1', '=Fn(2)');
    b.name('Rate', 'Inputs!$A$1');
    b.name('Fn', '_xlfn.LAMBDA(_xlpm.Rate,_xlpm.Rate*2)');
    expect(sheetOf(parse(b), 'Calc').references.map((r) => r.targetSheet)).toEqual([]);
  });

  it('keeps the valid targets of a name that also holds #REF!', () => {
    const b = new Book('Fallback.xlsx');
    b.sheet('Data').set('A1', 1);
    b.sheet('Out').set('A1', '=Fallback');
    b.name('Fallback', 'IFERROR(#REF!,Data!$A$1)');
    expect(sheetOf(parse(b), 'Out').references.map((r) => r.targetSheet)).toEqual(['Data']);
  });

  it('reads a lower-case INDIRECT address', () => {
    const b = new Book('Lower.xlsx');
    b.sheet('Data').set('A1', 1);
    b.sheet('View').set('A1', '=INDIRECT("Data!a1")');
    const refs = sheetOf(parse(b), 'View').references;
    expect(refs.map((r) => `${r.targetSheet}!${r.cells.join(',')}`)).toEqual(['Data!A1']);
  });
});

describe('INDIRECT in R1C1 style', () => {
  it('counts it as untraced instead of guessing an A1 address', () => {
    const b = new Book('R1C1.xlsx');
    b.sheet('Data').set('A1', 1);
    b.sheet('View').set('A1', '=INDIRECT("Data!R1C1",FALSE)').set('A2', '=INDIRECT("Data!A1",TRUE)');
    const view = sheetOf(parse(b), 'View');
    expect(view.workload.indirectRefs).toBe(1);
    expect(view.references.map((r) => `${r.sourceCell} ${r.targetSheet}!${r.cells.join(',')}`)).toEqual(['A2 Data!A1']);
  });
});

describe('more review edge cases', () => {
  it('keeps an INDIRECT address apart from a reference before it', () => {
    const b = new Book('Ind.xlsx');
    b.sheet('Data').set('A1', 1);
    b.sheet('View').set('B1', 2).set('A1', '=INDIRECT("Data!A1")+B1');
    expect(sheetOf(parse(b), 'View').references.map((r) => r.targetSheet)).toEqual(['Data']);
  });

  it('keeps the reads of a computed ROWS argument', () => {
    const b = new Book('Rows.xlsx');
    b.sheet('Data').set('A1', 1);
    b.sheet('S').set('A1', '=ROWS(Data!A1+1)').set('A2', '=ROWS(Data!A1:A9)');
    expect(sheetOf(parse(b), 'S').references.map((r) => `${r.sourceCell} ${r.targetSheet}`)).toEqual(['A1 Data']);
  });
});
