import { describe, expect, it } from 'vitest';
import { buildGraph } from '../../src/lib/graph';
import { parseWorkbookFromBuffer } from '../../src/lib/parser';
import { Book, toXlsx } from '../fixtures/models/xlsx-writer';

function parse(b: Book) {
  return parseWorkbookFromBuffer(new Uint8Array(toXlsx(b).bytes).buffer, b.file, 'id');
}

function targets(wb: ReturnType<typeof parse>, sheetName: string) {
  const sheet = wb.sheets.find((s) => s.sheetName === sheetName)!;
  return sheet.references.map((r) => `${r.namedRangeName ?? ''}@${r.namedRangeScopeSheet ?? ''}->${r.targetSheet}`).sort();
}

describe('names defined by formulas (B2)', () => {
  const b = new Book('Model.xlsx');
  b.sheet('Data').set('A1', 1).set('B1', 2);
  b.sheet('Lookup').set('A1', 1);
  b.sheet('Report').set('A1', '=SUM(Dynamic)').set('A2', '=A1*Rate').set('A3', '=Pair');
  b.name('Dynamic', 'OFFSET(Data!$A$1,0,0,COUNTA(Data!$A:$A),1)');
  b.name('Rate', '0.035');
  b.name('Pair', 'Data!$B$1+Lookup!$A$1');
  const wb = parse(b);

  it('records every sheet the formula reads', () => {
    expect(wb.namedRanges.find((n) => n.name === 'Pair')?.targets).toEqual([
      { targetWorkbook: null, targetSheet: 'Data', cells: '$B$1' },
      { targetWorkbook: null, targetSheet: 'Lookup', cells: '$A$1' },
    ]);
    expect(wb.namedRanges.find((n) => n.name === 'Dynamic')).toMatchObject({ targetSheet: 'Data', cells: '$A$1, $A:$A', formula: true });
  });

  it('links a formula that uses the name to each of those sheets', () => {
    expect(targets(wb, 'Report')).toEqual(['Dynamic@->Data', 'Pair@->Data', 'Pair@->Lookup']);
  });

  it('gives a constant no reference and the graph no invented sheet', () => {
    const ids = buildGraph([wb], 'graph', new Set(), true, true, 'LR').nodes.map((n) => n.id).sort();
    expect(ids).toEqual(['Model.xlsx::Data', 'Model.xlsx::Lookup', 'Model.xlsx::Report', '[nr]Model.xlsx::Dynamic', '[nr]Model.xlsx::Pair']);
  });

  it('shows a formula name by its definition', () => {
    const node = buildGraph([wb], 'graph', new Set(), true, true, 'LR').nodes.find((n) => n.id === '[nr]Model.xlsx::Dynamic');
    expect(node?.data.namedRangeRef).toBe('=OFFSET(Data!$A$1,0,0,COUNTA(Data!$A:$A),1)');
  });
});

describe('sheet-scoped names (B3)', () => {
  const b = new Book('Plan.xlsx');
  b.sheet('Inputs').set('B1', 0.1).set('B2', 0.2);
  b.sheet('Jan').set('B2', 1).set('C5', '=Rate*Month');
  b.sheet('Feb').set('B2', 2).set('C5', '=Rate*Month');
  b.sheet('Summary').set('A1', '=Rate').set('A2', '=Jan!Month+Feb!Month');
  b.name('Rate', 'Inputs!$B$1');
  b.name('Rate', 'Inputs!$B$2', { scope: 'Feb' });
  b.name('Month', 'Jan!$B$2', { scope: 'Jan' });
  b.name('Month', 'Feb!$B$2', { scope: 'Feb' });
  const wb = parse(b);

  it("uses the sheet's own name, which here points back at the sheet", () => {
    expect(targets(wb, 'Jan')).toEqual(['Rate@->Inputs']);
    expect(targets(wb, 'Feb')).toEqual(['Rate@Feb->Inputs']);
    expect(wb.sheets.find((s) => s.sheetName === 'Jan')!.workload.withinSheetRefs).toBe(1);
  });

  it('uses the workbook name on a sheet without its own, and follows Sheet!Name', () => {
    expect(targets(wb, 'Summary')).toEqual(['Month@Feb->Feb', 'Month@Jan->Jan', 'Rate@->Inputs']);
  });

  it('gives each scope its own name node', () => {
    const g = buildGraph([wb], 'graph', new Set(), true, true, 'LR');
    const nr = g.nodes.filter((n) => n.data.isNamedRange).map((n) => n.id).sort();
    expect(nr).toEqual(['[nr]Plan.xlsx::Feb!Month', '[nr]Plan.xlsx::Feb!Rate', '[nr]Plan.xlsx::Jan!Month', '[nr]Plan.xlsx::Rate']);
    const febRate = g.nodes.find((n) => n.id === '[nr]Plan.xlsx::Feb!Rate')!;
    expect(febRate.data).toMatchObject({ namedRangeScope: 'sheet', namedRangeScopeSheet: 'Feb', namedRangeRef: 'Inputs!$B$2' });
  });
});

describe('name spellings and workbook qualifiers', () => {
  const b = new Book('Model.xlsx');
  b.sheet('Data').set('B1', 1).set('C1', 2);
  b.sheet('Report').set('A1', '=TaxİRate').set('A2', '=Model.xlsx!Rate').set('A3', "='Model.xlsx'!Rate");
  b.sheet('Local').set('A1', '=Model.xlsx!Rate');
  b.name('TaxİRate', 'Data!$B$1');
  b.name('Rate', 'Data!$C$1');
  b.name('Rate', 'Local!$A$9', { scope: 'Local' });
  const wb = parse(b);

  it('matches a name with letters that change when lower-cased', () => {
    expect(wb.sheets.find((s) => s.sheetName === 'Report')!.references.filter((r) => r.sourceCell === 'A1').map((r) => r.namedRangeName)).toContain('TaxİRate');
  });

  it('resolves Book.xlsx!Name to the workbook name, even on a sheet with its own', () => {
    const refs = (sheet: string) => wb.sheets.find((s) => s.sheetName === sheet)!.references.filter((r) => r.namedRangeName === 'Rate');
    expect(refs('Report').map((r) => `${r.sourceCell}->${r.targetSheet}`).sort()).toEqual(['A2->Data', 'A3->Data']);
    expect(refs('Local').map((r) => `${r.namedRangeScopeSheet ?? ''}->${r.targetSheet}`)).toEqual(['->Data']);
  });
});
