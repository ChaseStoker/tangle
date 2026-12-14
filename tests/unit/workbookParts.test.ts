import type * as XLSX from 'xlsx';
import { describe, expect, it } from 'vitest';
import { WorkbookParts, readExternalLinks, readTables, repairSharedFormulas, shiftFormula, splitSheetRef } from '../../src/lib/workbookParts';

/** A workbook object carrying only the zip parts, the way SheetJS exposes them with bookFiles. */
function fakeBook(files: Record<string, string>): XLSX.WorkBook {
  return { SheetNames: [], Sheets: {}, files } as unknown as XLSX.WorkBook;
}

const WB_XML = `<workbook xmlns:r="r"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Q1" sheetId="2" r:id="rId2"/></sheets>
<externalReferences><externalReference r:id="rId4"/><externalReference r:id="rId3"/></externalReferences></workbook>`;
const WB_RELS = `<Relationships>
<Relationship Id="rId1" Type="x/worksheet" Target="worksheets/sheet1.xml"/>
<Relationship Id="rId2" Type="x/worksheet" Target="/xl/worksheets/sheet2.xml"/>
<Relationship Id="rId3" Type="x/externalLink" Target="externalLinks/externalLink1.xml"/>
<Relationship Id="rId4" Type="x/externalLink" Target="externalLinks/externalLink2.xml"/></Relationships>`;

describe('shiftFormula', () => {
  it('shifts relative cells and leaves anchored parts alone', () => {
    expect(shiftFormula('A1+$B2+C$3+$D$4', 1, 2)).toBe('B3+$B4+D$3+$D$4');
  });

  it('never shifts sheet names that look like cells', () => {
    expect(shiftFormula('SUM(Q1:Q4!C12)-C12', 1, 0)).toBe('SUM(Q1:Q4!D12)-D12');
    expect(shiftFormula('M01!H2+FY24!A1', 0, 1)).toBe('M01!H3+FY24!A2');
    expect(shiftFormula("'Q1'!A1+'M 01:M 36'!B2", 1, 1)).toBe("'Q1'!B2+'M 01:M 36'!C3");
    expect(shiftFormula('[1]Q1!A1+[1]!Total', 0, 1)).toBe('[1]Q1!A2+[1]!Total');
  });

  it('leaves text, functions, names and structured references alone', () => {
    expect(shiftFormula('IF(A1="B2",LOG10(B1),GL[Amount])', 1, 1)).toBe('IF(B2="B2",LOG10(C2),GL[Amount])');
    expect(shiftFormula('T[[#This Row],[A1]]+Rate1', 1, 1)).toBe('T[[#This Row],[A1]]+Rate1');
  });

  it('shifts whole-column and whole-row ranges', () => {
    expect(shiftFormula('SUM(B:B)+SUM($C:D)+SUM(2:3)', 1, 1)).toBe('SUM(C:C)+SUM($C:E)+SUM(3:4)');
  });
});

describe('splitSheetRef', () => {
  it('splits local, quoted and external references', () => {
    expect(splitSheetRef("'IBNR Summary'!$E$15")).toEqual({ workbook: null, sheet: 'IBNR Summary', cells: '$E$15' });
    expect(splitSheetRef('[2]Control!$B$5')).toEqual({ workbook: '2', sheet: 'Control', cells: '$B$5' });
    expect(splitSheetRef("'[2]Capex Plan'!$B$10")).toEqual({ workbook: '2', sheet: 'Capex Plan', cells: '$B$10' });
    expect(splitSheetRef("'Shareholders'' Equity'!A1:B2")).toEqual({ workbook: null, sheet: "Shareholders' Equity", cells: 'A1:B2' });
  });

  it('returns null for formulas', () => {
    expect(splitSheetRef('YEAR([2]Control!$B$3)')).toBeNull();
    expect(splitSheetRef('OFFSET(Ledger!$A$2,0,0,10)')).toBeNull();
  });
});

describe('readExternalLinks', () => {
  it('numbers links in externalReference order and reads cached names', () => {
    const parts = new WorkbookParts(fakeBook({
      'xl/workbook.xml': WB_XML,
      'xl/_rels/workbook.xml.rels': WB_RELS,
      'xl/externalLinks/externalLink1.xml': '<externalLink><externalBook r:id="rId1"><sheetNames><sheetName val="Q1"/></sheetNames></externalBook></externalLink>',
      'xl/externalLinks/_rels/externalLink1.xml.rels': '<Relationships><Relationship Id="rId1" Type="x" Target="file:///C:/Models/Second%20Book.xlsx" TargetMode="External"/></Relationships>',
      'xl/externalLinks/externalLink2.xml': `<externalLink><externalBook r:id="rId1"><sheetNames><sheetName val="IBNR Summary"/></sheetNames>
        <definedNames><definedName name="TotalIBNR" refersTo="='IBNR Summary'!$E$15"/><definedName name="Local" refersTo="=Sheet1!$A$1" sheetId="0"/></definedNames></externalBook></externalLink>`,
      'xl/externalLinks/_rels/externalLink2.xml.rels': '<Relationships><Relationship Id="rId1" Type="x" Target="First.xlsx" TargetMode="External"/></Relationships>',
    }));
    const links = readExternalLinks(parts);
    expect(links.get('1')?.file).toBe('First.xlsx');
    expect(links.get('1')?.names.get('totalibnr')).toEqual({ sheet: 'IBNR Summary', cells: '$E$15' });
    expect(links.get('1')?.names.has('local')).toBe(false);
    expect(links.get('2')).toMatchObject({ file: 'Second Book.xlsx', sheetNames: ['Q1'] });
  });

  it('reads past twenty links', () => {
    const files: Record<string, string> = {};
    for (let i = 1; i <= 25; i++) {
      files[`xl/externalLinks/externalLink${i}.xml`] = '<externalLink><externalBook r:id="rId1"/></externalLink>';
      files[`xl/externalLinks/_rels/externalLink${i}.xml.rels`] = `<Relationships><Relationship Id="rId1" Target="Book${i}.xlsx" TargetMode="External"/></Relationships>`;
    }
    expect(readExternalLinks(new WorkbookParts(fakeBook(files))).get('25')?.file).toBe('Book25.xlsx');
  });
});

describe('readTables', () => {
  it('reads table parts through the worksheet relationships', () => {
    const parts = new WorkbookParts(fakeBook({
      'xl/workbook.xml': WB_XML,
      'xl/_rels/workbook.xml.rels': WB_RELS,
      'xl/worksheets/_rels/sheet1.xml.rels': '<Relationships><Relationship Id="rId1" Type="http://x/relationships/table" Target="../tables/table3.xml"/></Relationships>',
      'xl/tables/table3.xml': '<table id="3" name="Table3" displayName="GL" ref="A1:C9"><tableColumns count="2"><tableColumn id="1" name="Amount"/><tableColumn id="2" name="R&amp;D"/></tableColumns></table>',
    }));
    expect(readTables(parts, ['Data', 'Q1'])).toEqual([
      { name: 'GL', ref: 'A1:C9', targetSheet: 'Data', cells: 'A1:C9', columns: ['Amount', 'R&D'] },
    ]);
  });
});

describe('repairSharedFormulas', () => {
  it('re-expands shared formulas that mention cell-like sheet names', () => {
    const parts = new WorkbookParts(fakeBook({
      'xl/worksheets/sheet1.xml': '<worksheet><sheetData><row r="15">' +
        '<c r="C15"><f t="shared" ref="C15:E15" si="0">SUM(Q1:Q4!C12)-C12</f><v>0</v></c>' +
        '<c r="D15"><f t="shared" si="0"/><v>0</v></c><c r="E15" s="1"><f t="shared" si="0"/><v>0</v></c>' +
        '<c r="F15"><f t="shared" ref="F15:G15" si="1">A1+B1</f><v>0</v></c><c r="G15"><f t="shared" si="1"/><v>0</v></c>' +
        '</row></sheetData></worksheet>',
    }));
    const sheet = {
      C15: { t: 'n', f: 'SUM(Q1:Q4!C12)-C12' },
      D15: { t: 'n', f: 'SUM(R1:R4!D12)-D12' },
      E15: { t: 'n', f: 'SUM(S1:S4!E12)-E12' },
      F15: { t: 'n', f: 'A1+B1' },
      G15: { t: 'n', f: 'untouched' },
    } as unknown as XLSX.WorkSheet;
    repairSharedFormulas(parts, 'xl/worksheets/sheet1.xml', sheet, ['Q1', 'Q4']);
    expect((sheet.D15 as XLSX.CellObject).f).toBe('SUM(Q1:Q4!D12)-D12');
    expect((sheet.E15 as XLSX.CellObject).f).toBe('SUM(Q1:Q4!E12)-E12');
    // groups that mention no such sheet keep SheetJS's expansion
    expect((sheet.G15 as XLSX.CellObject).f).toBe('untouched');
  });
});
