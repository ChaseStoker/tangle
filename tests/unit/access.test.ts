import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { ddlTargets, domainSources, odbcLabel, parseAccessFromBuffer, readQuery, sqlSources, type QueryRow } from '../../src/lib/accessParser';
import { buildGraph } from '../../src/lib/graph';
import { isSupportedFile, parseFileFromBuffer } from '../../src/lib/importFile';
import { parseWorkbookFromBuffer } from '../../src/lib/parser';
import type { ParsedSheet, WorkbookFile } from '../../src/types';

// The Access databases in tests/fixtures/access (see README.md there).
// tests/golden/access.txt records every object, reference and rebuilt SQL:
// re-record with `npx vitest run tests/unit/access.test.ts -u` and read the diff.

const FIXTURES = join(__dirname, '../fixtures');

function bytes(path: string): ArrayBuffer {
  const b = readFileSync(join(FIXTURES, path));
  return b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength);
}

const cache = new Map<string, WorkbookFile>();
function db(path: string): WorkbookFile {
  let wb = cache.get(path);
  if (!wb) {
    wb = parseAccessFromBuffer(bytes(`access/${path}`), path.split('/').pop()!, path);
    cache.set(path, wb);
  }
  return wb;
}
const excel = (path: string) => parseWorkbookFromBuffer(bytes(path), path.split('/').pop()!, path);

function obj(wb: WorkbookFile, name: string): ParsedSheet {
  const s = wb.sheets.find((x) => x.sheetName === name);
  if (!s) throw new Error(`${wb.name} has no ${name}`);
  return s;
}
/** `reads Claims_BE.accdb!tblClaim`, `writes tmpClaimSummary` */
const refs = (s: ParsedSheet) =>
  s.references.map((r) => `${r.flow} ${r.targetWorkbook ? `${r.targetWorkbook}!` : ''}${r.targetSheet || r.namedRangeName || ''}`);

const DATABASES = [
  'claims-system/Claims_BE.accdb',
  'claims-system/Claims_FE.accdb',
  'membership/Membership.mdb',
  'gl-warehouse/GL_Warehouse.accdb',
  'large/Reporting_Large.accdb',
];

describe('Access objects', () => {
  it('ACC-01: lists user tables, links and queries, and skips system tables and hidden ~sq_ queries', () => {
    const be = db('claims-system/Claims_BE.accdb');
    expect(be.format).toBe('access');
    expect(be.sheets.map((s) => s.sheetName)).toEqual([
      'Claim Notes', 'tblAdjuster', 'tblClaim', 'tblPayment', 'tblPolicy', 'tblReserve', 'tlkpCause',
    ]);
    const fe = db('claims-system/Claims_FE.accdb');
    const kinds = (k: string) => fe.sheets.filter((s) => s.access?.kind === k).length;
    expect([kinds('table'), kinds('linked-table'), kinds('query')]).toEqual([2, 9, 16]);
    expect(fe.sheets.some((s) => s.sheetName.startsWith('~') || s.sheetName.startsWith('MSys') || s.sheetName.startsWith('f_'))).toBe(false);
  });

  it('ACC-02: reads the .mdb (Access 2000) format', () => {
    const mdb = db('membership/Membership.mdb');
    expect(mdb.sheets.filter((s) => s.access?.kind === 'query')).toHaveLength(6);
    expect(refs(obj(mdb, 'Unpaid Dues'))).toEqual(['reads Active Members', 'reads Dues']);
  });

  it('ACC-03: every query type is recognized', () => {
    const types = (wb: WorkbookFile) => Object.fromEntries(wb.sheets.filter((s) => s.access?.queryType).map((s) => [s.sheetName, s.access!.queryType]));
    expect(types(db('claims-system/Claims_FE.accdb'))).toMatchObject({
      qryOpenClaims: 'select', qryIncurredByYear_Crosstab: 'crosstab', qryAllTransactions_Union: 'union',
      qapp_ClaimSummary: 'append', qupd_ReserveLoad: 'update', qdel_ClaimSummary: 'delete',
      qmak_ClosedClaimsArchive: 'make-table',
    });
    expect(types(db('gl-warehouse/GL_Warehouse.accdb'))).toMatchObject({
      qptGLTrialBalance: 'pass-through', qddl_IndexFact: 'data-definition',
    });
  });
});

describe('Linked tables', () => {
  const fe = db('claims-system/Claims_FE.accdb');
  const gl = db('gl-warehouse/GL_Warehouse.accdb');

  it('ACC-04: a link to another Access file points at the table there', () => {
    expect(refs(obj(fe, 'tblClaim'))).toEqual(['reads Claims_BE.accdb!tblClaim']);
    expect(refs(obj(fe, 'Claim Notes'))).toEqual(['reads Claims_BE.accdb!Claim Notes']);
    expect(obj(fe, 'tblClaim').access?.linkedTo).toBe('\\\\fileserver\\Claims\\Data\\Claims_BE.accdb');
  });

  it('ACC-05: a link to Excel points at the sheet, with the range when it has one', () => {
    expect(obj(fe, 'xlsExposure').references[0]).toMatchObject({ targetWorkbook: 'Claims-Data.xlsx', targetSheet: 'Exposure', cells: [] });
    expect(obj(fe, 'xlsLedger').references[0]).toMatchObject({ targetWorkbook: 'Claims-Data.xlsx', targetSheet: 'Ledger', cells: ['A1:K5000'] });
    expect(obj(gl, 'xlsGLExport').references[0]).toMatchObject({ targetWorkbook: 'Actuals-FY2026.xlsx', targetSheet: 'GL Export' });
    expect(obj(db('membership/Membership.mdb'), 'Donations_xls').references[0]).toMatchObject({ targetWorkbook: 'Donations 2003.xls', targetSheet: 'Sheet1' });
  });

  it('ACC-06: ODBC and text links name their source', () => {
    expect(refs(obj(gl, 'dbo_GL_Journal'))).toEqual(['reads Finance on FINSQL01 (ODBC)!dbo.GL_Journal']);
    expect(obj(gl, 'txtBankFeed').references[0]).toMatchObject({ targetWorkbook: 'bank_feed.csv', targetSheet: '', externalName: true });
    expect(odbcLabel('ODBC;DSN=Payroll;UID=x')).toBe('Payroll (ODBC)');
  });
});

describe('Query flows', () => {
  const fe = db('claims-system/Claims_FE.accdb');
  const gl = db('gl-warehouse/GL_Warehouse.accdb');

  it('ACC-07: FROM and JOIN tables, and queries built on queries', () => {
    expect(refs(obj(fe, 'qryOpenClaims'))).toEqual(['reads tblClaim', 'reads tblPolicy', 'reads tblAdjuster']);
    expect(refs(obj(fe, 'qryIncurred'))).toEqual(['reads qryOpenClaims', 'reads qryPaidByClaim', 'reads qryLatestReserve']);
    expect(refs(obj(fe, 'qryClaimNotes_Recent'))).toEqual(['reads Claim Notes', 'reads qryOpenClaims']);
  });

  it('ACC-08: subqueries, UNION parts and domain functions', () => {
    expect(refs(obj(fe, 'qryAllTransactions_Union'))).toEqual(['reads tblPayment', 'reads tblReserve']);
    expect(refs(obj(fe, 'qryUltimate'))).toEqual(['reads qryIncurred', 'reads xlsExposure', 'reads qryLatestReserve']);
    expect(refs(obj(gl, 'qryUnmappedAccounts'))).toEqual(['reads stgJournal', 'reads mapAccount']);
    expect(refs(obj(gl, 'qryBankRec'))).toEqual(['reads stgBank', 'reads stgJournal']);
    expect(refs(obj(gl, '09_app_logLoad'))).toEqual(['reads factBalance', 'writes logLoad']);
  });

  it('ACC-09: action queries write their target, and an update or delete target is not also a source', () => {
    expect(refs(obj(fe, 'qapp_ClaimSummary'))).toEqual(['reads qryUltimate', 'reads qryPaidByClaim', 'writes tmpClaimSummary']);
    expect(refs(obj(fe, 'qupd_ReserveLoad'))).toEqual(['reads tmpClaimSummary', 'reads tblParams', 'writes tblReserve']);
    expect(refs(obj(fe, 'qdel_ClaimSummary'))).toEqual(['writes tmpClaimSummary']);
    expect(refs(obj(fe, 'qmak_ClosedClaimsArchive'))).toEqual(['reads tblClaim', 'writes tblClaimArchive_2025']);
    expect(refs(obj(gl, 'qddl_IndexFact'))).toEqual(['writes factBalance']);
  });

  it('ACC-10: tables in other databases: IN, [path].table and an append into another file', () => {
    expect(refs(obj(fe, 'qapp_ArchiveToHistory'))).toEqual(['reads tblClaimArchive_2025', 'writes ClaimsHistory.accdb!tblClaimHistory']);
    expect(refs(obj(gl, 'qryBudgetFile'))).toEqual(['reads Budget.accdb!Budget']);
  });

  it('ACC-11: pass-through SQL reads tables on the server', () => {
    expect(refs(obj(gl, 'qptOpenPOs'))).toEqual([
      'reads Finance on FINSQL01 (ODBC)!dbo.PurchaseOrder', 'reads Finance on FINSQL01 (ODBC)!dbo.POLine',
    ]);
    expect(refs(obj(gl, 'qptGLTrialBalance'))).toEqual(['reads Finance on FINSQL01 (ODBC)!dbo.usp_TrialBalance']);
  });

  it('ACC-12: the rebuilt SQL is on every reference and on the object', () => {
    const q = obj(fe, 'qryOpenClaims');
    expect(q.access?.sql).toBe([
      'SELECT tblClaim.ClaimID, tblClaim.ClaimNo, tblPolicy.PolicyNo, tblPolicy.LOB, tblClaim.LossDate, tblAdjuster.AdjusterName',
      'FROM (tblClaim INNER JOIN tblPolicy ON (tblClaim.PolicyID = tblPolicy.PolicyID)) LEFT JOIN tblAdjuster ON (tblClaim.AdjusterID = tblAdjuster.AdjusterID)',
      'WHERE (((tblClaim.Status)="Open"))',
      'ORDER BY tblClaim.LossDate;',
    ].join('\n'));
    expect(q.references.every((r) => r.formula === q.access?.sql)).toBe(true);
  });

  it('ACC-13: the rebuilt SQL matches what Jackcess reads from the same rows', () => {
    // expected-sql.txt is written by the fixture generator from Jackcess. Two
    // known differences: Jackcess leaves out a crosstab's GROUP BY and does
    // not bracket names that start with a digit.
    const expected = new Map<string, string>();
    let file = '';
    for (const block of readFileSync(join(FIXTURES, 'access/expected-sql.txt'), 'utf8').split(/\n(?===== |-- )/)) {
      const head = block.match(/^==== (.*) ====/);
      if (head) { file = head[1]; continue; }
      const q = block.match(/^-- (.*) \(\w+\)\n([\s\S]*)$/);
      if (q) expected.set(`${file}|${q[1]}`, q[2]);
    }
    const norm = (s: string) => s.replace(/\s+/g, ' ').replace(/;\s*$/, '').replace(/\[(\d\w*)\]/g, '$1').replace(/ GROUP BY [^]*?(?= PIVOT)/, '').trim();
    let checked = 0;
    for (const path of DATABASES) {
      for (const s of db(path).sheets.filter((x) => x.access?.kind === 'query')) {
        expect(norm(s.access!.sql!), s.sheetName).toBe(norm(expected.get(`${db(path).name}|${s.sheetName}`) ?? ''));
        checked++;
      }
    }
    expect(checked).toBe(16 + 6 + 16 + 300);
  });
});

describe('SQL reader', () => {
  it('ACC-14: FROM lists, nested joins, paths, aliases and EXEC', () => {
    const names = (sql: string) => sqlSources(sql).map((s) => (s.path ? `${s.path}|${s.name}` : s.name));
    expect(names('SELECT * FROM a, [b c] AS x, d y WHERE 1')).toEqual(['a', 'b c', 'd']);
    expect(names('SELECT * FROM ((a INNER JOIN b ON a.k=b.k) LEFT JOIN c ON b.k=c.k)')).toEqual(['a', 'b', 'c']);
    expect(names("SELECT * FROM t IN 'C:\\x.accdb'")).toEqual(['C:\\x.accdb|t']);
    expect(names('SELECT * FROM [C:\\x.accdb].t')).toEqual(['C:\\x.accdb|t']);
    expect(names('SELECT * FROM (SELECT k FROM inner1) AS s')).toEqual(['inner1']);
    expect(names("SELECT 'FROM fake' AS s FROM real1")).toEqual(['real1']);
    expect(names('EXEC dbo.usp_Load @p = 1')).toEqual(['dbo.usp_Load']);
    // Comments are not SQL; comment-like text in strings and names is
    expect(names('SELECT * FROM dbo.Orders -- FROM dbo.OldOrders\n/* JOIN dbo.Gone */ WHERE x = \'-- FROM y\'')).toEqual(['dbo.Orders']);
    expect(names('SELECT * FROM [a--b]')).toEqual(['a--b']);
    // A bracketed keyword is a name, not syntax
    expect(names('SELECT [From], [Where] FROM Claims AS [Order]')).toEqual(['Claims']);
    expect(names('SELECT * FROM [Select]')).toEqual(['Select']);
    // A comma after a joined group starts another source; commas inside ON do not
    expect(names('SELECT * FROM (Claims INNER JOIN Payments ON Claims.id=Payments.id), Rates')).toEqual(['Claims', 'Payments', 'Rates']);
    expect(names('SELECT * FROM a INNER JOIN b ON Nz(a.k,0) = b.k WHERE x IN (SELECT k FROM c, d) ORDER BY 1, 2')).toEqual(['a', 'b', 'c', 'd']);
  });

  it('ACC-15: domain functions and data-definition targets', () => {
    expect(domainSources('DLookUp("A","tblX","k=1") + DSum(\'B\', \'[qry Y]\')').map((d) => d.name)).toEqual(['tblX', 'qry Y']);
    expect(domainSources('DSum("IIf([Status]=""Open"",[Amount],0)","Payments")').map((d) => d.name)).toEqual(['Payments']);
    expect(ddlTargets('CREATE INDEX i ON factBalance (a)')).toEqual(['factBalance']);
    expect(ddlTargets('ALTER TABLE [Big Table] ADD COLUMN x TEXT')).toEqual(['Big Table']);
  });
});

describe('Rows written directly', () => {
  // Query rows as Access stores them, for cases the fixtures do not cover.
  const FLAGS = { append: 64, union: 128, delete: 32, 'pass-through': 112, crosstab: 16 } as const;
  const query = (type: keyof typeof FLAGS, rows: Array<Partial<QueryRow>>, name = 'q') => {
    const full = rows.map((r) => ({ attribute: 0, expression: null, flag: null, extra: null, name1: null, name2: null, ...r }));
    return readQuery({ id: 1, name, type: 5, flags: FLAGS[type], database: null, connect: null, foreignName: null }, full);
  };
  const readQueryForTest = (type: keyof typeof FLAGS, rows: Array<Partial<QueryRow>>, name = 'q') =>
    query(type, rows, name).references.map((r) => `${r.flow} ${r.targetWorkbook ? `${r.targetWorkbook}!` : ''}${r.targetSheet}`);

  it('ACC-24: a delete from a table in another database writes it and does not also read it', () => {
    expect(readQueryForTest('delete', [
      { attribute: 1, flag: 5 },
      { attribute: 5, name1: 'Claims', expression: 'C:\\Data\\Claims_BE.accdb' },
      { attribute: 6, expression: 'Claims.*' },
    ])).toEqual(['writes Claims_BE.accdb!Claims']);
  });

  it('ACC-25: a pass-through query named like its server table still reads it', () => {
    expect(readQueryForTest('pass-through', [
      { attribute: 1, flag: 8, name1: 'ODBC;SERVER=S1;DATABASE=Sales;', expression: 'SELECT * FROM Orders' },
    ], 'Orders')).toEqual(['reads Sales on S1 (ODBC)!Orders']);
  });

  it('ACC-26: a crosstab puts GROUP BY before HAVING and ORDER BY', () => {
    const sql = query('crosstab', [
      { attribute: 1, flag: 6 },
      { attribute: 5, name1: 'Sales' },
      { attribute: 6, expression: 'Sum(Sales.Amount)', flag: 0 },
      { attribute: 6, expression: 'Sales.Region', flag: 2 },
      { attribute: 6, expression: 'Sales.Year', flag: 1 },
      { attribute: 9, expression: 'Sales.Region' },
      { attribute: 9, expression: 'Sales.Year' },
      { attribute: 10, expression: 'Sum(Sales.Amount) > 100' },
      { attribute: 11, expression: 'Sales.Region' },
    ]).access.sql!.split('\n');
    expect(sql.slice(3)).toEqual(['GROUP BY Sales.Region', 'HAVING Sum(Sales.Amount) > 100', 'ORDER BY Sales.Region', 'PIVOT Sales.Year;']);
  });

  it('ACC-23: an append that reads its own target keeps the read; a UNION branch\'s domain function is read', () => {
    expect(readQueryForTest('append', [
      { attribute: 1, flag: 3, name1: 'T' },
      { attribute: 5, name1: 'T' },
      { attribute: 6, expression: 'T.x', name2: 'x' },
    ])).toEqual(['reads T', 'writes T']);
    expect(readQueryForTest('union', [
      { attribute: 1, flag: 9 },
      { attribute: 5, name2: 'X7YZ_____1', expression: 'SELECT DLookUp("Rate","Rates") FROM Claims' },
      { attribute: 5, name2: 'X7YZ_____2', expression: 'SELECT 1 FROM Other' },
    ])).toEqual(['reads Claims', 'reads Rates', 'reads Other']);
  });
});

describe('Access in the graph', () => {
  const fe = db('claims-system/Claims_FE.accdb');
  const be = db('claims-system/Claims_BE.accdb');
  const xlsx = excel('models/actuarial-reserving/Claims-Data.xlsx');

  it('ACC-16: reads and writes become query and writes edges, in the direction data flows', () => {
    const { edges, nodes } = buildGraph([fe], 'graph');
    const kind = (s: string, t: string) => edges.find((e) => e.source === s && e.target === t)?.data?.edgeKind;
    const F = 'Claims_FE.accdb::';
    expect(kind(`${F}tblClaim`, `${F}qryOpenClaims`)).toBe('query');
    expect(kind(`${F}qapp_ClaimSummary`, `${F}tmpClaimSummary`)).toBe('writes');
    expect(kind(`${F}qupd_ReserveLoad`, `${F}tblReserve`)).toBe('writes');
    expect(kind('[file]Claims_BE.accdb', `${F}tblClaim`)).toBe('external');
    expect(nodes.find((n) => n.id === `${F}qryOpenClaims`)?.data.access).toMatchObject({ kind: 'query', queryType: 'select' });
    // A make-table target that does not exist yet is drawn as not loaded
    expect(nodes.find((n) => n.id === `${F}tblClaimArchive_2025`)?.data.isExternal).toBe(true);
  });

  it('ACC-17: a front end, its back end and a linked workbook make one graph', () => {
    const { edges } = buildGraph([fe, be, xlsx], 'graph');
    const kind = (s: string, t: string) => edges.find((e) => e.source === s && e.target === t)?.data?.edgeKind;
    expect(kind('Claims_BE.accdb::tblClaim', 'Claims_FE.accdb::tblClaim')).toBe('cross-file');
    expect(kind('Claims-Data.xlsx::Exposure', 'Claims_FE.accdb::xlsExposure')).toBe('cross-file');
    expect(kind('Claims-Data.xlsx::Ledger', 'Claims_FE.accdb::xlsLedger')).toBe('cross-file');
  });

  it('ACC-18: the overview joins the files, with a write to another database pointing away', () => {
    const { edges } = buildGraph([fe, be], 'overview');
    const ids = edges.map((e) => `${e.source} -> ${e.target} (${e.data?.edgeKind})`).sort();
    expect(ids).toContain('[file]Claims_BE.accdb -> [file]Claims_FE.accdb (cross-file)');
    expect(ids).toContain('[file]Claims_FE.accdb -> [file]ClaimsHistory.accdb (writes)');
  });

  it('ACC-19: the 300-query database parses and builds quickly', () => {
    const start = performance.now();
    const wb = parseAccessFromBuffer(bytes('access/large/Reporting_Large.accdb'), 'Reporting_Large.accdb', 'large');
    const { nodes, edges } = buildGraph([wb], 'graph');
    expect(nodes).toHaveLength(340);
    expect(edges.length).toBeGreaterThan(500);
    expect(performance.now() - start).toBeLessThan(10_000);
  });

  it('ACC-20: golden record of every database', async () => {
    const out: string[] = [];
    for (const path of DATABASES) {
      const wb = db(path);
      out.push(`==== ${path}`);
      for (const s of wb.sheets) {
        const a = s.access!;
        out.push(`${s.sheetName} [${a.queryType ?? a.kind}]${a.linkedTo ? ` -> ${a.linkedTo}` : ''}`);
        for (const r of s.references) out.push(`  ${r.flow} ${r.sourceCell}: ${r.targetWorkbook ? `[${r.targetWorkbook}]` : ''}${r.targetSheet}${r.cells.length ? `!${r.cells.join(',')}` : ''}${r.namedRangeName ? `#${r.namedRangeName}` : ''}`);
        if (a.sql && path !== 'large/Reporting_Large.accdb') out.push(...a.sql.split('\n').map((l) => `    | ${l}`));
      }
      const { nodes, edges } = buildGraph([wb], 'graph');
      out.push(`graph: ${nodes.length} nodes, ${edges.length} edges`);
    }
    await expect(out.join('\n') + '\n').toMatchFileSnapshot('../golden/access.txt');
  });
});

describe('Between databases', () => {
  const wb = (name: string, sheets: ParsedSheet[]): WorkbookFile => ({ id: name, name, originalName: name, sheets, namedRanges: [], tables: [], format: 'access' });
  const object = (workbookName: string, sheetName: string, references: ParsedSheet['references'] = []): ParsedSheet => ({
    workbookName, sheetName, references, access: { kind: references.length ? 'query' : 'table' },
    workload: { totalFormulas: 0, withinSheetRefs: 0, crossSheetRefs: 0, crossFileRefs: 0, brokenRefs: 0, indirectRefs: 0 },
  });
  const ref = (targetWorkbook: string, targetSheet: string, flow: 'reads' | 'writes') =>
    ({ targetWorkbook, targetSheet, cells: [], formula: '', sourceCell: '', flow });

  it('ACC-27: a reference into another loaded database matches its object names case-insensitively', () => {
    const a = wb('A.accdb', [object('A.accdb', 'q', [ref('B.accdb', 'TBLCLAIM', 'reads')])]);
    const b = wb('B.accdb', [object('B.accdb', 'tblClaim')]);
    const { edges, nodes } = buildGraph([a, b], 'graph');
    expect(edges.map((e) => `${e.source} -> ${e.target}`)).toEqual(['B.accdb::tblClaim -> A.accdb::q']);
    expect(nodes.some((n) => n.id === 'B.accdb::TBLCLAIM')).toBe(false);
  });

  it('ACC-28: a write and a read between two files stay separate edges, whatever the load order', () => {
    const a = wb('A.accdb', [object('A.accdb', 'qapp', [ref('B.accdb', 't', 'writes')]), object('A.accdb', 'src')]);
    const b = wb('B.accdb', [object('B.accdb', 'lnk', [{ ...ref('A.accdb', 'src', 'reads'), flow: undefined }]), object('B.accdb', 't')]);
    for (const order of [[a, b], [b, a]]) {
      const kinds = buildGraph(order, 'overview').edges.map((e) => `${e.source} -> ${e.target} ${e.data?.edgeKind}`).sort();
      expect(kinds).toEqual(['[file]A.accdb -> [file]B.accdb cross-file', '[file]A.accdb -> [file]B.accdb writes']);
    }
  });
});

describe('Opening files', () => {
  it('ACC-21: .accdb and .mdb go to the Access reader, everything else to SheetJS', () => {
    expect(isSupportedFile('a.ACCDB') && isSupportedFile('b.mdb') && isSupportedFile('c.xlsx')).toBe(true);
    expect(isSupportedFile('d.txt')).toBe(false);
    expect(parseFileFromBuffer(bytes('access/membership/Membership.mdb'), 'Membership.mdb', 'm').format).toBe('access');
    expect(parseFileFromBuffer(bytes('cross-sheet.xlsx'), 'cross-sheet.xlsx', 'x').format).toBeUndefined();
  });

  it('ACC-22: a file that is not a database fails with a clear message', () => {
    expect(() => parseAccessFromBuffer(new TextEncoder().encode('not a database').buffer as ArrayBuffer, 'bad.accdb', 'b'))
      .toThrow(/Could not read "bad.accdb" as an Access database/);
  });
});
