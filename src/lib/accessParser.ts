// Reads an Access database (.accdb, .mdb) into the same shape as a workbook:
// each table, linked table and saved query is a "sheet", and each query's
// references say which objects it reads and which it changes.
//
// Access keeps no SQL text for a saved query. MSysObjects lists the query
// (Type 5) and MSysQueries holds its parts as rows: the tables it reads,
// joins, columns, WHERE and so on. This file reads those rows, rebuilds the
// SQL for display, and finds every object the query touches, including
// tables in subqueries, UNION parts, domain functions such as DLookUp and
// pass-through SQL. Linked tables are MSysObjects rows of Type 6 (another
// Access file, Excel, text) or 4 (ODBC) with the source in Database/Connect.

import { Buffer } from 'buffer';
import MDBReader from 'mdb-reader';
import type {
  AccessObject, AccessQueryType, ParsedSheet, SheetReference, SheetWorkload, WorkbookFile,
} from '../types';

export const ACCESS_EXTENSIONS = ['.accdb', '.mdb'] as const;
export const ACCESS_EXT_RE = /\.(accdb|mdb)$/i;

export function isAccessFile(name: string): boolean {
  return ACCESS_EXT_RE.test(name);
}

// ── MSysObjects and MSysQueries ──────────────────────────────────────────────

const TYPE_TABLE = 1;
const TYPE_ODBC_LINK = 4;
const TYPE_QUERY = 5;
const TYPE_LINK = 6;
/** MSysObjects.Flags bits that mark a system object. */
const SYSTEM_FLAGS = 0x80000002;

const ATTR = {
  TYPE: 1, PARAM: 2, FLAG: 3, REMOTEDB: 4, TABLE: 5, COLUMN: 6, JOIN: 7,
  WHERE: 8, GROUPBY: 9, HAVING: 10, ORDERBY: 11,
} as const;

/** The query type in the TYPE row's Flag. */
const ROW_TYPES: Record<number, AccessQueryType> = {
  1: 'select', 2: 'make-table', 3: 'append', 4: 'update', 5: 'delete',
  6: 'crosstab', 7: 'data-definition', 8: 'pass-through', 9: 'union',
};
/** The query type in MSysObjects.Flags (& 0xF0), when the rows do not say. */
const OBJECT_TYPES: Record<number, AccessQueryType> = {
  0: 'select', 16: 'crosstab', 32: 'delete', 48: 'update', 64: 'append',
  80: 'make-table', 96: 'data-definition', 112: 'pass-through', 128: 'union',
};
const PARAM_TYPES: Record<number, string> = {
  0: 'Value', 1: 'Bit', 2: 'Byte', 3: 'Short', 4: 'Long', 5: 'Currency', 6: 'IEEESingle',
  7: 'IEEEDouble', 8: 'DateTime', 9: 'Binary', 10: 'Text', 11: 'LongBinary', 12: 'Text', 15: 'Guid',
};
const APPEND_VALUE_FLAG = 0x8000;
const UNION_PART = /^X7YZ_____\d$/;

export interface QueryRow {
  attribute: number;
  expression: string | null;
  flag: number | null;
  extra: number | null;
  name1: string | null;
  name2: string | null;
}

export interface ObjectRow {
  id: number;
  name: string;
  type: number;
  flags: number;
  database: string | null;
  connect: string | null;
  foreignName: string | null;
}

// ── Entry point ──────────────────────────────────────────────────────────────

export function parseAccessFromBuffer(buffer: ArrayBuffer, fileName: string, id: string): WorkbookFile {
  // mdb-reader uses the global Buffer, which browsers do not have.
  const g = globalThis as { Buffer?: unknown };
  g.Buffer ??= Buffer;
  let reader: MDBReader;
  try {
    reader = new MDBReader(Buffer.from(buffer));
  } catch (error) {
    throw new Error(`Could not read "${fileName}" as an Access database: ${(error as Error).message}`, { cause: error });
  }

  const objects = (reader.getTable('MSysObjects').getData({
    columns: ['Id', 'Name', 'Type', 'Flags', 'Database', 'Connect', 'ForeignName'],
  }) as Array<Record<string, unknown>>).map((r): ObjectRow => ({
    id: Number(r.Id),
    name: String(r.Name ?? ''),
    type: Number(r.Type),
    flags: Number(r.Flags ?? 0),
    database: (r.Database as string | null) ?? null,
    connect: (r.Connect as string | null) ?? null,
    foreignName: (r.ForeignName as string | null) ?? null,
  }));

  const queryRows = readQueryRows(reader);

  // Visible objects: user tables, links and queries. Access saves the record
  // source of a form or report as a hidden query named ~sq_...; those are skipped.
  const visible = objects.filter((o) =>
    o.name && !o.name.startsWith('~') && !o.name.startsWith('MSys') &&
    (o.type === TYPE_QUERY || o.type === TYPE_LINK || o.type === TYPE_ODBC_LINK ||
      (o.type === TYPE_TABLE && (o.flags & SYSTEM_FLAGS) === 0)),
  );
  // Access names are case-insensitive: references use the object's own spelling.
  const byLower = new Map(visible.map((o) => [o.name.toLowerCase(), o.name]));
  const canonical = (name: string) => byLower.get(name.toLowerCase()) ?? name;

  const sheets: ParsedSheet[] = [];
  for (const o of visible) {
    if (o.type === TYPE_QUERY) {
      const query = readQuery(o, queryRows.get(o.id) ?? [], canonical);
      sheets.push(sheet(fileName, o.name, query.access, query.references));
    } else if (o.type === TYPE_TABLE) {
      sheets.push(sheet(fileName, o.name, { kind: 'table' }, []));
    } else {
      const link = linkReference(o);
      sheets.push(sheet(fileName, o.name, { kind: 'linked-table', linkedTo: link.linkedTo }, [link.ref]));
    }
  }

  sheets.sort((a, b) => objectOrder(a) - objectOrder(b) || a.sheetName.localeCompare(b.sheetName));
  return { id, name: fileName, originalName: fileName, sheets, namedRanges: [], tables: [], format: 'access' };
}

function objectOrder(s: ParsedSheet): number {
  return s.access?.kind === 'query' ? 2 : s.access?.kind === 'linked-table' ? 1 : 0;
}

function sheet(workbookName: string, sheetName: string, access: AccessObject, references: SheetReference[]): ParsedSheet {
  const workload: SheetWorkload = {
    totalFormulas: access.kind === 'query' ? 1 : 0,
    withinSheetRefs: 0,
    crossSheetRefs: references.filter((r) => r.targetWorkbook === null).length,
    crossFileRefs: references.filter((r) => r.targetWorkbook !== null).length,
    brokenRefs: 0,
    indirectRefs: 0,
  };
  return { workbookName, sheetName, references, workload, access };
}

function readQueryRows(reader: MDBReader): Map<number, QueryRow[]> {
  const byQuery = new Map<number, Array<QueryRow & { order: string }>>();
  let rows: Array<Record<string, unknown>>;
  try {
    rows = reader.getTable('MSysQueries').getData() as Array<Record<string, unknown>>;
  } catch {
    return new Map();
  }
  for (const r of rows) {
    const id = Number(r.ObjectId);
    const order = r.Order instanceof Uint8Array ? Array.from(r.Order, (b) => b.toString(16).padStart(2, '0')).join('') : String(r.Order ?? '');
    const list = byQuery.get(id) ?? [];
    list.push({
      attribute: Number(r.Attribute),
      expression: (r.Expression as string | null) ?? null,
      flag: r.Flag == null ? null : Number(r.Flag),
      extra: r.LvExtra == null ? null : Number(r.LvExtra),
      name1: (r.Name1 as string | null) ?? null,
      name2: (r.Name2 as string | null) ?? null,
      order,
    });
    byQuery.set(id, list);
  }
  const out = new Map<number, QueryRow[]>();
  for (const [id, list] of byQuery) {
    out.set(id, list.sort((a, b) => (a.order < b.order ? -1 : a.order > b.order ? 1 : 0)));
  }
  return out;
}

// ── Linked tables ────────────────────────────────────────────────────────────

/** The file name at the end of a Windows or Unix path. */
export function baseName(path: string): string {
  return path.replace(/[\\/]+$/, '').split(/[\\/]/).pop() ?? path;
}

function connectPart(connect: string | null, key: string): string | undefined {
  if (!connect) return undefined;
  const m = connect.match(new RegExp(`(?:^|;)\\s*${key}\\s*=([^;]*)`, 'i'));
  return m ? m[1].trim() : undefined;
}

/** A readable name for an ODBC source: `Finance on FINSQL01 (ODBC)`. */
export function odbcLabel(connect: string): string {
  const db = connectPart(connect, 'DATABASE');
  const server = connectPart(connect, 'SERVER');
  const dsn = connectPart(connect, 'DSN');
  const name = db && server ? `${db} on ${server}` : db ?? server ?? dsn ?? 'ODBC source';
  return `${name} (ODBC)`;
}

function linkReference(o: ObjectRow): { linkedTo: string; ref: SheetReference } {
  const connect = o.connect ?? '';
  const foreign = o.foreignName ?? o.name;
  const base = { cells: [] as string[], formula: '', sourceCell: 'linked table', flow: 'reads' as const };

  if (o.type === TYPE_ODBC_LINK || /^ODBC;/i.test(connect)) {
    const label = odbcLabel(connect);
    return { linkedTo: label, ref: { ...base, targetWorkbook: label, targetSheet: foreign, formula: `${foreign} (ODBC)` } };
  }

  const path = o.database ?? connectPart(connect, 'DATABASE') ?? '';
  if (/^Excel /i.test(connect)) {
    const workbook = baseName(path);
    // "Sheet1$" is a whole sheet, "Sheet1$A1:D20" a range, anything else a workbook name.
    const m = foreign.match(/^'?(.*?)\$'?(.*)$/);
    const formula = `[${workbook}]${foreign}`;
    if (m) {
      return { linkedTo: path, ref: { ...base, targetWorkbook: workbook, targetSheet: m[1], cells: m[2] ? [m[2]] : [], formula } };
    }
    return {
      linkedTo: path,
      ref: { ...base, targetWorkbook: workbook, targetSheet: '', namedRangeName: foreign, externalName: true, formula },
    };
  }

  if (/^Text;/i.test(connect)) {
    // The table is the file itself: bank_feed#csv in the folder in Database.
    const file = foreign.replace(/#(\w+)$/, '.$1');
    return { linkedTo: `${path}\\${file}`, ref: { ...base, targetWorkbook: file, targetSheet: '', externalName: true, formula: file } };
  }

  const file = baseName(path);
  return { linkedTo: path, ref: { ...base, targetWorkbook: file, targetSheet: foreign, formula: `[${file}].[${foreign}]` } };
}

// ── Queries ──────────────────────────────────────────────────────────────────

interface ReadQuery {
  access: AccessObject;
  references: SheetReference[];
}

function queryTypeOf(o: ObjectRow, rows: QueryRow[]): AccessQueryType {
  const typeRow = rows.find((r) => r.attribute === ATTR.TYPE);
  const fromRow = typeRow?.flag != null ? ROW_TYPES[typeRow.flag] : undefined;
  return fromRow ?? OBJECT_TYPES[o.flags & 0xf0] ?? 'select';
}

/** One saved query: its type, rebuilt SQL, and what it reads and writes. `canonical` spells an object name the way the database does. */
export function readQuery(o: ObjectRow, rows: QueryRow[], canonical: (name: string) => string = (n) => n): ReadQuery {
  const queryType = queryTypeOf(o, rows);
  const sql = buildSql(queryType, rows);
  const of = (attr: number) => rows.filter((r) => r.attribute === attr);
  const typeRow = of(ATTR.TYPE)[0];
  const remoteDb = of(ATTR.REMOTEDB)[0]?.name1 ?? null;

  const refs: SheetReference[] = [];
  const seen = new Set<string>();
  // `workbook`: the other database or server the object lives in; null for this database.
  const add = (name: string, clause: string, workbook: string | null, flow: 'reads' | 'writes') => {
    const targetWorkbook = workbook;
    const targetSheet = targetWorkbook ? name : canonical(name);
    const key = `${flow}|${targetWorkbook ?? ''}|${targetSheet.toLowerCase()}`;
    if (seen.has(key)) return;
    if (!targetWorkbook && targetSheet.toLowerCase() === o.name.toLowerCase()) return;
    seen.add(key);
    refs.push({ targetWorkbook, targetSheet, cells: [], formula: sql, sourceCell: clause, flow });
  };

  // Aliases (FROM tblReserve AS r) name tables in column, update and delete rows.
  const tableRows = of(ATTR.TABLE).filter((r) => !(r.name2 && UNION_PART.test(r.name2)));
  const aliases = new Map<string, string>();
  for (const t of tableRows) {
    if (t.name1) {
      aliases.set(t.name1.toLowerCase(), t.name1);
      if (t.name2) aliases.set(t.name2.toLowerCase(), t.name1);
    }
  }

  // What the query changes
  const written: Array<{ name: string; path: string | null; clause: string }> = [];
  if ((queryType === 'append' || queryType === 'make-table') && typeRow?.name1) {
    written.push({ name: typeRow.name1, path: typeRow.name2, clause: queryType === 'append' ? 'INSERT INTO' : 'SELECT INTO' });
  } else if (queryType === 'update' || queryType === 'delete') {
    const targets = new Set<string>();
    for (const c of of(ATTR.COLUMN)) {
      const ident = queryType === 'update' ? c.name2 : c.expression;
      const table = ident ? tableOfColumn(ident) : null;
      const real = table ? aliases.get(table.toLowerCase()) : undefined;
      if (real) targets.add(real);
    }
    if (targets.size === 0 && tableRows[0]?.name1) targets.add(tableRows[0].name1);
    for (const t of targets) {
      written.push({ name: t, path: tableRows.find((r) => r.name1 === t)?.expression ?? remoteDb, clause: queryType === 'update' ? 'UPDATE' : 'DELETE FROM' });
    }
  } else if (queryType === 'data-definition' && typeRow?.expression) {
    for (const t of ddlTargets(typeRow.expression)) written.push({ name: t, path: null, clause: 'DDL' });
  }
  // UPDATE t / DELETE FROM t name their target in FROM; an append or make-table that reads its own target really reads it.
  const changedInPlace = queryType === 'update' || queryType === 'delete';
  const tableKey = (name: string, path: string | null) => `${path ? baseName(path).toLowerCase() : ''}|${name.toLowerCase()}`;
  const writtenTargets = new Set(written.filter(() => changedInPlace).map((w) => tableKey(w.name, w.path)));
  const fileOf = (path: string | null) => (path ? baseName(path) : null);

  // What it reads
  if (queryType === 'pass-through') {
    const server = odbcLabel(typeRow?.name1 ?? '');
    // Pass-through SQL runs on the server, so its tables live there.
    for (const s of sqlSources(typeRow?.expression ?? '')) add(s.name, s.clause, server, 'reads');
  } else {
    for (const t of tableRows) {
      if (!t.name1) continue;
      const path = t.expression ?? remoteDb;
      if (writtenTargets.has(tableKey(t.name1, path))) continue;
      add(t.name1, 'FROM', fileOf(path), 'reads');
    }
    for (const t of of(ATTR.TABLE)) {
      if (t.name2 && UNION_PART.test(t.name2) && t.expression) {
        for (const s of sqlSources(t.expression)) add(s.name, 'UNION', fileOf(s.path), 'reads');
        for (const d of domainSources(t.expression)) add(d.name, d.clause, null, 'reads');
      }
    }
    for (const r of rows) {
      if (!r.expression) continue;
      if (r.attribute === ATTR.TABLE || r.attribute === ATTR.TYPE || r.attribute === ATTR.REMOTEDB) continue;
      for (const s of sqlSources(r.expression)) add(s.name, 'subquery', fileOf(s.path), 'reads');
      for (const d of domainSources(r.expression)) add(d.name, d.clause, null, 'reads');
    }
  }

  for (const w of written) add(w.name, w.clause, fileOf(w.path), 'writes');

  return { access: { kind: 'query', queryType, sql }, references: refs };
}

/** `[tblReserve].[IBNRLoad]` or `r.IBNRLoad` or `tmp.*` → the part before the last dot. */
function tableOfColumn(ident: string): string | null {
  const parts = splitIdentifier(ident.trim());
  return parts.length >= 2 ? parts[parts.length - 2] : null;
}

/** Split a dotted name, keeping dots inside [brackets]: `[a.b].c` → ['a.b', 'c']. */
function splitIdentifier(ident: string): string[] {
  const parts: string[] = [];
  let cur = '';
  let inBracket = false;
  for (const ch of ident) {
    if (ch === '[') inBracket = true;
    else if (ch === ']') inBracket = false;
    else if (ch === '.' && !inBracket) { parts.push(cur); cur = ''; continue; }
    if (ch !== '[' && ch !== ']') cur += ch;
  }
  parts.push(cur);
  return parts;
}

// String arguments may escape a quote by doubling it: "IIf([S]=""Open"",1,0)".
const DOMAIN_RE = /\b(DLookUp|DSum|DCount|DAvg|DMin|DMax|DFirst|DLast|DStDevP?|DVarP?)\s*\(\s*(?:"(?:[^"]|"")*"|'(?:[^']|'')*')\s*,\s*(?:"((?:[^"]|"")+)"|'((?:[^']|'')+)')/gi;

/** Tables and queries named in domain functions: DLookUp("Field", "tblParams", ...). */
export function domainSources(expr: string): Array<{ name: string; clause: string }> {
  const out: Array<{ name: string; clause: string }> = [];
  for (const m of expr.matchAll(DOMAIN_RE)) {
    const name = (m[2] ?? m[3]).trim().replace(/^\[(.*)\]$/, '$1');
    out.push({ name, clause: m[1] });
  }
  return out;
}

// ── A small SQL reader ───────────────────────────────────────────────────────

const KEYWORDS = new Set([
  'where', 'group', 'order', 'having', 'union', 'inner', 'left', 'right', 'outer', 'join', 'on',
  'as', 'in', 'select', 'from', 'pivot', 'transform', 'with', 'into', 'values', 'set', 'full', 'cross',
]);

/** `bracketed`: written as [name], so never a keyword. */
type Token = { text: string; kind: 'ident' | 'string' | 'punct'; bracketed?: boolean };

function tokenize(sql: string): Token[] {
  const tokens: Token[] = [];
  // Comments (-- line, /* block */) are matched so they can be dropped; inside strings and [names] they are text.
  const re = /\[([^\]]*)\]|"((?:[^"]|"")*)"|'((?:[^']|'')*)'|(--[^\n]*|\/\*[\s\S]*?(?:\*\/|$))|([A-Za-z0-9_$#@\u00C0-\uFFFF]+)|(\S)/g;
  for (const m of sql.matchAll(re)) {
    if (m[4] !== undefined) continue;
    if (m[1] !== undefined) tokens.push({ text: m[1], kind: 'ident', bracketed: true });
    else if (m[2] !== undefined) tokens.push({ text: m[2].replace(/""/g, '"'), kind: 'string' });
    else if (m[3] !== undefined) tokens.push({ text: m[3].replace(/''/g, "'"), kind: 'string' });
    else if (m[5] !== undefined) tokens.push({ text: m[5], kind: 'ident' });
    else tokens.push({ text: m[6], kind: 'punct' });
  }
  return tokens;
}

/** A keyword-comparable form of an unbracketed name; '' for anything else. */
const lower = (t: Token | undefined) => (t && t.kind === 'ident' && !t.bracketed ? t.text.toLowerCase() : '');
const isPath = (s: string) => /[\\/:]|\.(accdb|mdb|xlsx?|xlsm|xlsb)$/i.test(s);

/**
 * The tables and queries a SQL statement reads, from its FROM and JOIN
 * clauses and EXEC: `FROM a, b`, `FROM (a INNER JOIN b ON ...)`,
 * `FROM [C:\x.accdb].t`, `FROM t IN 'C:\x.accdb'`, `EXEC dbo.proc`.
 */
export function sqlSources(sql: string): Array<{ name: string; path: string | null; clause: string }> {
  const tokens = tokenize(sql);
  const out: Array<{ name: string; path: string | null; clause: string }> = [];
  let i = 0;
  let depth = 0;
  // Paren depth of each FROM list still open: a comma at that depth starts another source.
  const fromDepths: number[] = [];
  const FROM_END = new Set(['where', 'group', 'having', 'order', 'union', 'pivot', 'select']);

  const readName = (): { name: string; path: string | null } | null => {
    while (tokens[i]?.text === '(') { i++; depth++; }
    const first = tokens[i];
    if (!first || first.kind !== 'ident' || lower(first) === 'select') return null;
    const parts = [first.text];
    i++;
    while (tokens[i]?.text === '.' && tokens[i + 1]?.kind === 'ident') {
      parts.push(tokens[i + 1].text);
      i += 2;
    }
    let path: string | null = null;
    if (parts.length > 1 && isPath(parts[0])) path = parts.shift() ?? null;
    if (lower(tokens[i]) === 'in' && tokens[i + 1]?.kind === 'string') {
      path = tokens[i + 1].text || null;
      i += 2;
    }
    // Optional alias: AS x, or a bare name that is not a keyword
    if (lower(tokens[i]) === 'as') i += 2;
    else if (tokens[i]?.kind === 'ident' && (tokens[i].bracketed || !KEYWORDS.has(lower(tokens[i])))) i++;
    return { name: parts.join('.'), path };
  };

  const read = (clause: string) => {
    const source = readName();
    if (source) out.push({ ...source, clause });
  };

  while (i < tokens.length) {
    const tok = tokens[i];
    const word = lower(tok);
    const open = fromDepths.length > 0 && fromDepths[fromDepths.length - 1] === depth;
    if (tok.text === '(' && tok.kind === 'punct') {
      depth++;
      i++;
    } else if (tok.text === ')' && tok.kind === 'punct') {
      while (fromDepths.length && fromDepths[fromDepths.length - 1] >= depth) fromDepths.pop();
      depth--;
      i++;
    } else if (word === 'from' || word === 'join') {
      if (word === 'from') {
        while (fromDepths.length && fromDepths[fromDepths.length - 1] >= depth) fromDepths.pop();
        fromDepths.push(depth);
      }
      i++;
      read(word.toUpperCase());
    } else if (open && tok.text === ',' && tok.kind === 'punct') {
      i++;
      read('FROM');
    } else if (open && FROM_END.has(word)) {
      fromDepths.pop();
      i++;
    } else if (word === 'exec' || word === 'execute') {
      i++;
      const proc = readName();
      if (proc) out.push({ ...proc, clause: 'EXEC' });
    } else {
      i++;
    }
  }
  return out;
}

/** Tables a data-definition statement changes: CREATE/ALTER/DROP TABLE t, CREATE INDEX i ON t. */
export function ddlTargets(sql: string): string[] {
  const tokens = tokenize(sql);
  const out: string[] = [];
  for (let i = 0; i < tokens.length; i++) {
    const w = lower(tokens[i]);
    if ((w === 'table') && ['create', 'alter', 'drop'].includes(lower(tokens[i - 1]))) {
      if (tokens[i + 1]?.kind === 'ident') out.push(tokens[i + 1].text);
    } else if (w === 'on' && tokens[i + 1]?.kind === 'ident' && tokens.slice(0, i).some((t) => lower(t) === 'index')) {
      out.push(tokens[i + 1].text);
    }
  }
  return out;
}

// ── Rebuilding the SQL for display ───────────────────────────────────────────

const quote = (name: string) => (/^[A-Za-z_][\w]*$/.test(name) ? name : `[${name}]`);

function buildSql(type: AccessQueryType, rows: QueryRow[]): string {
  const of = (attr: number) => rows.filter((r) => r.attribute === attr);
  const typeRow = of(ATTR.TYPE)[0];
  const flagRow = of(ATTR.FLAG)[0];
  const flags = flagRow?.flag ?? 0;

  if (type === 'pass-through' || type === 'data-definition') return typeRow?.expression ?? '';

  const lines: string[] = [];
  const params = of(ATTR.PARAM).map((p) => `${p.name1} ${PARAM_TYPES[p.flag ?? 0] ?? 'Value'}${p.flag === 10 && p.extra ? `(${p.extra})` : ''}`);
  if (params.length) lines.push(`PARAMETERS ${params.join(', ')};`);

  if (type === 'union') {
    const parts = of(ATTR.TABLE).filter((r) => r.name2 && UNION_PART.test(r.name2)).sort((a, b) => (a.name2! < b.name2! ? -1 : 1));
    const all = (flags & 0x02) === 0;
    lines.push(parts.map((p) => p.expression ?? '').join(`\nUNION ${all ? 'ALL ' : ''}`));
    return lines.join('\n');
  }

  const remote = of(ATTR.REMOTEDB)[0];
  const from = fromClause(of(ATTR.TABLE), of(ATTR.JOIN));
  const fromSql = from ? `FROM ${from}${remote?.name1 ? ` IN '${remote.name1}'` : ''}` : '';
  const columns = of(ATTR.COLUMN);
  const alias = (c: QueryRow) => (c.name1 ? `${c.expression} AS ${quote(c.name1)}` : c.expression ?? '');
  const selectCols = () => {
    const cols = columns.filter((c) => !(c.flag != null && (c.flag & APPEND_VALUE_FLAG))).map(alias);
    if (flags & 0x01) cols.push('*');
    return cols.join(', ');
  };
  const predicate = () =>
    (flags & 0x10) ? `TOP ${flagRow?.name1 ?? ''}${flags & 0x20 ? ' PERCENT' : ''} ` :
      (flags & 0x02) ? 'DISTINCT ' : (flags & 0x08) ? 'DISTINCTROW ' : '';
  /** WHERE, GROUP BY, HAVING, ORDER BY. A crosstab groups by its row headings, not its PIVOT column. */
  const tail = (skipGroup?: string | null) => {
    const out: string[] = [];
    const where = of(ATTR.WHERE)[0]?.expression;
    if (where) out.push(`WHERE ${where}`);
    const group = of(ATTR.GROUPBY).map((r) => r.expression).filter((g) => g !== skipGroup);
    if (group.length) out.push(`GROUP BY ${group.join(', ')}`);
    const having = of(ATTR.HAVING)[0]?.expression;
    if (having) out.push(`HAVING ${having}`);
    const order = of(ATTR.ORDERBY).map((r) => `${r.expression}${r.name1?.toUpperCase() === 'D' ? ' DESC' : ''}`);
    if (order.length) out.push(`ORDER BY ${order.join(', ')}`);
    return out;
  };
  const remoteIn = (row: QueryRow | undefined) => (row?.name2 ? ` IN '${row.name2}'` : '');
  const target = (row: QueryRow | undefined) => `${quote(row?.name1 ?? '')}${remoteIn(row)}`;

  switch (type) {
    case 'crosstab': {
      const value = columns.find((c) => c.flag === 0 || c.flag == null);
      const pivot = columns.find((c) => c.flag === 1);
      const heads = columns.filter((c) => c.flag === 2).map(alias);
      lines.push(`TRANSFORM ${value ? alias(value) : ''}`);
      lines.push(`SELECT ${heads.join(', ')}`);
      if (fromSql) lines.push(fromSql);
      lines.push(...tail(pivot?.expression));
      if (pivot) lines.push(`PIVOT ${pivot.expression}`);
      break;
    }
    case 'append': {
      const targets = columns.filter((c) => c.name2).map((c) => quote(c.name2!));
      lines.push(`INSERT INTO ${quote(typeRow?.name1 ?? '')}${targets.length ? ` (${targets.join(', ')})` : ''}${remoteIn(typeRow)}`);
      const values = columns.filter((c) => c.flag != null && (c.flag & APPEND_VALUE_FLAG));
      if (values.length) {
        lines.push(`VALUES (${values.map((c) => c.expression).join(', ')})`);
      } else {
        lines.push(`SELECT ${predicate()}${selectCols()}`);
        if (fromSql) lines.push(fromSql);
        lines.push(...tail());
      }
      break;
    }
    case 'update':
      lines.push(`UPDATE ${from}`);
      lines.push(`SET ${columns.map((c) => `${c.name2} = ${c.expression}`).join(', ')}`);
      lines.push(...tail());
      break;
    case 'delete':
      lines.push(`DELETE ${selectCols()}`);
      if (fromSql) lines.push(fromSql);
      lines.push(...tail());
      break;
    case 'make-table':
      lines.push(`SELECT ${predicate()}${selectCols()} INTO ${target(typeRow)}`);
      if (fromSql) lines.push(fromSql);
      lines.push(...tail());
      break;
    default:
      lines.push(`SELECT ${predicate()}${selectCols()}`);
      if (fromSql) lines.push(fromSql);
      lines.push(...tail());
  }
  return lines.join('\n') + ';';
}

const JOIN_WORDS: Record<number, string> = { 1: 'INNER JOIN', 2: 'LEFT JOIN', 3: 'RIGHT JOIN' };

/** FROM tables and joins, nested the way Access writes them: (a INNER JOIN b ON ...) LEFT JOIN c ON .... */
function fromClause(tables: QueryRow[], joins: QueryRow[]): string {
  type Source = { keys: Set<string>; sql: string };
  const sources: Source[] = [];
  for (const t of tables) {
    if (!t.name1 || (t.name2 && UNION_PART.test(t.name2))) continue;
    const sql = `${t.expression ? `[${t.expression}].` : ''}${quote(t.name1)}${t.name2 ? ` AS ${quote(t.name2)}` : ''}`;
    sources.push({ keys: new Set([(t.name2 ?? t.name1).toLowerCase()]), sql });
  }
  for (const j of joins) {
    const left = (j.name1 ?? '').toLowerCase();
    const right = (j.name2 ?? '').toLowerCase();
    const a = sources.find((s) => s.keys.has(left));
    const b = sources.find((s) => s.keys.has(right));
    if (!a || !b) continue;
    if (a === b) {
      a.sql = `${a.sql} AND ${j.expression}`;
      continue;
    }
    const wrap = (s: Source) => (s.keys.size > 1 ? `(${s.sql})` : s.sql);
    const joined: Source = {
      keys: new Set([...a.keys, ...b.keys]),
      sql: `${wrap(a)} ${JOIN_WORDS[j.flag ?? 1] ?? 'INNER JOIN'} ${wrap(b)} ON ${j.expression}`,
    };
    sources.splice(sources.indexOf(a), 1);
    sources.splice(sources.indexOf(b), 1);
    sources.push(joined);
  }
  return sources.map((s) => s.sql).join(', ');
}
