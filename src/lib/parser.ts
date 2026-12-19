import * as XLSX from 'xlsx';
import type { WorkbookFile, ParsedSheet, SheetReference, SheetWorkload, NamedRange, NamedRangeTarget, ExcelTable } from '../types';
import { analyzeCells, rangeBox, structuredRanges, type FormulaDeps } from './cellGraph';

export { structuredRanges };
import {
  CELL_LIKE_SHEET_RE, WorkbookParts, readExternalLinks, readTables, repairSharedFormulas, splitSheetRef,
  type ExternalLink,
} from './workbookParts';

// ── Supported Excel file types ───────────────────────────────────────────────
export const EXCEL_EXTENSIONS = ['.xlsx', '.xls', '.xlsm', '.xlsb'];
export const EXCEL_EXT_RE = /\.(xlsx|xls|xlsm|xlsb)$/i;

// Cell-ref portion supports: A1, $A$1, A1:B2, $A$1:$B$2, A:A, 1:10
const CELL_RE = '(?:\\$?[A-Z]+\\$?\\d+(?::\\$?[A-Z]+\\$?\\d+)?|\\$?[A-Z]+:\\$?[A-Z]+|\\$?\\d+:\\$?\\d+)';
// Unquoted sheet names: start with letter, digit, or underscore, continue with word chars, dots, spaces
const UNQUOTED_SHEET = '[A-Za-z0-9_\\u00C0-\\u024F][\\w. ]*';
// Full reference regex with cell capture. An unquoted sheet name starts a
// word, so #REF!B4 (a deleted reference) is not a sheet called REF.
const REF_WITH_CELL_RE = new RegExp(
  `(?:'(?:\\[([^\\]]+)\\])?([^']*(?:''[^']*)*)'|(?:\\[([^\\]]+)\\])?(?<![#\\w.])(${UNQUOTED_SHEET}))!(${CELL_RE})`,
  'g',
);
const MALFORMED_EXT_QUOTED_RE = new RegExp(
  `\\[([^\\]]+)\\]'([^']*(?:''[^']*)*)'!(${CELL_RE})`,
  'g',
);

// 3D reference: Sheet1:Sheet3!A1 or 'Sheet 1':'Sheet 3'!A1:B2
// Captures: [1] startSheet quoted, [2] endSheet quoted, [3] startSheet unquoted,
//           [4] endSheet unquoted, [5] cell range
const REF_3D_RE = new RegExp(
  `(?:'([^']*(?:''[^']*)*)':'([^']*(?:''[^']*)*)'|(${UNQUOTED_SHEET}):(${UNQUOTED_SHEET}))!(${CELL_RE})`,
  'g',
);

// External defined name: [1]!Name or '[1]'!Name (not a function call)
const EXTERNAL_NAME_RE = /(?:'\[([^\]]+)\]'|\[([^\]]+)\])!([\p{L}_\\][\p{L}\p{N}_.]*)(?![\p{L}\p{N}_.([!])/gu;
// A table in another workbook: [1]!Sales[Amount]
const EXTERNAL_TABLE_RE = /(?:'\[([^\]]+)\]'|\[([^\]]+)\])!([\p{L}_\\][\p{L}\p{N}_.]*)(?=\[)/gu;
// A reference to a cell on the formula's own sheet: B6, $C$1, B3:B5, $A:$A, 2:2.
// Not part of a name, a function call, a sheet-qualified or 3D reference.
const LOCAL_CELL_RE = /(?<![\p{L}\p{N}_.!'\]$:#])(?:\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)(?![\p{L}\p{N}_.(![:])/gu;
const LAMBDA_RE = /^(?:_xlfn\.)?LAMBDA\(/i;

/** `Data!a1` → `Data!A1`: Excel reads a text address in any case; sheet and workbook names keep theirs. */
function upperCaseCell(address: string): string {
  const bang = address.lastIndexOf('!');
  const cell = bang === -1 ? address : address.slice(bang + 1);
  if (!/^\$?[a-z]{1,3}\$?\d+(:\$?[a-z]{1,3}\$?\d+)?$/i.test(cell)) return address;
  return address.slice(0, bang + 1) + cell.toUpperCase();
}

/**
 * The text addresses in INDIRECT("...") calls, appended to a formula so the
 * reference passes read them, and the number of INDIRECT calls whose address
 * is built when Excel calculates or written in R1C1 style.
 */
function indirectAddresses(formula: string): { text: string; dynamic: number } {
  if (!/INDIRECT\(/i.test(formula)) return { text: '', dynamic: 0 };
  let text = '';
  let dynamic = 0;
  const call = /INDIRECT\(\s*(?:"((?:[^"]|"")*)"\s*(?=[,)]))?/gi;
  let m: RegExpExecArray | null;
  while ((m = call.exec(formula)) !== null) {
    // INDIRECT("R1C1",FALSE) is in R1C1 style, which these passes do not read
    const mode = m[1] === undefined ? null : /^\s*,([^,)]*)\)/.exec(formula.slice(call.lastIndex));
    if (m[1] === undefined || (mode && !/^\s*(TRUE|1)\s*$/i.test(mode[1]))) dynamic++;
    else text += `,${upperCaseCell(m[1].replace(/""/g, '"'))}`; // a comma, so B1 before it cannot join the sheet name
  }
  return { text, dynamic };
}

/**
 * ROW(A1), COLUMN(Data!B2), ROWS(A1:A9) and COLUMNS(...) use where a range is,
 * not what it holds, so their lone reference is blanked: it neither links the
 * sheets nor makes a cell depend on itself.
 */
// A bare reference: A1, $A$1:$B$9, A:A, 2:2, optionally Sheet! or 'My Sheet'! first
const ADDRESS_ONLY_RE = /^\s*(?:(?:'(?:[^']|'')*'|[\p{L}\p{N}_.[\]]+)!)?(?:\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)\s*$/iu;

function maskAddressOnly(formula: string): string {
  if (!/\b(?:ROWS?|COLUMNS?)\(/i.test(formula)) return formula;
  return formula.replace(/(\b(?:ROWS?|COLUMNS?)\()([^(),"]+)(?=\))/gi, (whole, fn: string, arg: string) =>
    ADDRESS_ONLY_RE.test(arg) ? fn + ' '.repeat(arg.length) : whole);
}

/** Whether `index` falls inside [...], such as a structured reference's column list. */
function insideBrackets(formula: string, index: number): boolean {
  let depth = 0;
  for (let i = 0; i < index; i++) {
    if (formula[i] === "'" && depth > 0) i++; // '[ or '] escapes a bracket in a column name
    else if (formula[i] === '[') depth++;
    else if (formula[i] === ']' && depth > 0) depth--;
  }
  return depth > 0;
}

/** The bracketed part right after `index` in a formula, `[...]` with nested brackets, or ''. */
function bracketAt(formula: string, index: number): string {
  if (formula[index] !== '[') return '';
  let depth = 0;
  for (let i = index; i < formula.length; i++) {
    if (formula[i] === "'") i++;
    else if (formula[i] === '[') depth++;
    else if (formula[i] === ']' && --depth === 0) return formula.slice(index + 1, i);
  }
  return '';
}

function unescapeQuotedSheetName(sheetName: string): string {
  return sheetName.replace(/''/g, "'");
}

// ── External links ──────────────────────────────────────────────────────────

function linkFiles(links: Map<string, ExternalLink>): Map<string, string> {
  return new Map([...links].map(([index, link]) => [index, link.file]));
}

/** Link index as formulas write it ("1" in [1]Sheet!A1) → the linked file's name. */
export function buildExternalLinkMap(wb: XLSX.WorkBook): Map<string, string> {
  return linkFiles(readExternalLinks(new WorkbookParts(wb)));
}

// ── Named range extraction ───────────────────────────────────────────────────

/**
 * Defined names. A name that points into another workbook (`[2]Control!$B$5`)
 * gets that workbook as its target, resolved through `linkMap` when the
 * qualifier is a link index. A name defined by a formula
 * (`OFFSET(Ledger!$B$2,0,0,COUNTA(Ledger!$A:$A)-1,1)`) targets every sheet the
 * formula reads, and a constant (`0.035`) targets none.
 */
export function extractNamedRanges(
  wb: XLSX.WorkBook,
  linkMap: Map<string, string> = new Map(),
  externalLinks: ReadonlyMap<string, ExternalLink> = new Map(),
): NamedRange[] {
  const names = (wb.Workbook?.Names ?? []) as Array<{
    Name?: string;
    Ref?: string;
    Sheet?: number;
  }>;
  const ranges: NamedRange[] = [];

  for (const entry of names) {
    if (!entry.Name || !entry.Ref) continue;
    // Skip Excel built-in names like _xlnm.Print_Area
    if (entry.Name.startsWith('_xlnm.') || entry.Name.startsWith('_xlnm\\')) continue;

    const ref = entry.Ref.replace(/^=/, '');
    const scope: 'workbook' | 'sheet' = entry.Sheet != null ? 'sheet' : 'workbook';
    const scopeSheet = entry.Sheet != null ? (wb.SheetNames[entry.Sheet] ?? undefined) : undefined;

    // A single range: "Sheet1!A1:B10", "'Sheet Name'!C3" or "[2]Control!$B$5"
    const split = ref.includes('#REF!') ? null : splitSheetRef(ref);
    if (split) {
      const targetWorkbook = split.workbook ? (linkMap.get(split.workbook) ?? split.workbook) : null;
      ranges.push({ name: entry.Name, ref, targetSheet: split.sheet, targetWorkbook, cells: split.cells, scope, scopeSheet });
      continue;
    }
    // A formula or a constant: its targets come below; a #REF! name reads nothing
    ranges.push({ name: entry.Name, ref, targetSheet: '', targetWorkbook: null, cells: ref, scope, scopeSheet, targets: [], formula: true });
  }

  resolveFormulaNames(ranges, wb.SheetNames, linkMap, externalLinks);
  return ranges;
}

/**
 * Fill in the targets of names defined by formulas. A definition that uses
 * other names (`TotalLoad = OffBal*(1+ExpenseLoad)`, or a LAMBDA) reads what
 * they read, so the targets are recomputed until no name gains one; each round
 * follows one more step of a chain.
 */
function resolveFormulaNames(
  ranges: NamedRange[],
  sheetNames: readonly string[],
  linkMap: Map<string, string>,
  externalLinks: ReadonlyMap<string, ExternalLink>,
) {
  const formulaNames = ranges.filter((nr) => nr.formula);
  if (formulaNames.length === 0) return;
  // Definitions are read in one pass per scope, as the cells of a scratch sheet
  const byScope = new Map<string, NamedRange[]>();
  for (const nr of formulaNames) {
    const scope = nr.scope === 'sheet' ? (nr.scopeSheet ?? '') : '';
    byScope.set(scope, [...(byScope.get(scope) ?? []), nr]);
  }
  for (let round = 0; round < 20; round++) {
    let changed = false;
    for (const [scope, names] of byScope) {
      const definitions: Record<string, unknown> = {};
      names.forEach((nr, i) => { definitions[`A${i + 1}`] = { t: 'n', v: 0, f: nr.ref }; });
      // No sheet is the definition's own, so every sheet reference comes back
      const { references } = extractReferences(
        definitions as XLSX.WorkSheet, '', '', linkMap, namesVisibleFrom(ranges, scope), new Map(), sheetNames, externalLinks,
      );
      const found = new Map<number, NamedRangeTarget[]>();
      for (const r of references) {
        if (r.tableName) continue;
        const i = Number(r.sourceCell.slice(1)) - 1;
        const remoteName = r.remoteName ?? (r.externalName && !r.targetSheet ? r.namedRangeName : undefined);
        const target: NamedRangeTarget = {
          targetWorkbook: r.targetWorkbook, targetSheet: r.targetSheet, cells: r.cells.join(', '), ...(remoteName ? { remoteName } : {}),
        };
        const list = found.get(i) ?? [];
        const same = list.find((t) => t.targetWorkbook === target.targetWorkbook && t.targetSheet === target.targetSheet && t.remoteName === target.remoteName);
        if (!same) list.push(target);
        else for (const c of target.cells.split(', ')) if (!same.cells.split(', ').includes(c)) same.cells += `, ${c}`;
        found.set(i, list);
      }
      names.forEach((nr, i) => {
        const targets = found.get(i) ?? [];
        if (JSON.stringify(targets) === JSON.stringify(nr.targets)) return;
        changed = true;
        nr.targets = targets;
        nr.targetSheet = targets[0]?.targetSheet ?? '';
        nr.targetWorkbook = targets[0]?.targetWorkbook ?? null;
        nr.cells = targets[0]?.cells ?? nr.ref;
      });
    }
    if (!changed) return;
  }
}

/** Every range a name reads: its targets, or the one range in targetSheet. */
export function namedRangeTargets(nr: NamedRange): NamedRangeTarget[] {
  if (nr.targets) return nr.targets;
  return nr.targetSheet ? [{ targetWorkbook: nr.targetWorkbook, targetSheet: nr.targetSheet, cells: nr.cells }] : [];
}

/**
 * The names a formula on `sheetName` can use, keyed by lower-case name: the
 * workbook's names with that sheet's own names in their place. Each
 * sheet-scoped name is also keyed as `sheet!name`, for a formula elsewhere that
 * qualifies it (Jan!MonthNum), and each workbook name as `!name`, for one that
 * qualifies it with the workbook (Book.xlsx!Rate).
 */
export function namesVisibleFrom(namedRanges: readonly NamedRange[], sheetName: string): Map<string, NamedRange> {
  const map = new Map<string, NamedRange>();
  const own = sheetName.toLowerCase();
  for (const nr of namedRanges) {
    if (nr.scope !== 'workbook' || map.has(nr.name.toLowerCase())) continue;
    map.set(nr.name.toLowerCase(), nr);
    map.set(`!${nr.name.toLowerCase()}`, nr);
  }
  for (const nr of namedRanges) {
    if (nr.scope !== 'sheet' || !nr.scopeSheet) continue;
    const scopeSheet = nr.scopeSheet.toLowerCase();
    map.set(`${scopeSheet}!${nr.name.toLowerCase()}`, nr);
    if (scopeSheet === own) map.set(nr.name.toLowerCase(), nr);
  }
  return map;
}

// ── Excel table extraction ───────────────────────────────────────────────────

/**
 * Excel tables. SheetJS Community Edition does not read table parts, so they
 * come from the zip (`xl/tables/*.xml`); a SheetJS build that exposes
 * `!tables` on a sheet is used when the zip has none.
 */
export function extractTables(wb: XLSX.WorkBook, parts: WorkbookParts = new WorkbookParts(wb)): ExcelTable[] {
  const fromParts = readTables(parts, wb.SheetNames);
  if (fromParts.length > 0) return fromParts;
  const tables: ExcelTable[] = [];
  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName] as Record<string, unknown>;
    if (!ws) continue;
    const rawTables = ws['!tables'];
    if (!Array.isArray(rawTables)) continue;
    for (const entry of rawTables as {
      name?: string;
      displayName?: string;
      ref?: string;
      columns?: Array<{ name?: string } | string>;
    }[]) {
      if (!entry.ref) continue;
      const name = entry.displayName ?? entry.name ?? 'Table';
      let columns: string[] | undefined;
      if (Array.isArray(entry.columns) && entry.columns.length > 0) {
        const names = entry.columns.map((c) =>
          typeof c === 'string' ? c : (c as { name?: string }).name ?? '',
        ).filter(Boolean);
        if (names.length > 0) columns = names;
      }
      tables.push({
        name,
        ref: entry.ref,
        targetSheet: sheetName,
        cells: entry.ref,
        ...(columns ? { columns } : {}),
      });
    }
  }
  return tables;
}

// ── String literal masking ──────────────────────────────────────────────────
// Replace content inside "..." with spaces so regex passes don't match
// ref-like patterns inside string literals. Preserves string length to keep
// index positions stable. Excel uses "" for literal quote inside strings,
// so we greedily consume non-quote chars and "" pairs.
export function maskStringLiterals(formula: string): string {
  return formula.replace(/"(?:[^"]|"")*"/g, (match) => '"' + ' '.repeat(match.length - 2) + '"');
}

/**
 * The formula as Excel shows it, with each link index named:
 * `[3]Sheet!A1` → `[Prior.xlsx]Sheet!A1`, quoted as Excel quotes it when
 * the file name has spaces: `'[Prior Year.xlsx]Sheet'!A1`.
 */
export function displayFormula(formula: string, linkMap: ReadonlyMap<string, string>): string {
  if (linkMap.size === 0 || !formula.includes('[')) return formula;
  const masked = maskStringLiterals(formula);
  // [n] opening a reference to another workbook: followed by its sheet and !, or by ! and a name
  const re = /(?<![\w\][,#@])\[(\d+)\]/g;
  const UNQUOTED_SHEET = /^[^\s!'"(),;+\-*/^&=<>[\]]*!/;
  const QUOTED_SHEET = /^(?:[^']|'')*'!/;
  let out = '';
  let last = 0;
  for (const m of masked.matchAll(re)) {
    const file = linkMap.get(m[1]);
    if (!file) continue;
    const rest = masked.slice(m.index + m[0].length);
    const quoted = formula[m.index - 1] === "'";
    const sheet = (quoted ? QUOTED_SHEET : UNQUOTED_SHEET).exec(rest)?.[0];
    if (sheet === undefined) continue;
    out += formula.slice(last, m.index);
    if (quoted) {
      out += `[${file.replace(/'/g, "''")}]`;
      last = m.index + m[0].length;
    } else {
      const sheetName = sheet.slice(0, -1);
      const needsQuotes = sheetName !== '' && /[^\p{L}\p{N}_.]/u.test(file + sheetName);
      out += needsQuotes ? `'[${file.replace(/'/g, "''")}]${sheetName.replace(/'/g, "''")}'!` : `[${file}]${sheet}`;
      last = m.index + m[0].length + sheet.length;
    }
  }
  return out + formula.slice(last);
}

// ── Reference extraction ────────────────────────────────────────────────────

/** The workbook in a `[Book.xlsx]` qualifier ending right at `index`, if any. */
function externalWorkbookBefore(formula: string, index: number): string | null {
  return /\[([^\]]+)\]$/.exec(formula.slice(0, index))?.[1] ?? null;
}

export function extractReferences(
  sheet: XLSX.WorkSheet,
  sheetName: string,
  workbookName: string,
  linkMap: Map<string, string>,
  namedRangeMap: Map<string, NamedRange>,
  tableMap: Map<string, ExcelTable> = new Map(),
  sheetNames: readonly string[] = [],
  externalLinks: ReadonlyMap<string, ExternalLink> = new Map(),
  /** When given, receives each formula cell with every range it reads, for the cell-level check. */
  deps?: FormulaDeps[],
): { references: SheetReference[]; workload: SheetWorkload } {
  const refs: SheetReference[] = [];
  const workload: SheetWorkload = { totalFormulas: 0, withinSheetRefs: 0, crossSheetRefs: 0, crossFileRefs: 0, brokenRefs: 0, indirectRefs: 0 };
  if (!sheet) return { references: refs, workload };

  const selfSheet = sheetName.toLowerCase();
  const selfWb = workbookName.toLowerCase().replace(EXCEL_EXT_RE, '');
  const sheetIndex = new Map<string, number>();
  sheetNames.forEach((name, i) => {
    if (!sheetIndex.has(name.toLowerCase())) sheetIndex.set(name.toLowerCase(), i);
  });

  // Build a single combined regex for all named range names: \b(Name1|Name2|...)\b(?!!)
  // The (?!!) avoids sheet refs like Sheet2!A1; a name followed by ( is a
  // function call unless the name is a LAMBDA
  let namedRangeRe: RegExp | null = null;
  if (namedRangeMap.size > 0) {
    // One spelling per name, as defined: lower-casing can change a name's
    // letters (İ), and the regex then no longer matches it
    const spellings = new Map<string, string>();
    for (const nr of namedRangeMap.values()) {
      if (!spellings.has(nr.name.toLowerCase())) spellings.set(nr.name.toLowerCase(), nr.name);
    }
    const escaped = [...spellings.values()].map((name) =>
      name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'),
    );
    // A LAMBDA parameter or LET variable is saved as _xlpm.Name and is not the workbook name
    namedRangeRe = new RegExp(`(?<!_xlpm\\.)\\b(${escaped.join('|')})\\b(?!!)`, 'gi');
  }

  // Build a regex for Excel table names: TableName[ means structured reference like TableName[Column]
  // Also match plain TableName\b when not followed by ( (to catch full-table references)
  let tableRe: RegExp | null = null;
  if (tableMap.size > 0) {
    // Longest names first, so Sales.Total wins over Sales
    const escaped = Array.from(tableMap.values())
      .map((t) => t.name)
      .sort((x, y) => y.length - x.length)
      .map((name) => name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'));
    // TableName[ (structured ref, also Query.Result[) or TableName not followed
    // by more of a name, a function call or a sheet qualifier
    tableRe = new RegExp(`(?<![\\w.])(${escaped.join('|')})(?:\\[|(?![\\w(!]))`, 'gi');
  }

  for (const [cellAddr, cell] of Object.entries(sheet)) {
    if (cellAddr.startsWith('!') || !cell || typeof cell !== 'object') continue;
    const formula: string | undefined = (cell as XLSX.CellObject).f;
    if (!formula) continue;
    const formulaText = displayFormula(formula, linkMap);
    // Mask string literals so regex passes don't produce false-positive refs
    // from ref-like patterns inside "..." segments. Keep original for display.
    // The text address of an INDIRECT is a reference, so it is read too.
    const indirect = indirectAddresses(formula);
    const maskedFormula = maskAddressOnly(maskStringLiterals(formula)) + indirect.text;
    workload.indirectRefs += indirect.dynamic;
    workload.brokenRefs += maskedFormula.split('#REF!').length - 1;
    // For the local name and table passes, external names ([1]!Total), tables
    // in other workbooks ([1]!Sales[) and quoted sheet names ('Sales Data'!A1)
    // are blanked too
    let namesFormula = maskedFormula.includes(']!')
      ? maskedFormula.replace(EXTERNAL_NAME_RE, (m) => ' '.repeat(m.length)).replace(EXTERNAL_TABLE_RE, (m) => ' '.repeat(m.length))
      : maskedFormula;
    if (namesFormula.includes("'")) {
      namesFormula = namesFormula.replace(/'(?:[^']|'')*'(?=!)/g, (m) => ' '.repeat(m.length));
    }

    workload.totalFormulas++;

    let match: RegExpExecArray | null;
    // Group matches per (workbook, sheet) pair within this formula
    const byTarget = new Map<string, SheetReference>();
    // Ranges on this formula's own sheet, and the cells of tables it reads, for the cell-level check
    const ownReads: string[] = [];
    const tableReads: Array<{ sheet: string; range: string }> = [];
    const externalTableReads: FormulaDeps['external'] = [];

    function addFormulaReference(targetWorkbook: string | null, targetSheet: string, cellRange: string) {
      if (!targetSheet) return;

      if (targetWorkbook && linkMap.has(targetWorkbook)) {
        targetWorkbook = linkMap.get(targetWorkbook)!;
      }

      // Skip self-sheet references (case-insensitive), but count them
      const tgtSheet = targetSheet.toLowerCase();
      if (!targetWorkbook && tgtSheet === selfSheet) {
        workload.withinSheetRefs++;
        ownReads.push(cellRange);
        return;
      }
      if (targetWorkbook) {
        const tgtWb = targetWorkbook.toLowerCase().replace(EXCEL_EXT_RE, '');
        if (tgtWb === selfWb && tgtSheet === selfSheet) {
          workload.withinSheetRefs++;
          ownReads.push(cellRange);
          return;
        }
      }

      const key = `${targetWorkbook ?? ''}|${targetSheet}`;
      if (!byTarget.has(key)) {
        byTarget.set(key, {
          targetWorkbook,
          targetSheet,
          cells: [],
          formula: formulaText,
          sourceCell: cellAddr,
        });
      }
      byTarget.get(key)!.cells.push(cellRange);
    }

    // A 3D reference covers every sheet from the first to the last in workbook
    // order. An external one records only its two ends, since that workbook's
    // sheet order is unknown. For a local unquoted one (Jan:Dec!A1) the first
    // pass has already recorded the end sheet.
    function add3D(external: string | null, startSheet: string, endSheet: string, cellRange: string, withEnd: boolean) {
      addFormulaReference(external, startSheet, cellRange);
      if (external || withEnd) addFormulaReference(external, endSheet, cellRange);
      if (external) return;
      const a = sheetIndex.get(startSheet.toLowerCase());
      const b = sheetIndex.get(endSheet.toLowerCase());
      if (a === undefined || b === undefined) return;
      for (let i = Math.min(a, b) + 1; i < Math.max(a, b); i++) {
        addFormulaReference(null, sheetNames[i], cellRange);
      }
    }

    // External 3D references ([Book.xlsx]Jan:Mar!A1) are recorded in the 3D
    // pass below, so the first pass skips the end sheet it would otherwise take
    // for a local one.
    const externalSpans3D: Array<[number, number]> = [];
    REF_3D_RE.lastIndex = 0;
    while ((match = REF_3D_RE.exec(maskedFormula)) !== null) {
      if (externalWorkbookBefore(maskedFormula, match.index)) {
        externalSpans3D.push([match.index, match.index + match[0].length]);
      }
    }

    REF_WITH_CELL_RE.lastIndex = 0;
    while ((match = REF_WITH_CELL_RE.exec(maskedFormula)) !== null) {
      const [, wbQuoted, sheetQuoted, wbUnquoted, sheetUnquoted, cellRange] = match;
      if (!wbQuoted && sheetQuoted && match.index > 0 && maskedFormula[match.index - 1] === ']') {
        continue;
      }
      const at = match.index;
      if (externalSpans3D.some(([start, end]) => at > start && at < end)) continue;
      const targetSheet = sheetQuoted ? unescapeQuotedSheetName(sheetQuoted) : sheetUnquoted;
      // Sheet names cannot contain ':', so a quoted 'Jan:Dec' is a 3D span.
      const colon = sheetQuoted ? targetSheet.indexOf(':') : -1;
      if (colon !== -1) {
        add3D(wbQuoted ?? null, targetSheet.slice(0, colon), targetSheet.slice(colon + 1), cellRange, true);
        continue;
      }
      addFormulaReference(wbQuoted ?? wbUnquoted ?? null, targetSheet, cellRange);
    }

    MALFORMED_EXT_QUOTED_RE.lastIndex = 0;
    while ((match = MALFORMED_EXT_QUOTED_RE.exec(maskedFormula)) !== null) {
      const [, wbMalformed, sheetMalformed, cellRange] = match;
      addFormulaReference(wbMalformed, unescapeQuotedSheetName(sheetMalformed), cellRange);
    }

    // Second pass: detect named range references in this formula
    if (namedRangeRe) {
      namedRangeRe.lastIndex = 0;
      let nrMatch: RegExpExecArray | null;
      while ((nrMatch = namedRangeRe.exec(namesFormula)) !== null) {
        const matchedName = nrMatch[0];
        if (insideBrackets(namesFormula, nrMatch.index)) continue; // a column header: T[Rate]
        // [1]!Name is an external name, read below
        if (maskedFormula.slice(Math.max(0, nrMatch.index - 2), nrMatch.index) === ']!') continue;
        // Jan!MonthNum names the sheet whose name it means
        const qualifier = maskedFormula[nrMatch.index - 1] === '!'
          ? /(?:'((?:[^']|'')+)'|([\p{L}\p{N}_.]+))!$/u.exec(maskedFormula.slice(0, nrMatch.index))
          : null;
        const qualifiedSheet = qualifier ? (qualifier[1] ? unescapeQuotedSheetName(qualifier[1]) : qualifier[2]) : null;
        const lower = matchedName.toLowerCase();
        // Book.xlsx!Rate (or any qualifier without a sheet name of its own) means the workbook name
        const nr = qualifiedSheet
          ? (namedRangeMap.get(`${qualifiedSheet.toLowerCase()}!${lower}`) ?? namedRangeMap.get(`!${lower}`))
          : namedRangeMap.get(lower);
        if (!nr) continue;
        if (namesFormula[nrMatch.index + matchedName.length] === '(' && !LAMBDA_RE.test(nr.ref)) continue;
        for (const target of namedRangeTargets(nr)) {
          // A range on this sheet is a within-sheet reference
          if (!target.targetWorkbook && !target.remoteName && target.targetSheet.toLowerCase() === selfSheet) {
            workload.withinSheetRefs++;
            ownReads.push(...target.cells.split(/,\s*/));
            continue;
          }
          const scopeKey = nr.scope === 'sheet' ? `${nr.scopeSheet ?? ''}!` : '';
          const key = `NR|${scopeKey}${nr.name}|${target.targetWorkbook ?? ''}|${target.targetSheet}|${target.remoteName ?? ''}`;
          if (byTarget.has(key)) continue;
          byTarget.set(key, {
            targetWorkbook: target.targetWorkbook,
            targetSheet: target.targetSheet,
            cells: [target.cells],
            formula: formulaText,
            sourceCell: cellAddr,
            namedRangeName: nr.name,
            ...(nr.scope === 'sheet' && nr.scopeSheet ? { namedRangeScopeSheet: nr.scopeSheet } : {}),
            ...(target.remoteName ? { remoteName: target.remoteName } : {}),
          });
        }
      }
    }

    // Third pass: Excel table references. Matching the table name covers every
    // form (Table[Col], Table[[#Headers],[Col]], Query.Result[Col]) with one entry.
    if (tableRe) {
      tableRe.lastIndex = 0;
      let tMatch: RegExpExecArray | null;
      while ((tMatch = tableRe.exec(namesFormula)) !== null) {
        if (insideBrackets(namesFormula, tMatch.index)) continue; // a column header: Sales[Revenue]
        const matchedName = tMatch[1] ?? tMatch[0].replace(/\[$/, '');
        const table = tableMap.get(matchedName.toLowerCase());
        if (!table) continue;
        if (deps) {
          const spec = bracketAt(namesFormula, tMatch.index + matchedName.length);
          for (const range of structuredRanges(table, spec, cellAddr)) tableReads.push({ sheet: table.targetSheet, range });
        }
        // Tables are local to the workbook; skip if same sheet as source
        if (table.targetSheet.toLowerCase() === selfSheet) {
          workload.withinSheetRefs++;
          continue;
        }
        const key = `TBL|${table.name}|${table.targetSheet}`;
        if (!byTarget.has(key)) {
          byTarget.set(key, {
            targetWorkbook: null,
            targetSheet: table.targetSheet,
            cells: [table.cells],
            formula: formulaText,
            sourceCell: cellAddr,
            tableName: table.name,
          });
        }
      }
    }

    // Tables in other workbooks: [1]!Sales[Amount]. buildGraph finds the
    // table's sheet in that workbook when it is loaded.
    EXTERNAL_TABLE_RE.lastIndex = 0;
    while ((match = EXTERNAL_TABLE_RE.exec(maskedFormula)) !== null) {
      const [, wbQuoted, wbUnquoted, name] = match;
      const index = wbQuoted ?? wbUnquoted;
      const targetWorkbook = externalLinks.get(index)?.file ?? linkMap.get(index) ?? index;
      if (deps) externalTableReads.push({ workbook: targetWorkbook, targetSheet: '', range: '', remoteName: name, spec: bracketAt(maskedFormula, match.index + match[0].length) });
      const key = `XT|${name.toLowerCase()}|${targetWorkbook}`;
      if (byTarget.has(key)) continue;
      byTarget.set(key, {
        targetWorkbook,
        targetSheet: '',
        cells: [name],
        formula: formulaText,
        sourceCell: cellAddr,
        tableName: name,
        externalName: true,
      });
    }

    // Plain references to cells on this sheet: B6, $C$1:$C$9
    LOCAL_CELL_RE.lastIndex = 0;
    while ((match = LOCAL_CELL_RE.exec(namesFormula)) !== null) {
      if (namesFormula.includes('[') && insideBrackets(namesFormula, match.index)) continue;
      workload.withinSheetRefs++;
      ownReads.push(match[0]);
    }

    // Fourth pass: [@Rate], [Rate] and [[#This Row],[Rate]] with no table
    // name, in a formula inside a table, read that table
    if (maskedFormula.includes('[')) {
      let home: ExcelTable | null | undefined;
      for (let i = 0; i < maskedFormula.length; i++) {
        if (maskedFormula[i] !== '[') continue;
        const spec = bracketAt(maskedFormula, i);
        const end = i + spec.length + 2;
        if (!spec || /[\p{L}\p{N}_.\]'!]$/u.test(maskedFormula.slice(0, i)) || /^[\p{L}\p{N}_.'!]/u.test(maskedFormula.slice(end))) { i = Math.max(i, end - 1); continue; }
        i = end - 1;
        if (spec.startsWith('@')) workload.withinSheetRefs++;
        if (!deps) continue;
        if (home === undefined) {
          home = [...tableMap.values()].find((t) => {
            const b = rangeBox(t.ref);
            const c = rangeBox(cellAddr);
            return t.targetSheet.toLowerCase() === selfSheet && b && c && c.c1 >= b.c1 && c.c1 <= b.c2 && c.r1 >= b.r1 && c.r1 <= b.r2;
          }) ?? null;
        }
        if (home) for (const range of structuredRanges(home, spec, cellAddr)) tableReads.push({ sheet: sheetName, range });
      }
    }

    REF_3D_RE.lastIndex = 0;
    while ((match = REF_3D_RE.exec(maskedFormula)) !== null) {
      const [, startQuoted, endQuoted, startUnquoted, endUnquoted, cellRange] = match;
      add3D(
        externalWorkbookBefore(maskedFormula, match.index),
        startQuoted ? unescapeQuotedSheetName(startQuoted) : startUnquoted,
        endQuoted ? unescapeQuotedSheetName(endQuoted) : endUnquoted,
        cellRange,
        false,
      );
    }

    // External defined names: [1]!TotalIBNR. The link part usually caches
    // where the name points; when it does not, the sheet is left empty and
    // buildGraph resolves the name against the loaded workbook.
    EXTERNAL_NAME_RE.lastIndex = 0;
    while ((match = EXTERNAL_NAME_RE.exec(maskedFormula)) !== null) {
      const [, wbQuoted, wbUnquoted, name] = match;
      const index = wbQuoted ?? wbUnquoted;
      const link = externalLinks.get(index);
      const targetWorkbook = link?.file ?? linkMap.get(index) ?? index;
      const cached = link?.names.get(name.toLowerCase());
      const key = `XN|${name.toLowerCase()}|${targetWorkbook}`;
      if (byTarget.has(key)) continue;
      byTarget.set(key, {
        targetWorkbook,
        targetSheet: cached?.sheet ?? '',
        cells: [cached?.cells ?? name],
        formula: formulaText,
        sourceCell: cellAddr,
        namedRangeName: name,
        externalName: true,
      });
    }

    for (const ref of byTarget.values()) {
      if (ref.targetWorkbook) {
        workload.crossFileRefs++;
      } else {
        workload.crossSheetRefs++;
      }
      refs.push(ref);
    }
    if (deps) {
      const item = formulaDeps(sheetName, cellAddr, ownReads, tableReads, externalTableReads, byTarget.values(), (book) => book.toLowerCase().replace(EXCEL_EXT_RE, '') === selfWb);
      // An array formula fills a range; its other cells hold no formula of their own
      const output = (cell as XLSX.CellObject).F;
      if (output && output !== cellAddr) item.output = output;
      deps.push(item);
    }
  }

  return { references: refs, workload };
}

/**
 * One formula cell's reads, split into this workbook's ranges and other
 * workbooks'. A reference that names this workbook's own file
 * ([Self.xlsx]B!A1) is a read in this workbook.
 */
function formulaDeps(
  sheet: string, cell: string, ownReads: string[], tableReads: FormulaDeps['reads'],
  externalTableReads: FormulaDeps['external'], refs: Iterable<SheetReference>, isSelf: (workbook: string) => boolean,
): FormulaDeps {
  const reads = [...ownReads.map((range) => ({ sheet, range })), ...tableReads];
  const external: FormulaDeps['external'] = [...externalTableReads];
  for (const ref of refs) {
    const ranges = ref.cells.flatMap((c) => c.split(/,\s*/));
    const local = !ref.targetWorkbook || isSelf(ref.targetWorkbook);
    if (ref.tableName) continue; // in tableReads or externalTableReads
    if (local) {
      if (ref.targetSheet && !ref.remoteName) for (const range of ranges) reads.push({ sheet: ref.targetSheet, range });
      continue;
    }
    const remoteName = ref.targetSheet ? undefined : (ref.remoteName ?? (ref.externalName ? ref.namedRangeName : undefined));
    if (!ref.targetSheet && !remoteName) continue;
    if (remoteName) external.push({ workbook: ref.targetWorkbook!, targetSheet: '', range: '', remoteName });
    else for (const range of ranges) external.push({ workbook: ref.targetWorkbook!, targetSheet: ref.targetSheet, range });
  }
  return { sheet, cell, reads, external };
}

// ── Public API ──────────────────────────────────────────────────────────────

/**
 * Parse a workbook from a raw ArrayBuffer (a fresh upload or a copy restored
 * from IndexedDB).
 */
export function parseWorkbookFromBuffer(data: ArrayBuffer, fileName: string, fileId: string): WorkbookFile {
  const wb = XLSX.read(data, { type: 'array', cellFormula: true, bookFiles: true });
  const parts = new WorkbookParts(wb);
  const externalLinks = readExternalLinks(parts);
  const linkMap = linkFiles(externalLinks);
  repairCellLikeSheetNames(wb, parts, externalLinks);
  const namedRanges = extractNamedRanges(wb, linkMap, externalLinks);
  const tables = extractTables(wb, parts);
  // Build lookup map: lowercase name → ExcelTable
  const tableMap = new Map<string, ExcelTable>();
  for (const t of tables) {
    tableMap.set(t.name.toLowerCase(), t);
  }
  const deps: FormulaDeps[] = [];
  const sheets: ParsedSheet[] = wb.SheetNames.map((sheetName) => {
    const { references, workload } = extractReferences(
      wb.Sheets[sheetName], sheetName, fileName, linkMap, namesVisibleFrom(namedRanges, sheetName), tableMap, wb.SheetNames, externalLinks, deps,
    );
    return { workbookName: fileName, sheetName, references, workload };
  });
  return { id: fileId, name: fileName, originalName: fileName, sheets, namedRanges, tables, cellCheck: analyzeCells(deps) };
}

/** Undo SheetJS's shifting of sheet names like Q1 or M01 in shared formulas. */
function repairCellLikeSheetNames(wb: XLSX.WorkBook, parts: WorkbookParts, externalLinks: Map<string, ExternalLink>) {
  const cellLike = [...wb.SheetNames, ...[...externalLinks.values()].flatMap((l) => l.sheetNames)]
    .filter((name) => CELL_LIKE_SHEET_RE.test(name));
  if (cellLike.length === 0) return;
  const paths = parts.sheetPaths();
  for (const sheetName of wb.SheetNames) {
    const path = paths.get(sheetName);
    if (path && wb.Sheets[sheetName]) repairSharedFormulas(parts, path, wb.Sheets[sheetName], [...new Set(cellLike)]);
  }
}
