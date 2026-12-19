import type * as XLSX from 'xlsx';
import type { ExcelTable } from '../types';

// Reads the OOXML parts of an .xlsx that SheetJS Community Edition reads
// incompletely: worksheet paths, table parts, external-link parts and the raw
// shared formulas. The parts come from `wb.files`, which SheetJS fills when
// `read` is called with `bookFiles: true`. A workbook without them (.xls,
// .xlsb) gives empty results.

// File entry from SheetJS bookFiles: a string, raw bytes, or a CFB-style
// object with `.content`.
interface CfbEntry { content: unknown; [k: string]: unknown }

function decodeEntry(entry: unknown): string | null {
  if (!entry) return null;
  if (typeof entry === 'string') return entry;
  if (entry instanceof Uint8Array || entry instanceof ArrayBuffer) return new TextDecoder().decode(entry);
  const content = (entry as CfbEntry).content;
  if (!content) return null;
  if (typeof content === 'string') return content;
  if (content instanceof Uint8Array || content instanceof ArrayBuffer) return new TextDecoder().decode(content);
  // Node Buffer (a Uint8Array that may fail instanceof across realms)
  if (typeof (content as { toString?: unknown }).toString === 'function') {
    return (content as { toString: (enc: string) => string }).toString('utf8');
  }
  return null;
}

export class WorkbookParts {
  private readonly files: Record<string, unknown>;
  private lowerKeys: Map<string, string> | null = null;

  constructor(wb: XLSX.WorkBook) {
    this.files = ((wb as unknown as Record<string, unknown>).files as Record<string, unknown> | undefined) ?? {};
  }

  /** The text of the part at `path` (no leading slash), or null. */
  read(path: string): string | null {
    const direct = this.files[path] ?? this.files[`/${path}`];
    if (direct) return decodeEntry(direct);
    if (!this.lowerKeys) {
      this.lowerKeys = new Map(Object.keys(this.files).map((k) => [k.replace(/^\//, '').toLowerCase(), k]));
    }
    const key = this.lowerKeys.get(path.toLowerCase());
    return key ? decodeEntry(this.files[key]) : null;
  }

  /** Relationship id → target path for the part at `path`. */
  rels(path: string): Map<string, { type: string; target: string }> {
    const map = new Map<string, { type: string; target: string }>();
    const slash = path.lastIndexOf('/');
    const dir = slash === -1 ? '' : path.slice(0, slash);
    const xml = this.read(`${dir ? `${dir}/` : ''}_rels/${path.slice(slash + 1)}.rels`);
    if (!xml) return map;
    for (const tag of xml.match(/<(?:\w+:)?Relationship\b[^>]*>/g) ?? []) {
      const id = attr(tag, 'Id');
      const target = attr(tag, 'Target');
      if (!id || target === null) continue;
      const external = attr(tag, 'TargetMode') === 'External';
      map.set(id, { type: attr(tag, 'Type') ?? '', target: external ? target : resolvePath(dir, target) });
    }
    return map;
  }

  /** Sheet name → worksheet part path, from xl/workbook.xml. */
  sheetPaths(): Map<string, string> {
    const map = new Map<string, string>();
    const xml = this.read('xl/workbook.xml');
    if (!xml) return map;
    const rels = this.rels('xl/workbook.xml');
    for (const tag of xml.match(/<(?:\w+:)?sheet\b[^>]*>/g) ?? []) {
      const name = attr(tag, 'name');
      const rid = attr(tag, 'r:id') ?? attr(tag, 'id');
      const target = rid ? rels.get(rid)?.target : undefined;
      if (name !== null && target) map.set(name, target);
    }
    return map;
  }
}

/** Resolve a relationship target against the directory of its source part. */
function resolvePath(dir: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1);
  const parts = dir ? dir.split('/') : [];
  for (const seg of target.split('/')) {
    if (seg === '..') parts.pop();
    else if (seg !== '.' && seg !== '') parts.push(seg);
  }
  return parts.join('/');
}

export function decodeXml(s: string): string {
  return s.replace(/&(?:#x([0-9a-fA-F]+)|#(\d+)|(amp|lt|gt|quot|apos));/g, (_m, hex: string, dec: string, named: string) => {
    if (hex) return String.fromCodePoint(parseInt(hex, 16));
    if (dec) return String.fromCodePoint(parseInt(dec, 10));
    return { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }[named as 'amp']!;
  });
}

/** The decoded value of attribute `name` in an XML start tag, or null. */
export function attr(tag: string, name: string): string | null {
  const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const m = new RegExp(`\\s${escaped}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`).exec(tag);
  if (!m) return null;
  return decodeXml(m[1] ?? m[2]);
}

// ── Tables ───────────────────────────────────────────────────────────────────

/** Excel tables, from the table parts each worksheet links to. */
export function readTables(parts: WorkbookParts, sheetNames: readonly string[]): ExcelTable[] {
  const tables: ExcelTable[] = [];
  const paths = parts.sheetPaths();
  for (const sheetName of sheetNames) {
    const sheetPath = paths.get(sheetName);
    if (!sheetPath) continue;
    for (const rel of parts.rels(sheetPath).values()) {
      if (!/\/table$/.test(rel.type)) continue;
      const xml = parts.read(rel.target);
      const tag = xml ? /<(?:\w+:)?table\b[^>]*>/.exec(xml)?.[0] : undefined;
      if (!xml || !tag) continue;
      const ref = attr(tag, 'ref');
      const name = attr(tag, 'displayName') ?? attr(tag, 'name');
      if (!ref || !name) continue;
      const columns = (xml.match(/<(?:\w+:)?tableColumn\b[^>]*>/g) ?? [])
        .map((t) => attr(t, 'name') ?? '')
        .filter(Boolean);
      const totalsRows = Number(attr(tag, 'totalsRowCount') ?? 0);
      tables.push({ name, ref, targetSheet: sheetName, cells: ref, ...(columns.length ? { columns } : {}), ...(totalsRows > 0 ? { totalsRows } : {}) });
    }
  }
  return tables;
}

// ── External links ──────────────────────────────────────────────────────────

export interface ExternalName {
  sheet: string;
  cells: string;
}

export interface ExternalLink {
  /** The linked file's name, without its folder. */
  file: string;
  /** The linked workbook's sheet names, as cached in the link part. */
  sheetNames: string[];
  /** Workbook-scope names in the linked workbook, lowercase name → target. */
  names: Map<string, ExternalName>;
}

/**
 * Formulas name an external workbook by its 1-based position among the
 * workbook's <externalReference> elements: `[1]Sheet!A1`. Returns those
 * positions as strings mapped to the link they name. Without workbook.xml,
 * falls back to the externalLinkN.xml part numbers.
 */
export function readExternalLinks(parts: WorkbookParts): Map<string, ExternalLink> {
  const out = new Map<string, ExternalLink>();
  const linkPaths: string[] = [];
  const wbXml = parts.read('xl/workbook.xml');
  if (wbXml) {
    const rels = parts.rels('xl/workbook.xml');
    for (const tag of wbXml.match(/<(?:\w+:)?externalReference\b[^>]*>/g) ?? []) {
      const rid = attr(tag, 'r:id') ?? attr(tag, 'id');
      const target = rid ? rels.get(rid)?.target : undefined;
      if (target) linkPaths.push(target);
    }
  }
  if (linkPaths.length === 0) {
    for (let i = 1; parts.read(`xl/externalLinks/externalLink${i}.xml.rels`) !== null || parts.read(`xl/externalLinks/externalLink${i}.xml`) !== null; i++) {
      linkPaths.push(`xl/externalLinks/externalLink${i}.xml`);
    }
  }

  linkPaths.forEach((path, i) => {
    const xml = parts.read(path) ?? '';
    const book = /<(?:\w+:)?externalBook\b[^>]*>/.exec(xml)?.[0];
    const rid = book ? attr(book, 'r:id') ?? attr(book, 'id') : null;
    const rels = parts.rels(path);
    const target = (rid ? rels.get(rid)?.target : undefined) ?? [...rels.values()][0]?.target;
    if (!target) return;
    const file = decodeUriSafe(target.replace(/\\/g, '/').split('/').pop() ?? target);
    if (!file) return;
    const sheetNames = (xml.match(/<(?:\w+:)?sheetName\b[^>]*>/g) ?? []).map((t) => attr(t, 'val') ?? '');
    const names = new Map<string, ExternalName>();
    for (const tag of xml.match(/<(?:\w+:)?definedName\b[^>]*>/g) ?? []) {
      const name = attr(tag, 'name');
      const refersTo = attr(tag, 'refersTo');
      if (!name || !refersTo || attr(tag, 'sheetId') !== null) continue;
      const parsed = splitSheetRef(refersTo.replace(/^=/, ''));
      if (parsed?.sheet && !parsed.workbook) names.set(name.toLowerCase(), { sheet: parsed.sheet, cells: parsed.cells });
    }
    out.set(String(i + 1), { file, sheetNames, names });
  });
  return out;
}

/** Percent-decode a link target's file name; a literal % (Rates 100%.xlsx) is kept as is. */
function decodeUriSafe(s: string): string {
  try {
    return decodeURIComponent(s);
  } catch {
    return s;
  }
}

/**
 * Split a single sheet-qualified reference such as `'IBNR Summary'!$E$15`,
 * `[2]Control!$B$5` or `'[2]Sheet Name'!A1` into its parts. Returns null for
 * anything else, such as a formula.
 */
export function splitSheetRef(ref: string): { workbook: string | null; sheet: string; cells: string } | null {
  const m = /^(?:'(?:\[([^\]]+)\])?((?:[^']|'')+)'|(?:\[([^\]]+)\])?([^'![\]()=,+\-*/&^<>" ]+))!(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+)$/.exec(ref.trim());
  if (!m) return null;
  const [, wbQuoted, sheetQuoted, wbUnquoted, sheetUnquoted, cells] = m;
  return {
    workbook: wbQuoted ?? wbUnquoted ?? null,
    sheet: sheetQuoted ? sheetQuoted.replace(/''/g, "'") : sheetUnquoted,
    cells,
  };
}

// ── Shared formulas ─────────────────────────────────────────────────────────

/** A sheet name SheetJS would mistake for a cell address. */
export const CELL_LIKE_SHEET_RE = /^\$?[A-Za-z]{1,3}\$?\d+$/;

/**
 * SheetJS expands a shared formula by shifting every cell-like token in it,
 * including sheet names such as Q1 or M01, so `SUM(Q1:Q4!C12)` filled right
 * becomes `SUM(R1:R4!D12)`. For a sheet whose shared formulas mention any of
 * `cellLikeSheets`, this re-expands them from the raw worksheet XML with
 * `shiftFormula`, which leaves sheet names alone, and writes the result back
 * to the cells' `f`.
 */
export function repairSharedFormulas(
  parts: WorkbookParts,
  sheetPath: string,
  sheet: XLSX.WorkSheet,
  cellLikeSheets: readonly string[],
): void {
  if (cellLikeSheets.length === 0) return;
  const xml = parts.read(sheetPath);
  if (!xml || !xml.includes('t="shared"')) return;
  const mention = new RegExp(
    `(?<![\\w.])(?:${cellLikeSheets.map((s) => s.replace(/[.*+?^${}()|[\]\\$]/g, '\\$&')).join('|')})(?![\\w(])`,
    'i',
  );

  const masters = new Map<string, { formula: string; col: number; row: number }>();
  const dependents: Array<{ address: string; si: string }> = [];
  // <f> is the first child of <c> in a worksheet.
  const cellRe = /<(?:\w+:)?c\b([^>]*?)(?:\/>|>\s*<(?:\w+:)?f\b([^>]*?)(?:\/>|>([^<]*)<\/(?:\w+:)?f>))/g;
  let m: RegExpExecArray | null;
  while ((m = cellRe.exec(xml)) !== null) {
    const fAttrs = m[2];
    if (fAttrs === undefined || !/\st\s*=\s*"shared"/.test(fAttrs)) continue;
    const address = attr(m[1], 'r');
    const si = attr(fAttrs, 'si');
    if (!address || si === null) continue;
    const text = m[3] !== undefined ? decodeXml(m[3]) : '';
    if (text && attr(fAttrs, 'ref') !== null) {
      if (!mention.test(text)) continue;
      const a = parseAddress(address);
      if (a) masters.set(si, { formula: text, ...a });
    } else {
      dependents.push({ address, si });
    }
  }
  if (masters.size === 0) return;

  for (const { address, si } of dependents) {
    const master = masters.get(si);
    const cell = (sheet as Record<string, XLSX.CellObject | undefined>)[address];
    const a = parseAddress(address);
    if (!master || !cell || !a) continue;
    cell.f = shiftFormula(master.formula, a.col - master.col, a.row - master.row);
  }
}

function colToIndex(letters: string): number {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

function indexToCol(index: number): string {
  let n = index + 1;
  let s = '';
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

const MAX_COL = 16383; // XFD
const MAX_ROW = 1048576;

function inGrid(col: string, row: string): boolean {
  const r = Number(row);
  return colToIndex(col) <= MAX_COL && r >= 1 && r <= MAX_ROW;
}

function parseAddress(a: string): { col: number; row: number } | null {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(a);
  return m ? { col: colToIndex(m[1]), row: Number(m[2]) } : null;
}

const SHIFT_TOKENS = new RegExp(
  [
    '("(?:[^"]|"")*")', // 1 string literal
    "('(?:[^']|'')*'!?)", // 2 quoted sheet name
    '(\\[)', // 3 bracket: external qualifier or structured reference
    '((?<![\\w.$])[\\w.\\u00C0-\\uFFFF]+(?::[\\w.\\u00C0-\\uFFFF]+)?!)', // 4 unquoted sheet name or 3D span
    '((?<![\\w.$])\\$?[A-Z]{1,3}:\\$?[A-Z]{1,3}(?![\\w(!.]))', // 5 whole columns
    '((?<![\\w.$])\\$?\\d+:\\$?\\d+(?![\\w(!.]))', // 6 whole rows
    '((?<![\\w.])\\$?[A-Z]{1,3}\\$?\\d+(?![\\w(!.]))', // 7 cell
    '([A-Za-z_\\\\\\u00C0-\\uFFFF][\\w.\\u00C0-\\uFFFF]*)', // 8 other identifier: function, name, TRUE
  ].join('|'),
  'gy',
);

/**
 * Shift the relative cell references in an A1 formula by (dc, dr), the way
 * Excel fills a shared formula. Sheet names, text, structured references and
 * $-anchored parts are left alone.
 */
export function shiftFormula(formula: string, dc: number, dr: number): string {
  let out = '';
  let i = 0;
  const shiftCol = (abs: string, col: string) => abs + (abs ? col : indexToCol(colToIndex(col) + dc));
  const shiftRow = (abs: string, row: string) => abs + (abs ? row : String(Number(row) + dr));
  while (i < formula.length) {
    SHIFT_TOKENS.lastIndex = i;
    const m = SHIFT_TOKENS.exec(formula);
    if (!m) {
      out += formula[i++];
      continue;
    }
    const [whole, , , bracket, , cols, rows, cell] = m;
    if (bracket) {
      let depth = 0;
      let j = i;
      for (; j < formula.length; j++) {
        if (formula[j] === "'" && depth > 0) j++; // '[ or '] escapes a bracket in a column name
        else if (formula[j] === '[') depth++;
        else if (formula[j] === ']' && --depth === 0) break;
      }
      out += formula.slice(i, j + 1);
      i = j + 1;
      continue;
    }
    if (cols) {
      const [a, b] = cols.split(':');
      const [, aAbs, aCol] = /^(\$?)([A-Z]+)$/.exec(a)!;
      const [, bAbs, bCol] = /^(\$?)([A-Z]+)$/.exec(b)!;
      out += inGrid(aCol, '1') && inGrid(bCol, '1') ? `${shiftCol(aAbs, aCol)}:${shiftCol(bAbs, bCol)}` : cols;
    } else if (rows) {
      const [a, b] = rows.split(':');
      const [, aAbs, aRow] = /^(\$?)(\d+)$/.exec(a)!;
      const [, bAbs, bRow] = /^(\$?)(\d+)$/.exec(b)!;
      out += `${shiftRow(aAbs, aRow)}:${shiftRow(bAbs, bRow)}`;
    } else if (cell) {
      const [, cAbs, col, rAbs, row] = /^(\$?)([A-Z]+)(\$?)(\d+)$/.exec(cell)!;
      // XFE1 or A1048577 is outside the grid, so it is a name, not a cell
      out += inGrid(col, row) ? shiftCol(cAbs, col) + shiftRow(rAbs, row) : cell;
    } else {
      out += whole;
    }
    i += whole.length;
  }
  return out;
}
