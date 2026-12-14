// tests/fixtures/models/xlsx-writer.ts
// A small, dependency-free .xlsx writer for the model fixtures.
//
// SheetJS Community Edition cannot write Excel tables or external-link parts,
// and real Excel files store external references as [1]Sheet!A1 with the
// filename kept in xl/externalLinks/. To get files shaped like the ones Excel
// saves, this writer emits the OOXML parts directly: worksheets with shared
// and array formulas, defined names (workbook, sheet-scoped and formula
// names), tables, external links, hidden sheets and fullCalcOnLoad so Excel
// computes every value when the file is opened.
//
// Formulas are written with external workbooks by filename, e.g.
// `[Claims-Data.xlsx]Ledger!B2` or `'[Claims-Data.xlsx]Paid Triangle'!C4`.
// On write each filename becomes a numeric index ([1], [2], ...) backed by an
// externalLink part, exactly as Excel stores them.

import { crc32, deflateRawSync } from 'node:zlib'
import { writeFileSync } from 'node:fs'
import { join } from 'node:path'

// ── Cells ────────────────────────────────────────────────────────────────────

export type Style = 'text' | 'bold' | 'num' | 'money' | 'pct' | 'factor' | 'date'
const STYLE_INDEX: Record<Style, number> = { text: 0, bold: 1, num: 2, money: 3, pct: 4, factor: 5, date: 6 }

/** A cell value: number, boolean, text, or a formula (a string starting with "="). */
export type Value = string | number | boolean | null | undefined

interface CellSpec {
  value?: string | number | boolean
  formula?: string
  /** 'shared' master: the range the formula is filled across. */
  sharedRef?: string
  /** Index of the shared formula group this cell belongs to. */
  sharedIndex?: number
  /** Array (CSE) formula over this range. */
  arrayRef?: string
  style: number
}

export function colName(index: number): string {
  let n = index + 1
  let s = ''
  while (n > 0) {
    const r = (n - 1) % 26
    s = String.fromCharCode(65 + r) + s
    n = Math.floor((n - 1) / 26)
  }
  return s
}

export function colIndex(letters: string): number {
  let n = 0
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64)
  return n - 1
}

export function addr(col: number, row: number): string {
  return `${colName(col)}${row}`
}

function parseAddr(a: string): { col: number; row: number } {
  const m = /^([A-Z]+)(\d+)$/.exec(a)
  if (!m) throw new Error(`bad cell address ${a}`)
  return { col: colIndex(m[1]), row: Number(m[2]) }
}

/**
 * Shift the relative references in an A1 formula by (dc, dr), the way Excel
 * fills a formula across a range. Sheet-qualified and $-anchored parts are
 * handled; text inside "..." and structured references are left alone.
 */
export function shiftFormula(formula: string, dc: number, dr: number): string {
  let out = ''
  let i = 0
  while (i < formula.length) {
    const ch = formula[i]
    if (ch === '"') {
      const end = formula.indexOf('"', i + 1)
      let j = end
      while (j !== -1 && formula[j + 1] === '"') j = formula.indexOf('"', j + 2)
      const stop = j === -1 ? formula.length : j + 1
      out += formula.slice(i, stop)
      i = stop
      continue
    }
    if (ch === '[') {
      // structured reference or external-workbook qualifier: copy to the matching ]
      let depth = 0
      let j = i
      for (; j < formula.length; j++) {
        if (formula[j] === '[') depth++
        else if (formula[j] === ']' && --depth === 0) break
      }
      out += formula.slice(i, j + 1)
      i = j + 1
      continue
    }
    // a sheet name (or 3D span) before "!" is never shifted: M01!B2, Jan:Dec!C5
    const sheetName = /^[A-Za-z_][\w.]*(?::[A-Za-z_][\w.]*)?!/.exec(formula.slice(i))
    if (sheetName && !/[\w.]/.test(i > 0 ? formula[i - 1] : '')) {
      out += sheetName[0]
      i += sheetName[0].length
      continue
    }
    if (ch === "'") {
      const end = formula.indexOf("'!", i + 1)
      if (end !== -1) {
        out += formula.slice(i, end + 2)
        i = end + 2
        continue
      }
    }
    const m = /^(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\w(])/.exec(formula.slice(i))
    const prev = i > 0 ? formula[i - 1] : ''
    if (m && !/[\w.]/.test(prev)) {
      const [whole, cAbs, cl, rAbs, rw] = m
      const c = cAbs ? cl : colName(colIndex(cl) + dc)
      const r = rAbs ? rw : String(Number(rw) + dr)
      out += `${cAbs}${c}${rAbs}${r}`
      i += whole.length
      continue
    }
    // copy an identifier whole so names like LOG10 or Q1 inside a word stay intact
    const word = /^[A-Za-z_][\w.]*/.exec(formula.slice(i))
    if (word && !/^[A-Z]{1,3}\d/.test(word[0])) {
      out += word[0]
      i += word[0].length
      continue
    }
    out += ch
    i++
  }
  return out
}

// ── Workbook model ───────────────────────────────────────────────────────────

export interface TableSpec {
  name: string
  ref: string
  columns: string[]
  /** Formulas for calculated columns, keyed by column name. */
  calculated?: Record<string, string>
  totalsRow?: boolean
}

export class Sheet {
  readonly name: string
  readonly cells = new Map<string, CellSpec>()
  readonly tables: TableSpec[] = []
  readonly widths: Record<number, number> = {}
  hidden: 0 | 1 | 2 = 0
  private sharedCounter: { n: number }

  constructor(name: string, sharedCounter: { n: number }) {
    this.name = name
    this.sharedCounter = sharedCounter
    this.widths[0] = 30
  }

  /** Set one cell. Strings starting with "=" are formulas. */
  set(a: string, value: Value, style: Style = 'text'): this {
    if (value === null || value === undefined) return this
    let st = STYLE_INDEX[style]
    if (typeof value === 'string' && value.startsWith('=')) {
      if (style === 'text') st = STYLE_INDEX.num
      this.cells.set(a, { formula: value.slice(1), style: st })
    } else {
      if (typeof value === 'number' && style === 'text') st = STYLE_INDEX.num
      this.cells.set(a, { value, style: st })
    }
    return this
  }

  /** Write values left to right starting at `start`. */
  row(start: string, values: Value[], style: Style = 'text'): this {
    const { col, row } = parseAddr(start)
    values.forEach((v, i) => this.set(addr(col + i, row), v, style))
    return this
  }

  /** Write values top to bottom starting at `start`. */
  column(start: string, values: Value[], style: Style = 'text'): this {
    const { col, row } = parseAddr(start)
    values.forEach((v, i) => this.set(addr(col, row + i), v, style))
    return this
  }

  /**
   * Fill `formula` (written for the top-left cell of `range`) across the
   * range as one shared formula, the way Excel saves a filled block.
   */
  fill(range: string, formula: string, style: Style = 'num'): this {
    const [a, b] = range.split(':')
    const p = parseAddr(a)
    const q = parseAddr(b ?? a)
    const si = this.sharedCounter.n++
    const f = formula.startsWith('=') ? formula.slice(1) : formula
    for (let r = p.row; r <= q.row; r++) {
      for (let c = p.col; c <= q.col; c++) {
        const cell: CellSpec = {
          formula: shiftFormula(f, c - p.col, r - p.row),
          style: STYLE_INDEX[style],
          sharedIndex: si,
        }
        if (r === p.row && c === p.col) cell.sharedRef = range
        this.cells.set(addr(c, r), cell)
      }
    }
    return this
  }

  /** An array (Ctrl+Shift+Enter) formula over `range`. */
  array(range: string, formula: string, style: Style = 'num'): this {
    const [a] = range.split(':')
    this.cells.set(a, { formula: formula.replace(/^=/, ''), arrayRef: range, style: STYLE_INDEX[style] })
    return this
  }

  /**
   * Write an Excel table: header row at `topLeft`, then `rows`. Calculated
   * columns hold a formula on every row.
   */
  table(spec: Omit<TableSpec, 'ref'> & { topLeft: string; rows: Value[][]; styles?: Style[] }): this {
    const { col, row } = parseAddr(spec.topLeft)
    this.row(spec.topLeft, spec.columns, 'bold')
    spec.rows.forEach((values, i) => {
      spec.columns.forEach((colNameText, j) => {
        const calc = spec.calculated?.[colNameText]
        const v = calc !== undefined ? calc : values[j]
        this.set(addr(col + j, row + 1 + i), v, spec.styles?.[j] ?? 'text')
      })
    })
    let lastRow = row + spec.rows.length
    if (spec.totalsRow) {
      lastRow++
      this.set(addr(col, lastRow), 'Total', 'bold')
    }
    const ref = `${addr(col, row)}:${addr(col + spec.columns.length - 1, lastRow)}`
    this.tables.push({ name: spec.name, ref, columns: spec.columns, calculated: spec.calculated, totalsRow: spec.totalsRow })
    return this
  }

  width(col: string, w: number): this {
    this.widths[colIndex(col)] = w
    return this
  }
}

interface NameDef {
  name: string
  ref: string
  scopeSheet?: string
  comment?: string
  hidden?: boolean
}

export class Book {
  readonly file: string
  readonly sheets: Sheet[] = []
  readonly names: NameDef[] = []
  private shared = { n: 0 }

  constructor(file: string) {
    this.file = file
  }

  sheet(name: string): Sheet {
    const s = new Sheet(name, this.shared)
    this.sheets.push(s)
    return s
  }

  /** A defined name. `ref` is the formula without "=", e.g. "Inputs!$B$2". */
  name(name: string, ref: string, opts: { scope?: string; comment?: string; hidden?: boolean } = {}): this {
    this.names.push({ name, ref, scopeSheet: opts.scope, comment: opts.comment, hidden: opts.hidden })
    return this
  }

  formulaCount(): number {
    let n = 0
    for (const s of this.sheets) for (const c of s.cells.values()) if (c.formula !== undefined) n++
    return n
  }
}

// ── Serialization ────────────────────────────────────────────────────────────

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS_PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml'

function esc(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
}

function quoteSheet(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !/^[A-Z]{1,3}\d+$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`
}

/** Sheet-name helper for model code: `ref('Paid Triangle', 'B4')` → `'Paid Triangle'!B4`. */
export function ref(sheet: string, cells: string, workbook?: string): string {
  if (!workbook) return `${quoteSheet(sheet)}!${cells}`
  const q = quoteSheet(sheet)
  if (q.startsWith("'")) return `'[${workbook}]${q.slice(1, -1)}'!${cells}`
  return /^[\w.-]+$/.test(workbook) ? `[${workbook}]${q}!${cells}` : `'[${workbook}]${q}'!${cells}`
}

interface ExternalLinks {
  index(file: string): number
  sheetsFor(i: number): string[]
  noteSheet(i: number, sheet: string): void
  files: string[]
}

function externalLinks(): ExternalLinks {
  const files: string[] = []
  const sheets: Set<string>[] = []
  return {
    files,
    index(file: string) {
      let i = files.findIndex((f) => f.toLowerCase() === file.toLowerCase())
      if (i === -1) {
        files.push(file)
        sheets.push(new Set())
        i = files.length - 1
      }
      return i + 1
    },
    sheetsFor: (i) => [...sheets[i - 1]],
    noteSheet: (i, sheet) => sheets[i - 1].add(sheet),
  }
}

/** Replace [File.xlsx] qualifiers with [n] and remember which sheets each link uses. */
function numberExternalRefs(formula: string, links: ExternalLinks): string {
  // quoted: '[File.xlsx]Sheet Name'!  or  '[File.xlsx]Jan':'Dec'! is not valid Excel, so only one form
  let f = formula.replace(/'\[([^\]]+\.xls[xmb]?)\]((?:[^']|'')+)'!/gi, (_m, file: string, sheet: string) => {
    const i = links.index(file)
    for (const s of sheet.split(':')) links.noteSheet(i, s.replace(/''/g, "'"))
    return `'[${i}]${sheet}'!`
  })
  f = f.replace(/\[([^\]]+\.xls[xmb]?)\]([A-Za-z_][\w.]*(?::[A-Za-z_][\w.]*)?)!/gi, (_m, file: string, sheet: string) => {
    const i = links.index(file)
    for (const s of sheet.split(':')) links.noteSheet(i, s)
    return `[${i}]${sheet}!`
  })
  // an external defined name: [File.xlsx]!Name
  f = f.replace(/\[([^\]]+\.xls[xmb]?)\](?=!)/gi, (_m, file: string) => `[${links.index(file)}]`)
  return f
}

function sheetXml(sheet: Sheet, links: ExternalLinks, tableRelIds: string[]): string {
  const rows = new Map<number, { col: number; xml: string }[]>()
  let maxCol = 0
  let maxRow = 0
  for (const [a, cell] of sheet.cells) {
    const { col, row } = parseAddr(a)
    maxCol = Math.max(maxCol, col)
    maxRow = Math.max(maxRow, row)
    const s = cell.style ? ` s="${cell.style}"` : ''
    let xml: string
    if (cell.formula !== undefined) {
      const f = esc(numberExternalRefs(cell.formula, links))
      let fx: string
      if (cell.arrayRef) fx = `<f t="array" ref="${cell.arrayRef}">${f}</f>`
      else if (cell.sharedIndex !== undefined && cell.sharedRef) fx = `<f t="shared" ref="${cell.sharedRef}" si="${cell.sharedIndex}">${f}</f>`
      else if (cell.sharedIndex !== undefined) fx = `<f t="shared" si="${cell.sharedIndex}"/>`
      else fx = `<f>${f}</f>`
      xml = `<c r="${a}"${s}>${fx}<v>0</v></c>`
    } else if (typeof cell.value === 'number') {
      xml = `<c r="${a}"${s}><v>${cell.value}</v></c>`
    } else if (typeof cell.value === 'boolean') {
      xml = `<c r="${a}"${s} t="b"><v>${cell.value ? 1 : 0}</v></c>`
    } else {
      xml = `<c r="${a}"${s} t="inlineStr"><is><t xml:space="preserve">${esc(String(cell.value))}</t></is></c>`
    }
    if (!rows.has(row)) rows.set(row, [])
    rows.get(row)!.push({ col, xml })
  }
  const dim = sheet.cells.size ? `A1:${addr(maxCol, maxRow)}` : 'A1'
  const cols = Object.entries(sheet.widths)
    .sort((a, b) => Number(a[0]) - Number(b[0]))
    .map(([c, w]) => `<col min="${Number(c) + 1}" max="${Number(c) + 1}" width="${w}" customWidth="1"/>`)
    .join('')
  const body = [...rows.entries()]
    .sort((a, b) => a[0] - b[0])
    .map(([r, cs]) => `<row r="${r}">${cs.sort((a, b) => a.col - b.col).map((c) => c.xml).join('')}</row>`)
    .join('')
  const parts = tableRelIds.length
    ? `<tableParts count="${tableRelIds.length}">${tableRelIds.map((id) => `<tablePart r:id="${id}"/>`).join('')}</tableParts>`
    : ''
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<worksheet xmlns="${NS}" xmlns:r="${NS_R}"><dimension ref="${dim}"/>` +
    `<sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>` +
    (cols ? `<cols>${cols}</cols>` : '') +
    `<sheetData>${body}</sheetData>` +
    `<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>` +
    parts +
    `</worksheet>`
  )
}

function tableXml(t: TableSpec, id: number): string {
  const cols = t.columns
    .map((c, i) => {
      const calc = t.calculated?.[c]
      const inner = calc ? `<calculatedColumnFormula>${esc(calc.replace(/^=/, ''))}</calculatedColumnFormula>` : ''
      const totals = t.totalsRow && i === 0 ? ' totalsRowLabel="Total"' : ''
      return `<tableColumn id="${i + 1}" name="${esc(c)}"${totals}>${inner}</tableColumn>`
    })
    .join('')
  const [a, b] = t.ref.split(':')
  const end = parseAddr(b)
  const filterRef = t.totalsRow ? `${a}:${addr(end.col, end.row - 1)}` : t.ref
  const totals = t.totalsRow ? ' totalsRowCount="1"' : ' totalsRowShown="0"'
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<table xmlns="${NS}" id="${id}" name="${esc(t.name)}" displayName="${esc(t.name)}" ref="${t.ref}"${totals}>` +
    `<autoFilter ref="${filterRef}"/><tableColumns count="${t.columns.length}">${cols}</tableColumns>` +
    `<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>`
  )
}

const STYLES_XML =
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
  `<styleSheet xmlns="${NS}">` +
  `<numFmts count="3"><numFmt numFmtId="164" formatCode="#,##0.00_);(#,##0.00)"/><numFmt numFmtId="165" formatCode="0.0%"/><numFmt numFmtId="166" formatCode="0.0000"/></numFmts>` +
  `<fonts count="2"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts>` +
  `<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>` +
  `<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>` +
  `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
  `<cellXfs count="7">` +
  `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>` +
  `<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>` +
  `<xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>` +
  `<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>` +
  `<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>` +
  `<xf numFmtId="166" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>` +
  `<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>` +
  `</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`

/** Serialize a book to the bytes of an .xlsx file. */
export function toXlsx(book: Book, firstTableId = 1): { bytes: Buffer; nextTableId: number } {
  const links = externalLinks()
  const files: [string, string][] = []
  const overrides: string[] = []
  const wbRels: string[] = []
  let tableId = firstTableId

  book.sheets.forEach((sheet, i) => {
    const n = i + 1
    const relIds: string[] = []
    const sheetRels: string[] = []
    sheet.tables.forEach((t, j) => {
      const id = tableId++
      relIds.push(`rId${j + 1}`)
      sheetRels.push(`<Relationship Id="rId${j + 1}" Type="${REL}/table" Target="../tables/table${id}.xml"/>`)
      files.push([`xl/tables/table${id}.xml`, tableXml(t, id)])
      overrides.push(`<Override PartName="/xl/tables/table${id}.xml" ContentType="${CT}.table+xml"/>`)
    })
    files.push([`xl/worksheets/sheet${n}.xml`, sheetXml(sheet, links, relIds)])
    overrides.push(`<Override PartName="/xl/worksheets/sheet${n}.xml" ContentType="${CT}.worksheet+xml"/>`)
    wbRels.push(`<Relationship Id="rId${n}" Type="${REL}/worksheet" Target="worksheets/sheet${n}.xml"/>`)
    if (sheetRels.length) {
      files.push([
        `xl/worksheets/_rels/sheet${n}.xml.rels`,
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS_PKG}">${sheetRels.join('')}</Relationships>`,
      ])
    }
  })

  const sheetIndex = new Map(book.sheets.map((s, i) => [s.name, i]))
  const definedNames = book.names
    .map((d) => {
      const attrs = [`name="${esc(d.name)}"`]
      if (d.scopeSheet !== undefined) {
        const idx = sheetIndex.get(d.scopeSheet)
        if (idx === undefined) throw new Error(`${book.file}: name ${d.name} scoped to missing sheet ${d.scopeSheet}`)
        attrs.push(`localSheetId="${idx}"`)
      }
      if (d.comment) attrs.push(`comment="${esc(d.comment)}"`)
      if (d.hidden) attrs.push('hidden="1"')
      return `<definedName ${attrs.join(' ')}>${esc(numberExternalRefs(d.ref, links))}</definedName>`
    })
    .join('')

  // external links are numbered in the order formulas first mention them
  const sheetCount = book.sheets.length
  const extRefs: string[] = []
  links.files.forEach((file, i) => {
    const n = i + 1
    const rid = `rId${sheetCount + 2 + i}`
    const sheetNames = links.sheetsFor(n).map((s) => `<sheetName val="${esc(s)}"/>`).join('')
    files.push([
      `xl/externalLinks/externalLink${n}.xml`,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<externalLink xmlns="${NS}" xmlns:r="${NS_R}"><externalBook r:id="rId1"><sheetNames>${sheetNames}</sheetNames></externalBook></externalLink>`,
    ])
    files.push([
      `xl/externalLinks/_rels/externalLink${n}.xml.rels`,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS_PKG}"><Relationship Id="rId1" Type="${REL}/externalLinkPath" Target="${esc(file)}" TargetMode="External"/></Relationships>`,
    ])
    overrides.push(`<Override PartName="/xl/externalLinks/externalLink${n}.xml" ContentType="${CT}.externalLink+xml"/>`)
    wbRels.push(`<Relationship Id="${rid}" Type="${REL}/externalLink" Target="externalLinks/externalLink${n}.xml"/>`)
    extRefs.push(`<externalReference r:id="${rid}"/>`)
  })
  wbRels.push(`<Relationship Id="rId${sheetCount + 1}" Type="${REL}/styles" Target="styles.xml"/>`)

  const sheetsXml = book.sheets
    .map((s, i) => {
      const state = s.hidden === 1 ? ' state="hidden"' : s.hidden === 2 ? ' state="veryHidden"' : ''
      return `<sheet name="${esc(s.name)}" sheetId="${i + 1}"${state} r:id="rId${i + 1}"/>`
    })
    .join('')
  const workbookXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<workbook xmlns="${NS}" xmlns:r="${NS_R}"><workbookPr/><bookViews><workbookView/></bookViews>` +
    `<sheets>${sheetsXml}</sheets>` +
    (extRefs.length ? `<externalReferences>${extRefs.join('')}</externalReferences>` : '') +
    (definedNames ? `<definedNames>${definedNames}</definedNames>` : '') +
    `<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`

  files.unshift(
    [
      '[Content_Types].xml',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
        `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        `<Default Extension="xml" ContentType="application/xml"/>` +
        `<Override PartName="/xl/workbook.xml" ContentType="${CT}.sheet.main+xml"/>` +
        `<Override PartName="/xl/styles.xml" ContentType="${CT}.styles+xml"/>` +
        overrides.join('') +
        `</Types>`,
    ],
    [
      '_rels/.rels',
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS_PKG}"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    ],
    ['xl/workbook.xml', workbookXml],
    ['xl/_rels/workbook.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS_PKG}">${wbRels.join('')}</Relationships>`],
    ['xl/styles.xml', STYLES_XML],
  )

  return { bytes: zip(files), nextTableId: tableId }
}

export function writeBook(book: Book, dir: string): void {
  writeFileSync(join(dir, book.file), toXlsx(book).bytes)
}

// ── Zip (deflate, fixed timestamps so output is byte-for-byte reproducible) ──

function zip(entries: [string, string][]): Buffer {
  const DOS_TIME = 0 // 00:00:00
  const DOS_DATE = ((2026 - 1980) << 9) | (1 << 5) | 1 // 2026-01-01
  const locals: Buffer[] = []
  const centrals: Buffer[] = []
  let offset = 0
  for (const [name, text] of entries) {
    const nameBuf = Buffer.from(name, 'utf8')
    const raw = Buffer.from(text, 'utf8')
    const data = deflateRawSync(raw, { level: 9 })
    const crc = crc32(raw)
    const local = Buffer.alloc(30)
    local.writeUInt32LE(0x04034b50, 0)
    local.writeUInt16LE(20, 4)
    local.writeUInt16LE(0x0800, 6) // UTF-8 names
    local.writeUInt16LE(8, 8) // deflate
    local.writeUInt16LE(DOS_TIME, 10)
    local.writeUInt16LE(DOS_DATE, 12)
    local.writeUInt32LE(crc, 14)
    local.writeUInt32LE(data.length, 18)
    local.writeUInt32LE(raw.length, 22)
    local.writeUInt16LE(nameBuf.length, 26)
    local.writeUInt16LE(0, 28)
    const central = Buffer.alloc(46)
    central.writeUInt32LE(0x02014b50, 0)
    central.writeUInt16LE(20, 4)
    central.writeUInt16LE(20, 6)
    central.writeUInt16LE(0x0800, 8)
    central.writeUInt16LE(8, 10)
    central.writeUInt16LE(DOS_TIME, 12)
    central.writeUInt16LE(DOS_DATE, 14)
    central.writeUInt32LE(crc, 16)
    central.writeUInt32LE(data.length, 20)
    central.writeUInt32LE(raw.length, 24)
    central.writeUInt16LE(nameBuf.length, 28)
    central.writeUInt32LE(offset, 42)
    locals.push(local, nameBuf, data)
    centrals.push(central, nameBuf)
    offset += local.length + nameBuf.length + data.length
  }
  const cd = Buffer.concat(centrals)
  const end = Buffer.alloc(22)
  end.writeUInt32LE(0x06054b50, 0)
  end.writeUInt16LE(entries.length, 8)
  end.writeUInt16LE(entries.length, 10)
  end.writeUInt32LE(cd.length, 12)
  end.writeUInt32LE(offset, 16)
  return Buffer.concat([...locals, cd, end])
}
