// tests/unit/parser.error.test.ts
// Covers: PARSE-09 (empty workbook), PARSE-10 (corrupt file rejection), PARSE-11 (circular refs)
import * as XLSX from 'xlsx'
import { readFileSync } from 'node:fs'
import { describe, it, expect, beforeAll } from 'vitest'
import { FIXTURES } from '../fixtures/index'
import { parseWorkbookFromBuffer, extractReferences } from '../../src/lib/parser'

const toArrayBuffer = (buf: Buffer) => buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength) as ArrayBuffer

// ── PARSE-09: Empty workbook ─────────────────────────────────────────────────
describe('extractReferences — empty workbook (PARSE-09)', () => {
  it('returns zero references for an empty workbook', () => {
    // empty.xlsx: Sheet1 has plain values, no formula cells
    const buf = readFileSync(FIXTURES.empty)
    const wb = XLSX.read(buf, { type: 'buffer', cellFormula: true })
    const { references } = extractReferences(
      wb.Sheets['Sheet1'], 'Sheet1', 'empty.xlsx', new Map(), new Map()
    )
    expect(references).toHaveLength(0)
  })

  it('returns all-zero workload metrics for an empty workbook', () => {
    const buf = readFileSync(FIXTURES.empty)
    const wb = XLSX.read(buf, { type: 'buffer', cellFormula: true })
    const { workload } = extractReferences(
      wb.Sheets['Sheet1'], 'Sheet1', 'empty.xlsx', new Map(), new Map()
    )
    expect(workload.totalFormulas).toBe(0)
    expect(workload.crossSheetRefs).toBe(0)
    expect(workload.crossFileRefs).toBe(0)
    expect(workload.withinSheetRefs).toBe(0)
  })
})

// ── PARSE-10: Corrupt file rejection ─────────────────────────────────────────
describe('parseWorkbookFromBuffer — malformed file (PARSE-10)', () => {
  it('throws an Error (not a crash or a silent result) for a corrupt .xlsx file', () => {
    // malformed.xlsx: PK header + garbage bytes — XLSX.read() throws on parse.
    // Do NOT assert on error message text — SheetJS error messages vary by version
    const buf = readFileSync(FIXTURES.malformed)
    expect(() => parseWorkbookFromBuffer(toArrayBuffer(buf), 'malformed.xlsx', 'test-id')).toThrow(Error)
  })
})

// ── PARSE-11: Circular references ────────────────────────────────────────────
describe('extractReferences — circular references (PARSE-11)', () => {
  let wb: XLSX.WorkBook

  beforeAll(() => {
    // circular.xlsx: Sheet1.A1.f = 'Sheet2!A1', Sheet2.A1.f = 'Sheet1!A1'
    // extractReferences() is pure regex — no traversal, no recursion.
    // Both sheets must extract without hanging.
    const buf = readFileSync(FIXTURES.circular)
    wb = XLSX.read(buf, { type: 'buffer', cellFormula: true })
  })

  it('PARSE-11: Sheet1 extracts circular ref to Sheet2 without hanging', () => {
    const { references } = extractReferences(
      wb.Sheets['Sheet1'], 'Sheet1', 'circular.xlsx', new Map(), new Map()
    )
    expect(references).toHaveLength(1)
    expect(references[0].targetSheet).toBe('Sheet2')
    expect(references[0].targetWorkbook).toBeNull()
  })

  it('PARSE-11: Sheet2 extracts circular ref back to Sheet1 without hanging', () => {
    const { references } = extractReferences(
      wb.Sheets['Sheet2'], 'Sheet2', 'circular.xlsx', new Map(), new Map()
    )
    expect(references).toHaveLength(1)
    expect(references[0].targetSheet).toBe('Sheet1')
    expect(references[0].targetWorkbook).toBeNull()
  })

  it('PARSE-11: workload metrics are correct for each circular sheet', () => {
    const { workload: w1 } = extractReferences(
      wb.Sheets['Sheet1'], 'Sheet1', 'circular.xlsx', new Map(), new Map()
    )
    expect(w1.totalFormulas).toBe(1)
    expect(w1.crossSheetRefs).toBe(1)

    const { workload: w2 } = extractReferences(
      wb.Sheets['Sheet2'], 'Sheet2', 'circular.xlsx', new Map(), new Map()
    )
    expect(w2.totalFormulas).toBe(1)
    expect(w2.crossSheetRefs).toBe(1)
  })
})

// ── PARSE-19: parseWorkbookFromBuffer success path ──────────────────────────────────────

describe('parseWorkbookFromBuffer — success path (PARSE-19)', () => {
  it('PARSE-19: resolves with a WorkbookFile containing the correct id and name', () => {
    const buf = readFileSync(FIXTURES.crossSheet)
    const result = parseWorkbookFromBuffer(toArrayBuffer(buf), 'cross-sheet.xlsx', 'test-id-123')
    expect(result.id).toBe('test-id-123')
    expect(result.name).toBe('cross-sheet.xlsx')
  })

  it('PARSE-19: resolved WorkbookFile has sheets, namedRanges, and tables arrays', () => {
    const buf = readFileSync(FIXTURES.crossSheet)
    const result = parseWorkbookFromBuffer(toArrayBuffer(buf), 'cross-sheet.xlsx', 'test-id')
    expect(result.sheets.length).toBeGreaterThan(0)
    expect(Array.isArray(result.namedRanges)).toBe(true)
    expect(Array.isArray(result.tables)).toBe(true)
  })

  it('PARSE-19: resolved sheets contain references detected from formulas', () => {
    // cross-sheet.xlsx has Sheet1.A1.f = 'Sheet2!A1' — should detect one cross-sheet ref
    const buf = readFileSync(FIXTURES.crossSheet)
    const result = parseWorkbookFromBuffer(toArrayBuffer(buf), 'cross-sheet.xlsx', 'test-id')
    const sheet1 = result.sheets.find(s => s.sheetName === 'Sheet1')
    expect(sheet1).toBeDefined()
    expect(sheet1!.references).toHaveLength(1)
    expect(sheet1!.references[0].targetSheet).toBe('Sheet2')
  })
})
