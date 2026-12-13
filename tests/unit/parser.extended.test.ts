// tests/unit/parser.extended.test.ts
// Covers: PARSE-19 (3D refs), PARSE-20 (spill refs), PARSE-21 (structured table refs)
// Each form must produce at most one reference per formula and target.
import * as XLSX from 'xlsx'
import { describe, it, expect } from 'vitest'
import { extractReferences, parseWorkbookFromBuffer } from '../../src/lib/parser'
import type { ExcelTable } from '../../src/types'

// ── Helpers ─────────────────────────────────────────────────────────────────

function refsFor(
  formula: string,
  sourceSheet: string,
  tableMap: Map<string, ExcelTable> = new Map(),
  sheetNames: string[] = [],
) {
  const sheet: XLSX.WorkSheet = { A1: { t: 'n', v: 0, f: formula }, '!ref': 'A1:A1' }
  return extractReferences(sheet, sourceSheet, 'test.xlsx', new Map(), new Map(), tableMap, sheetNames)
}

/** Every (workbook, sheet, table) target appears at most once per formula. */
function expectOneRefPerTarget(references: { targetWorkbook: string | null; targetSheet: string; tableName?: string; namedRangeName?: string }[]) {
  const keys = references.map((r) => `${r.targetWorkbook ?? ''}|${r.targetSheet}|${r.tableName ?? ''}|${r.namedRangeName ?? ''}`)
  expect(keys).toEqual([...new Set(keys)])
}

// ── PARSE-19: 3D References (Sheet1:Sheet3!A1) ──────────────────────────────
// Given the workbook's sheet order, a 3D reference covers every sheet from the
// first to the last. Without it, only the two end sheets are known.

describe('extractReferences — 3D references (PARSE-19)', () => {
  it('PARSE-19a: unquoted Sheet1:Sheet3!A1 references both end sheets once each', () => {
    const { references } = refsFor('SUM(Sheet1:Sheet3!A1)', 'Summary')
    expect(references.map((r) => r.targetSheet).sort()).toEqual(['Sheet1', 'Sheet3'])
    expect(references.every((r) => r.cells.includes('A1'))).toBe(true)
  })

  it('PARSE-19b: quoted \'Jan\':\'Mar\'!B2:B100 references Jan with its range', () => {
    const { references } = refsFor("SUM('Jan':'Mar'!B2:B100)", 'Summary')
    const jan = references.find((r) => r.targetSheet === 'Jan')
    expect(jan?.cells).toContain('B2:B100')
    expectOneRefPerTarget(references)
  })

  it('PARSE-19c: 3D ref with spaces in sheet names', () => {
    const { references } = refsFor("SUM('Sheet 1':'Sheet 3'!A1:A10)", 'Summary')
    expect(references.map((r) => r.targetSheet)).toContain('Sheet 1')
    expectOneRefPerTarget(references)
  })

  it('PARSE-19d: 3D ref counted as cross-sheet ref in workload', () => {
    const { workload } = refsFor('SUM(Sheet1:Sheet3!A1)', 'Summary')
    expect(workload.crossSheetRefs).toBeGreaterThanOrEqual(1)
    expect(workload.totalFormulas).toBe(1)
  })

  it('PARSE-19e: 3D ref where both sheets equal source sheet is within-sheet', () => {
    const { references, workload } = refsFor('SUM(Sheet1:Sheet1!A1)', 'Sheet1')
    expect(references).toHaveLength(0)
    expect(workload.withinSheetRefs).toBeGreaterThanOrEqual(1)
  })

  it('PARSE-19f: a 3D ref and a plain ref to the same sheet make one reference', () => {
    const { references, workload } = refsFor('SUM(Jan:Mar!B5)+Jan!C1', 'Summary')
    expectOneRefPerTarget(references)
    expect(references.find((r) => r.targetSheet === 'Jan')?.cells.sort()).toEqual(['B5', 'C1'])
    expect(workload.crossSheetRefs).toBe(references.length)
  })

  const months = ['Summary', 'Jan', 'Feb', 'Mar', 'Apr']

  it('PARSE-19g: Jan:Mar!B5 includes the sheets in between, in workbook order', () => {
    const { references, workload } = refsFor('SUM(Jan:Mar!B5)', 'Summary', new Map(), months)
    expect(references.map((r) => r.targetSheet).sort()).toEqual(['Feb', 'Jan', 'Mar'])
    expect(references.every((r) => r.cells.join() === 'B5')).toBe(true)
    expect(workload.crossSheetRefs).toBe(3)
  })

  it('PARSE-19h: a reversed range (Mar:Jan) covers the same sheets', () => {
    const { references } = refsFor("SUM('Mar':'Jan'!B5)", 'Summary', new Map(), months)
    expect(references.map((r) => r.targetSheet).sort()).toEqual(['Feb', 'Jan', 'Mar'])
    expectOneRefPerTarget(references)
  })

  it('PARSE-19i: sheet names match case-insensitively; in-between sheets keep their own names', () => {
    const { references } = refsFor('SUM(jan:MAR!B5)', 'Summary', new Map(), months)
    expect(references.map((r) => r.targetSheet).sort()).toEqual(['Feb', 'MAR', 'jan'])
    expectOneRefPerTarget(references)
  })

  it('PARSE-19j: the source sheet inside the range counts as within-sheet', () => {
    const { references, workload } = refsFor('SUM(Jan:Mar!B5)', 'Feb', new Map(), months)
    expect(references.map((r) => r.targetSheet).sort()).toEqual(['Jan', 'Mar'])
    expect(workload.withinSheetRefs).toBe(1)
  })

  it('PARSE-19k: a 3D ref plus a plain ref to a middle sheet make one reference', () => {
    const { references } = refsFor('SUM(Jan:Mar!B5)+Feb!C1', 'Summary', new Map(), months)
    expectOneRefPerTarget(references)
    expect(references.find((r) => r.targetSheet === 'Feb')?.cells.sort()).toEqual(['B5', 'C1'])
  })

  it('PARSE-19l: an end sheet missing from the workbook falls back to the two ends', () => {
    const { references } = refsFor('SUM(Jan:Dec!B5)', 'Summary', new Map(), months)
    expect(references.map((r) => r.targetSheet).sort()).toEqual(['Dec', 'Jan'])
  })

  it('PARSE-19n: an external 3D ref points at the other workbook, never at local sheets', () => {
    const { references, workload } = refsFor('SUM([Other.xlsx]Jan:Mar!B5)', 'Summary', new Map(), months)
    expect(references.map((r) => `${r.targetWorkbook}|${r.targetSheet}`).sort()).toEqual([
      'Other.xlsx|Jan',
      'Other.xlsx|Mar',
    ])
    expect(workload.crossFileRefs).toBe(2)
    expect(workload.crossSheetRefs).toBe(0)
  })

  it('PARSE-19m: parsing a workbook expands 3D refs using its own sheet order', () => {
    const wb = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(wb, { A1: { t: 'n', v: 0, f: 'SUM(Q1:Q4!B5)' }, '!ref': 'A1' }, 'Total')
    for (const name of ['Q1', 'Q2', 'Q3', 'Q4']) {
      XLSX.utils.book_append_sheet(wb, { B5: { t: 'n', v: 1 }, '!ref': 'B5' }, name)
    }
    const buffer = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer
    const parsed = parseWorkbookFromBuffer(buffer, 'quarters.xlsx', 'id1')
    const total = parsed.sheets.find((s) => s.sheetName === 'Total')
    expect(total?.references.map((r) => r.targetSheet).sort()).toEqual(['Q1', 'Q2', 'Q3', 'Q4'])
  })
})

// ── PARSE-20: Spill References (A1#) ────────────────────────────────────────

describe('extractReferences — spill references (PARSE-20)', () => {
  it('PARSE-20a: Sheet2!A1# makes exactly one reference to Sheet2', () => {
    const { references, workload } = refsFor('FILTER(Sheet2!A1#,Sheet2!B1#>0)', 'Sheet1')
    expect(references).toHaveLength(1)
    expect(references[0].targetSheet).toBe('Sheet2')
    expect(references[0].cells).toEqual(['A1', 'B1'])
    expect(workload.crossSheetRefs).toBe(1)
  })

  it('PARSE-20b: spill ref on same-sheet reference is within-sheet', () => {
    const { references, workload } = refsFor('SORT(Sheet1!A1#)', 'Sheet1')
    expect(references).toHaveLength(0)
    expect(workload.withinSheetRefs).toBe(1)
  })

  it('PARSE-20c: bare spill ref without sheet prefix makes no reference', () => {
    const { references } = refsFor('SORT(A1#)', 'Sheet1')
    expect(references).toHaveLength(0)
  })

  it('PARSE-20d: quoted sheet spill ref \'Data Sheet\'!C5# makes one reference', () => {
    const { references } = refsFor("SORT('Data Sheet'!C5#)", 'Sheet1')
    expect(references).toHaveLength(1)
    expect(references[0].targetSheet).toBe('Data Sheet')
    expect(references[0].cells).toEqual(['C5'])
  })
})

// ── PARSE-21: Enhanced Structured Table References ──────────────────────────

describe('extractReferences — enhanced structured table refs (PARSE-21)', () => {
  const tableMap = new Map<string, ExcelTable>([
    ['salestable', {
      name: 'SalesTable',
      ref: 'A1:D100',
      targetSheet: 'Data',
      cells: 'A1:D100',
      columns: ['Name', 'Amount', 'Date', 'Region'],
    }],
  ])

  for (const formula of [
    'SalesTable[[#Headers],[Name]]',
    'SalesTable[[#All]]',
    'SalesTable[[#This Row],[Amount]]',
    'SalesTable[[#Totals]]',
    'SalesTable[[#Data]]',
    'SUM(SalesTable[Amount])',
    'SUM(SalesTable.Result[Amount])',
    'SalesTable[[#Headers],[Name]]&SalesTable[Amount]',
  ]) {
    it(`PARSE-21: ${formula} makes exactly one reference to the table`, () => {
      const { references, workload } = refsFor(formula, 'Summary', tableMap)
      expect(references).toHaveLength(1)
      expect(references[0].tableName).toBe('SalesTable')
      expect(references[0].targetSheet).toBe('Data')
      expect(workload.crossSheetRefs).toBe(1)
    })
  }

  it('PARSE-21e: structured ref on same sheet is counted once as within-sheet', () => {
    const { references, workload } = refsFor('SalesTable[[#Headers],[Name]]', 'Data', tableMap)
    expect(references).toHaveLength(0)
    expect(workload.withinSheetRefs).toBe(1)
  })
})
