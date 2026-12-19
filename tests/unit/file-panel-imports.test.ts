import { describe, expect, it } from 'vitest'
import type { WorkbookFile, SheetWorkload } from '../../src/types'
import { formatImportNotice, planImport, resolveImportedWorkbooks } from '../../src/components/FilePanel/importUtils'

const zeroWorkload: SheetWorkload = {
  totalFormulas: 0, withinSheetRefs: 0, crossSheetRefs: 0, crossFileRefs: 0, brokenRefs: 0, indirectRefs: 0,
}

function makeWorkbook(name: string, originalName = name, contentHash?: string): WorkbookFile {
  return {
    id: `${name}-${contentHash ?? 'x'}-id`,
    contentHash,
    name,
    originalName,
    namedRanges: [],
    tables: [],
    sheets: [{
      workbookName: name,
      sheetName: 'Sheet1',
      references: [],
      workload: { ...zeroWorkload },
    }],
  }
}

describe('file import helpers', () => {
  it('keeps duplicate uploads and numbers each further copy', () => {
    const existing = [makeWorkbook('actuals-2026.xlsx')]
    const parsed = [makeWorkbook('actuals-2026.xlsx'), makeWorkbook('actuals-2026.xlsx')]

    const result = resolveImportedWorkbooks(existing, parsed)

    expect(result.workbooks.map((wb) => wb.name)).toEqual(['actuals-2026 (2).xlsx', 'actuals-2026 (3).xlsx'])
    expect(result.workbooks.every((wb) => wb.originalName === 'actuals-2026.xlsx')).toBe(true)
  })

  it('numbers a copy without an extension and skips names already taken', () => {
    const existing = [makeWorkbook('report'), makeWorkbook('report (2)')]
    const result = resolveImportedWorkbooks(existing, [makeWorkbook('report')])
    expect(result.workbooks[0].name).toBe('report (3)')
  })

  it('uses the NFC form of the filename as the name', () => {
    const decomposed = 'Cafe\u0301.xlsx' // é as e + combining accent, as macOS may supply it
    const result = resolveImportedWorkbooks([], [makeWorkbook(decomposed)])
    expect(result.workbooks[0].name).toBe('Caf\u00e9.xlsx')
    expect(result.workbooks[0].originalName).toBe(decomposed)
  })

  const file = (name: string, hash: string) => ({ workbook: makeWorkbook(name, name, hash), data: new ArrayBuffer(0) })

  it('changes nothing when a loaded file is added again, whatever the case of its name', () => {
    const existing = [makeWorkbook('Actuals-2026.xlsx', 'Actuals-2026.xlsx', 'h1')]
    const plan = planImport(existing, [file('actuals-2026.xlsx', 'h1')])
    expect(plan.add).toEqual([])
    expect(plan.replace).toEqual([])
    expect(plan.unchanged).toEqual(['actuals-2026.xlsx'])
    expect(formatImportNotice(plan, { lockFiles: [], unsupported: [] })).toBe('actuals-2026.xlsx is already loaded.')
  })

  it('replaces a loaded file with a changed version of the same name', () => {
    const old = makeWorkbook('TB.xlsx', 'TB.xlsx', 'old')
    const plan = planImport([old], [file('TB.xlsx', 'new')])
    expect(plan.add).toEqual([])
    expect(plan.replace).toHaveLength(1)
    expect(plan.replace[0].old).toBe(old)
    expect(plan.replace[0].next.workbook.contentHash).toBe('new')
    expect(formatImportNotice(plan, { lockFiles: [], unsupported: [] })).toContain('Replaced TB.xlsx')
  })

  it('keeps two different files of one name added together, and drops a repeat in the same upload', () => {
    const plan = planImport([], [file('TB.xlsx', 'jan'), file('TB.xlsx', 'feb'), file('TB.xlsx', 'jan')])
    expect(plan.add.map((f) => f.workbook.contentHash)).toEqual(['jan', 'feb'])
    expect(plan.copies).toEqual(['TB.xlsx'])
    expect(plan.unchanged).toEqual(['TB.xlsx'])
  })

  it('keeps both versions when an upload holds the loaded file and a new one, in either order', () => {
    for (const order of [['new', 'old'], ['old', 'new']]) {
      const old = makeWorkbook('TB.xlsx', 'TB.xlsx', 'old')
      const plan = planImport([old], order.map((h) => file('TB.xlsx', h)))
      expect(plan.replace).toEqual([])
      expect(plan.unchanged).toEqual(['TB.xlsx'])
      expect(plan.add.map((f) => f.workbook.contentHash)).toEqual(['new'])
    }
  })

  it('re-adding a whole folder adds only the new files', () => {
    const existing = [makeWorkbook('A.xlsx', 'A.xlsx', 'a'), makeWorkbook('B.xlsx', 'B.xlsx', 'b')]
    const plan = planImport(existing, [file('A.xlsx', 'a'), file('B.xlsx', 'b'), file('C.xlsx', 'c')])
    expect(plan.add.map((f) => f.workbook.originalName)).toEqual(['C.xlsx'])
    expect(plan.unchanged).toEqual(['A.xlsx', 'B.xlsx'])
  })

  it('says which lock files and unsupported files were skipped, and nothing when all went in', () => {
    const empty = planImport([], [])
    expect(formatImportNotice(empty, { lockFiles: [], unsupported: [] })).toBeNull()
    const note = formatImportNotice(empty, { lockFiles: ['~$Budget.xlsx'], unsupported: ['comps.csv'] })
    expect(note).toContain('Skipped ~$Budget.xlsx: Excel makes this lock file')
    expect(note).toContain('Skipped comps.csv: Tangle reads Excel and Access files.')
  })
})
