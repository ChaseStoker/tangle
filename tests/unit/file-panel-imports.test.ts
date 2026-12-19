import { describe, expect, it } from 'vitest'
import type { WorkbookFile, SheetWorkload } from '../../src/types'
import { formatDuplicateImportNotice, resolveImportedWorkbooks } from '../../src/components/FilePanel/importUtils'

const zeroWorkload: SheetWorkload = {
  totalFormulas: 0, withinSheetRefs: 0, crossSheetRefs: 0, crossFileRefs: 0, brokenRefs: 0, indirectRefs: 0,
}

function makeWorkbook(name: string, originalName = name): WorkbookFile {
  return {
    id: `${name}-id`,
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
    expect(result.duplicateOriginalNames).toEqual(['actuals-2026.xlsx'])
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

  it('treats selecting the same filename again as a duplicate even with case changes', () => {
    const existing = [makeWorkbook('actuals-2026.xlsx', 'Actuals-2026.xlsx')]
    const parsed = [makeWorkbook('actuals-2026.xlsx', 'actuals-2026.xlsx')]

    const result = resolveImportedWorkbooks(existing, parsed)

    expect(result.duplicateOriginalNames).toEqual(['actuals-2026.xlsx'])
  })

  it('returns a user notice only when duplicates were imported', () => {
    expect(formatDuplicateImportNotice([])).toBeNull()
    expect(formatDuplicateImportNotice(['actuals-2026.xlsx'])).toContain('actuals-2026.xlsx')
    expect(formatDuplicateImportNotice(['a.xlsx', 'b.xlsx'])).toContain('"a.xlsx" and "b.xlsx"')
  })
})
