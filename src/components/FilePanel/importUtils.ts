import type { WorkbookFile } from '../../types'

function normalizeImportedName(name: string): string {
  return name.normalize('NFC').toLowerCase()
}

/** `File.xlsx`, or for a further copy `File (2).xlsx`, `File (3).xlsx`, … */
function uniqueName(fileName: string, used: Set<string>): string {
  const name = fileName.normalize('NFC')
  if (!used.has(name)) return name
  const dot = name.lastIndexOf('.')
  const [base, ext] = dot > 0 ? [name.slice(0, dot), name.slice(dot)] : [name, '']
  for (let n = 2; ; n++) {
    const candidate = `${base} (${n})${ext}`
    if (!used.has(candidate)) return candidate
  }
}

export function resolveImportedWorkbooks(
  existingWorkbooks: WorkbookFile[],
  parsedWorkbooks: WorkbookFile[],
): { workbooks: WorkbookFile[]; duplicateOriginalNames: string[] } {
  const usedNames = new Set(existingWorkbooks.map((wb) => wb.name))
  const seenOriginalNames = new Set(existingWorkbooks.map((wb) => normalizeImportedName(wb.originalName)))
  const duplicateOriginalNames = new Set<string>()

  const workbooks = parsedWorkbooks.map((wb) => {
    const normalizedOriginalName = normalizeImportedName(wb.originalName)
    if (seenOriginalNames.has(normalizedOriginalName)) {
      duplicateOriginalNames.add(wb.originalName)
    }

    const name = uniqueName(wb.originalName, usedNames)
    usedNames.add(name)
    seenOriginalNames.add(normalizedOriginalName)

    return { ...wb, name }
  })

  return {
    workbooks,
    duplicateOriginalNames: Array.from(duplicateOriginalNames.values()),
  }
}

export function formatDuplicateImportNotice(duplicateOriginalNames: string[]): string | null {
  if (duplicateOriginalNames.length === 0) return null

  if (duplicateOriginalNames.length === 1) {
    return `Added another copy of ${duplicateOriginalNames[0]}. Both stay loaded; the graph numbers the copy, e.g. (2).`
  }

  const quoted = duplicateOriginalNames.map((name) => `"${name}"`)
  const list = quoted.length === 2
    ? quoted.join(' and ')
    : `${quoted.slice(0, -1).join(', ')}, and ${quoted.at(-1)}`

  return `Added duplicate files ${list}. All stay loaded; the graph numbers each copy, e.g. (2).`
}
