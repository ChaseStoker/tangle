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

/** Gives each added workbook a name no loaded workbook has. */
export function resolveImportedWorkbooks(
  existingWorkbooks: WorkbookFile[],
  parsedWorkbooks: WorkbookFile[],
): { workbooks: WorkbookFile[] } {
  const usedNames = new Set(existingWorkbooks.map((wb) => wb.name))
  const workbooks = parsedWorkbooks.map((wb) => {
    const name = uniqueName(wb.originalName, usedNames)
    usedNames.add(name)
    return { ...wb, name }
  })
  return { workbooks }
}

/** A parsed upload and its bytes. */
export interface ImportedFile {
  workbook: WorkbookFile
  data: ArrayBuffer
}

/** What an upload does to the loaded files. */
export interface ImportPlan {
  /** New files, and further copies with the same name added in one go. */
  add: ImportedFile[]
  /** A changed version of a loaded file takes its place, keeping its name. */
  replace: { old: WorkbookFile; next: ImportedFile }[]
  /** Files already loaded byte for byte. Nothing happens to them. */
  unchanged: string[]
  /** Files added under a numbered name because another file of that name came in the same upload. */
  copies: string[]
}

/**
 * Adding a file that is already loaded changes nothing, and adding a changed
 * version of it replaces it: a formula can only point at one file of a name,
 * so two would double every link. Two different files of one name in a
 * single upload (Jan/TB.xlsx and Feb/TB.xlsx) both stay, numbered.
 */
export function planImport(existing: WorkbookFile[], incoming: ImportedFile[]): ImportPlan {
  const plan: ImportPlan = { add: [], replace: [], unchanged: [], copies: [] }
  const loaded = new Map<string, WorkbookFile[]>()
  for (const wb of existing) {
    const key = normalizeImportedName(wb.originalName)
    loaded.set(key, [...(loaded.get(key) ?? []), wb])
  }
  const groups = new Map<string, ImportedFile[]>()
  for (const file of incoming) {
    const key = normalizeImportedName(file.workbook.originalName)
    groups.set(key, [...(groups.get(key) ?? []), file])
  }
  const same = (a: WorkbookFile, b: WorkbookFile) => a.contentHash !== undefined && a.contentHash === b.contentHash

  for (const [key, files] of groups) {
    const matches = loaded.get(key) ?? []
    // Each distinct version once; a version already loaded stays as it is
    const versions: ImportedFile[] = []
    for (const file of files) {
      if ([...matches, ...versions.map((v) => v.workbook)].some((wb) => same(wb, file.workbook))) {
        plan.unchanged.push(file.workbook.originalName)
      } else {
        versions.push(file)
      }
    }
    const loadedKept = matches.length > 0 && versions.length < files.length
      && files.some((f) => matches.some((wb) => same(wb, f.workbook)))
    versions.forEach((file, i) => {
      if (i === 0 && matches.length > 0 && !loadedKept) {
        plan.replace.push({ old: matches[0], next: file })
      } else if (i === 0 && matches.length === 0) {
        plan.add.push(file)
      } else {
        plan.add.push(file)
        plan.copies.push(file.workbook.originalName)
      }
    })
  }
  return plan
}

function listNames(names: string[]): string {
  const unique = [...new Set(names)]
  if (unique.length === 1) return unique[0]
  if (unique.length === 2) return `${unique[0]} and ${unique[1]}`
  if (unique.length <= 4) return `${unique.slice(0, -1).join(', ')} and ${unique.at(-1)}`
  return `${unique.slice(0, 3).join(', ')} and ${unique.length - 3} more`
}

/** One short line per thing the user should know about an upload, or null. */
export function formatImportNotice(plan: ImportPlan, skipped: { lockFiles: string[]; unsupported: string[] }): string | null {
  const lines: string[] = []
  if (plan.unchanged.length > 0) {
    const n = new Set(plan.unchanged).size
    lines.push(n > 4 ? `${n} of these files are already loaded and stay as they are.` : `${listNames(plan.unchanged)} ${n === 1 ? 'is' : 'are'} already loaded.`)
  }
  if (plan.replace.length > 0) {
    lines.push(`Replaced ${listNames(plan.replace.map((r) => r.old.name))} with the version you just added.`)
  }
  if (plan.copies.length > 0) {
    lines.push(`Added another file named ${listNames(plan.copies)}. Both stay loaded; the copy is numbered, e.g. (2).`)
  }
  if (skipped.lockFiles.length > 0) {
    lines.push(`Skipped ${listNames(skipped.lockFiles)}: Excel makes ${skipped.lockFiles.length === 1 ? 'this lock file' : 'these lock files'} while a workbook is open.`)
  }
  if (skipped.unsupported.length > 0) {
    lines.push(`Skipped ${listNames(skipped.unsupported)}: Tangle reads Excel and Access files.`)
  }
  return lines.length > 0 ? lines.join(' ') : null
}
