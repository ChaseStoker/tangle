// tests/fixtures/real-world/split.ts
// Run: npm run fixtures:real-world   (or: node tests/fixtures/real-world/split.ts)
//
// Splits two lifelib sample models (see README.md) into linked workbooks, the
// way models are often split in practice: the model in one file, its
// assumptions and economic inputs in others. Formulas that reach a moved
// sheet become external references ([1]mortality!B4), so the split sets
// exercise cross-file links on real actuarial formulas. Values and formulas
// are kept; formatting is not. The originals in this folder stay untouched.

import * as XLSX from 'xlsx'
import { mkdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { Book, toXlsx } from '../models/xlsx-writer.ts'

const DIR = dirname(fileURLToPath(import.meta.url))

function split(source: string, outDir: string, layout: Record<string, string[]>): void {
  const wb = XLSX.read(readFileSync(join(DIR, source)), { cellFormula: true })
  const fileOf = new Map<string, string>()
  for (const [file, sheets] of Object.entries(layout)) for (const s of sheets) fileOf.set(s, file)
  for (const name of wb.SheetNames) {
    if (!fileOf.has(name)) throw new Error(`${source}: sheet ${name} has no target file`)
  }

  const dir = join(DIR, outDir)
  rmSync(dir, { recursive: true, force: true })
  mkdirSync(dir, { recursive: true })
  let rewritten = 0
  for (const [file, sheets] of Object.entries(layout)) {
    const book = new Book(file)
    for (const name of sheets) {
      const ws = wb.Sheets[name]
      const out = book.sheet(name)
      for (const [addr, cell] of Object.entries(ws)) {
        if (addr.startsWith('!')) continue
        const c = cell as XLSX.CellObject
        if (c.f) {
          // a reference to a sheet now in another file gains that file's name
          const f = c.f.replace(/(?<![\w'\]])([A-Za-z_]\w*)!/g, (m, sheet: string) => {
            const target = fileOf.get(sheet)
            if (!target || target === file) return m
            rewritten++
            return `[${target}]${sheet}!`
          })
          out.set(addr, `=${f}`)
        } else if (typeof c.v === 'string' && c.v.startsWith('=')) {
          out.set(addr, `'${c.v}`)
        } else if (c.v !== undefined && c.v !== null && !(c.v instanceof Date)) {
          out.set(addr, c.v as string | number | boolean)
        }
      }
    }
    writeFileSync(join(dir, file), toXlsx(book).bytes)
    console.log(`[${outDir}] ${file}: ${book.formulaCount()} formula cells`)
  }
  console.log(`[${outDir}] ${rewritten} references now point to another file`)
}

split('basic_term_sample.xlsx', 'basic-term-split', {
  'BasicTerm-Model.xlsx': ['prot_model'],
  'BasicTerm-Mortality.xlsx': ['mortality'],
  'BasicTerm-Discount.xlsx': ['discount_curve'],
})

split('cash_value_sample.xlsx', 'cash-value-split', {
  'CashValue-Model.xlsx': ['saving_model', 'model_points'],
  'CashValue-Assumptions.xlsx': ['mortality', 'lapse', 'product_specs'],
  'CashValue-Economic.xlsx': ['discount_curve', 'return'],
})
