import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import { contentHash, isLockFile, parseFileFromBuffer, UnreadableFileError } from '../../src/lib/importFile'

const bytes = (b: Uint8Array) => b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer
const fixture = (name: string) => bytes(readFileSync(new URL(`../fixtures/${name}`, import.meta.url)))

describe('importing files', () => {
  it('knows Excel lock files by their ~$ prefix, in any folder', () => {
    expect(isLockFile('~$Budget.xlsx')).toBe(true)
    expect(isLockFile('close/Nov/~$TB.xlsx')).toBe(true)
    expect(isLockFile('Budget ~$.xlsx')).toBe(false)
  })

  it('refuses bytes that are not a workbook instead of loading an empty one', () => {
    const junk = new Uint8Array(500).map((_, i) => (i * 7919 + 13) % 251)
    for (const name of ['Comps.xlsx', 'Comps.xlsm', 'Comps.xlsb', 'Old.xls', '~$Owner.xlsx']) {
      expect(() => parseFileFromBuffer(bytes(junk), name, 'id')).toThrow(UnreadableFileError)
    }
    expect(() => parseFileFromBuffer(bytes(junk), 'Comps.xlsx', 'id')).toThrow("Comps.xlsx isn't a valid Excel file")
  })

  it('reads .xls saved as HTML, as Excel does', () => {
    const html = new TextEncoder().encode('<html><body><table><tr><td>1</td><td>2</td></tr></table></body></html>')
    expect(parseFileFromBuffer(bytes(html), 'Report.xls', 'id').sheets.length).toBe(1)
    const text = '\uFEFF<html><body><table><tr><td>1</td></tr></table></body></html>'
    const utf16 = new Uint8Array(text.length * 2)
    for (let i = 0; i < text.length; i++) { utf16[i * 2] = text.charCodeAt(i) & 0xff; utf16[i * 2 + 1] = text.charCodeAt(i) >> 8 }
    expect(() => parseFileFromBuffer(bytes(utf16), 'Report16.xls', 'id')).not.toThrow()
  })

  it('fingerprints the bytes, so the same file matches and a changed one does not', () => {
    const data = fixture('cross-sheet.xlsx')
    const wb = parseFileFromBuffer(data, 'cross-sheet.xlsx', 'id')
    expect(wb.contentHash).toBe(contentHash(data))
    const changed = new Uint8Array(data.slice(0))
    changed[changed.length - 1] ^= 1
    expect(contentHash(bytes(changed))).not.toBe(wb.contentHash)
  })
})
