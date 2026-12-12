import 'fake-indexeddb/auto'
import { IDBFactory } from 'fake-indexeddb'
import { beforeEach, describe, expect, it, vi } from 'vitest'
import { clearAllFiles, loadAllFiles, removeFile, saveFile } from '../../src/lib/storage'

const bytes = (n: number) => new Uint8Array([n]).buffer

beforeEach(() => {
  // Fresh, empty database per test.
  globalThis.indexedDB = new IDBFactory()
  vi.spyOn(console, 'warn').mockImplementation(() => {})
})

describe('storage', () => {
  it('round-trips saved files', async () => {
    await saveFile('a', 'a.xlsx', bytes(1))
    const files = await loadAllFiles()
    expect(files.map((f) => f.id)).toEqual(['a'])
    expect(new Uint8Array(files[0].data)[0]).toBe(1)
  })

  it('applies a remove issued right after a save, without awaiting the save (IndexedDB orders them)', async () => {
    const save = saveFile('a', 'a.xlsx', bytes(1))
    const remove = removeFile('a')
    await Promise.all([save, remove])
    expect(await loadAllFiles()).toEqual([])
  })

  it('applies clear after pending saves, in call order', async () => {
    const pending = [saveFile('a', 'a.xlsx', bytes(1)), saveFile('b', 'b.xlsx', bytes(2))]
    const clear = clearAllFiles()
    await Promise.all([...pending, clear])
    expect(await loadAllFiles()).toEqual([])
  })

  it('rejects when a write fails, and keeps later operations working', async () => {
    // Functions cannot be structured-cloned, so the put throws DataCloneError.
    const bad = saveFile('x', 'x.xlsx', (() => {}) as unknown as ArrayBuffer)
    await expect(bad).rejects.toBeTruthy()
    await saveFile('a', 'a.xlsx', bytes(1))
    expect((await loadAllFiles()).map((f) => f.id)).toEqual(['a'])
  })
})
