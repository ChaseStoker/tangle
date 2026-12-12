/**
 * IndexedDB persistence for uploaded Excel files.
 *
 * Stores raw ArrayBuffers so we can re-parse on load without schema versioning.
 *
 * IndexedDB runs connection requests and overlapping readwrite transactions in
 * the order they were made, so a remove issued after a save always wins.
 * Failures (including aborts such as quota exceeded) are logged and rethrown so
 * callers can tell the user. If IndexedDB is unavailable (some private-browsing
 * modes), operations are no-ops: nothing is persisted.
 */

const DB_NAME = 'tangle-files';
const DB_VERSION = 1;
const STORE_NAME = 'files';

export interface StoredFile {
  id: string;
  name: string;
  data: ArrayBuffer;
}

function isAvailable(): boolean {
  try {
    return typeof indexedDB !== 'undefined' && indexedDB !== null;
  } catch {
    return false;
  }
}

function openDB(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME, { keyPath: 'id' });
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

/** Run one transaction on the files store; resolves when it commits. */
async function run<T>(
  op: string,
  mode: IDBTransactionMode,
  body: (store: IDBObjectStore) => IDBRequest<T> | void,
): Promise<T | undefined> {
  if (!isAvailable()) return undefined;
  try {
    const db = await openDB();
    try {
      return await new Promise<T | undefined>((resolve, reject) => {
        const tx = db.transaction(STORE_NAME, mode);
        const request = body(tx.objectStore(STORE_NAME));
        tx.oncomplete = () => resolve(request ? request.result : undefined);
        tx.onerror = () => reject(tx.error);
        tx.onabort = () => reject(tx.error ?? new DOMException('Transaction aborted', 'AbortError'));
      });
    } finally {
      db.close();
    }
  } catch (err) {
    console.warn(`[tangle/storage] ${op} failed:`, err);
    throw err;
  }
}

export async function saveFile(id: string, name: string, data: ArrayBuffer): Promise<void> {
  await run('saveFile', 'readwrite', (store) => { store.put({ id, name, data }); });
}

export async function loadAllFiles(): Promise<StoredFile[]> {
  return (await run<StoredFile[]>('loadAllFiles', 'readonly', (store) => store.getAll())) ?? [];
}

export async function removeFile(id: string): Promise<void> {
  await run('removeFile', 'readwrite', (store) => { store.delete(id); });
}

export async function clearAllFiles(): Promise<void> {
  await run('clearAllFiles', 'readwrite', (store) => { store.clear(); });
}
