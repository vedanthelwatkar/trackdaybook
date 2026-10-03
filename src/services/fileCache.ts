/**
 * The last downloaded copy of the workbook, kept on the device (IndexedDB) so reopening the
 * app skips the download when OneDrive says the file hasn't changed (same eTag). Purely an
 * optimisation: any failure just means downloading as before.
 */
export interface CachedFile {
  eTag: string
  bytes: ArrayBuffer
}

/** iOS WebKit can leave an IndexedDB request unanswered forever; never wait on it longer than this. */
const TIMEOUT_MS = 1500
const withTimeout = <T>(p: Promise<T | null>): Promise<T | null> =>
  Promise.race([p, new Promise<null>((resolve) => setTimeout(() => resolve(null), TIMEOUT_MS))])

const DB = 'daybook'
const STORE = 'file'
const KEY = 'workbook'

function open(): Promise<IDBDatabase | null> {
  if (typeof indexedDB === 'undefined') return Promise.resolve(null)
  return new Promise((resolve) => {
    try {
      const req = indexedDB.open(DB, 1)
      req.onupgradeneeded = () => req.result.createObjectStore(STORE)
      req.onsuccess = () => resolve(req.result)
      req.onerror = () => resolve(null)
      req.onblocked = () => resolve(null)
    } catch {
      resolve(null)
    }
  })
}

function run<T>(mode: IDBTransactionMode, op: (store: IDBObjectStore) => IDBRequest<T>): Promise<T | null> {
  return withTimeout(runUnbounded(mode, op))
}

async function runUnbounded<T>(mode: IDBTransactionMode, op: (store: IDBObjectStore) => IDBRequest<T>): Promise<T | null> {
  const db = await open()
  if (!db) return null
  return new Promise((resolve) => {
    try {
      const req = op(db.transaction(STORE, mode).objectStore(STORE))
      req.onsuccess = () => resolve(req.result)
      req.onerror = () => resolve(null)
    } catch {
      resolve(null)
    }
  }).finally(() => db.close()) as Promise<T | null>
}

export async function loadCachedFile(): Promise<CachedFile | null> {
  const v = (await run('readonly', (s) => s.get(KEY))) as CachedFile | undefined | null
  return v && typeof v.eTag === 'string' && v.bytes instanceof ArrayBuffer ? v : null
}

export function saveCachedFile(file: CachedFile): Promise<unknown> {
  return run('readwrite', (s) => s.put(file, KEY))
}

export function clearCachedFile(): Promise<unknown> {
  return run('readwrite', (s) => s.delete(KEY))
}
