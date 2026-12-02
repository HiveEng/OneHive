// Tiny IndexedDB key-value store (falls back to memory where IndexedDB isn't available, e.g. tests).
const DB_NAME = "onehive";
const STORE = "kv";
let dbPromise: Promise<IDBDatabase | null> | null = null;
const memory = new Map<string, unknown>();

function openDb(): Promise<IDBDatabase | null> {
  if (dbPromise) return dbPromise;
  dbPromise = new Promise((resolve) => {
    try {
      if (typeof indexedDB === "undefined") return resolve(null);
      const req = indexedDB.open(DB_NAME, 1);
      req.onupgradeneeded = () => req.result.createObjectStore(STORE);
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
  return dbPromise;
}

export async function get<T>(key: string, fallback: T): Promise<T> {
  const db = await openDb();
  if (!db) return memory.has(key) ? (memory.get(key) as T) : fallback;
  return new Promise((resolve) => {
    const req = db.transaction(STORE).objectStore(STORE).get(key);
    req.onsuccess = () => resolve(req.result === undefined ? fallback : (req.result as T));
    req.onerror = () => resolve(fallback);
  });
}

export async function set(key: string, value: unknown): Promise<void> {
  const db = await openDb();
  if (!db) { memory.set(key, value); return; }
  return new Promise((resolve) => {
    const tx = db.transaction(STORE, "readwrite");
    tx.objectStore(STORE).put(value, key);
    tx.oncomplete = () => resolve();
    tx.onerror = () => resolve();
  });
}

export async function del(key: string): Promise<void> {
  const db = await openDb();
  if (!db) { memory.delete(key); return; }
  return new Promise((resolve) => {
    const tx = db.transaction(STORE, "readwrite");
    tx.objectStore(STORE).delete(key);
    tx.oncomplete = () => resolve();
    tx.onerror = () => resolve();
  });
}

/** Keys are namespaced per signed-in account so two people on one PC don't mix. */
export function ns(accountId: string | null | undefined, key: string): string {
  return `${accountId || "anon"}::${key}`;
}
