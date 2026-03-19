/*
Simple IndexedDB cache for uploaded files (no external deps)
- Store original file blob + metadata
- Store multiple records for history list
*/

export type CachedFileRecord = {
  id: string;
  name: string;
  type: string;
  size: number;
  lastModified: number;
  savedAt: number;
  blob: Blob;
};

const DB_NAME = "excel-image-tagger-db";
const STORE = "files";
const DB_VERSION = 2;

function openDB(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE)) {
        const os = db.createObjectStore(STORE, { keyPath: "id" });
        os.createIndex("savedAt", "savedAt", { unique: false });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

function tx<T>(db: IDBDatabase, mode: IDBTransactionMode, fn: (store: IDBObjectStore) => IDBRequest<T>): Promise<T> {
  return new Promise((resolve, reject) => {
    const t = db.transaction(STORE, mode);
    const store = t.objectStore(STORE);
    const req = fn(store);
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

export async function putCachedFile(record: CachedFileRecord): Promise<void> {
  const db = await openDB();
  await tx(db, "readwrite", (store) => store.put(record as any));
  db.close();
}

export async function getCachedFile(id: string): Promise<CachedFileRecord | null> {
  const db = await openDB();
  const res = await tx<CachedFileRecord | undefined>(db, "readonly", (store) => store.get(id));
  db.close();
  return (res ?? null) as any;
}

export async function deleteCachedFile(id: string): Promise<void> {
  const db = await openDB();
  await tx(db, "readwrite", (store) => store.delete(id));
  db.close();
}

export async function listCachedFiles(): Promise<CachedFileRecord[]> {
  const db = await openDB();
  const records = await new Promise<CachedFileRecord[]>((resolve, reject) => {
    const t = db.transaction(STORE, "readonly");
    const store = t.objectStore(STORE);
    const req = store.getAll();
    req.onsuccess = () => resolve((req.result as any) ?? []);
    req.onerror = () => reject(req.error);
  });
  db.close();
  // latest first
  return records.sort((a, b) => (b.savedAt ?? 0) - (a.savedAt ?? 0));
}
