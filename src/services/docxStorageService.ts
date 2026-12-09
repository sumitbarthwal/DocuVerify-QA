const DB_NAME = 'chinghams_docuverify_docx_store';
const DB_VERSION = 1;
const STORE_NAME = 'docx_buffers';
export const AUTOSAVE_DOCX_KEY = '__autosave_active_docx__';

function openDocxDatabase(): Promise<IDBDatabase | null> {
  if (typeof window === 'undefined' || typeof indexedDB === 'undefined') {
    return Promise.resolve(null);
  }
  return new Promise((resolve) => {
    try {
      const request = indexedDB.open(DB_NAME, DB_VERSION);
      request.onupgradeneeded = () => {
        const db = request.result;
        if (!db.objectStoreNames.contains(STORE_NAME)) {
          db.createObjectStore(STORE_NAME);
        }
      };
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
}

export async function saveDocxBufferToIndexedDB(key: string, buffer: ArrayBuffer): Promise<boolean> {
  if (!key || !buffer || buffer.byteLength === 0) return false;
  const db = await openDocxDatabase();
  if (!db) return false;

  return new Promise((resolve) => {
    try {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      // Store a clean copy so detached/transferred buffers never corrupt storage
      const clone = buffer.slice(0);
      const req = store.put(clone, key);
      req.onsuccess = () => resolve(true);
      req.onerror = () => resolve(false);
    } catch {
      resolve(false);
    }
  });
}

export async function loadDocxBufferFromIndexedDB(key: string): Promise<ArrayBuffer | null> {
  if (!key) return null;
  const db = await openDocxDatabase();
  if (!db) return null;

  return new Promise((resolve) => {
    try {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const store = tx.objectStore(STORE_NAME);
      const req = store.get(key);
      req.onsuccess = () => {
        const result = req.result;
        if (result instanceof ArrayBuffer && result.byteLength > 0) {
          resolve(result.slice(0));
        } else {
          resolve(null);
        }
      };
      req.onerror = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
}

export async function deleteDocxBufferFromIndexedDB(key: string): Promise<void> {
  if (!key) return;
  const db = await openDocxDatabase();
  if (!db) return;

  return new Promise((resolve) => {
    try {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      const req = store.delete(key);
      req.onsuccess = () => resolve();
      req.onerror = () => resolve();
    } catch {
      resolve();
    }
  });
}

export async function clearAllDocxBuffersFromIndexedDB(): Promise<void> {
  const db = await openDocxDatabase();
  if (!db) return;

  return new Promise((resolve) => {
    try {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      const req = store.clear();
      req.onsuccess = () => resolve();
      req.onerror = () => resolve();
    } catch {
      resolve();
    }
  });
}

export function getRecentDocxStorageKey(filename: string, explicitId?: string): string {
  return explicitId || `doc_${filename.replace(/[^a-zA-Z0-9]/g, '_')}`;
}
