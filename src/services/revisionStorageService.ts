import { ResultSummaryInfo } from '../components/MultimodalCommandStudio';

export interface RevisionMetadata {
  id: string;
  revisionNumber: number;
  fileName: string;
  sourceFormat: 'pptx' | 'pdf' | 'image-pptx';
  originalPdfName?: string;
  summary: ResultSummaryInfo | null;
  byteLength: number;
  createdAt: number;
}

const DB_NAME = 'surgical_pptx_studio_db';
const STORE_NAME = 'revisions';
const DB_VERSION = 1;
const MAX_RING_REVISIONS = 15;

const memoryFallbackStore = new Map<string, Uint8Array>();

function openDb(): Promise<IDBDatabase | null> {
  if (typeof indexedDB === 'undefined') {
    return Promise.resolve(null);
  }
  return new Promise((resolve) => {
    try {
      const req = indexedDB.open(DB_NAME, DB_VERSION);
      req.onupgradeneeded = () => {
        const db = req.result;
        if (!db.objectStoreNames.contains(STORE_NAME)) {
          db.createObjectStore(STORE_NAME, { keyPath: 'id' });
        }
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => resolve(null);
    } catch {
      resolve(null);
    }
  });
}

export async function saveRevisionSnapshotBytes(
  id: string,
  pptxBytes: Uint8Array
): Promise<void> {
  const db = await openDb();
  if (!db) {
    memoryFallbackStore.set(id, pptxBytes);
    if (memoryFallbackStore.size > MAX_RING_REVISIONS) {
      const oldestKey = memoryFallbackStore.keys().next().value;
      if (oldestKey) memoryFallbackStore.delete(oldestKey);
    }
    return;
  }

  return new Promise((resolve) => {
    try {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      store.put({ id, bytes: pptxBytes, savedAt: Date.now() });
      tx.oncomplete = () => {
        db.close();
        resolve();
      };
      tx.onerror = () => {
        memoryFallbackStore.set(id, pptxBytes);
        db.close();
        resolve();
      };
    } catch {
      memoryFallbackStore.set(id, pptxBytes);
      resolve();
    }
  });
}

export async function loadRevisionSnapshotBytes(id: string): Promise<Uint8Array | null> {
  if (memoryFallbackStore.has(id)) {
    return memoryFallbackStore.get(id) || null;
  }
  const db = await openDb();
  if (!db) return null;

  return new Promise((resolve) => {
    try {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const store = tx.objectStore(STORE_NAME);
      const req = store.get(id);
      req.onsuccess = () => {
        const val = req.result;
        db.close();
        if (val && val.bytes instanceof Uint8Array) {
          resolve(val.bytes);
        } else if (val && val.bytes) {
          resolve(new Uint8Array(val.bytes));
        } else {
          resolve(null);
        }
      };
      req.onerror = () => {
        db.close();
        resolve(null);
      };
    } catch {
      resolve(null);
    }
  });
}

export async function deleteRevisionSnapshotBytes(id: string): Promise<void> {
  memoryFallbackStore.delete(id);
  const db = await openDb();
  if (!db) return;

  return new Promise((resolve) => {
    try {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      tx.objectStore(STORE_NAME).delete(id);
      tx.oncomplete = () => {
        db.close();
        resolve();
      };
      tx.onerror = () => {
        db.close();
        resolve();
      };
    } catch {
      resolve();
    }
  });
}

export async function enforceRevisionRingBuffer(
  history: RevisionMetadata[],
  maxSize = MAX_RING_REVISIONS
): Promise<RevisionMetadata[]> {
  if (history.length <= maxSize) return history;
  // Keep index 0 (original file snapshot) + newest (maxSize - 1) revisions
  const original = history[0];
  const tail = history.slice(history.length - (maxSize - 1));
  const keepIds = new Set([original.id, ...tail.map((r) => r.id)]);
  for (const item of history) {
    if (!keepIds.has(item.id)) {
      await deleteRevisionSnapshotBytes(item.id);
    }
  }
  return [original, ...tail];
}

export async function clearAllRevisionSnapshots(history: RevisionMetadata[]): Promise<void> {
  for (const item of history) {
    await deleteRevisionSnapshotBytes(item.id);
  }
}
