import type {FileSystemFileHandleLike} from './fileSystem';

const WORKBOOK_B64_STORAGE_KEY = 'controle_provas_workbook_b64_v1';
const IDB_NAME = 'controle_provas_db';
const IDB_STORE = 'workbooks';
const IDB_KEY = 'active_workbook';
const IDB_HANDLE_KEY = 'active_file_handle';
const MAX_LOCAL_STORAGE_BYTES = 1_500_000;

function arrayBufferToBase64(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  const chunkSize = 0x8000;
  let binary = '';
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const chunk = bytes.subarray(i, i + chunkSize);
    binary += String.fromCharCode(...chunk);
  }
  return btoa(binary);
}

function base64ToArrayBuffer(base64: string): ArrayBuffer {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) {
    bytes[i] = binary.charCodeAt(i);
  }
  return bytes.buffer;
}

function openWorkbookDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    if (typeof window === 'undefined' || !window.indexedDB) {
      reject(new Error('IndexedDB indisponível'));
      return;
    }
    const request = window.indexedDB.open(IDB_NAME, 1);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains(IDB_STORE)) {
        db.createObjectStore(IDB_STORE);
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

export async function saveWorkbookBuffer(buffer: ArrayBuffer): Promise<void> {
  const copy = buffer.slice(0);

  try {
    if (copy.byteLength <= MAX_LOCAL_STORAGE_BYTES) {
      window.localStorage.setItem(WORKBOOK_B64_STORAGE_KEY, arrayBufferToBase64(copy));
    } else {
      window.localStorage.removeItem(WORKBOOK_B64_STORAGE_KEY);
    }
  } catch {
    // Ignore localStorage quota errors; IndexedDB below handles larger files
  }

  try {
    const db = await openWorkbookDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(IDB_STORE, 'readwrite');
      tx.objectStore(IDB_STORE).put(copy, IDB_KEY);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  } catch {
    // Ignore IndexedDB errors
  }
}

export function loadWorkbookBufferSync(): ArrayBuffer | null {
  try {
    const b64 = window.localStorage.getItem(WORKBOOK_B64_STORAGE_KEY);
    if (!b64) return null;
    return base64ToArrayBuffer(b64);
  } catch {
    return null;
  }
}

export async function loadWorkbookBuffer(): Promise<ArrayBuffer | null> {
  const syncBuffer = loadWorkbookBufferSync();
  if (syncBuffer) {
    return syncBuffer;
  }

  try {
    const db = await openWorkbookDb();
    const result = await new Promise<ArrayBuffer | null>((resolve, reject) => {
      const tx = db.transaction(IDB_STORE, 'readonly');
      const req = tx.objectStore(IDB_STORE).get(IDB_KEY);
      req.onsuccess = () => {
        const val = req.result;
        if (val instanceof ArrayBuffer) {
          resolve(val);
        } else if (val instanceof Uint8Array) {
          const copy = new Uint8Array(val.byteLength);
          copy.set(val);
          resolve(copy.buffer);
        } else {
          resolve(null);
        }
      };
      req.onerror = () => reject(req.error);
    });
    db.close();
    return result;
  } catch {
    return null;
  }
}

export async function saveFileHandle(
  handle: FileSystemFileHandleLike | null
): Promise<void> {
  try {
    const db = await openWorkbookDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(IDB_STORE, 'readwrite');
      if (handle) {
        tx.objectStore(IDB_STORE).put(handle, IDB_HANDLE_KEY);
      } else {
        tx.objectStore(IDB_STORE).delete(IDB_HANDLE_KEY);
      }
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  } catch {
    // Ignore IndexedDB structured-clone or availability errors
  }
}

export async function loadFileHandle(): Promise<FileSystemFileHandleLike | null> {
  try {
    const db = await openWorkbookDb();
    const result = await new Promise<FileSystemFileHandleLike | null>(
      (resolve, reject) => {
        const tx = db.transaction(IDB_STORE, 'readonly');
        const req = tx.objectStore(IDB_STORE).get(IDB_HANDLE_KEY);
        req.onsuccess = () => {
          const val = req.result as FileSystemFileHandleLike | undefined;
          if (val && val.kind === 'file' && typeof val.createWritable === 'function') {
            resolve(val);
          } else {
            resolve(null);
          }
        };
        req.onerror = () => reject(req.error);
      }
    );
    db.close();
    return result;
  } catch {
    return null;
  }
}

export async function clearWorkbookBuffer(): Promise<void> {
  try {
    window.localStorage.removeItem(WORKBOOK_B64_STORAGE_KEY);
  } catch {
    // Ignore
  }

  try {
    const db = await openWorkbookDb();
    await new Promise<void>((resolve, reject) => {
      const tx = db.transaction(IDB_STORE, 'readwrite');
      tx.objectStore(IDB_STORE).delete(IDB_KEY);
      tx.objectStore(IDB_STORE).delete(IDB_HANDLE_KEY);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
    db.close();
  } catch {
    // Ignore
  }
}
