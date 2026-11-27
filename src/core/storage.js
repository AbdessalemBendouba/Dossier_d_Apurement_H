/**
 * Cross-browser IndexedDB persistence (with safe localStorage fallback and v1 migration).
 * Avoids the 5MB localStorage QuotaExceededError when storing uploaded .docx templates and large client datasets.
 */

const DB_NAME = 'dossiers_appurement_db';
const STORE_NAME = 'kv';
const DB_VERSION = 1;

function openDb() {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('IndexedDB indisponible'));
      return;
    }
    const req = indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME);
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error || new Error('Ouverture IndexedDB impossible'));
  });
}

export async function idbGet(key) {
  try {
    const db = await openDb();
    return await new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const req = tx.objectStore(STORE_NAME).get(key);
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  } catch (_) {
    try {
      const raw = localStorage.getItem(`appur_v2_${key}`);
      return raw ? JSON.parse(raw) : undefined;
    } catch (_) {
      return undefined;
    }
  }
}

export async function idbSet(key, value) {
  try {
    const db = await openDb();
    await new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      tx.objectStore(STORE_NAME).put(value, key);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error || new Error('Écriture IndexedDB refusée'));
      tx.onabort = () => reject(tx.error || new Error('Transaction IndexedDB annulée'));
    });
    return { ok: true };
  } catch (err) {
    try {
      localStorage.setItem(`appur_v2_${key}`, JSON.stringify(value));
      return { ok: true };
    } catch (lsErr) {
      return {
        ok: false,
        error: lsErr?.message || err?.message || 'Espace de stockage navigateur insuffisant.',
      };
    }
  }
}

export function readLegacyLocalStorage() {
  try {
    const settings = JSON.parse(localStorage.getItem('appur_s') || 'null');
    const clients = JSON.parse(localStorage.getItem('appur_c') || 'null');
    return {
      settings: settings && typeof settings === 'object' ? settings : null,
      clients: Array.isArray(clients) ? clients : null,
    };
  } catch (_) {
    return { settings: null, clients: null };
  }
}
