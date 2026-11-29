/**
 * Unified Open / Save With Custom Name / Share / Recent Drafts bridge
 * for Desktop Web, Mobile Web, and Capacitor Android WebView.
 */

import { uint8ToBase64 } from '../core/ooxml-utils.js';

const DB_NAME = 'OfficeStudioDB';
const STORE_RECENT = 'recentDocs';

export function isAndroidNative() {
  return Boolean(typeof window !== 'undefined' && window.AndroidBridge && typeof window.AndroidBridge.saveFile === 'function');
}

export function canShareFiles() {
  if (isAndroidNative() && typeof window.AndroidBridge.shareFile === 'function') return true;
  return Boolean(typeof navigator !== 'undefined' && navigator.share && navigator.canShare);
}

/**
 * Saves binary bytes using the user's custom filename.
 * Returns { ok: boolean, message: string }.
 */
export async function saveBytesWithCustomName({ bytes, filename, mimeType, useAndroidSaf = false }) {
  const data = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);

  // 1. Android Capacitor Native Bridge
  if (isAndroidNative()) {
    const base64 = uint8ToBase64(data);
    if (useAndroidSaf && typeof window.AndroidBridge.saveFileAs === 'function') {
      const resJson = window.AndroidBridge.saveFileAs(base64, filename, mimeType);
      const res = safeParseJson(resJson);
      if (res && res.started) {
        return { ok: true, message: `Choose folder in Android picker to save "${filename}"` };
      }
      return { ok: false, message: res?.error || 'Could not launch Android folder picker.' };
    }

    const resJson = window.AndroidBridge.saveFile(base64, filename, mimeType, 'Office-Studio');
    const res = safeParseJson(resJson);
    if (res && res.success) {
      return { ok: true, message: `Saved to ${res.folder}/${res.fileName}` };
    }
    return { ok: false, message: res?.error || 'Failed to save file on Android.' };
  }

  // 2. Modern Desktop Browser File System Access API (Save As dialog)
  if (typeof window !== 'undefined' && typeof window.showSaveFilePicker === 'function') {
    try {
      const ext = filename.includes('.') ? filename.slice(filename.lastIndexOf('.')) : '';
      const handle = await window.showSaveFilePicker({
        suggestedName: filename,
        types: ext
          ? [
              {
                description: `${ext.toUpperCase()} File`,
                accept: { [mimeType]: [ext] }
              }
            ]
          : undefined
      });
      const writable = await handle.createWritable();
      await writable.write(data);
      await writable.close();
      return { ok: true, message: `Saved "${handle.name || filename}"` };
    } catch (err) {
      if (err && err.name === 'AbortError') {
        return { ok: false, cancelled: true, message: 'Save cancelled.' };
      }
      // Fall through to standard <a download> fallback if showSaveFilePicker fails
    }
  }

  // 3. Standard Web Blob Download Fallback
  const blob = new Blob([data], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  setTimeout(() => {
    URL.revokeObjectURL(url);
    a.remove();
  }, 1000);

  return { ok: true, message: `Downloaded "${filename}"` };
}

export async function shareBytesFile({ bytes, filename, mimeType }) {
  const data = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  if (isAndroidNative() && typeof window.AndroidBridge.shareFile === 'function') {
    window.AndroidBridge.shareFile(uint8ToBase64(data), filename, mimeType);
    return { ok: true };
  }

  if (typeof navigator !== 'undefined' && navigator.share) {
    const file = new File([data], filename, { type: mimeType });
    if (!navigator.canShare || navigator.canShare({ files: [file] })) {
      await navigator.share({
        title: filename,
        files: [file]
      });
      return { ok: true };
    }
  }

  return { ok: false, message: 'Sharing is not supported in this browser.' };
}

function safeParseJson(str) {
  try {
    return JSON.parse(str);
  } catch {
    return null;
  }
}

// --- IndexedDB Offline Recent Drafts ---

function openDb() {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('IndexedDB unavailable'));
      return;
    }
    const req = indexedDB.open(DB_NAME, 1);
    req.onupgradeneeded = () => {
      const db = req.result;
      if (!db.objectStoreNames.contains(STORE_RECENT)) {
        db.createObjectStore(STORE_RECENT, { keyPath: 'id' });
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

export async function saveRecentDraft({ id, title, docType, model }) {
  try {
    const db = await openDb();
    return await new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_RECENT, 'readwrite');
      const store = tx.objectStore(STORE_RECENT);
      store.put({
        id,
        title,
        docType,
        model,
        updatedAt: Date.now()
      });
      tx.oncomplete = () => resolve(true);
      tx.onerror = () => reject(tx.error);
    });
  } catch {
    return false;
  }
}

export async function listRecentDrafts() {
  try {
    const db = await openDb();
    const items = await new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_RECENT, 'readonly');
      const req = tx.objectStore(STORE_RECENT).getAll();
      req.onsuccess = () => resolve(req.result || []);
      req.onerror = () => reject(req.error);
    });
    return items.sort((a, b) => (b.updatedAt || 0) - (a.updatedAt || 0)).slice(0, 12);
  } catch {
    return [];
  }
}

export async function deleteRecentDraft(id) {
  try {
    const db = await openDb();
    await new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_RECENT, 'readwrite');
      tx.objectStore(STORE_RECENT).delete(id);
      tx.oncomplete = () => resolve(true);
      tx.onerror = () => reject(tx.error);
    });
  } catch {
    // ignore
  }
}
