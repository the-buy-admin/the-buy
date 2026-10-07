// Single-slot, on-device store for an unsaved order form (including its photos),
// so a tab that iOS Safari discards in the background, a dropped connection, or
// a reload doesn't throw away work in progress. The caller encrypts what it puts
// here (see encryptLocal in storage.js) - this module only moves opaque records
// in and out of IndexedDB. Everything is best-effort: IndexedDB can be missing or
// blocked (private browsing, storage pressure), and callers must tolerate that.
const DB_NAME = "the-buy-local";
const STORE = "drafts";
const KEY = "order-draft";

function openDb() {
  return new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, 1);
    req.onupgradeneeded = () => req.result.createObjectStore(STORE);
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

async function withStore(mode, fn) {
  const db = await openDb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE, mode);
    const request = fn(tx.objectStore(STORE));
    tx.oncomplete = () => { db.close(); resolve(request ? request.result : undefined); };
    tx.onerror = tx.onabort = () => { db.close(); reject(tx.error); };
  });
}

export const putDraft = (record) => withStore("readwrite", (s) => s.put(record, KEY));
export const getDraft = () => withStore("readonly", (s) => s.get(KEY));
export const clearDraft = () => withStore("readwrite", (s) => s.delete(KEY));
