const STORE = 'settings';
const KEY = 'saramin-4.2-template';
const STORAGE_TIMEOUT_MS = 2000;

const runStorage = (mode, operation) => new Promise((resolve, reject) => {
  let finished = false;
  let db;
  let transaction;
  const finish = (settle, value) => {
    if (finished) return;
    finished = true;
    clearTimeout(timeout);
    db?.close();
    settle(value);
  };
  const fail = (error) => finish(reject, error);
  const timeout = setTimeout(() => {
    try { transaction?.abort(); } catch { /* The transaction may already be finished. */ }
    fail(new Error('Template storage timed out'));
  }, STORAGE_TIMEOUT_MS);

  try {
    const open = indexedDB.open('committee-profile-extractor', 1);
    open.onupgradeneeded = () => {
      if (finished) open.transaction.abort();
      else open.result.createObjectStore(STORE);
    };
    open.onerror = () => fail(open.error);
    open.onblocked = () => fail(new Error('Template storage is blocked'));
    open.onsuccess = () => {
      db = open.result;
      if (finished) {
        db.close();
        return;
      }
      try {
        transaction = db.transaction(STORE, mode);
        const request = operation(transaction.objectStore(STORE));
        transaction.oncomplete = () => finish(resolve, request.result);
        transaction.onabort = () => fail(transaction.error);
      } catch (error) {
        fail(error);
      }
    };
  } catch (error) {
    fail(error);
  }
});

export const loadSaraminTemplate = () => runStorage('readonly', (store) => store.get(KEY));
export const saveSaraminTemplate = (template) => runStorage('readwrite', (store) => store.put(template, KEY));
export const forgetSaraminTemplate = () => runStorage('readwrite', (store) => store.delete(KEY));
