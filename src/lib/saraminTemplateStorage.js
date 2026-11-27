const STORE = 'settings';
const KEY = 'saramin-4.2-template';

const openStorage = () => new Promise((resolve, reject) => {
  const request = indexedDB.open('committee-profile-extractor', 1);
  request.onupgradeneeded = () => request.result.createObjectStore(STORE);
  request.onerror = () => reject(request.error);
  request.onblocked = () => reject(new Error('Template storage is blocked'));
  request.onsuccess = () => resolve(request.result);
});

const runStorage = async (mode, operation) => {
  const db = await openStorage();
  try {
    return await new Promise((resolve, reject) => {
      const transaction = db.transaction(STORE, mode);
      const request = operation(transaction.objectStore(STORE));
      transaction.oncomplete = () => resolve(request.result);
      transaction.onabort = () => reject(transaction.error);
    });
  } finally {
    db.close();
  }
};

export const loadSaraminTemplate = () => runStorage('readonly', (store) => store.get(KEY));
export const saveSaraminTemplate = (template) => runStorage('readwrite', (store) => store.put(template, KEY));
export const forgetSaraminTemplate = () => runStorage('readwrite', (store) => store.delete(KEY));
