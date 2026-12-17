/**
 * IndexedDB storage for the parsed password book parameters.
 * Data stays strictly local to the current origin / PWA installation.
 */

const DB_NAME = 'excel_password_remover_db';
const DB_VERSION = 1;
const STORE_NAME = 'settings';
const PASSWORD_BOOK_KEY = 'password_book';

function openDatabase() {
  return new Promise((resolve, reject) => {
    if (typeof indexedDB === 'undefined') {
      reject(new Error('此瀏覽器環境不支援 IndexedDB'));
      return;
    }
    const request = indexedDB.open(DB_NAME, DB_VERSION);
    request.onupgradeneeded = () => {
      const db = request.result;
      if (!db.objectStoreNames.contains(STORE_NAME)) {
        db.createObjectStore(STORE_NAME);
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error || new Error('無法開啟本機 IndexedDB 資料庫'));
  });
}

export async function loadPasswordBook() {
  const db = await openDatabase();
  try {
    return await new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readonly');
      const store = tx.objectStore(STORE_NAME);
      const req = store.get(PASSWORD_BOOK_KEY);
      req.onsuccess = () => resolve(req.result || null);
      req.onerror = () => reject(req.error || new Error('讀取本機密碼本設定失敗'));
    });
  } finally {
    db.close();
  }
}

export async function savePasswordBook(parsedBook) {
  const db = await openDatabase();
  try {
    return await new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      store.put(parsedBook, PASSWORD_BOOK_KEY);
      tx.oncomplete = () => resolve(parsedBook);
      tx.onerror = () => reject(tx.error || new Error('寫入本機密碼本設定失敗'));
      tx.onabort = () => reject(tx.error || new Error('寫入本機密碼本設定已中止'));
    });
  } finally {
    db.close();
  }
}

export async function clearPasswordBook() {
  const db = await openDatabase();
  try {
    return await new Promise((resolve, reject) => {
      const tx = db.transaction(STORE_NAME, 'readwrite');
      const store = tx.objectStore(STORE_NAME);
      store.delete(PASSWORD_BOOK_KEY);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error || new Error('清除本機密碼本設定失敗'));
      tx.onabort = () => reject(tx.error || new Error('清除本機密碼本設定已中止'));
    });
  } finally {
    db.close();
  }
}
