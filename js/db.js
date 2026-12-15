// IndexedDB の薄いラッパー。写真・工事・マスタ・黒板タイプはすべて端末内のこの DB に保存する。
// 工事・マスタ・黒板タイプは画面から直接ここを呼ばず、store.js（共有データ層）を通す。
const DB_NAME = 'denshi-kokuban';
const DB_VERSION = 1;

let dbPromise = null;

export function openDB() {
  if (!dbPromise) {
    dbPromise = new Promise((resolve, reject) => {
      const req = indexedDB.open(DB_NAME, DB_VERSION);
      req.onupgradeneeded = () => {
        const db = req.result;
        db.createObjectStore('projects', { keyPath: 'id' });
        db.createObjectStore('fields', { keyPath: 'id' });
        db.createObjectStore('values', { keyPath: 'id' }).createIndex('fieldId', 'fieldId');
        db.createObjectStore('types', { keyPath: 'id' });
        const photos = db.createObjectStore('photos', { keyPath: 'id' });
        photos.createIndex('projectId', 'projectId');
        // 元写真（黒板なし）は一覧表示で読み込まないよう別ストアに分ける
        db.createObjectStore('originals', { keyPath: 'id' });
      };
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }
  return dbPromise;
}

function wrap(req) {
  return new Promise((resolve, reject) => {
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

function done(tx) {
  return new Promise((resolve, reject) => {
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
    tx.onabort = () => reject(tx.error || new Error('保存が中断されました'));
  });
}

export async function getAll(store) {
  const db = await openDB();
  return wrap(db.transaction(store).objectStore(store).getAll());
}

export async function get(store, id) {
  const db = await openDB();
  return wrap(db.transaction(store).objectStore(store).get(id));
}

export async function put(store, value) {
  const db = await openDB();
  const tx = db.transaction(store, 'readwrite');
  tx.objectStore(store).put(value);
  await done(tx);
  return value;
}

export async function del(store, id) {
  const db = await openDB();
  const tx = db.transaction(store, 'readwrite');
  tx.objectStore(store).delete(id);
  await done(tx);
}

export async function getByIndex(store, index, key) {
  const db = await openDB();
  return wrap(db.transaction(store).objectStore(store).index(index).getAll(key));
}

/** 複数レコードの削除を 1 つのトランザクションで行う。items は [store, id] の配列 */
export async function delMany(items) {
  if (!items.length) return;
  const db = await openDB();
  const tx = db.transaction([...new Set(items.map((i) => i[0]))], 'readwrite');
  for (const [store, id] of items) tx.objectStore(store).delete(id);
  await done(tx);
}

export async function photosOf(projectId) {
  const db = await openDB();
  const list = await wrap(db.transaction('photos').objectStore('photos').index('projectId').getAll(projectId));
  return list.sort((a, b) => b.createdAt - a.createdAt);
}

export async function countPhotos() {
  const list = await getAll('photos');
  const counts = {};
  for (const p of list) counts[p.projectId] = (counts[p.projectId] || 0) + 1;
  return counts;
}

/** 写真の記録（設定・サムネイル）と元写真を 1 つのトランザクションで保存する。original を省くと元写真は触らない */
export async function savePhoto(photo, original) {
  const db = await openDB();
  const stores = original ? ['photos', 'originals'] : ['photos'];
  const tx = db.transaction(stores, 'readwrite');
  tx.objectStore('photos').put(photo);
  if (original) tx.objectStore('originals').put({ id: photo.id, blob: original });
  await done(tx);
  return photo;
}

export async function getOriginal(id) {
  const rec = await get('originals', id);
  return rec ? rec.blob : null;
}

export async function deletePhoto(id) {
  const db = await openDB();
  const tx = db.transaction(['photos', 'originals'], 'readwrite');
  tx.objectStore('photos').delete(id);
  tx.objectStore('originals').delete(id);
  await done(tx);
}

export async function deleteProject(id) {
  const photos = await photosOf(id);
  const db = await openDB();
  const tx = db.transaction(['projects', 'photos', 'originals'], 'readwrite');
  for (const p of photos) {
    tx.objectStore('photos').delete(p.id);
    tx.objectStore('originals').delete(p.id);
  }
  tx.objectStore('projects').delete(id);
  await done(tx);
}
