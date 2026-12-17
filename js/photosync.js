// 他の端末で撮った写真を SharePoint から取り込む（写真一覧に出し、開けるようにする）。
//
// 手がかりは工事フォルダの _元写真/<写真id>.json（黒板の設定。uploader.js が送るもの）。
// - 工事フォルダを開いたとき・開いている間の定期の同期で、その工事の _元写真 の一覧を 1 回取り、
//   json の eTag が前回と違うものだけ中身を取る（変わっていなければ一覧の 1 回だけ）
// - 端末に置くのは、黒板の設定と小さな見本（長辺 THUMB_SIZE）だけ。見本は元写真の SharePoint のサムネイルに
//   この端末で黒板を描いて作る（元写真は変わらないので、黒板を編集しても見本と黒板がずれない）
// - 本体（元写真）は開くとき・編集するときに SharePoint から取る。電波がなければ開けない
// - この端末で削除した写真（uploads に削除の印）は取り込まない。送信待ちの写真（この端末の変更が未送信）も上書きしない
import * as db from './db.js';
import { stableJSON } from './db.js';
import * as store from './store.js';
import * as graph from './graph.js';
import { isConfigured } from './config.js';
import { typesForPhoto } from './board.js';
import { loadImage, makeThumb, renderComposite, scaleImage } from './compose.js';
import { ORIGINALS_DIR, PHOTO_FORMAT, refreshPending } from './uploader.js';
import { AuthRequiredError, OfflineError } from './errors.js';

export const THUMB_SIZE = 400;
// 同じ工事の一覧を取り直す間隔の下限（画面の作り直しのたびに取りに行かないように）
const LIST_GAP = 15_000;

/** 元写真が SharePoint にない（json だけある壊れた組など）ので本体を開けない */
export class MissingOriginalError extends Error {
  constructor() {
    super('元写真が SharePoint に見つかりません');
    this.name = 'MissingOriginalError';
  }
}

// ---------- 変更の知らせ ----------
const listeners = new Set();
/** 取り込みで写真が増えた・変わった・減ったとき fn({ projectId, ids }) */
export function onPhotosChanged(fn) {
  listeners.add(fn);
  return () => listeners.delete(fn);
}
function notify(projectId, ids) {
  for (const fn of listeners) {
    try { fn({ projectId, ids }); } catch (e) { console.error(e); }
  }
}

// ---------- 工事ごとの一覧の取り込み ----------
const dirCache = new Map(); // 工事フォルダの id → _元写真 フォルダの id
const lastList = new Map(); // 工事の id → 最後に一覧を取った時刻
const runningList = new Map(); // 工事の id → 実行中の Promise

async function originalsDirOf(folderId) {
  if (dirCache.has(folderId)) return dirCache.get(folderId);
  const item = await graph.findChild(folderId, ORIGINALS_DIR);
  // まだない（その工事で 1 枚も送られていない）ときは覚えない（次に確かめ直す）
  if (item && item.folder) dirCache.set(folderId, item.id);
  return item && item.folder ? item.id : null;
}

const isPhotoJson = (name) => /\.json$/i.test(name) && !name.startsWith('.');

/** 写真の設定 json として使えるか（形式・id・黒板の位置） */
function validDoc(doc, id) {
  const b = doc && doc.board;
  return doc && doc.format === PHOTO_FORMAT && doc.photoId === id && b && b.rect
    && Number.isFinite(b.rect.x) && Number.isFinite(b.rect.y) && Number.isFinite(b.rect.w)
    && Number.isFinite(doc.width) && Number.isFinite(doc.height) && Number.isFinite(doc.createdAt);
}

/**
 * 工事の写真の一覧を SharePoint から取り込む。電波なし・接続設定なし・工事フォルダ未作成なら何もしない。
 * @returns 変わった写真の数（電波なしなどで確かめられなかったときは -1）
 */
export function refreshProject(projectId, { force = false } = {}) {
  if (runningList.has(projectId)) return runningList.get(projectId);
  if (!force && Date.now() - (lastList.get(projectId) || 0) < LIST_GAP) return Promise.resolve(0);
  const run = (async () => {
    try {
      return await listProject(projectId);
    } catch (e) {
      if (e instanceof OfflineError || e instanceof AuthRequiredError) return -1;
      console.warn('他の端末の写真を確かめられませんでした', e);
      return -1;
    } finally {
      runningList.delete(projectId);
    }
  })();
  runningList.set(projectId, run);
  return run;
}

async function listProject(projectId) {
  if (!isConfigured() || !navigator.onLine) return -1;
  const project = await store.getProject(projectId);
  if (!project || project.deleted || !project.folderId) return 0;
  lastList.set(projectId, Date.now());
  const dirId = await originalsDirOf(project.folderId);
  const items = dirId ? await graph.listChildren(dirId) : [];
  const byName = new Map(items.map((x) => [String(x.name).toLowerCase(), x]));
  const [photos, uploads, outbox] = await Promise.all([db.photosOf(projectId), db.getAll('uploads'), db.getAll('outbox')]);
  const local = new Map(photos.map((p) => [p.id, p]));
  const ups = new Map(uploads.map((u) => [u.photoId, u]));
  const queued = new Set(outbox.map((o) => o.photoId));
  const changed = [];

  for (const it of items) {
    if (!it.file || !isPhotoJson(it.name)) continue;
    const id = it.name.replace(/\.json$/i, '');
    const up = ups.get(id);
    if ((up && up.deleted) || queued.has(id)) continue;
    const orig = byName.get(`${id}.jpg`.toLowerCase()) || null;
    // 前回と同じ版なら中身は取らない（見本をまだ作れていない写真は、作り直すため取り直す）
    const same = up && up.jsonEtag && up.jsonEtag === it.eTag;
    if (same && (up.skip || (local.has(id) && local.get(id).thumb))) {
      // 元写真だけが後から消された・置かれたときは、印だけ直す（編集できるかどうかが変わる）
      if (!up.skip && !!up.broken !== !orig) {
        await db.patchUpload(id, { broken: !orig, ...(orig ? { originalId: orig.id } : {}) });
        changed.push(id);
      }
      continue;
    }
    if (await importOne(project, it, { originalItem: orig, broken: !orig }, local.get(id))) changed.push(id);
  }
  // SharePoint で消された他の端末の写真（見本だけのもの）は一覧から外す
  for (const p of photos) {
    if (p.remote && !byName.has(`${p.id}.json`.toLowerCase()) && await db.dropRemotePhoto(p.id)) changed.push(p.id);
  }
  if (changed.length) notify(projectId, changed);
  return changed.length;
}

/** json の中身を読む。読めない・形式が違うときは null（電波なし・サインイン切れは例外のまま） */
async function readDoc(it, id) {
  try {
    const doc = JSON.parse(await graph.downloadText(it));
    return validDoc(doc, id) ? doc : null;
  } catch (e) {
    if (e instanceof OfflineError || e instanceof AuthRequiredError) throw e;
    return null;
  }
}

/** json の中身から、写真の記録と uploads に書く内容を作る */
function fromDoc(project, it, doc, where, cur) {
  const files = doc.files || {};
  const updatedAt = Number.isFinite(doc.updatedAt) ? doc.updatedAt : doc.createdAt;
  const upPatch = {
    jsonId: it.id, jsonEtag: it.eTag, skip: false,
    itemId: (files.composite && files.composite.itemId) || undefined,
    name: (files.composite && files.composite.name) || undefined,
    originalId: where.originalItem ? where.originalItem.id : (files.original && files.original.itemId) || undefined,
    folderId: project.folderId,
    broken: !!where.broken,
    // SharePoint の内容はこの版で送信済み（uploader.js が送り直さないように）
    compositeRev: updatedAt, jsonRev: updatedAt,
  };
  for (const k of Object.keys(upPatch)) if (upPatch[k] === undefined) delete upPatch[k];
  const rec = {
    ...(cur || {}),
    id: doc.photoId,
    projectId: project.id,
    createdAt: doc.createdAt,
    updatedAt,
    width: doc.width,
    height: doc.height,
    source: doc.source || 'camera',
    board: doc.board,
    typeDef: doc.type || null,
    remote: cur ? !!cur.remote : true,
  };
  return { rec, upPatch };
}

/**
 * 写真 1 枚の設定 json を取り込む。変えたら true
 * @param it     json のアイテム（id・eTag・ダウンロード用の URL）
 * @param where  { originalItem: 元写真のアイテム（一覧で見つかったもの）, broken: 元写真がない }
 */
async function importOne(project, it, where, cur) {
  const id = it.name.replace(/\.json$/i, '');
  const doc = await readDoc(it, id);
  if (!doc) {
    // 読めない json は、変わるまで取り直さない
    console.warn('写真の設定を読めませんでした', it.name);
    await db.patchUpload(id, { jsonId: it.id, jsonEtag: it.eTag, skip: true });
    return false;
  }
  const { rec, upPatch } = fromDoc(project, it, doc, where, cur);
  // この端末の記録と同じ内容（自分で送った版など）なら、版だけ覚える。
  // 違えば SharePoint の内容を採る（端末の時計のずれに左右されないよう、updatedAt の大小では決めない。
  // この端末の未送信の変更は、送信待ちにある写真を取り込まないことで守る）
  const same = cur && cur.updatedAt === rec.updatedAt && sameBoard(cur.board, doc.board);
  if (same && cur.thumb) {
    await db.patchUpload(id, { jsonId: it.id, jsonEtag: it.eTag, skip: false, broken: !!where.broken });
    return false;
  }
  rec.thumb = await makeRemoteThumb(rec, project, upPatch, cur);
  // 見本をまた作れなかっただけで中身が同じなら、書かない（画面を作り直さない）
  if (!rec.thumb && same) return false;
  if (!await db.importPhoto(rec, cur ? cur.updatedAt : undefined)) return false;
  await db.patchUpload(id, upPatch);
  return true;
}

/**
 * 「読み直す」: SharePoint の今の内容で写真を置き換える。この端末の未送信の変更（他の端末と競合して止めたものなど）は捨てる。
 * 電波なしは OfflineError
 */
export async function reloadPhoto(id) {
  if (!navigator.onLine) throw new OfflineError();
  const [photo, up] = await Promise.all([db.get('photos', id), db.getUpload(id)]);
  if (!photo) throw new Error('写真が見つかりません');
  const project = await store.getProject(photo.projectId);
  const it = up.jsonId ? await graph.getItem(up.jsonId) : null;
  const doc = it ? await readDoc(it, id) : null;
  if (!project || !doc) throw new Error('SharePoint にこの写真の設定が見つかりません');
  const { rec, upPatch } = fromDoc(project, it, doc, { originalItem: up.originalId ? { id: up.originalId } : null, broken: !!up.broken }, photo);
  rec.thumb = await makeRemoteThumb(rec, project, upPatch, photo);
  await db.replaceWithRemote(rec, { dropOriginal: !!photo.remote });
  await db.patchUpload(id, upPatch);
  memo.delete(id);
  await refreshPending();
  notify(photo.projectId, [id]);
  return rec;
}

/** 黒板の設定が同じか（撮影日の設定のない前の版の写真は「入れる」として比べる） */
function sameBoard(a, b) {
  const n = (x) => ({ ...x, showDate: !!x && x.showDate !== false });
  return stableJSON(n(a)) === stableJSON(n(b));
}

/** 見本: この端末に元写真があればそれから、なければ SharePoint のサムネイルから作る。作れなければ前の見本（なければ null） */
async function makeRemoteThumb(rec, project, up, cur) {
  const types = typesForPhoto(await store.listTypes(), rec);
  try {
    const original = await db.getOriginal(rec.id);
    if (original) {
      const { img, url, w, h } = await loadImage(original);
      try {
        return await makeThumb(img, w, h, rec.board, types, project, rec.createdAt);
      } finally {
        URL.revokeObjectURL(url);
      }
    }
    // 元写真のサムネイルに黒板を描く。元写真がない壊れた組は、合成写真のサムネイルをそのまま使う
    const src = up.broken ? up.itemId : up.originalId;
    if (!src) return (cur && cur.thumb) || null;
    const blob = await graph.thumbnailBlob(src, THUMB_SIZE);
    if (!blob) return (cur && cur.thumb) || null;
    const { img, url, w, h } = await loadImage(blob);
    try {
      return up.broken
        ? await scaleImage(img, w, h, THUMB_SIZE)
        : await renderComposite(img, w, h, rec.board, { types, project, createdAt: rec.createdAt, maxSide: THUMB_SIZE, quality: 0.8 });
    } finally {
      URL.revokeObjectURL(url);
    }
  } catch (e) {
    if (e instanceof OfflineError || e instanceof AuthRequiredError) throw e;
    console.warn('見本を作れませんでした', e);
    return (cur && cur.thumb) || null;
  }
}

/**
 * 写真 1 枚の設定が SharePoint で変わっていないか確かめ、変わっていれば取り込む（写真を開いたとき）。
 * 確かめるのは json のアイテムの情報 1 回だけ。変えたら true
 */
export async function refreshPhoto(id) {
  if (!isConfigured() || !navigator.onLine) return false;
  try {
    const [photo, up, queued] = await Promise.all([db.get('photos', id), db.getUpload(id), db.get('outbox', id)]);
    if (!photo || !up.jsonId || up.deleted || queued) return false;
    const project = await store.getProject(photo.projectId);
    if (!project || !project.folderId) return false;
    const it = await graph.getItem(up.jsonId);
    if (!it || it.eTag === up.jsonEtag) return false;
    const changed = await importOne(project, it, { originalItem: up.originalId ? { id: up.originalId } : null, broken: !!up.broken }, photo);
    if (changed) notify(photo.projectId, [id]);
    return changed;
  } catch (e) {
    if (!(e instanceof OfflineError || e instanceof AuthRequiredError)) console.warn('写真の更新を確かめられませんでした', e);
    return false;
  }
}

/** 他の端末で削除された工事の、見本だけの写真を一覧から外す（端末に本体がある写真は残す） */
export async function dropPhotosOfDeletedProjects() {
  const projects = (await db.getAll('projects')).filter((p) => p.deleted);
  for (const p of projects) {
    const ids = [];
    for (const ph of await db.photosOf(p.id)) {
      if (ph.remote && await db.dropRemotePhoto(ph.id)) ids.push(ph.id);
    }
    if (ids.length) notify(p.id, ids);
  }
}

// ---------- 本体（元写真）の取得 ----------
// 開いた写真の本体は、表示と編集の行き来で取り直さないよう、少しだけメモリーに置く（端末には保存しない）
const memo = new Map();
const MEMO_MAX = 2;

/**
 * 写真の元写真。この端末にあればそれ、なければ SharePoint から取る。
 * 電波なしは OfflineError、元写真が SharePoint にないときは MissingOriginalError
 */
export async function getOriginal(photo) {
  const local = await db.getOriginal(photo.id);
  if (local) return local;
  if (memo.has(photo.id)) return memo.get(photo.id);
  if (!photo.remote) return null;
  if (!navigator.onLine) throw new OfflineError();
  const up = await db.getUpload(photo.id);
  if (!up.originalId || up.broken) throw new MissingOriginalError();
  const item = await graph.getItem(up.originalId);
  if (!item) {
    await db.patchUpload(photo.id, { broken: true });
    throw new MissingOriginalError();
  }
  const blob = await graph.downloadBlob(item);
  memo.set(photo.id, blob);
  while (memo.size > MEMO_MAX) memo.delete(memo.keys().next().value);
  return blob;
}

/** SharePoint の合成写真（元写真がない壊れた組を見せるとき）。なければ null */
export async function getRemoteComposite(photo) {
  if (!navigator.onLine) throw new OfflineError();
  const up = await db.getUpload(photo.id);
  if (!up.itemId) return null;
  const item = await graph.getItem(up.itemId);
  return item ? graph.downloadBlob(item) : null;
}

/** 接続設定を変えたときに、覚えているフォルダの id などを捨てる */
export function resetPhotoSyncCache() {
  dirCache.clear();
  lastList.clear();
  memo.clear();
}
