// 写真を SharePoint の工事フォルダへ送る。送れないとき（電波なし・サインイン切れ・失敗）は端末内の送信待ちにためて、
// オンライン復帰時・起動時・「今すぐ送る」で再送する。端末内の写真は送った後も消さない。
//
// 送るもの（1 枚の写真につき 3 つ）:
//   <工事フォルダ>/<工事名>_<撮影日時>.jpg      黒板を合成した写真。編集したら同じファイルの中身を上書きする
//   <工事フォルダ>/_元写真/<写真id>.jpg          黒板なしの元写真（変わらないので 1 回だけ）
//   <工事フォルダ>/_元写真/<写真id>.json         黒板の設定。編集したら上書きする（他の端末で編集するための材料）
import * as db from './db.js';
import * as store from './store.js';
import * as graph from './graph.js';
import { isConfigured } from './config.js';
import { setState } from './syncstate.js';
import { ensureProjectFolder, reportError } from './sync.js';
import { compositeOfPhoto } from './compose.js';
import { findType } from './board.js';
import { fmtStamp } from './ui.js';
import { AuthRequiredError, OfflineError, GraphError, describeError } from './errors.js';

export const ORIGINALS_DIR = '_元写真';
export const PHOTO_FORMAT = 'denshi-kokuban-photo';

/** SharePoint に置く合成写真のファイル名: <工事名>_<撮影日時>.jpg */
export function remoteFileName(photo, project) {
  return `${graph.spSafeName(project ? project.name : '工事', 80)}_${fmtStamp(photo.createdAt)}.jpg`;
}

/** 写真を保存し、接続設定があれば送信待ちに入れて送信を始める */
export async function savePhotoAndQueue(photo, original) {
  const queue = isConfigured();
  await db.savePhoto(photo, original, { queue });
  if (queue) {
    await refreshPending();
    kick();
  }
  return photo;
}

export async function refreshPending() {
  setState({ pending: await db.countOutbox() });
}

// ---------- 1 枚分の送信 ----------
const origDirCache = new Map();

async function originalsDir(folderId) {
  if (!origDirCache.has(folderId)) origDirCache.set(folderId, (await graph.ensureFolder(folderId, ORIGINALS_DIR)).id);
  return origDirCache.get(folderId);
}

const isNotFound = (e) => e instanceof GraphError && e.status === 404;

/** 既存のファイルを上書きする。ファイルが SharePoint で消されていたら null（新しく作り直す） */
async function replaceOrNull(itemId, blob) {
  try {
    return await graph.replaceContent(itemId, blob);
  } catch (e) {
    if (isNotFound(e)) return null;
    throw e;
  }
}

/** 工事フォルダ。記録した item id のフォルダが SharePoint で消されていたら、同じ名前で作り直す */
async function projectFolder(project, { recreate = false } = {}) {
  if (recreate) {
    const item = await graph.ensureFolder(graph.rootFolderId(), graph.spSafeName(project.name));
    await store.setProjectFolder(project.id, item.id, item.name);
    return item.id;
  }
  return ensureProjectFolder(project);
}

async function uploadPhoto(entry) {
  const id = entry.photoId;
  const photo = await db.get('photos', id);
  const original = photo ? await db.getOriginal(id) : null;
  if (!photo || !original) return true; // 端末から消された写真は送らない
  const [project, types] = await Promise.all([store.getProject(photo.projectId), store.listTypes()]);
  if (!project) throw new Error('写真の工事が見つかりません');
  const rev = photo.updatedAt;

  let up = await db.getUpload(id);
  let folderId = await projectFolder(project);
  // 工事フォルダが消されていたときは 1 回だけ作り直してやり直す
  const inFolder = async (fn) => {
    try {
      return await fn(folderId);
    } catch (e) {
      if (!isNotFound(e)) throw e;
      origDirCache.delete(folderId);
      folderId = await projectFolder(project, { recreate: true });
      return fn(folderId);
    }
  };

  // 1. 黒板を合成した写真（編集したら同じファイルを上書き）
  if (up.compositeRev !== rev) {
    const blob = await compositeOfPhoto(photo, original, project, types);
    let item = up.itemId ? await replaceOrNull(up.itemId, blob) : null;
    if (!item) item = await inFolder((f) => graph.uploadNew(f, remoteFileName(photo, project), blob, 'rename'));
    up = await db.patchUpload(id, { itemId: item.id, name: item.name, folderId, compositeRev: rev });
  }
  // 2. 黒板なしの元写真（変わらないので 1 回だけ。同じ名前なら置き換え）
  if (!up.originalId) {
    const item = await inFolder(async (f) => graph.uploadNew(await originalsDir(f), `${id}.jpg`, original, 'replace'));
    up = await db.patchUpload(id, { originalId: item.id });
  }
  // 3. 黒板の設定（編集したら上書き）
  if (up.jsonRev !== rev) {
    const type = findType(types, photo.board.typeId);
    const doc = {
      format: PHOTO_FORMAT,
      version: 1,
      photoId: id,
      projectId: project.id,
      projectName: project.name,
      contractor: project.contractor || '',
      createdAt: photo.createdAt,
      updatedAt: photo.updatedAt,
      width: photo.width,
      height: photo.height,
      source: photo.source,
      // 撮影日の設定のない（前の版で撮った）写真も、日付入りであることがわかるよう showDate を明記する
      board: { ...photo.board, showDate: photo.board.showDate !== false },
      // 他の端末に同じ黒板タイプがなくても描けるよう、使った黒板タイプの定義も入れる
      type: { id: type.id, name: type.name, aspect: type.aspect, rows: type.rows, memo: type.memo },
      files: {
        composite: { itemId: up.itemId, name: up.name },
        original: { itemId: up.originalId, name: `${ORIGINALS_DIR}/${id}.jpg` },
      },
    };
    const blob = new Blob([JSON.stringify(doc, null, 2)], { type: 'application/json' });
    let item = up.jsonId ? await replaceOrNull(up.jsonId, blob) : null;
    if (!item) item = await inFolder(async (f) => graph.uploadNew(await originalsDir(f), `${id}.json`, blob, 'replace'));
    // eTag は、他の端末の写真の取り込み（photosync.js）で「自分が送った版か」を見分けるために覚える
    await db.patchUpload(id, { jsonId: item.id, jsonRev: rev, jsonEtag: item.eTag });
  }
  return db.finishOutbox(id, entry.queuedAt);
}

// ---------- 送信待ちの処理 ----------
let running = null;
let again = false;

/** 送信待ちを順に送る（同時に 1 つだけ）。サインイン切れ・オフラインならそこで止めて、残りは待たせる */
export function processQueue() {
  if (!isConfigured()) return Promise.resolve();
  if (running) {
    again = true;
    return running;
  }
  running = (async () => {
    setState({ photoBusy: true });
    try {
      do {
        again = false;
        let lastError = '';
        let sent = 0;
        for (const entry of await db.listOutbox()) {
          try {
            await uploadPhoto(entry);
            sent++;
          } catch (e) {
            if (e instanceof AuthRequiredError || e instanceof OfflineError) throw e;
            console.error(e);
            lastError = describeError(e);
            await db.failOutbox(entry.photoId, lastError);
          } finally {
            await refreshPending();
          }
        }
        setState({ photoError: lastError ? '写真を送れませんでした: ' + lastError : '' });
        // 実際に送れたときだけ「サインイン済み・最後に同期した日時」を更新する（送信待ちが空なら何も変えない）
        if (sent) setState({ needLogin: false, ...(lastError ? {} : { lastSync: Date.now() }) });
      } while (again);
    } catch (e) {
      reportError(e, 'photoError');
    } finally {
      await refreshPending();
      setState({ photoBusy: false });
      running = null;
    }
  })();
  return running;
}

let timer = null;
/** 少し待ってから送る（撮影の直後に画面の動きを邪魔しないように） */
export function kick(ms = 800) {
  clearTimeout(timer);
  timer = setTimeout(() => processQueue(), ms);
}

/** 接続設定を変えたときに、覚えているフォルダの id を捨てる */
export function resetUploaderCache() {
  origDirCache.clear();
}
