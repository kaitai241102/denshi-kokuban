// 写真を SharePoint の工事フォルダへ送る。送れないとき（電波なし・サインイン切れ・失敗）は端末内の送信待ちにためて、
// オンライン復帰時・起動時・「今すぐ送る」で再送する。端末内の写真は送った後も消さない。
//
// 送るもの（1 枚の写真につき 3 つ）:
//   <工事フォルダ>/<工事名>_<撮影日時>.jpg      黒板を合成した写真。編集したら同じファイルの中身を上書きする
//   <工事フォルダ>/_元写真/<写真id>.jpg          黒板なしの元写真（変わらないので 1 回だけ）
//   <工事フォルダ>/_元写真/<写真id>.json         黒板の設定。編集したら上書きする（他の端末で編集するための材料）
//
// 同時編集: 一度送った写真（他の端末の写真も）を編集して送るときは、json を先に If-Match（編集を始めたときの版）で書く。
// 他の端末が先に保存していれば 412 になるので、合成写真も含めて何も書かずに止め、送信待ちに conflict の印を付ける
// （この端末の変更は消さない。写真の画面で「読み直す」と SharePoint の内容にする）。先に保存された内容が SharePoint に残る
import * as db from './db.js';
import * as store from './store.js';
import * as graph from './graph.js';
import { isConfigured } from './config.js';
import { setState } from './syncstate.js';
import { ensureProjectFolder, reportError } from './sync.js';
import { compositeOfPhoto } from './compose.js';
import { findType, typesForPhoto } from './board.js';
import { fmtStamp } from './ui.js';
import { AuthRequiredError, OfflineError, GraphError, describeError } from './errors.js';

export const ORIGINALS_DIR = '_元写真';
export const PHOTO_FORMAT = 'denshi-kokuban-photo';

/** SharePoint に置く合成写真のファイル名: <工事名>_<撮影日時>.jpg */
export function remoteFileName(photo, project) {
  return `${graph.spSafeName(project ? project.name : '工事', 80)}_${fmtStamp(photo.createdAt)}.jpg`;
}

/**
 * 写真を保存し、接続設定があれば送信待ちに入れて送信を始める。
 * baseEtag: 編集を始めたときの SharePoint の json の版（同時編集の検出に使う）
 */
export async function savePhotoAndQueue(photo, original, { baseEtag } = {}) {
  const queue = isConfigured();
  await db.savePhoto(photo, original, { queue, baseEtag });
  if (queue) {
    await refreshPending();
    kick();
  }
  return photo;
}

/** 送信待ちの件数と、他の端末と競合して止めた写真の件数を画面に知らせる */
export async function refreshPending() {
  const list = await db.listOutbox();
  setState({ pending: list.length, conflicts: list.filter((e) => e.conflict).length });
}

/** 412: 他の端末が先に保存していた */
const isConflict = (e) => e instanceof GraphError && e.status === 412;

// ---------- 1 枚分の送信 ----------
const origDirCache = new Map();

async function originalsDir(folderId) {
  if (!origDirCache.has(folderId)) origDirCache.set(folderId, (await graph.ensureFolder(folderId, ORIGINALS_DIR)).id);
  return origDirCache.get(folderId);
}

const isNotFound = (e) => e instanceof GraphError && e.status === 404;

/** 既存のファイルを上書きする。ファイルが SharePoint で消されていたら null（新しく作り直す）。ifMatch の版と違えば 412 */
async function replaceOrNull(itemId, blob, ifMatch) {
  try {
    return await graph.replaceContent(itemId, blob, { ifMatch });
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

/** 黒板の設定（_元写真/<写真id>.json の中身） */
function photoDoc(photo, project, types, up) {
  const type = findType(types, photo.board.typeId);
  return {
    format: PHOTO_FORMAT,
    version: 1,
    photoId: photo.id,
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
      original: { itemId: up.originalId, name: `${ORIGINALS_DIR}/${photo.id}.jpg` },
    },
  };
}

/**
 * 1 枚分を送る。戻り値: true（送り終えた・送る必要がない）/ 'conflict'（他の端末が先に保存していたので止めた）
 */
async function uploadPhoto(queuedEntry) {
  const id = queuedEntry.photoId;
  // 送信の順番を待つ間に保存し直された・競合の印が付いたかもしれないので、読み直す
  const entry = await db.get('outbox', id);
  if (!entry) return true;
  if (entry.conflict) return 'conflict';
  const photo = await db.get('photos', id);
  const original = photo ? await db.getOriginal(id) : null;
  if (!photo || !original) return true; // 端末から消された写真は送らない
  const [project, allTypes] = await Promise.all([store.getProject(photo.projectId), store.listTypes()]);
  if (!project) throw new Error('写真の工事が見つかりません');
  const types = typesForPhoto(allTypes, photo);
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
  const jsonBlob = () => new Blob([JSON.stringify(photoDoc(photo, project, types, up), null, 2)], { type: 'application/json' });
  const conflict = async () => {
    await db.markConflict(id, entry.queuedAt);
    return 'conflict';
  };

  // 0. 送ったことのある写真の編集: json を先に、編集を始めたときの版で書く（他の端末が先に保存していたら 412 で止まる）
  if (up.jsonId && up.jsonRev !== rev) {
    let item;
    try {
      item = await replaceOrNull(up.jsonId, jsonBlob(), entry.baseEtag || up.jsonEtag || undefined);
    } catch (e) {
      if (isConflict(e)) return conflict();
      throw e;
    }
    // json が SharePoint で消されていたときは、3 で作り直す
    if (item) up = await db.patchUpload(id, { jsonId: item.id, jsonRev: rev, jsonEtag: item.eTag });
  }
  // 1. 黒板を合成した写真（編集したら同じファイルを上書き）
  let compositeMoved = false;
  if (up.compositeRev !== rev) {
    const blob = await compositeOfPhoto(photo, original, project, types);
    let item = up.itemId ? await replaceOrNull(up.itemId, blob) : null;
    if (!item) {
      item = await inFolder((f) => graph.uploadNew(f, remoteFileName(photo, project), blob, 'rename'));
      compositeMoved = !!up.itemId; // 合成写真が SharePoint で消されていて、作り直した
    }
    up = await db.patchUpload(id, { itemId: item.id, name: item.name, folderId, compositeRev: rev });
  }
  // 2. 黒板なしの元写真（変わらないので 1 回だけ。同じ名前なら置き換え）
  if (!up.originalId) {
    const item = await inFolder(async (f) => graph.uploadNew(await originalsDir(f), `${id}.jpg`, original, 'replace'));
    up = await db.patchUpload(id, { originalId: item.id });
  }
  // 3. 黒板の設定（初めて送るとき・0 で送れなかったとき・合成写真を作り直してファイルの id が変わったとき）
  if (up.jsonRev !== rev || compositeMoved) {
    let item;
    try {
      item = up.jsonId ? await replaceOrNull(up.jsonId, jsonBlob(), up.jsonEtag || undefined) : null;
    } catch (e) {
      if (isConflict(e)) return conflict();
      throw e;
    }
    if (!item) item = await inFolder(async (f) => graph.uploadNew(await originalsDir(f), `${id}.json`, jsonBlob(), 'replace'));
    // eTag は、他の端末の写真の取り込み（photosync.js）で「自分が送った版か」を見分けるのと、次の編集の版の確認に使う
    up = await db.patchUpload(id, { jsonId: item.id, jsonRev: rev, jsonEtag: item.eTag });
  }
  await db.finishOutbox(id, entry.queuedAt, up.jsonEtag);
  // 他の端末の写真は、編集のために置いた元写真を送り終えたら消す（端末には見本だけを置く）
  if (photo.remote) await db.dropOriginalIfIdle(id);
  return true;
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
          if (entry.conflict) continue; // 他の端末と競合して止めた写真は、読み直すか編集し直すまで送らない
          try {
            if (await uploadPhoto(entry) === true) sent++;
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
