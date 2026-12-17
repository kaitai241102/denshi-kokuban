// 共有データ（工事・マスタの項目と値・黒板タイプ）を SharePoint の「電子黒板/_共有データ/master.json」と同期する。
// - マージは id ごとに updatedAt が新しい方を採る。削除は tombstone（deleted: true）で伝える
// - 書き込みは eTag の If-Match で行い、412（他の端末が先に書いた）なら取り直してマージし、やり直す
// - 起動時・オンライン復帰時・端末内の変更時と、画面を開いている間は定期的に同期する。つながらないときは端末内だけで動き、後で同期する
// - 最後に読み書きした master.json の eTag を覚えておき、変わっていなければ中身を取りに行かない（1 回の確認は一覧の取得 1 回）
import * as store from './store.js';
import * as graph from './graph.js';
import { getConfig } from './config.js';
import { setState } from './syncstate.js';
import { AuthRequiredError, OfflineError, GraphError, describeError } from './errors.js';
import { stableJSON } from './db.js';
import { fmtStamp } from './ui.js';

export const SHARED_DIR = '_共有データ';
export const MASTER_FILE = 'master.json';
const FORMAT = 'denshi-kokuban-master';
const DIRTY_KEY = 'dk-sync-dirty';
const ETAG_KEY = 'dk-master-etag';
const MAX_TRIES = 5;

// ---------- マージ ----------
function validRecord(r) {
  return r && typeof r === 'object' && typeof r.id === 'string' && r.id && Number.isFinite(r.updatedAt);
}

/** master.json の中身を読む。形式が違えば例外 */
export function parseMaster(text) {
  const j = JSON.parse(text);
  if (!j || typeof j !== 'object' || j.format !== FORMAT) throw new Error('master.json の形式が違います');
  const doc = {};
  for (const s of store.SHARED_STORES) doc[s] = Array.isArray(j[s]) ? j[s].filter(validRecord) : [];
  return doc;
}

function emptyDoc() {
  return Object.fromEntries(store.SHARED_STORES.map((s) => [s, []]));
}

/**
 * 端末内（local）と SharePoint（remote）を id ごとにマージする。
 * @returns { doc: 書き戻す内容, toLocal: 端末に書く [store, record], remoteChanged: remote と違うか }
 */
export function mergeShared(local, remote) {
  const doc = {};
  const toLocal = [];
  let remoteChanged = false;
  for (const s of store.SHARED_STORES) {
    const L = new Map((local[s] || []).map((r) => [r.id, r]));
    const R = new Map((remote[s] || []).map((r) => [r.id, r]));
    const out = [];
    for (const id of new Set([...L.keys(), ...R.keys()])) {
      const l = L.get(id);
      const r = R.get(id);
      // 同じ時刻なら SharePoint 側を採る（全端末が同じ内容にそろうように）
      let w = !r ? l : !l ? r : (l.updatedAt > r.updatedAt ? l : r);
      // 工事フォルダの item id は一度決まったら変わらない情報なので、どちらかにあれば引き継ぐ
      if (s === 'projects' && !w.folderId) {
        const other = w === l ? r : l;
        if (other && other.folderId) w = { ...w, folderId: other.folderId, folderName: other.folderName };
      }
      out.push(w);
      if (!l || stableJSON(l) !== stableJSON(w)) toLocal.push([s, w]);
      if (!r || stableJSON(r) !== stableJSON(w)) remoteChanged = true;
    }
    out.sort((a, b) => (a.createdAt || 0) - (b.createdAt || 0) || (a.id < b.id ? -1 : 1));
    doc[s] = out;
  }
  return { doc, toLocal, remoteChanged };
}

// ---------- SharePoint とのやり取り ----------
let sharedDirId = null;
let sharedDirFor = '';

async function sharedDir() {
  const root = graph.rootFolderId();
  if (sharedDirId && sharedDirFor === root) return sharedDirId;
  const item = await graph.ensureFolder(root, SHARED_DIR);
  sharedDirId = item.id;
  sharedDirFor = root;
  return sharedDirId;
}

const remoteListeners = new Set();
/** 他の端末の変更を受け取ったとき（画面の作り直しの合図） */
export function onRemoteChange(fn) {
  remoteListeners.add(fn);
  return () => remoteListeners.delete(fn);
}

/** 最後に読み書きした master.json の版（eTag）。接続先ごとに覚える */
function knownEtag() {
  try {
    const j = JSON.parse(localStorage.getItem(ETAG_KEY) || 'null');
    return j && j.root === graph.rootFolderId() ? j.eTag : '';
  } catch {
    return '';
  }
}
function rememberEtag(eTag) {
  if (eTag) localStorage.setItem(ETAG_KEY, JSON.stringify({ root: graph.rootFolderId(), eTag }));
  else localStorage.removeItem(ETAG_KEY);
}

async function syncOnce() {
  const dir = await sharedDir();
  let received = 0;
  for (let i = 0; i < MAX_TRIES; i++) {
    const item = await graph.findChild(dir, MASTER_FILE);
    // SharePoint 側が前回から変わっておらず、端末内にも未送信の変更がなければ、中身は取らない
    if (item && i === 0 && item.eTag && item.eTag === knownEtag() && localStorage.getItem(DIRTY_KEY) !== '1') break;
    let remote = emptyDoc();
    let broken = false;
    if (item) {
      const text = await graph.downloadText(item);
      try {
        remote = parseMaster(text);
      } catch (e) {
        // 壊れた master.json は消さずに別名で残し、端末内の内容で作り直す
        console.warn('master.json を読めませんでした', e);
        broken = true;
        await graph.uploadNew(dir, `master_読めなかったファイル_${fmtStamp(Date.now())}.json`, new Blob([text], { type: 'application/json' }), 'rename');
        setState({ warning: 'SharePoint の master.json が壊れていたため、別名（master_読めなかったファイル_…）で残し、この端末の内容で作り直しました。' });
      }
    }
    const local = await store.exportShared();
    const { doc, toLocal, remoteChanged } = mergeShared(local, remote);
    if (toLocal.length) received += await store.importShared(toLocal);
    if (item && !broken && !remoteChanged) {
      rememberEtag(item.eTag);
      break;
    }
    const blob = new Blob([JSON.stringify({ format: FORMAT, version: 1, updatedAt: Date.now(), ...doc })], { type: 'application/json' });
    try {
      const written = item
        ? await graph.replaceContent(item.id, blob, { ifMatch: item.eTag })
        : await graph.uploadNew(dir, MASTER_FILE, blob, 'fail');
      rememberEtag(written && written.eTag);
      break;
    } catch (e) {
      // 412: 読んだ後に他の端末が書いた / 409: 同時に最初の master.json を作った → 読み直してやり直す
      if (e instanceof GraphError && (e.status === 412 || e.status === 409) && i < MAX_TRIES - 1) continue;
      throw e;
    }
  }
  return received;
}

/** 工事フォルダがまだない工事について「電子黒板/<工事名>」を作り（既にあれば使い）、item id を工事に記録する */
export async function ensureProjectFolder(project) {
  if (project.folderId) return project.folderId;
  const name = graph.spSafeName(project.name);
  const item = await graph.ensureFolder(graph.rootFolderId(), name);
  await store.setProjectFolder(project.id, item.id, item.name || name);
  return item.id;
}

async function ensureAllProjectFolders() {
  for (const p of await store.listProjects()) {
    if (!p.folderId) await ensureProjectFolder(p);
  }
}

// ---------- 実行の管理 ----------
let running = null;
let again = false;
let localSeq = 0;

function markDirty() {
  localSeq++;
  localStorage.setItem(DIRTY_KEY, '1');
  setState({ masterDirty: true });
}

/**
 * 例外を画面の状態に反映する。サインイン切れ・オフラインは「後で送る」だけなのでエラー表示にしない。
 * @param key  エラーを書く欄（masterError / photoError）
 */
export function reportError(e, key) {
  if (e instanceof AuthRequiredError) {
    setState({ needLogin: true, [key]: '' });
  } else if (e instanceof OfflineError) {
    setState({ online: navigator.onLine, [key]: '' });
  } else {
    console.error(e);
    setState({ [key]: describeError(e) });
  }
}

/** 共有データを同期する（同時に 1 つだけ。実行中に呼ばれたら終わった後にもう一度） */
export function syncMaster() {
  if (!getConfig()) return Promise.resolve();
  if (running) {
    again = true;
    return running;
  }
  running = (async () => {
    setState({ masterBusy: true });
    try {
      do {
        again = false;
        const seq = localSeq;
        const received = await syncOnce();
        if (seq === localSeq) {
          localStorage.removeItem(DIRTY_KEY);
          setState({ masterDirty: false });
        }
        setState({ lastSync: Date.now(), masterError: '', needLogin: false, online: true });
        if (received) for (const fn of remoteListeners) fn();
        await ensureAllProjectFolders();
      } while (again);
    } catch (e) {
      reportError(e, 'masterError');
    } finally {
      setState({ masterBusy: false });
      running = null;
    }
  })();
  return running;
}

let timer = null;
/** 少し待ってから同期する（続けて変更したときにまとめるため） */
export function scheduleSync(ms = 1500) {
  clearTimeout(timer);
  timer = setTimeout(() => syncMaster(), ms);
}

/** 起動時に呼ぶ。端末内の変更を見張り、変更があれば同期する */
export function initMasterSync() {
  setState({ masterDirty: localStorage.getItem(DIRTY_KEY) === '1' });
  store.onLocalChange(() => {
    markDirty();
    if (getConfig()) scheduleSync();
  });
}

/** 接続設定を変えたときに、覚えているフォルダの id を捨てる */
export function resetSyncCache() {
  sharedDirId = null;
  sharedDirFor = '';
  localStorage.removeItem(ETAG_KEY);
}
