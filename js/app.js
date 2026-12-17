// アプリの入口: 画面の切り替え（#/... のハッシュで管理）と起動時の準備
import { h, toast, confirmDialog } from './ui.js';
import * as store from './store.js';
import * as config from './config.js';
import * as auth from './auth.js';
import { subscribe, setState } from './syncstate.js';
import { viewSettings, applyConfig, setConfigChangedHandler } from './views-settings.js';
import { initMasterSync, syncMaster, onRemoteChange, resetSyncCache } from './sync.js';
import { processQueue, refreshPending, resetUploaderCache } from './uploader.js';
import { refreshProject, refreshPhoto, onPhotosChanged, dropPhotosOfDeletedProjects, resetPhotoSyncCache } from './photosync.js';
import { viewProjects, viewProject, viewMaster, viewTypes, viewTypeNew } from './views-setup.js';
import { viewShoot, viewCamera, viewNewFromFile } from './views-shoot.js';
import { viewPhoto, viewEdit } from './views-photo.js';

const routes = [
  { re: /^#\/shoot$/, view: viewShoot, tab: 'shoot', title: '撮影' },
  { re: /^#\/camera$/, view: viewCamera, tab: 'shoot', title: 'カメラ', full: true },
  { re: /^#\/new(?:\/(\d+))?$/, view: viewNewFromFile, tab: 'shoot', title: '黒板の配置', full: true },
  { re: /^#\/projects$/, view: viewProjects, tab: 'projects', title: '工事・写真' },
  { re: /^#\/project\/([^/]+)$/, view: viewProject, tab: 'projects', title: '工事フォルダ' },
  { re: /^#\/photo\/([^/]+)$/, view: viewPhoto, tab: 'projects', title: '写真' },
  { re: /^#\/edit\/([^/]+)$/, view: viewEdit, tab: 'projects', title: '写真の編集', full: true },
  { re: /^#\/master$/, view: viewMaster, tab: 'master', title: 'マスタ' },
  { re: /^#\/types$/, view: viewTypes, tab: 'types', title: '黒板タイプ' },
  { re: /^#\/types\/new$/, view: viewTypeNew, tab: 'types', title: '黒板タイプの追加' },
  { re: /^#\/settings$/, view: viewSettings, tab: '', title: '設定（SharePoint 連携）' },
];

// 他の端末の変更を取りに行く間隔（画面を開いている間）
const POLL_MS = 45_000;
// ほかのアプリから戻ったとき・画面を開いたときに取りに行くが、直前に取ったばかりなら省く
const KICK_GAP_RETURN = 5_000;
const KICK_GAP_OPEN = 10_000;
// 開いたときに取りに行く画面（撮影の準備・工事・マスタ・黒板タイプ）
const SYNC_ON_OPEN = /^#\/(shoot|projects|project\/[^/]+|master|types)$/;

let cleanup = null;
let renderSeq = 0;

async function render() {
  const seq = ++renderSeq;
  if (cleanup) {
    try { cleanup(); } catch (e) { console.error(e); }
    cleanup = null;
  }
  if (config.isSetupHash(location.hash)) {
    // リンクの中身（接続設定）は履歴に残さない
    const text = location.hash;
    history.replaceState(null, '', location.pathname + location.search + '#/settings');
    setTimeout(() => handleSetupLink(text).catch((e) => toast(e.message, 6000)));
  }
  let hash = location.hash;
  let route = routes.find((r) => r.re.test(hash));
  if (!route) {
    hash = '#/shoot';
    history.replaceState(null, '', hash);
    route = routes[0];
  }
  const params = hash.match(route.re).slice(1).map(decodeURIComponent);
  document.body.classList.toggle('fullscreen', !!route.full);
  document.getElementById('page-title').textContent = route.title;
  document.title = `${route.title} - 電子黒板`;
  for (const a of document.querySelectorAll('.tabbar a')) a.classList.toggle('active', a.dataset.tab === route.tab);

  // 描画先は遷移ごとに新しい要素にする。view は async なので、描き終える前に次の遷移が来ると、
  // 古い view が後から描画先に書き込む。差し替えておけば、その書き込みは画面から外した古い要素に入るだけで残らない
  // （view は main.isConnected で、自分がまだ表示中の画面かを判断できる）
  const old = document.getElementById('view');
  const main = old.cloneNode(false);
  old.replaceWith(main);
  window.scrollTo(0, 0);
  try {
    const c = await route.view(main, ...params);
    if (seq !== renderSeq) {
      if (typeof c === 'function') c();
      return;
    }
    cleanup = typeof c === 'function' ? c : null;
  } catch (e) {
    console.error(e);
    main.append(h('div', { class: 'card error' }, '画面を表示できませんでした: ' + (e && e.message ? e.message : e)));
  }
}

/** 接続設定のリンク（#setup=…）を開いたとき: 設定を保存して設定画面へ */
async function handleSetupLink(text) {
  let next;
  try {
    next = config.parseSetupText(text);
  } catch (e) {
    toast(e.message, 6000);
    return;
  }
  const cur = config.getConfig();
  if (config.sameConfig(cur, next)) {
    toast('この接続設定はすでに保存されています');
    return;
  }
  if (cur && !await confirmDialog('この端末にはすでに別の接続設定があります。リンクの設定に置き換えますか？', { okLabel: '置き換える' })) return;
  await applyConfig(next);
  toast('接続設定を保存しました。サインインしてください。', 4000);
  render();
}

/** アプリバーの右端: 連携の状態（未送信の件数・サインインが必要か）と設定画面への入口 */
function mountSyncChip() {
  const chip = document.getElementById('sync-chip');
  subscribe((s) => {
    chip.classList.toggle('hidden', !s.configured);
    const err = s.lastError || s.masterError || s.photoError;
    chip.classList.toggle('warn', s.configured && (s.needLogin || !!err || s.conflicts > 0));
    let text = '同期済み';
    if (s.needLogin) text = 'サインインしてください';
    else if (s.conflicts) text = `要確認 ${s.conflicts}`;
    else if (s.masterBusy || s.photoBusy) text = '送信中…';
    else if (err) text = s.pending ? `送信エラー（未送信 ${s.pending}）` : '送信エラー';
    else if (s.pending) text = `未送信 ${s.pending}`;
    else if (!s.online) text = 'オフライン';
    else if (s.masterDirty) text = '未同期';
    chip.textContent = '☁ ' + text;
  });
}

async function startSharePoint() {
  resetSyncCache();
  resetUploaderCache();
  resetPhotoSyncCache();
  setState({ configured: config.isConfigured() });
  if (!config.isConfigured()) return;
  await refreshPending();
  await auth.initAuth();
  // 同期は待たない（画面はすぐ出す）
  syncAll();
}

/**
 * 共有データの同期と、写真の送信待ちの再送（工事フォルダの item id を先にそろえるため、共有データが先）。
 * そのあと、開いている工事・写真について、他の端末の写真の変化を取り込む
 */
async function syncAll() {
  if (!config.isConfigured()) return;
  await syncMaster();
  await processQueue();
  await dropPhotosOfDeletedProjects().catch((e) => console.error(e));
  await refreshShown();
}

/** 開いている工事フォルダ・写真について、他の端末の写真の変化を取り込む（変われば画面を作り直す） */
function refreshShown() {
  const m = location.hash.match(/^#\/(project|photo)\/([^/]+)$/);
  if (!m) return Promise.resolve();
  return m[1] === 'project' ? refreshProject(decodeURIComponent(m[2])) : refreshPhoto(decodeURIComponent(m[2]));
}

/** 入力中（文字が入った入力欄にいる）か、ダイアログが開いている */
function busyOnScreen() {
  const typing = document.activeElement && /^(INPUT|TEXTAREA|SELECT)$/.test(document.activeElement.tagName) && document.activeElement.value;
  return !!typing || !!document.querySelector('#modal-root > *');
}

/** 他の端末の変更を受け取ったら、入力中でなければ今の画面を作り直す */
function rerenderOnRemoteChange() {
  const safe = /^#\/(shoot|projects|project\/[^/]+|master|types)$/.test(location.hash);
  if (safe && !busyOnScreen()) render();
}

/** 他の端末の写真を取り込んだら、その工事・写真を見ていて入力中でなければ画面を作り直す */
function rerenderOnPhotosChanged({ projectId, ids }) {
  const h = location.hash;
  const m = h.match(/^#\/photo\/([^/]+)$/);
  const shown = h === '#/projects' || h === '#/project/' + projectId || (m && ids.includes(decodeURIComponent(m[1])));
  if (shown && !busyOnScreen()) render();
}

async function start() {
  try {
    await store.ensureBuiltinFields();
    await store.ensureRowFields();
  } catch (e) {
    console.error(e);
    toast('データの保存場所を開けませんでした。プライベートブラウズでは使えません。', 6000);
  }
  // 写真が自動で消されにくくなるよう、永続保存を要求する（許可されるかはブラウザー次第）
  if (navigator.storage && navigator.storage.persist) {
    navigator.storage.persisted().then((p) => (p ? true : navigator.storage.persist())).catch(() => {});
  }
  mountSyncChip();
  setConfigChangedHandler(startSharePoint, syncAll);
  initMasterSync();
  onRemoteChange(rerenderOnRemoteChange);
  onPhotosChanged(rerenderOnPhotosChanged);
  window.addEventListener('online', () => {
    setState({ online: true });
    syncAll();
  });
  window.addEventListener('offline', () => setState({ online: false }));
  // 他の端末の変更を取りに行く: 開いている間は POLL_MS ごと、ほかのアプリから戻ったとき、撮影・準備の画面を開いたとき。
  // 変わっていなければ 1 回の確認は Graph への要求 1 回（master.json の一覧）なので、数人が同時に使っても制限に当たらない
  let lastKick = Date.now();
  const kick = (minGap) => {
    if (document.visibilityState !== 'visible' || Date.now() - lastKick < minGap) return;
    lastKick = Date.now();
    syncAll();
  };
  document.addEventListener('visibilitychange', () => kick(KICK_GAP_RETURN));
  setInterval(() => kick(POLL_MS - 5_000), POLL_MS);
  window.addEventListener('hashchange', () => {
    if (SYNC_ON_OPEN.test(location.hash)) kick(KICK_GAP_OPEN);
  });

  // サインインから戻ってきたとき（#code=…）は、画面を出す前に MSAL に処理させる
  const sp = startSharePoint().catch((e) => {
    console.error(e);
    setState({ lastError: 'SharePoint 連携を開始できませんでした: ' + e.message });
  });
  if (auth.isAuthResponseHash(location.hash)) await sp;

  window.addEventListener('hashchange', render);
  render();

  // service worker は相対パスで登録する（GitHub Pages のサブパスでも動くように）
  if ('serviceWorker' in navigator) {
    navigator.serviceWorker.register('./sw.js').catch((e) => console.warn('service worker を登録できませんでした', e));
  }
}

start();
