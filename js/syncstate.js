// SharePoint 連携の状態（サインイン・未送信の件数・最後に同期した日時など）を画面へ知らせる小さな仕組み。
const LAST_SYNC_KEY = 'dk-sync-last';

const state = {
  configured: false,
  signedIn: false,
  account: '', // サインインしている人の表示名（メールアドレス）
  needLogin: false, // サインインしていない・トークン切れ
  online: navigator.onLine,
  masterBusy: false, // 共有データを同期中
  photoBusy: false, // 写真を送信中
  pending: 0, // 未送信の写真の件数
  conflicts: 0, // 他の端末が先に保存していたため送らずに止めた写真の件数（未送信の件数に含む）
  masterDirty: false, // 共有データ（工事・マスタ・黒板タイプ）に未送信の変更がある
  lastSync: Number(localStorage.getItem(LAST_SYNC_KEY)) || 0,
  lastError: '', // サインインまわりのエラー
  masterError: '', // 共有データの同期のエラー
  photoError: '', // 写真の送信のエラー
  warning: '', // master.json が壊れていたときなどの注意
};

const listeners = new Set();

export function getState() {
  return { ...state };
}

export function setState(patch) {
  let changed = false;
  for (const [k, v] of Object.entries(patch)) {
    if (state[k] !== v) {
      state[k] = v;
      changed = true;
    }
  }
  if ('lastSync' in patch) localStorage.setItem(LAST_SYNC_KEY, String(state.lastSync || 0));
  if (changed) for (const fn of listeners) fn(getState());
}

export function subscribe(fn) {
  listeners.add(fn);
  fn(getState());
  return () => listeners.delete(fn);
}

export function resetLastSync() {
  localStorage.removeItem(LAST_SYNC_KEY);
  setState({ lastSync: 0, lastError: '', masterError: '', photoError: '', warning: '' });
}
