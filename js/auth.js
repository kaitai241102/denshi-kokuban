// Microsoft 365 へのサインイン（Entra ID・認可コード＋PKCE）。MSAL.js（js/vendor に同梱）を使う。
// iPad のホーム画面アプリではポップアップが使えないことがあるため、サインインはリダイレクトで行う。
// トークンが取れないときは画面を移動せず AuthRequiredError を投げ、呼び出し側は送信待ちにためる。
import { getConfig } from './config.js';
import { setState } from './syncstate.js';
import { AuthRequiredError, OfflineError } from './errors.js';

export const SCOPES = ['User.Read', 'Sites.ReadWrite.All'];
const RETURN_KEY = 'dk-auth-return';
const MSAL_SRC = './js/vendor/msal-browser.min.js';

let pca = null;
let initPromise = null;

/** アプリの置き場所（リダイレクト URI）。例: https://<ユーザー>.github.io/denshi-kokuban/ */
export function redirectUri() {
  return new URL('./', location.href).href;
}

/** URL のハッシュがサインインからの戻り（#code=… / #error=…）か */
export function isAuthResponseHash(hash) {
  return /^#(.*&)?(code|error)=/.test(hash || '') && /(^#|&)state=/.test(hash || '');
}

function loadScript(src) {
  if (window.msal) return Promise.resolve();
  return new Promise((resolve, reject) => {
    const s = document.createElement('script');
    s.src = src;
    s.onload = () => resolve();
    s.onerror = () => reject(new Error('サインイン用のファイルを読み込めませんでした'));
    document.head.append(s);
  });
}

function activeAccount() {
  if (!pca) return null;
  const a = pca.getActiveAccount();
  if (a) return a;
  const all = pca.getAllAccounts();
  if (all.length) {
    pca.setActiveAccount(all[0]);
    return all[0];
  }
  return null;
}

function publish() {
  const a = activeAccount();
  setState({ signedIn: !!a, account: a ? (a.username || a.name || '') : '', needLogin: !a });
}

async function doInit() {
  const cfg = getConfig();
  if (!cfg) return null;
  await loadScript(MSAL_SRC);
  const app = new window.msal.PublicClientApplication({
    auth: {
      clientId: cfg.clientId,
      authority: `https://login.microsoftonline.com/${cfg.tenantId}`,
      redirectUri: redirectUri(),
      postLogoutRedirectUri: redirectUri(),
    },
    // ホーム画面アプリを閉じてもサインインが続くよう localStorage に保存する
    cache: { cacheLocation: 'localStorage' },
  });
  await app.initialize();
  pca = app;
  const fromLogin = isAuthResponseHash(location.hash);
  try {
    // 戻り先の画面はこちらで覚えているので、MSAL には元のページへの移動をさせない
    const res = await app.handleRedirectPromise({ navigateToLoginRequestUrl: false });
    if (res && res.account) app.setActiveAccount(res.account);
  } catch (e) {
    console.error(e);
    setState({ lastError: 'サインインできませんでした: ' + (e.errorMessage || e.message || e) });
  } finally {
    if (fromLogin) {
      // #code=… を消して、サインイン前に開いていた画面へ戻す
      const back = sessionStorage.getItem(RETURN_KEY) || '#/settings';
      sessionStorage.removeItem(RETURN_KEY);
      history.replaceState(null, '', location.pathname + location.search + back);
    }
  }
  publish();
  return app;
}

/** MSAL を準備する（接続設定がなければ何もしない）。サインインからの戻りもここで処理する */
export function initAuth() {
  if (!initPromise) {
    initPromise = doInit().catch((e) => {
      initPromise = null;
      throw e;
    });
  }
  return initPromise;
}

/** 接続設定を変えたとき・消したときに呼ぶ */
export function resetAuth({ clearCache = false } = {}) {
  pca = null;
  initPromise = null;
  if (clearCache) {
    for (const s of [localStorage, sessionStorage]) {
      for (const k of Object.keys(s)) if (k.startsWith('msal.')) s.removeItem(k);
    }
  }
  setState({ signedIn: false, account: '', needLogin: false });
}

/** サインイン画面へ移動する（戻ってきたら今の画面に戻る） */
export async function signIn() {
  const app = await initAuth();
  if (!app) throw new Error('接続設定がありません');
  sessionStorage.setItem(RETURN_KEY, location.hash && !isAuthResponseHash(location.hash) ? location.hash : '#/settings');
  await app.loginRedirect({ scopes: SCOPES, prompt: 'select_account' });
}

export async function signOut() {
  const app = await initAuth();
  if (!app) return;
  const a = activeAccount();
  sessionStorage.setItem(RETURN_KEY, '#/settings');
  await app.logoutRedirect({ account: a || undefined });
}

function needsInteraction(e) {
  const m = window.msal;
  if (m && m.InteractionRequiredAuthError && e instanceof m.InteractionRequiredAuthError) return true;
  return /interaction_required|login_required|consent_required|no_account|no_tokens_found|monitor_window_timeout|refresh_token_expired|invalid_grant/.test(String(e && (e.errorCode || e.message)));
}

/** Microsoft Graph のアクセストークン。取れないときは AuthRequiredError / OfflineError */
export async function getToken() {
  const app = await initAuth();
  if (!app) throw new AuthRequiredError('接続設定がありません');
  const account = activeAccount();
  if (!account) {
    publish();
    throw new AuthRequiredError();
  }
  try {
    const r = await app.acquireTokenSilent({ scopes: SCOPES, account });
    setState({ signedIn: true, needLogin: false });
    return r.accessToken;
  } catch (e) {
    if (needsInteraction(e)) {
      setState({ needLogin: true });
      throw new AuthRequiredError('サインインの有効期限が切れました。もう一度サインインしてください');
    }
    if (!navigator.onLine || /network|post_request_failed|get_request_failed/i.test(String(e && (e.errorCode || e.message)))) {
      throw new OfflineError();
    }
    throw e;
  }
}
