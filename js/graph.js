// Microsoft Graph（SharePoint のドキュメント ライブラリ）を読み書きする薄い部品。
// 対象のライブラリ（drive）とフォルダは接続設定（config.js）で決まる。
import { getToken } from './auth.js';
import { getConfig } from './config.js';
import { setState } from './syncstate.js';
import { AuthRequiredError, OfflineError, GraphError } from './errors.js';

const GRAPH = 'https://graph.microsoft.com/v1.0';
// これより大きいファイルはアップロード セッション（createUploadSession）で分けて送る
export const SIMPLE_UPLOAD_MAX = 4 * 1024 * 1024;
// 分割の大きさは 320 KiB の倍数にする（Graph の決まり）
export const CHUNK_SIZE = 320 * 1024 * 10;

function drive() {
  const c = getConfig();
  if (!c) throw new AuthRequiredError('接続設定がありません');
  return `/drives/${encodeURIComponent(c.driveId)}`;
}

export function rootFolderId() {
  const c = getConfig();
  if (!c) throw new AuthRequiredError('接続設定がありません');
  return c.folderId;
}

function encodePath(rel) {
  return rel.split('/').map(encodeURIComponent).join('/');
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

async function send(url, init) {
  if (!navigator.onLine) throw new OfflineError();
  try {
    return await fetch(url, init);
  } catch {
    // fetch の失敗は、ほとんどが電波なし・接続の切断
    throw new OfflineError();
  }
}

async function toError(res) {
  let code = '';
  let message = '';
  try {
    const j = await res.json();
    code = (j.error && j.error.code) || '';
    message = (j.error && j.error.message) || '';
  } catch { /* 本文が JSON でないときは状態コードだけで判断する */ }
  return new GraphError(res.status, code, message ? `SharePoint への要求が失敗しました（${res.status} ${code}: ${message}）` : '');
}

/**
 * Graph を呼ぶ。allow に入れた状態コードは例外にせず Response を返す。
 * 401 はサインインが必要、429 / 503 / 504 は少し待って数回やり直す。
 */
export async function call(method, path, { body, json, headers = {}, allow = [] } = {}) {
  for (let attempt = 0; ; attempt++) {
    const token = await getToken();
    const h = { Authorization: 'Bearer ' + token, ...headers };
    let b = body;
    if (json !== undefined) {
      h['Content-Type'] = 'application/json';
      b = JSON.stringify(json);
    }
    const res = await send(GRAPH + path, { method, headers: h, body: b });
    if (res.ok || allow.includes(res.status)) return res;
    if (res.status === 401) {
      setState({ needLogin: true });
      throw new AuthRequiredError('サインインの有効期限が切れました。もう一度サインインしてください');
    }
    if ([429, 503, 504].includes(res.status) && attempt < 3) {
      const wait = Math.min(30, Number(res.headers.get('Retry-After')) || 2 ** attempt);
      await sleep(wait * 1000);
      continue;
    }
    throw await toError(res);
  }
}

/**
 * フォルダの中から名前でアイテムを探す（大文字・小文字は区別しない。SharePoint と同じ）。なければ null。
 * 「ない」ときに 404 を出さないよう、パス指定の GET ではなく子アイテムの一覧から探す。
 */
export async function findChild(parentId, name) {
  const want = name.toLowerCase();
  let path = `${drive()}/items/${encodeURIComponent(parentId)}/children?$top=200`;
  while (path) {
    const j = await (await call('GET', path)).json();
    const hit = (j.value || []).find((x) => String(x.name).toLowerCase() === want);
    if (hit) return hit;
    const next = j['@odata.nextLink'];
    path = next ? next.replace(/^https:\/\/graph\.microsoft\.com\/v1\.0/, '') : null;
  }
  return null;
}

/** フォルダの中のアイテムをすべて（ページをたどって） */
export async function listChildren(parentId) {
  const out = [];
  let path = `${drive()}/items/${encodeURIComponent(parentId)}/children?$top=200`;
  while (path) {
    const j = await (await call('GET', path)).json();
    out.push(...(j.value || []));
    const next = j['@odata.nextLink'];
    path = next ? next.replace(/^https:\/\/graph\.microsoft\.com\/v1\.0/, '') : null;
  }
  return out;
}

export async function getItem(id) {
  const res = await call('GET', `${drive()}/items/${encodeURIComponent(id)}`, { allow: [404] });
  return res.status === 404 ? null : res.json();
}

/** フォルダを用意する。同じ名前のフォルダが既にあれば、それを使う */
export async function ensureFolder(parentId, name) {
  const found = await findChild(parentId, name);
  if (found && found.folder) return found;
  if (!found) {
    const res = await call('POST', `${drive()}/items/${encodeURIComponent(parentId)}/children`, {
      json: { name, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' },
      allow: [409],
    });
    if (res.status !== 409) return res.json();
    // 409: ほかの端末が同時に作った → それを使う
    const again = await findChild(parentId, name);
    if (again && again.folder) return again;
  }
  throw new GraphError(409, 'nameAlreadyExists', `「${name}」という名前のファイルがあるため、フォルダを作れません`);
}

/** ファイルの中身（テキスト） */
export async function downloadText(item) {
  const url = item['@microsoft.graph.downloadUrl'];
  if (url) {
    // ダウンロード用の URL は認証済みの一時 URL なので、トークンを付けずに取る
    const res = await send(url, {});
    if (!res.ok) throw await toError(res);
    return res.text();
  }
  const res = await call('GET', `${drive()}/items/${encodeURIComponent(item.id)}/content`);
  return res.text();
}

/** ファイルの中身（Blob）。item はアイテムの情報（ダウンロード用の URL があればそれを使う） */
export async function downloadBlob(item) {
  const url = item['@microsoft.graph.downloadUrl'];
  if (url) {
    const res = await send(url, {});
    if (!res.ok) throw await toError(res);
    return res.blob();
  }
  const res = await call('GET', `${drive()}/items/${encodeURIComponent(item.id)}/content`);
  return res.blob();
}

/**
 * 画像ファイルの縮小画像（SharePoint が作るサムネイル）。長辺が size 以内のものを取る。
 * 決まった大きさ（c<幅>x<高さ>）が使えないときは large（長辺 800 程度）を取る。作られていなければ null
 */
export async function thumbnailBlob(itemId, size = 400) {
  const sel = `c${size}x${size}`;
  const base = `${drive()}/items/${encodeURIComponent(itemId)}/thumbnails`;
  let url = '';
  const res = await call('GET', `${base}?select=${sel}`, { allow: [400, 404] });
  if (res.ok) {
    const j = await res.json();
    const t = (j.value || [])[0];
    url = t && t[sel] && t[sel].url;
  }
  if (!url) {
    const r2 = await call('GET', `${base}/0/large`, { allow: [400, 404] });
    if (!r2.ok) return null;
    url = (await r2.json()).url;
  }
  if (!url) return null;
  // サムネイルの URL も認証済みの一時 URL なので、トークンを付けずに取る
  const img = await send(url, {});
  if (!img.ok) throw await toError(img);
  return img.blob();
}

/** アップロード セッションの URL へ分けて送る（この URL にはトークンを付けない） */
async function uploadChunks(uploadUrl, blob) {
  const total = blob.size;
  let start = 0;
  try {
    for (;;) {
      const end = Math.min(start + CHUNK_SIZE, total);
      const res = await send(uploadUrl, {
        method: 'PUT',
        headers: { 'Content-Range': `bytes ${start}-${end - 1}/${total}` },
        body: blob.slice(start, end),
      });
      if (res.status === 200 || res.status === 201) return res.json();
      if (res.status !== 202) throw await toError(res);
      const j = await res.json().catch(() => ({}));
      // 次に送る位置はサーバーの返事に従う（"12345-" の形）
      const next = j.nextExpectedRanges && j.nextExpectedRanges[0] ? Number(j.nextExpectedRanges[0].split('-')[0]) : end;
      start = Number.isFinite(next) ? next : end;
      if (start >= total) throw new GraphError(500, 'uploadIncomplete', 'アップロードが完了しませんでした');
    }
  } catch (e) {
    // 途中で失敗したセッションは捨てる（次の再送では新しいセッションを作る）
    send(uploadUrl, { method: 'DELETE' }).catch(() => {});
    throw e;
  }
}

/**
 * 新しいファイルとして送る。conflict: 同じ名前があるとき rename（別名にする）/ replace（上書き）/ fail（409）
 */
export async function uploadNew(parentId, name, blob, conflict = 'rename') {
  const base = `${drive()}/items/${encodeURIComponent(parentId)}:/${encodePath(name)}:`;
  if (blob.size <= SIMPLE_UPLOAD_MAX) {
    const res = await call('PUT', `${base}/content?@microsoft.graph.conflictBehavior=${conflict}`, {
      body: blob, headers: { 'Content-Type': blob.type || 'application/octet-stream' },
    });
    return res.json();
  }
  const res = await call('POST', `${base}/createUploadSession`, { json: { item: { '@microsoft.graph.conflictBehavior': conflict } } });
  const { uploadUrl } = await res.json();
  return uploadChunks(uploadUrl, blob);
}

/** 既存のファイル（item id）の中身を置き換える。ifMatch を渡すと、その eTag のときだけ書く（違えば 412） */
export async function replaceContent(itemId, blob, { ifMatch } = {}) {
  const base = `${drive()}/items/${encodeURIComponent(itemId)}`;
  const extra = ifMatch ? { 'If-Match': ifMatch } : {};
  if (blob.size <= SIMPLE_UPLOAD_MAX) {
    const res = await call('PUT', `${base}/content`, {
      body: blob, headers: { 'Content-Type': blob.type || 'application/octet-stream', ...extra },
    });
    return res.json();
  }
  const res = await call('POST', `${base}/createUploadSession`, {
    json: { item: { '@microsoft.graph.conflictBehavior': 'replace' } }, headers: extra,
  });
  const { uploadUrl } = await res.json();
  return uploadChunks(uploadUrl, blob);
}

/**
 * SharePoint のファイル名・フォルダ名に使えない文字や名前を置き換える。
 * 使えない文字: " * : < > ? / \ | と制御文字。# と % は使える環境もあるが、他のアプリで扱いにくいため置き換える。
 */
export function spSafeName(s, max = 100) {
  let n = String(s || '')
    .replace(/[\u0000-\u001f"*:<>?/\\|#%]/g, '_')
    .replace(/\s+/g, ' ')
    .trim()
    .replace(/^~\$/, '_')
    .replace(/[. ]+$/, '');
  if (n.length > max) n = n.slice(0, max).replace(/[. ]+$/, '');
  if (/^(con|prn|aux|nul|com\d|lpt\d|desktop\.ini|\.lock|_vti_.*)$/i.test(n) || /^_vti_/i.test(n)) n = '_' + n;
  return n || '無題';
}
