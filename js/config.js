// SharePoint 連携の接続設定（テナント ID・アプリの ID・ドライブ ID・「電子黒板」フォルダの ID）。
// 公開リポジトリに社内の値を入れないため、値はコードに書かず、この端末の localStorage にだけ保存する。
// 管理者は設定画面で「接続設定のリンク」（index.html#setup=<base64url の JSON>）を作って社内で配る。
const KEY = 'dk-sp-config';
const FIELDS = ['tenantId', 'clientId', 'driveId', 'folderId'];

export const FIELD_LABELS = {
  tenantId: 'テナント ID（ディレクトリ ID）',
  clientId: 'アプリケーション（クライアント）ID',
  driveId: 'ドキュメント ライブラリのドライブ ID',
  folderId: '「電子黒板」フォルダのアイテム ID',
};

const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const DOMAIN = /^[a-z0-9-]+(\.[a-z0-9-]+)+$/i;

/** 入力の誤りを返す（なければ空の配列） */
export function validate(c) {
  const errs = [];
  if (!c) return ['設定がありません'];
  if (!GUID.test(c.tenantId || '') && !DOMAIN.test(c.tenantId || '')) errs.push(`${FIELD_LABELS.tenantId} は GUID（xxxxxxxx-xxxx-…）か、テナントのドメイン名で入力してください`);
  if (!GUID.test(c.clientId || '')) errs.push(`${FIELD_LABELS.clientId} は GUID（xxxxxxxx-xxxx-…）で入力してください`);
  if (!/^b![A-Za-z0-9_-]{10,}$/.test(c.driveId || '')) errs.push(`${FIELD_LABELS.driveId} は「b!」で始まる値です`);
  if (!/^[A-Za-z0-9!_-]{10,}$/.test(c.folderId || '')) errs.push(`${FIELD_LABELS.folderId} を入力してください`);
  return errs;
}

function clean(c) {
  const o = {};
  for (const k of FIELDS) o[k] = String((c && c[k]) || '').trim();
  return o;
}

/** 保存済みの接続設定。未設定・不正なときは null（端末内だけで動く） */
export function getConfig() {
  try {
    const c = clean(JSON.parse(localStorage.getItem(KEY) || 'null'));
    return validate(c).length ? null : c;
  } catch {
    return null;
  }
}

export function isConfigured() {
  return !!getConfig();
}

export function saveConfig(c) {
  const v = clean(c);
  const errs = validate(v);
  if (errs.length) throw new Error(errs.join('\n'));
  localStorage.setItem(KEY, JSON.stringify(v));
  return v;
}

export function clearConfig() {
  localStorage.removeItem(KEY);
}

export function sameConfig(a, b) {
  return !!a && !!b && FIELDS.every((k) => a[k] === b[k]);
}

// ---------- 接続設定のリンク ----------
function toBase64Url(str) {
  const bytes = new TextEncoder().encode(str);
  let bin = '';
  for (const b of bytes) bin += String.fromCharCode(b);
  return btoa(bin).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}

function fromBase64Url(s) {
  const b64 = s.replace(/-/g, '+').replace(/_/g, '/') + '==='.slice((s.length + 3) % 4);
  const bin = atob(b64);
  return new TextDecoder().decode(Uint8Array.from(bin, (ch) => ch.charCodeAt(0)));
}

/** 接続設定のリンクを作る。base はアプリの URL（index.html の場所） */
export function makeSetupLink(c, base) {
  const v = clean(c);
  const errs = validate(v);
  if (errs.length) throw new Error(errs.join('\n'));
  const url = new URL('./index.html', base);
  url.hash = 'setup=' + toBase64Url(JSON.stringify({ v: 1, ...v }));
  return url.href;
}

/**
 * 接続設定のリンク（または #setup= の部分・コードだけ）から設定を取り出す。
 * 形式が違うときは例外を投げる。
 */
export function parseSetupText(text) {
  const t = String(text || '').trim();
  const m = t.match(/setup=([A-Za-z0-9_-]+)/);
  const code = m ? m[1] : t;
  if (!/^[A-Za-z0-9_-]+$/.test(code)) throw new Error('接続設定のリンクの形式ではありません');
  let obj;
  try {
    obj = JSON.parse(fromBase64Url(code));
  } catch {
    throw new Error('接続設定のリンクを読み取れませんでした（途中で切れていないか確認してください）');
  }
  const v = clean(obj);
  const errs = validate(v);
  if (errs.length) throw new Error(errs.join('\n'));
  return v;
}

/** URL のハッシュが接続設定のリンクか */
export function isSetupHash(hash) {
  return /^#setup=/.test(hash || '');
}
