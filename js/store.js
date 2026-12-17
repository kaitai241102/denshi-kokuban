// 共有データ層: 工事・マスタ（項目と値）・黒板タイプの読み書きはすべてこのモジュールを通す。
// 各レコードは一意の id（UUID）と updatedAt（ミリ秒）を持つ。
// 削除は SharePoint と同期するため、レコードを消さずに deleted: true と updatedAt を付けて残す（tombstone）。
// 画面に出す一覧は deleted のものを除く。同期（sync.js）は exportShared / importShared を使う。
// 写真は端末内の db.js を直接使い、送信は uploader.js が行う。
import * as db from './db.js';
import { uid } from './ui.js';
import { BUILTIN_FIELDS, BUILTIN_TYPES, normalizeType, textRowFieldId } from './board.js';

export const SHARED_STORES = ['projects', 'fields', 'values', 'types'];

const now = () => Date.now();
const alive = (r) => r && !r.deleted;

// 端末内で共有データが変わったとき（同期の合図）
const localListeners = new Set();
export function onLocalChange(fn) {
  localListeners.add(fn);
  return () => localListeners.delete(fn);
}
function changed() {
  for (const fn of localListeners) {
    try { fn(); } catch (e) { console.error(e); }
  }
}

async function tombstone(store, rec, t = now()) {
  if (!rec || rec.deleted) return;
  await db.put(store, { ...rec, deleted: true, updatedAt: t });
}

// ---------- 工事 ----------
export async function listProjects() {
  const list = (await db.getAll('projects')).filter(alive);
  return list.sort((a, b) => b.createdAt - a.createdAt);
}

/** 工事を id で取る。削除済み（他の端末で削除）でも返す（端末内の写真を表示するため） */
export function getProject(id) {
  return db.get('projects', id);
}

export async function addProject({ name, contractor }) {
  const t = now();
  const p = await db.put('projects', { id: uid(), name, contractor, createdAt: t, updatedAt: t });
  changed();
  return p;
}

/** SharePoint に作った工事フォルダの item id を工事に記録する（全員で同じフォルダを使うため） */
export async function setProjectFolder(id, folderId, folderName) {
  const p = await db.get('projects', id);
  if (!p || p.folderId === folderId) return p;
  const next = { ...p, folderId, folderName, updatedAt: Math.max(now(), (p.updatedAt || 0) + 1) };
  await db.put('projects', next);
  changed();
  return next;
}

/** 工事を削除する。端末内の写真は消し、工事は tombstone で残す（SharePoint 上のフォルダと写真は消さない） */
export async function deleteProject(id) {
  await db.deleteProject(id);
  changed();
}

/** 他の端末で削除された工事のうち、この端末に写真が残っているもの */
export async function listOrphanProjects(counts) {
  return (await db.getAll('projects')).filter((p) => p.deleted && counts[p.id]);
}

// ---------- マスタ（項目と値） ----------
/** 初回起動時などに、標準の項目（工種・測点・施工内容・工事場所）がなければ作る */
export async function ensureBuiltinFields() {
  const existing = new Set((await db.getAll('fields')).map((f) => f.id));
  for (const [i, f] of BUILTIN_FIELDS.entries()) {
    if (!existing.has(f.id)) {
      // 標準の項目は全端末で同じ id。updatedAt を 0 にして、同期で他の端末の内容を上書きしないようにする
      await db.put('fields', { id: f.id, label: f.label, builtin: true, order: i, createdAt: i, updatedAt: 0 });
    }
  }
}

/** 項目の一覧。各項目に values（値レコードの配列、登録順）を付けて返す */
export async function listFields() {
  const [fields, values] = await Promise.all([db.getAll('fields'), db.getAll('values')]);
  const live = fields.filter(alive);
  live.sort((a, b) => (a.order ?? 0) - (b.order ?? 0) || a.createdAt - b.createdAt);
  const vals = values.filter(alive).sort((a, b) => a.createdAt - b.createdAt);
  return live.map((f) => {
    // 別々の端末で同じ値を追加したときは、同期後に 2 つになるので 1 つにまとめて見せる
    const seen = new Set();
    const list = vals.filter((v) => v.fieldId === f.id && !seen.has(v.value) && seen.add(v.value));
    return { ...f, values: list };
  });
}

export async function addField(label) {
  const t = now();
  const f = await db.put('fields', { id: uid(), label, builtin: false, order: 100, createdAt: t, updatedAt: t });
  changed();
  return f;
}

/** 同じ名前の項目があればそれを、なければ新しく作って返す（黒板タイプの追加で「新しい項目」の欄を作るとき） */
export async function fieldByLabel(label) {
  const live = (await db.getAll('fields')).filter(alive);
  return live.find((f) => f.label === label && f.builtin) || live.find((f) => f.label === label) || addField(label);
}

/**
 * 旧版で作った黒板タイプの自由項目（text の欄）を結び付けるマスタ項目がなければ作る。
 * id・作成日時は名前とタイプから決めて updatedAt を 0 にするので、複数の端末が同時に作っても同じ記録になり、
 * 同期で他の端末の内容（名前の変更や削除）を上書きしない。削除済み（tombstone）の項目は作り直さない
 */
export async function ensureRowFields() {
  const [fields, types] = await Promise.all([db.getAll('fields'), db.getAll('types')]);
  const have = new Set(fields.map((f) => f.id));
  let added = 0;
  for (const t of types.filter(alive)) {
    const rows = t.rows || [];
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      if (r.kind !== 'text') continue;
      const id = textRowFieldId(r.label);
      if (have.has(id)) continue;
      have.add(id);
      added++;
      await db.put('fields', { id, label: r.label, builtin: false, order: 100, createdAt: (t.createdAt || 0) + i, updatedAt: 0 });
    }
  }
  if (added) changed();
  return added;
}

export async function deleteField(id) {
  const t = now();
  const f = await db.get('fields', id);
  const values = await db.getByIndex('values', 'fieldId', id);
  await tombstone('fields', f, t);
  for (const v of values) await tombstone('values', v, t);
  changed();
}

/** 値を追加する。同じ項目に同じ値があれば追加せずそれを返す */
export async function addValue(fieldId, value) {
  const v = String(value).trim();
  if (!v) return null;
  const existing = (await db.getByIndex('values', 'fieldId', fieldId)).filter(alive);
  const dup = existing.find((r) => r.value === v);
  if (dup) return dup;
  const t = now();
  const rec = await db.put('values', { id: uid(), fieldId, value: v, createdAt: t, updatedAt: t });
  changed();
  return rec;
}

/** 値を削除する。同じ項目の同じ値（別の端末で追加された重複）もまとめて削除する */
export async function deleteValue(id) {
  const rec = await db.get('values', id);
  if (!rec) return;
  const t = now();
  const same = (await db.getByIndex('values', 'fieldId', rec.fieldId)).filter((r) => r.value === rec.value);
  for (const r of same) await tombstone('values', r, t);
  changed();
}

// ---------- 黒板タイプ ----------
/** 標準タイプ（コード内の定義）＋追加したタイプ。旧版の自由項目の欄はマスタ項目の欄に読み替えて返す */
export async function listTypes() {
  const custom = (await db.getAll('types')).filter(alive).sort((a, b) => a.createdAt - b.createdAt);
  return [...BUILTIN_TYPES, ...custom.map(normalizeType)];
}

export async function addType(type) {
  const t = now();
  const rec = await db.put('types', { ...type, id: uid(), builtin: false, createdAt: t, updatedAt: t });
  changed();
  return rec;
}

export async function deleteType(id) {
  await tombstone('types', await db.get('types', id));
  changed();
}

// ---------- 同期用 ----------
/** 共有データのすべてのレコード（tombstone を含む） */
export async function exportShared() {
  const out = {};
  for (const s of SHARED_STORES) out[s] = await db.getAll(s);
  return out;
}

/**
 * 同期で受け取ったレコードを書き込む。端末内のレコードの方が新しければ書かない（同期中の編集を守る）。
 * @param items  [store, record] の配列
 * @returns 書き込んだ件数
 */
export async function importShared(items) {
  const n = await db.putIfNewer(items);
  // 古い版の端末が自由項目のある黒板タイプを作ったときは、その欄のマスタ項目を用意する
  if (n && items.some(([s]) => s === 'types')) await ensureRowFields();
  return n;
}
