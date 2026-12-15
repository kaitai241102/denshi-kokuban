// 共有データ層: 工事・マスタ（項目と値）・黒板タイプの読み書きはすべてこのモジュールを通す。
// 各レコードは一意の id（UUID）と updatedAt（ミリ秒）を持つ。
// 将来 SharePoint などと同期するときは、このモジュールの中（IndexedDB の手前）に同期処理を足す想定。
// 写真は端末内だけに保存するため、このモジュールの対象外（db.js を直接使う）。
import * as db from './db.js';
import { uid } from './ui.js';
import { BUILTIN_FIELDS, BUILTIN_TYPES } from './board.js';

const now = () => Date.now();

// ---------- 工事 ----------
export async function listProjects() {
  const list = await db.getAll('projects');
  return list.sort((a, b) => b.createdAt - a.createdAt);
}

export function getProject(id) {
  return db.get('projects', id);
}

export async function addProject({ name, contractor }) {
  const t = now();
  return db.put('projects', { id: uid(), name, contractor, createdAt: t, updatedAt: t });
}

/** 工事と、その工事の写真（端末内）をまとめて消す */
export function deleteProject(id) {
  return db.deleteProject(id);
}

// ---------- マスタ（項目と値） ----------
/** 初回起動時などに、標準の項目（工種・測点・施工内容）がなければ作る */
export async function ensureBuiltinFields() {
  const existing = new Set((await db.getAll('fields')).map((f) => f.id));
  for (const [i, f] of BUILTIN_FIELDS.entries()) {
    if (!existing.has(f.id)) {
      const t = now();
      await db.put('fields', { id: f.id, label: f.label, builtin: true, order: i, createdAt: t, updatedAt: t });
    }
  }
}

/** 項目の一覧。各項目に values（値レコードの配列、登録順）を付けて返す */
export async function listFields() {
  const [fields, values] = await Promise.all([db.getAll('fields'), db.getAll('values')]);
  fields.sort((a, b) => (a.order ?? 0) - (b.order ?? 0) || a.createdAt - b.createdAt);
  values.sort((a, b) => a.createdAt - b.createdAt);
  return fields.map((f) => ({ ...f, values: values.filter((v) => v.fieldId === f.id) }));
}

export async function addField(label) {
  const t = now();
  return db.put('fields', { id: uid(), label, builtin: false, order: 100, createdAt: t, updatedAt: t });
}

export async function deleteField(id) {
  const values = await db.getByIndex('values', 'fieldId', id);
  await db.delMany([['fields', id], ...values.map((v) => ['values', v.id])]);
}

/** 値を追加する。同じ項目に同じ値があれば追加せずそれを返す */
export async function addValue(fieldId, value) {
  const v = String(value).trim();
  if (!v) return null;
  const existing = await db.getByIndex('values', 'fieldId', fieldId);
  const dup = existing.find((r) => r.value === v);
  if (dup) return dup;
  const t = now();
  return db.put('values', { id: uid(), fieldId, value: v, createdAt: t, updatedAt: t });
}

export function deleteValue(id) {
  return db.del('values', id);
}

// ---------- 黒板タイプ ----------
/** 標準タイプ（コード内の定義）＋追加したタイプ */
export async function listTypes() {
  const custom = (await db.getAll('types')).sort((a, b) => a.createdAt - b.createdAt);
  return [...BUILTIN_TYPES, ...custom];
}

export async function addType(type) {
  const t = now();
  return db.put('types', { ...type, id: uid(), builtin: false, createdAt: t, updatedAt: t });
}

export function deleteType(id) {
  return db.del('types', id);
}
