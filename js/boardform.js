// 黒板の記入フォーム（黒板タイプ・各欄の値・撮影日の有無・文字サイズ）。撮影前の準備と、保存した写真の編集で共通に使う。
import { h, toast } from './ui.js';
import { findType, valueKey, rowValue, MEMO_KEY } from './board.js';
import * as store from './store.js';

const MANUAL = '__manual__';
export const FONT_MIN = 0.6;
export const FONT_MAX = 1.6;

/**
 * @param cfg  { typeId, values, fontScale, showDate } … 入力に合わせて書き換える（showDate が false なら撮影日を入れない）
 * @param ctx  { types, fields, project, onChange }
 */
export function boardForm(cfg, ctx) {
  const root = h('div', { class: 'board-form' });
  const changed = () => ctx.onChange && ctx.onChange();

  function render() {
    const type = findType(ctx.types, cfg.typeId);
    cfg.typeId = type.id;
    root.replaceChildren();

    const typeSel = h('select', {
      id: 'bf-type',
      onchange: () => {
        cfg.typeId = typeSel.value;
        render();
        changed();
      },
    }, ctx.types.map((t) => h('option', { value: t.id, selected: t.id === type.id }, t.name)));
    root.append(h('label', { class: 'field' }, h('span', { class: 'field-label' }, '黒板のタイプ'), typeSel));

    for (const row of type.rows) {
      if (row.kind === 'project') {
        root.append(h('div', { class: 'field' },
          h('span', { class: 'field-label' }, row.label),
          h('div', { class: 'fixed-value' }, ctx.project ? ctx.project.name : '（工事を選んでください）')));
      } else if (row.kind === 'field') {
        root.append(fieldInput(row));
      } else {
        const key = valueKey(row);
        root.append(h('label', { class: 'field' },
          h('span', { class: 'field-label' }, row.label),
          h('input', {
            type: 'text', value: cfg.values[key] || '', 'data-key': key, placeholder: '入力（空欄でも可）',
            oninput: (e) => { cfg.values[key] = e.target.value; changed(); },
          })));
      }
    }
    if (type.memo) {
      root.append(h('label', { class: 'field' },
        h('span', { class: 'field-label' }, type.memo === 'center' ? 'メモ欄' : '自由記述欄'),
        h('textarea', {
          rows: 3, 'data-key': MEMO_KEY, placeholder: '改行も使えます',
          oninput: (e) => { cfg.values[MEMO_KEY] = e.target.value; changed(); },
        }, cfg.values[MEMO_KEY] || '')));
    }

    root.append(h('label', { class: 'field check-row' },
      h('input', {
        type: 'checkbox', id: 'bf-date', checked: cfg.showDate !== false,
        onchange: (e) => { cfg.showDate = e.target.checked; changed(); },
      }),
      h('span', null, '撮影日を入れる'),
      h('span', { class: 'hint' }, '（黒板の右下）')));

    const pct = h('span', { class: 'font-pct' });
    const range = h('input', {
      type: 'range', id: 'bf-font', min: FONT_MIN * 100, max: FONT_MAX * 100, step: 5,
      value: Math.round((cfg.fontScale || 1) * 100),
      oninput: () => setFont(range.value / 100),
    });
    const setFont = (v) => {
      cfg.fontScale = Math.min(FONT_MAX, Math.max(FONT_MIN, Math.round(v * 20) / 20));
      range.value = Math.round(cfg.fontScale * 100);
      pct.textContent = Math.round(cfg.fontScale * 100) + '%';
      changed();
    };
    pct.textContent = Math.round((cfg.fontScale || 1) * 100) + '%';
    root.append(h('div', { class: 'field' },
      h('span', { class: 'field-label' }, '文字サイズ'),
      h('div', { class: 'font-row' },
        h('button', { class: 'btn btn-icon', type: 'button', 'aria-label': '文字を小さく', onclick: () => setFont(cfg.fontScale - 0.1) }, 'A−'),
        range,
        h('button', { class: 'btn btn-icon', type: 'button', 'aria-label': '文字を大きく', onclick: () => setFont(cfg.fontScale + 0.1) }, 'A＋'),
        pct)));
  }

  // マスタ項目の欄: ドロップダウンで選ぶか、手入力して必要ならマスタに追加する。
  // 旧版のキー（legacyKey）にしか値がない写真は、その値を手入力の値として見せる（変えたら新しいキーに書く）
  function fieldInput(row) {
    const key = valueKey(row);
    const field = ctx.fields.find((f) => f.id === row.fieldId);
    const options = field ? field.values.map((v) => v.value) : [];
    const cur = rowValue(cfg.values, row) || '';
    const isManual = cur !== '' && !options.includes(cur);

    const text = h('input', {
      type: 'text', value: isManual ? cur : '', placeholder: '手入力', 'data-key': key,
      oninput: () => { cfg.values[key] = text.value; changed(); },
    });
    const addBtn = h('button', {
      class: 'btn btn-small', type: 'button',
      onclick: async () => {
        const v = text.value.trim();
        if (!v) { toast('値を入力してください'); return; }
        if (!field) { toast('この項目はマスタにありません'); return; }
        await store.addValue(field.id, v);
        ctx.fields = await store.listFields();
        cfg.values[key] = v;
        toast(`「${v}」を${row.label}のマスタに追加しました`);
        render();
        changed();
      },
    }, 'マスタに追加');
    const manualBox = h('div', { class: 'manual-row' + (isManual ? '' : ' hidden') }, text, field ? addBtn : null);

    const sel = h('select', {
      'data-key': key,
      onchange: () => {
        if (sel.value === MANUAL) {
          manualBox.classList.remove('hidden');
          cfg.values[key] = text.value;
          text.focus();
        } else {
          manualBox.classList.add('hidden');
          cfg.values[key] = sel.value;
        }
        changed();
      },
    },
    h('option', { value: '', selected: !cur }, '（空欄）'),
    options.map((v) => h('option', { value: v, selected: !isManual && v === cur }, v)),
    h('option', { value: MANUAL, selected: isManual }, '手入力…'));

    return h('div', { class: 'field' }, h('span', { class: 'field-label' }, row.label), sel, manualBox);
  }

  render();
  return root;
}
