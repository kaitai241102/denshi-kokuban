// 事前準備の画面: 工事の登録と工事フォルダ（写真一覧）、マスタ、黒板タイプ
import { h, toast, confirmDialog, fmtDateTime, fmtBytes } from './ui.js';
import * as store from './store.js';
import * as db from './db.js';
import { paintBoardCanvas, MEMO_KEY, valueKey } from './board.js';
import { setShootProject } from './views-shoot.js';
import { projectZipFile, buildComposites, progressDialog, readyDialog, canShareFiles } from './export.js';
import { isConfigured } from './config.js';
import { refreshProject } from './photosync.js';

// ---------- 端末内保存の注意 ----------
export function storageNotice() {
  const status = h('p', { class: 'hint' }, '保存状況を確認中…');
  const box = isConfigured()
    ? h('div', { class: 'card notice' },
      h('strong', null, '写真は SharePoint の工事フォルダにも送ります'),
      h('p', null, '送るまでの写真（未送信）はこの端末の中にだけあります。Safari の「履歴と Web サイトデータを消去」などで消えることがあるので、未送信の写真が残っているときは電波のある所でアプリを開いてください。'),
      status)
    : h('div', { class: 'card notice' },
      h('strong', null, '写真はこの端末の中だけに保存されます'),
      h('p', null, 'Safari の「履歴と Web サイトデータを消去」や、アプリを長い間使わなかったときに、写真が消えることがあります。撮った写真はこまめに「書き出し」で写真アプリやファイルへ保存してください。'),
      status);
  (async () => {
    const parts = [];
    if (navigator.storage && navigator.storage.persisted) {
      const p = await navigator.storage.persisted().catch(() => false);
      parts.push(p ? '消されにくい保存: 許可済み' : '消されにくい保存: 未許可（ホーム画面に追加すると許可されやすくなります）');
    }
    if (navigator.storage && navigator.storage.estimate) {
      const e = await navigator.storage.estimate().catch(() => null);
      if (e) parts.push(`使用量 ${fmtBytes(e.usage)} / 上限の目安 ${fmtBytes(e.quota)}`);
    }
    status.textContent = parts.join('　') || '';
  })();
  return box;
}

// ---------- 工事一覧と登録 ----------
export async function viewProjects(main) {
  const [projects, counts] = await Promise.all([store.listProjects(), db.countPhotos()]);
  const orphans = await store.listOrphanProjects(counts);
  const name = h('input', { type: 'text', id: 'pj-name', placeholder: '例: ○○マンション新築工事', required: true, autocomplete: 'off' });
  const contractor = h('input', { type: 'text', id: 'pj-contractor', placeholder: '例: サンプル建設株式会社', autocomplete: 'off' });
  const form = h('form', {
    class: 'card',
    onsubmit: async (e) => {
      e.preventDefault();
      const n = name.value.trim();
      if (!n) { toast('工事名を入力してください'); name.focus(); return; }
      if (projects.some((p) => p.name === n)) { toast('同じ工事名がすでに登録されています'); return; }
      const p = await store.addProject({ name: n, contractor: contractor.value.trim() });
      toast(`「${p.name}」のフォルダを作りました`);
      location.hash = '#/project/' + p.id;
    },
  },
  h('h2', null, '工事を登録'),
  h('label', { class: 'field' }, h('span', { class: 'field-label' }, '工事名（フォルダ名になります）'), name),
  h('label', { class: 'field' }, h('span', { class: 'field-label' }, '施工業者名'), contractor),
  h('button', { class: 'btn btn-primary', type: 'submit' }, '登録してフォルダを作る'));

  const list = h('div', { class: 'card' }, h('h2', null, `工事フォルダ（${projects.length} 件）`));
  if (!projects.length) list.append(h('p', { class: 'empty' }, 'まだ工事が登録されていません。上の欄から登録してください。'));
  for (const p of projects) {
    list.append(h('a', { class: 'list-item', href: '#/project/' + p.id },
      h('span', { class: 'folder-icon', 'aria-hidden': 'true' }, '📁'),
      h('span', { class: 'list-main' }, h('span', { class: 'list-title' }, p.name), h('span', { class: 'list-sub' }, p.contractor || '施工業者名なし')),
      h('span', { class: 'badge' }, `${counts[p.id] || 0} 枚`)));
  }
  // 他の端末で削除された工事でも、この端末に写真が残っていれば見られるようにする
  for (const p of orphans) {
    list.append(h('a', { class: 'list-item', href: '#/project/' + p.id },
      h('span', { class: 'folder-icon', 'aria-hidden': 'true' }, '📁'),
      h('span', { class: 'list-main' }, h('span', { class: 'list-title' }, p.name, h('span', { class: 'tag' }, '削除済みの工事')), h('span', { class: 'list-sub' }, '他の端末で削除されました（この端末に写真が残っています）')),
      h('span', { class: 'badge' }, `${counts[p.id] || 0} 枚`)));
  }
  main.append(storageNotice(), form, list);
}

// ---------- 工事フォルダ（写真一覧・まとめて書き出し） ----------
export async function viewProject(main, id) {
  const project = await store.getProject(id);
  if (!project) {
    main.append(h('div', { class: 'card' }, h('p', null, '工事が見つかりません。'), h('a', { class: 'btn', href: '#/projects' }, '工事一覧へ')));
    return;
  }
  // 別の画面へ移った後（描画先が外れた後）は、次の画面の見出しを書き換えない
  if (main.isConnected) document.getElementById('page-title').textContent = project.name;
  const photos = await db.photosOf(id);
  const queued = new Set(isConfigured() ? (await db.listOutbox()).map((q) => q.photoId) : []);
  const urls = [];
  const remoteCount = photos.filter((p) => p.remote).length;
  // 他の端末で撮った写真を SharePoint に確かめに行く（増えた・変わったら app.js が画面を作り直す）
  const remoteLine = isConfigured() && !project.deleted ? h('p', { class: 'hint', id: 'remote-status' }) : null;
  const offlineText = '電波がないため、他の端末で撮った新しい写真は確かめられません（端末にある見本は見られます）。';
  const checkRemote = () => {
    if (!navigator.onLine) {
      remoteLine.textContent = offlineText;
      return;
    }
    remoteLine.textContent = 'SharePoint の写真を確かめています…';
    refreshProject(id).then((n) => {
      remoteLine.textContent = n >= 0 ? '' : !navigator.onLine ? offlineText : '他の端末で撮った写真を確かめられませんでした（右上の ☁ で状態を確認できます）。';
    });
  };
  if (remoteLine) {
    checkRemote();
    // 電波が戻ったら確かめ直す
    window.addEventListener('online', checkRemote);
  }

  const head = h('div', { class: 'card' },
    project.deleted ? h('p', { class: 'notice-text' }, 'この工事は他の端末で削除されました。この端末に残っている写真は見る・書き出すことができます。') : null,
    h('div', { class: 'row-between' },
      h('div', null, h('h2', { class: 'tight' }, '📁 ' + project.name),
        h('p', { class: 'hint' }, `施工業者: ${project.contractor || '（なし）'}　写真 ${photos.length} 枚`, remoteCount ? `（うち他の端末で撮った写真 ${remoteCount} 枚）` : ''),
        remoteLine),
      h('a', { class: 'btn', href: '#/projects' }, '← 工事一覧')),
    h('div', { class: 'btn-row' },
      project.deleted ? null : h('button', { class: 'btn btn-primary', onclick: () => { setShootProject(id); location.hash = '#/shoot'; } }, 'この工事で撮影'),
      h('button', { class: 'btn', id: 'btn-zip', disabled: !photos.length, onclick: exportZip }, 'まとめて書き出し（zip）'),
      h('button', { class: 'btn', id: 'btn-share-all', disabled: !photos.length, onclick: shareAll }, '写真をまとめて共有'),
      h('button', { class: 'btn btn-danger', onclick: removeProject }, '工事を削除')));

  const skippedNote = (n) => (n ? ` 他の端末で撮った写真のうち ${n} 枚は、SharePoint から本体を取れなかったため含めていません（電波のある所でやり直してください）。` : '');

  async function exportZip() {
    const types = await store.listTypes();
    const pd = progressDialog('zip を作っています');
    try {
      const file = await projectZipFile(project, photos, types, pd.update);
      pd.close();
      readyDialog([file], { note: [canShareFiles([file]) ? '「共有／保存」→「"ファイル"に保存」で zip を保存できます。' : '', skippedNote(file.skipped)].join(' ').trim() || undefined });
    } catch (e) {
      pd.close();
      console.error(e);
      toast('書き出しに失敗しました: ' + e.message, 5000);
    }
  }

  async function shareAll() {
    const types = await store.listTypes();
    const pd = progressDialog('合成写真を作っています');
    try {
      const items = await buildComposites(project, photos, types, pd.update);
      pd.close();
      if (!items.length) {
        toast(skippedNote(items.skipped) || '書き出せる写真がありません', 5000);
        return;
      }
      const files = items.map((i) => new File([i.blob], i.name, { type: 'image/jpeg', lastModified: i.date }));
      readyDialog(files, { note: (canShareFiles(files) ? '共有シートの「画像を保存」で写真アプリにまとめて保存できます。' : '1 枚ずつダウンロードします。') + skippedNote(items.skipped) });
    } catch (e) {
      pd.close();
      console.error(e);
      toast('書き出しに失敗しました: ' + e.message, 5000);
    }
  }

  async function removeProject() {
    const ok = await confirmDialog(isConfigured()
      ? `工事「${project.name}」を削除し、この端末の写真 ${photos.length} 枚を消します。ほかの端末の工事一覧からも消えます。SharePoint 上の工事フォルダと写真は消えません。`
      : `工事「${project.name}」と、その中の写真 ${photos.length} 枚をこの端末から削除します。元に戻せません。`, { okLabel: '削除する', danger: true });
    if (!ok) return;
    await store.deleteProject(id);
    toast('工事を削除しました');
    location.hash = '#/projects';
  }

  const grid = h('div', { class: 'photo-grid' });
  if (!photos.length) grid.append(h('p', { class: 'empty' }, 'この工事の写真はまだありません。「この工事で撮影」から撮影してください。'));
  for (const p of photos) {
    let pic;
    if (p.thumb) {
      const url = URL.createObjectURL(p.thumb);
      urls.push(url);
      pic = h('img', { src: url, alt: '写真 ' + fmtDateTime(p.createdAt), loading: 'lazy' });
    } else {
      // 他の端末の写真で、見本をまだ作れていない（SharePoint のサムネイルがまだない など）
      pic = h('span', { class: 'photo-nothumb' }, '見本なし');
    }
    grid.append(h('a', { class: 'photo-cell' + (p.remote ? ' remote' : ''), href: '#/photo/' + p.id, 'data-photo': p.id },
      pic,
      h('span', { class: 'photo-date' }, fmtDateTime(p.createdAt), p.updatedAt > p.createdAt + 1000 ? ' (編集済)' : '', queued.has(p.id) ? ' ☁未送信' : '',
        p.remote ? h('span', { class: 'photo-remote' }, ' 他の端末') : '')));
  }
  main.append(head, h('div', { class: 'card' }, grid));
  return () => {
    urls.forEach((u) => URL.revokeObjectURL(u));
    window.removeEventListener('online', checkRemote);
  };
}

// ---------- マスタ ----------
export async function viewMaster(main) {
  const fields = await store.listFields();
  main.append(h('div', { class: 'card' },
    h('h2', null, 'マスタ'),
    h('p', { class: 'hint' }, '各項目の値を登録しておくと、撮影のときにドロップダウンで選べます。工種・測点・施工内容・工事場所のほかに項目を追加できます。')));

  for (const f of fields) {
    const input = h('input', { type: 'text', placeholder: `${f.label}の値を入力`, 'data-field': f.id });
    const add = async () => {
      const v = input.value.trim();
      if (!v) { toast('値を入力してください'); return; }
      await store.addValue(f.id, v);
      toast(`「${v}」を追加しました`);
      rerender();
    };
    input.addEventListener('keydown', (e) => { if (e.key === 'Enter' && !e.isComposing) { e.preventDefault(); add(); } });
    const chips = h('div', { class: 'chips' },
      f.values.length ? f.values.map((v) => h('span', { class: 'chip' }, v.value,
        h('button', {
          class: 'chip-del', 'aria-label': `${v.value} を削除`,
          onclick: async () => { await store.deleteValue(v.id); toast(`「${v.value}」を削除しました`); rerender(); },
        }, '×'))) : h('span', { class: 'hint' }, 'まだ値がありません'));
    main.append(h('div', { class: 'card', 'data-field-card': f.id },
      h('div', { class: 'row-between' },
        h('h3', { class: 'tight' }, f.label, f.builtin ? h('span', { class: 'tag' }, '標準') : null),
        f.builtin ? null : h('button', {
          class: 'btn btn-small btn-danger',
          onclick: async () => {
            if (!await confirmDialog(`項目「${f.label}」と登録した値を削除します。`, { okLabel: '削除する', danger: true })) return;
            await store.deleteField(f.id);
            toast('項目を削除しました');
            rerender();
          },
        }, '項目を削除')),
      chips,
      h('div', { class: 'input-row' }, input, h('button', { class: 'btn', onclick: add }, '追加'))));
  }

  const newLabel = h('input', { type: 'text', id: 'new-field', placeholder: '例: 使用材料、天候' });
  main.append(h('div', { class: 'card' },
    h('h3', null, '項目を追加'),
    h('div', { class: 'input-row' }, newLabel, h('button', {
      class: 'btn btn-primary',
      onclick: async () => {
        const l = newLabel.value.trim();
        if (!l) { toast('項目名を入力してください'); return; }
        if (fields.some((f) => f.label === l)) { toast('同じ名前の項目があります'); return; }
        await store.addField(l);
        toast(`項目「${l}」を追加しました。黒板タイプの追加で欄として使えます。`);
        rerender();
      },
    }, '項目を追加'))));

  function rerender() {
    const y = window.scrollY;
    main.replaceChildren();
    viewMaster(main).then(() => window.scrollTo(0, y));
  }
}

// ---------- 黒板タイプ ----------
const SAMPLE = {
  projectName: '○○マンション新築工事',
  contractor: 'サンプル建設株式会社',
  date: '2026年12月16日',
  fontScale: 1,
};

function sampleValues(type) {
  const values = {};
  for (const r of type.rows) {
    const k = valueKey(r);
    if (k) values[k] = '（' + r.label + '）';
  }
  if (type.memo) values[MEMO_KEY] = 'メモ・自由記述';
  return values;
}

function typePreview(type, width) {
  const c = h('canvas', { class: 'type-preview' });
  paintBoardCanvas(c, width, type, { ...SAMPLE, values: sampleValues(type) });
  return c;
}

export async function viewTypes(main) {
  const types = await store.listTypes();
  main.append(h('div', { class: 'card' },
    h('div', { class: 'row-between' },
      h('h2', { class: 'tight' }, '黒板タイプ'),
      h('a', { class: 'btn btn-primary', href: '#/types/new' }, '＋ タイプを追加')),
    h('p', { class: 'hint' }, '撮影のときに使う黒板の形です。標準の 2 種類のほかに、欄の構成を選んで新しいタイプを作れます。')));
  const grid = h('div', { class: 'type-grid' });
  for (const t of types) {
    grid.append(h('div', { class: 'card type-card' },
      typePreview(t, 260),
      h('div', { class: 'type-name' }, t.name),
      t.builtin ? h('span', { class: 'tag' }, '標準') : h('button', {
        class: 'btn btn-small btn-danger',
        onclick: async () => {
          if (!await confirmDialog(`黒板タイプ「${t.name}」を削除します。このタイプで撮った写真はタイプ1で表示されます（編集で別のタイプを選べます）。`, { okLabel: '削除する', danger: true })) return;
          await store.deleteType(t.id);
          toast('削除しました');
          main.replaceChildren();
          viewTypes(main);
        },
      }, '削除')));
  }
  main.append(grid);
}

export async function viewTypeNew(main) {
  const fields = await store.listFields();
  const draft = { name: '', aspect: 4 / 3, rows: [{ kind: 'project', label: '工事名' }], memo: 'left' };

  const preview = h('canvas', { class: 'type-preview' });
  const previewBox = h('div', { class: 'preview-box' }, preview);
  const rowsBox = h('div', { class: 'rows-box' });
  const nameInput = h('input', { type: 'text', id: 'type-name', placeholder: '例: 配筋検査用', oninput: () => { draft.name = nameInput.value; } });
  const aspectSel = h('select', { id: 'type-aspect', onchange: () => { draft.aspect = Number(aspectSel.value); redraw(); } },
    h('option', { value: 4 / 3, selected: true }, '横長（4:3）'),
    h('option', { value: 3 / 2 }, 'より横長（3:2）'),
    h('option', { value: 1 }, '正方形（1:1）'),
    h('option', { value: 3 / 4 }, '縦長（3:4）'));
  const memoSel = h('select', { id: 'type-memo', onchange: () => { draft.memo = memoSel.value || null; redraw(); } },
    h('option', { value: 'left', selected: true }, 'あり（左上から書く）'),
    h('option', { value: 'center' }, 'あり（中央に書く）'),
    h('option', { value: '' }, 'なし'));

  // 追加できる欄の候補。工事名以外はすべてマスタの項目に結び付けた欄にする（候補から選べて、手入力の値をマスタに追加できる）
  const addSel = h('select', { id: 'row-add' },
    h('option', { value: 'project' }, '工事名（自動で入る）'),
    fields.map((f) => h('option', { value: 'field:' + f.id }, `${f.label}（マスタから選ぶ）`)),
    h('option', { value: 'new' }, '新しい項目（名前を付けてマスタに作る）'));
  const freeLabel = h('input', { type: 'text', id: 'row-free-label', placeholder: '新しい項目の名前（例: 使用材料）', class: 'hidden' });
  addSel.addEventListener('change', () => freeLabel.classList.toggle('hidden', addSel.value !== 'new'));

  function addRow() {
    if (draft.rows.length >= 8) { toast('欄は 8 つまでです'); return; }
    const v = addSel.value;
    if (v === 'project') draft.rows.push({ kind: 'project', label: '工事名' });
    else if (v === 'new') {
      const l = freeLabel.value.trim();
      if (!l) { toast('新しい項目の名前を入力してください'); return; }
      if (draft.rows.some((r) => r.kind === 'field' && r.label === l)) { toast('同じ名前の欄があります'); return; }
      // マスタに同じ名前の項目があればそれを使う。なければ保存するときにマスタへ項目を作る（fieldId なし）
      const f = fields.find((x) => x.label === l);
      draft.rows.push(f ? { kind: 'field', fieldId: f.id, label: f.label } : { kind: 'field', fieldId: null, label: l });
      freeLabel.value = '';
    } else {
      const f = fields.find((x) => 'field:' + x.id === v);
      draft.rows.push({ kind: 'field', fieldId: f.id, label: f.label });
    }
    redraw();
  }

  function redraw() {
    rowsBox.replaceChildren();
    if (!draft.rows.length) rowsBox.append(h('p', { class: 'hint' }, '欄がありません（メモ欄と施工業者名・日付だけの黒板になります）'));
    draft.rows.forEach((r, i) => {
      // 新しい項目の欄は、名前がそのままマスタの項目名になるので変えられないようにする
      const label = h('input', {
        type: 'text', value: r.label, 'aria-label': '欄の名前', disabled: r.kind === 'field' && !r.fieldId,
        oninput: () => { r.label = label.value; paintPreview(); },
      });
      rowsBox.append(h('div', { class: 'row-item' },
        h('span', { class: 'row-kind' }, r.kind === 'project' ? '工事名' : r.fieldId ? 'マスタ' : '新項目'),
        label,
        h('button', { class: 'btn btn-icon', 'aria-label': '上へ', disabled: i === 0, onclick: () => { [draft.rows[i - 1], draft.rows[i]] = [draft.rows[i], draft.rows[i - 1]]; redraw(); } }, '↑'),
        h('button', { class: 'btn btn-icon', 'aria-label': '下へ', disabled: i === draft.rows.length - 1, onclick: () => { [draft.rows[i + 1], draft.rows[i]] = [draft.rows[i], draft.rows[i + 1]]; redraw(); } }, '↓'),
        h('button', { class: 'btn btn-icon btn-danger', 'aria-label': '欄を削除', onclick: () => { draft.rows.splice(i, 1); redraw(); } }, '×')));
    });
    paintPreview();
  }

  function paintPreview() {
    const w = Math.min(previewBox.clientWidth || 320, 480);
    // まだマスタにない新しい項目の欄は、見本の値が欄ごとに入るよう仮の id を付けて描く
    const t = { ...draft, rows: draft.rows.map((r, i) => ({ ...r, label: r.label || '', fieldId: r.fieldId || (r.kind === 'field' ? 'new-' + i : undefined) })) };
    paintBoardCanvas(preview, w, t, { ...SAMPLE, values: sampleValues(t) });
  }

  async function save() {
    const n = draft.name.trim();
    if (!n) { toast('タイプの名前を入力してください'); nameInput.focus(); return; }
    if (!draft.rows.length && !draft.memo) { toast('欄かメモ欄を 1 つ以上入れてください'); return; }
    const rows = [];
    for (const r of draft.rows) {
      const row = { ...r, label: r.label.trim() || '　' };
      if (row.kind === 'field' && !row.fieldId) row.fieldId = (await store.fieldByLabel(row.label)).id;
      rows.push(row);
    }
    await store.addType({ name: n, aspect: draft.aspect, rows, memo: draft.memo });
    toast(`黒板タイプ「${n}」を追加しました`);
    location.hash = '#/types';
  }

  main.append(
    h('div', { class: 'card' },
      h('div', { class: 'row-between' }, h('h2', { class: 'tight' }, '黒板タイプを追加'), h('a', { class: 'btn', href: '#/types' }, '← 戻る')),
      h('label', { class: 'field' }, h('span', { class: 'field-label' }, 'タイプの名前'), nameInput),
      h('label', { class: 'field' }, h('span', { class: 'field-label' }, '黒板の形'), aspectSel),
      h('div', { class: 'field' }, h('span', { class: 'field-label' }, '上に並べる欄（上から順）'), rowsBox),
      h('div', { class: 'field' }, h('span', { class: 'field-label' }, '欄を追加'),
        h('div', { class: 'input-row' }, addSel, h('button', { class: 'btn', id: 'row-add-btn', onclick: addRow }, '追加')), freeLabel),
      h('label', { class: 'field' }, h('span', { class: 'field-label' }, '下の自由記述欄'), memoSel),
      h('p', { class: 'hint' }, '下の端には施工業者名と撮影日が入ります（撮影日は、撮影のときに入れるかどうかを選べます）。')),
    h('div', { class: 'card' }, h('h3', null, 'プレビュー'), previewBox),
    h('div', { class: 'btn-row sticky-actions' }, h('button', { class: 'btn btn-primary', id: 'type-save', onclick: save }, 'このタイプを保存')));
  redraw();
  const ro = new ResizeObserver(() => paintPreview());
  ro.observe(previewBox);
  return () => ro.disconnect();
}
