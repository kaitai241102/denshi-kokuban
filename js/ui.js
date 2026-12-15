// 画面部品の小さなヘルパー（DOM 生成・トースト・ダイアログ・日付書式）

export function h(tag, props, ...children) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(props || {})) {
    if (v == null || v === false) continue;
    if (k === 'class') el.className = v;
    else if (k === 'style' && typeof v === 'object') Object.assign(el.style, v);
    else if (k.startsWith('on') && typeof v === 'function') el.addEventListener(k.slice(2).toLowerCase(), v);
    else if (k === 'value' || k === 'checked' || k === 'selected' || k === 'disabled') el[k] = v;
    else el.setAttribute(k, v === true ? '' : v);
  }
  for (const c of children.flat(Infinity)) {
    if (c == null || c === false) continue;
    el.append(c instanceof Node ? c : document.createTextNode(String(c)));
  }
  return el;
}

export function uid() {
  if (window.crypto && crypto.randomUUID) return crypto.randomUUID();
  return Date.now().toString(36) + Math.random().toString(36).slice(2, 10);
}

let toastTimer = null;
export function toast(message, ms = 2400) {
  const el = document.getElementById('toast');
  el.textContent = message;
  el.classList.add('show');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => el.classList.remove('show'), ms);
}

/**
 * モーダルを開く。actions の onClick が false を返したときは閉じない。
 * 戻り値の close() で外から閉じられる。
 */
export function modal({ title, body, actions = [], dismissible = true }) {
  const root = document.getElementById('modal-root');
  const box = h('div', { class: 'modal', role: 'dialog', 'aria-modal': 'true' });
  const backdrop = h('div', { class: 'modal-backdrop' }, box);
  let closed = false;
  const close = () => {
    if (closed) return;
    closed = true;
    backdrop.remove();
  };
  if (title) box.append(h('h2', { class: 'modal-title' }, title));
  if (body) box.append(typeof body === 'string' ? h('p', { class: 'modal-body' }, body) : body);
  const bar = h('div', { class: 'modal-actions' });
  for (const a of actions) {
    bar.append(h('button', {
      class: 'btn ' + (a.primary ? 'btn-primary' : a.danger ? 'btn-danger' : ''),
      onclick: async () => {
        const r = a.onClick ? await a.onClick() : undefined;
        if (r !== false) close();
      },
    }, a.label));
  }
  if (actions.length) box.append(bar);
  if (dismissible) backdrop.addEventListener('click', (e) => { if (e.target === backdrop) close(); });
  root.append(backdrop);
  return { close, box };
}

export function confirmDialog(message, { okLabel = 'OK', danger = false } = {}) {
  return new Promise((resolve) => {
    modal({
      title: '確認',
      body: message,
      dismissible: false,
      actions: [
        { label: 'キャンセル', onClick: () => resolve(false) },
        { label: okLabel, primary: !danger, danger, onClick: () => resolve(true) },
      ],
    });
  });
}

const pad = (n, w = 2) => String(n).padStart(w, '0');

/** 画面表示用 2026/12/16 14:05 */
export function fmtDateTime(ts) {
  const d = new Date(ts);
  return `${d.getFullYear()}/${pad(d.getMonth() + 1)}/${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
}

/** 黒板の日付欄 2026年12月16日 */
export function fmtBoardDate(ts) {
  const d = new Date(ts);
  return `${d.getFullYear()}年${d.getMonth() + 1}月${d.getDate()}日`;
}

/** ファイル名用 20261216_140512 */
export function fmtStamp(ts) {
  const d = new Date(ts);
  return `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}_${pad(d.getHours())}${pad(d.getMinutes())}${pad(d.getSeconds())}`;
}

/** ファイル名に使えない文字を置き換える */
export function safeName(s) {
  return (String(s || '').replace(/[\\/:*?"<>|\u0000-\u001f]/g, '_').trim() || '無題').slice(0, 60);
}

export function fmtBytes(n) {
  if (!n && n !== 0) return '-';
  if (n < 1024 * 1024) return `${Math.round(n / 1024)} KB`;
  if (n < 1024 * 1024 * 1024) return `${(n / 1024 / 1024).toFixed(1)} MB`;
  return `${(n / 1024 / 1024 / 1024).toFixed(2)} GB`;
}
