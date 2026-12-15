// アプリの入口: 画面の切り替え（#/... のハッシュで管理）と起動時の準備
import { h, toast } from './ui.js';
import * as store from './store.js';
import { viewProjects, viewProject, viewMaster, viewTypes, viewTypeNew } from './views-setup.js';
import { viewShoot, viewCamera, viewNewFromFile } from './views-shoot.js';
import { viewPhoto, viewEdit } from './views-photo.js';

const routes = [
  { re: /^#\/shoot$/, view: viewShoot, tab: 'shoot', title: '撮影' },
  { re: /^#\/camera$/, view: viewCamera, tab: 'shoot', title: 'カメラ', full: true },
  { re: /^#\/new$/, view: viewNewFromFile, tab: 'shoot', title: '黒板の配置', full: true },
  { re: /^#\/projects$/, view: viewProjects, tab: 'projects', title: '工事・写真' },
  { re: /^#\/project\/([^/]+)$/, view: viewProject, tab: 'projects', title: '工事フォルダ' },
  { re: /^#\/photo\/([^/]+)$/, view: viewPhoto, tab: 'projects', title: '写真' },
  { re: /^#\/edit\/([^/]+)$/, view: viewEdit, tab: 'projects', title: '写真の編集', full: true },
  { re: /^#\/master$/, view: viewMaster, tab: 'master', title: 'マスタ' },
  { re: /^#\/types$/, view: viewTypes, tab: 'types', title: '黒板タイプ' },
  { re: /^#\/types\/new$/, view: viewTypeNew, tab: 'types', title: '黒板タイプの追加' },
];

let cleanup = null;
let renderSeq = 0;

async function render() {
  const seq = ++renderSeq;
  if (cleanup) {
    try { cleanup(); } catch (e) { console.error(e); }
    cleanup = null;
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

  const main = document.getElementById('view');
  main.replaceChildren();
  main.scrollTop = 0;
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

async function start() {
  try {
    await store.ensureBuiltinFields();
  } catch (e) {
    console.error(e);
    toast('データの保存場所を開けませんでした。プライベートブラウズでは使えません。', 6000);
  }
  // 写真が自動で消されにくくなるよう、永続保存を要求する（許可されるかはブラウザー次第）
  if (navigator.storage && navigator.storage.persist) {
    navigator.storage.persisted().then((p) => (p ? true : navigator.storage.persist())).catch(() => {});
  }
  window.addEventListener('hashchange', render);
  render();

  // service worker は相対パスで登録する（GitHub Pages のサブパスでも動くように）
  if ('serviceWorker' in navigator) {
    navigator.serviceWorker.register('./sw.js').catch((e) => console.warn('service worker を登録できませんでした', e));
  }
}

start();
