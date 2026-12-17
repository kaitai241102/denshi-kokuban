// 現場での撮影: 準備（工事・黒板タイプ・記入値・文字サイズ・プレビュー）→ カメラ画面 → 撮影・保存
import { h, toast, uid } from './ui.js';
import * as store from './store.js';
import { findType, paintBoardCanvas } from './board.js';
import { BoardPlacer } from './placer.js';
import { boardForm } from './boardform.js';
import { boardData, canvasToBlob, makeThumb } from './compose.js';
import { photoEditor } from './editor.js';
import { savePhotoAndQueue } from './uploader.js';

const KEY = 'dk-shoot';

/** 撮影の設定（前回の内容を覚えておく。撮影日を入れるかどうかも前回の選択を使い、初めては入れる） */
function loadCfg() {
  try {
    const c = JSON.parse(localStorage.getItem(KEY) || '{}');
    return { projectId: c.projectId || '', typeId: c.typeId || '', values: c.values || {}, fontScale: c.fontScale || 1, showDate: c.showDate !== false };
  } catch {
    return { projectId: '', typeId: '', values: {}, fontScale: 1, showDate: true };
  }
}
function saveCfg(cfg) {
  localStorage.setItem(KEY, JSON.stringify(cfg));
}

export function setShootProject(projectId) {
  const cfg = loadCfg();
  cfg.projectId = projectId;
  saveCfg(cfg);
}

// 端末のカメラアプリで撮った写真（黒板の配置前）。再読み込みで消えてよい一時的なもの
let pendingFile = null;

/** 端末のカメラアプリ（<input capture>）で撮る。getUserMedia が使えないときの代わり */
export function captureWithFileInput(projectId) {
  const input = document.getElementById('file-capture');
  input.value = '';
  input.onchange = () => {
    const file = input.files && input.files[0];
    if (!file) return;
    pendingFile = { blob: file, projectId };
    location.hash = '#/new';
  };
  input.click();
}

// ---------- 撮影の準備 ----------
export async function viewShoot(main) {
  const [projects, types, fields] = await Promise.all([store.listProjects(), store.listTypes(), store.listFields()]);
  if (!projects.length) {
    main.append(h('div', { class: 'card empty-state' },
      h('h2', null, '工事が登録されていません'),
      h('p', null, '撮影の前に、工事名と施工業者名を登録してください。登録した工事ごとに写真の保存フォルダができます。'),
      h('a', { class: 'btn btn-primary', href: '#/projects' }, '工事を登録する')));
    return;
  }
  const cfg = loadCfg();
  if (!projects.some((p) => p.id === cfg.projectId)) cfg.projectId = projects[0].id;
  cfg.typeId = findType(types, cfg.typeId).id;
  const project = () => projects.find((p) => p.id === cfg.projectId);

  const preview = h('canvas', { id: 'shoot-preview', class: 'board-preview' });
  const previewBox = h('div', { class: 'preview-box' }, preview);
  const paint = () => {
    const w = Math.min(previewBox.clientWidth || 320, 560);
    paintBoardCanvas(preview, w, findType(types, cfg.typeId), boardData(cfg, project(), Date.now()));
  };
  const changed = () => { saveCfg(cfg); paint(); };

  const formBox = h('div');
  const renderForm = () => formBox.replaceChildren(boardForm(cfg, { types, fields, project: project(), onChange: changed }));

  const projectSel = h('select', {
    id: 'shoot-project',
    onchange: () => { cfg.projectId = projectSel.value; renderForm(); changed(); },
  }, projects.map((p) => h('option', { value: p.id, selected: p.id === cfg.projectId }, p.name)));

  renderForm();
  main.append(h('div', { class: 'shoot-layout' },
    h('div', { class: 'card' },
      h('label', { class: 'field' }, h('span', { class: 'field-label' }, '工事名（写真の保存先フォルダ）'), projectSel),
      formBox),
    h('div', { class: 'card shoot-side' },
      h('h3', null, '黒板のプレビュー'),
      previewBox,
      h('div', { class: 'btn-col' },
        h('button', { class: 'btn btn-primary btn-large', id: 'open-camera', onclick: () => { saveCfg(cfg); location.hash = '#/camera'; } }, '📷 この黒板で撮影する'),
        h('button', { class: 'btn', id: 'use-file', onclick: () => { saveCfg(cfg); captureWithFileInput(cfg.projectId); } }, '端末のカメラアプリで撮る（撮影後に黒板を配置）')))));
  paint();
  const ro = new ResizeObserver(paint);
  ro.observe(previewBox);
  return () => ro.disconnect();
}

// ---------- カメラ画面 ----------
async function openStream() {
  if (!navigator.mediaDevices || !navigator.mediaDevices.getUserMedia) {
    throw new Error('このブラウザーではアプリ内のカメラが使えません（HTTPS で開いているか確認してください）');
  }
  const tries = [
    // 背面カメラを優先し、できるだけ高い解像度を求める（端末が出せる範囲に自動で下がる）
    { video: { facingMode: { ideal: 'environment' }, width: { ideal: 4096 }, height: { ideal: 3072 } }, audio: false },
    { video: { facingMode: { ideal: 'environment' } }, audio: false },
    { video: true, audio: false },
  ];
  let last;
  for (const c of tries) {
    try {
      return await navigator.mediaDevices.getUserMedia(c);
    } catch (e) {
      last = e;
      if (e && (e.name === 'NotAllowedError' || e.name === 'SecurityError')) break;
    }
  }
  throw last;
}

function cameraErrorText(e) {
  if (e && e.name === 'NotAllowedError') return 'カメラの使用が許可されていません。設定でカメラを許可するか、「端末のカメラアプリで撮る」を使ってください。';
  if (e && e.name === 'NotFoundError') return 'カメラが見つかりません。「端末のカメラアプリで撮る」を使ってください。';
  return 'カメラを起動できませんでした（' + (e && e.message ? e.message : e) + '）。「端末のカメラアプリで撮る」を使ってください。';
}

export async function viewCamera(main) {
  const cfg = loadCfg();
  const [project, types] = await Promise.all([cfg.projectId ? store.getProject(cfg.projectId) : null, store.listTypes()]);
  if (!project || project.deleted) {
    location.replace('#/shoot');
    return;
  }
  const type = findType(types, cfg.typeId);
  const video = h('video', { autoplay: true, muted: true, playsinline: true });
  // iOS Safari は属性だけでなくプロパティも必要
  video.muted = true;
  video.playsInline = true;

  const stage = h('div', { class: 'stage camera-stage' });
  const placer = new BoardPlacer(stage, video, {
    getSize: () => ({ w: video.videoWidth, h: video.videoHeight }),
    rectMemory: 'dk-rect',
  });
  placer.setBoard(type, boardData(cfg, project, Date.now()));

  const msg = h('div', { class: 'cam-msg hidden' });
  const lastLink = h('a', { class: 'cam-last hidden', 'aria-label': '最後に撮った写真' });
  const shutter = h('button', { class: 'shutter', id: 'shutter', 'aria-label': '撮影', disabled: true });
  const flash = h('div', { class: 'cam-flash' });
  let lastUrl = null;

  const bar = h('div', { class: 'cam-bar' },
    h('button', { class: 'btn cam-btn', onclick: () => { location.hash = '#/shoot'; } }, '← 戻る'),
    shutter,
    h('div', { class: 'cam-right' },
      lastLink,
      h('button', { class: 'btn cam-btn btn-small', onclick: () => captureWithFileInput(project.id) }, '端末のカメラ')));

  main.append(h('div', { class: 'camera' },
    h('div', { class: 'cam-top' }, '📁 ' + project.name),
    stage, flash, msg, bar));

  let stream = null;
  let stopped = false;
  const onResize = () => placer.layout();
  video.addEventListener('loadedmetadata', onResize);
  video.addEventListener('resize', onResize);

  try {
    stream = await openStream();
    if (stopped) {
      stream.getTracks().forEach((t) => t.stop());
      return;
    }
    video.srcObject = stream;
    await video.play().catch(() => {});
    shutter.disabled = false;
  } catch (e) {
    console.warn(e);
    msg.replaceChildren(h('p', null, cameraErrorText(e)),
      h('button', { class: 'btn btn-primary', onclick: () => captureWithFileInput(project.id) }, '端末のカメラアプリで撮る'));
    msg.classList.remove('hidden');
  }

  shutter.addEventListener('click', async () => {
    const vw = video.videoWidth;
    const vh = video.videoHeight;
    if (!vw || !vh) return;
    shutter.disabled = true;
    flash.classList.remove('on');
    void flash.offsetWidth;
    flash.classList.add('on');
    try {
      const c = document.createElement('canvas');
      c.width = vw;
      c.height = vh;
      c.getContext('2d').drawImage(video, 0, 0, vw, vh);
      const original = await canvasToBlob(c, 0.92);
      const createdAt = Date.now();
      const board = { typeId: type.id, values: { ...cfg.values }, fontScale: cfg.fontScale, showDate: cfg.showDate, rect: placer.getRect() };
      const thumb = await makeThumb(c, vw, vh, board, types, project, createdAt);
      c.width = c.height = 1;
      const photo = { id: uid(), projectId: project.id, createdAt, updatedAt: createdAt, width: vw, height: vh, source: 'camera', board, thumb };
      await savePhotoAndQueue(photo, original);
      if (lastUrl) URL.revokeObjectURL(lastUrl);
      lastUrl = URL.createObjectURL(thumb);
      lastLink.replaceChildren(h('img', { src: lastUrl, alt: '' }));
      lastLink.href = '#/photo/' + photo.id;
      lastLink.classList.remove('hidden');
      toast(`保存しました（${project.name}）`);
    } catch (e) {
      console.error(e);
      toast('保存できませんでした: ' + e.message, 5000);
    } finally {
      shutter.disabled = false;
    }
  });

  return () => {
    stopped = true;
    if (stream) stream.getTracks().forEach((t) => t.stop());
    placer.destroy();
    if (lastUrl) URL.revokeObjectURL(lastUrl);
  };
}

// ---------- 端末のカメラアプリで撮った写真に黒板を配置 ----------
export async function viewNewFromFile(main) {
  if (!pendingFile) {
    location.replace('#/shoot');
    return;
  }
  const { blob, projectId } = pendingFile;
  const cfg = loadCfg();
  const [project, types, fields] = await Promise.all([store.getProject(projectId), store.listTypes(), store.listFields()]);
  if (!project) {
    location.replace('#/shoot');
    return;
  }
  const createdAt = Date.now();
  return photoEditor(main, {
    blob,
    board: { typeId: cfg.typeId, values: cfg.values, fontScale: cfg.fontScale, showDate: cfg.showDate, rect: null },
    project, types, fields, createdAt,
    heading: '黒板を配置して保存',
    saveLabel: 'この位置で保存',
    onCancel: () => { pendingFile = null; location.hash = '#/shoot'; },
    onSave: async (board, image) => {
      const thumb = await makeThumb(image.img, image.w, image.h, board, types, project, createdAt);
      const photo = { id: uid(), projectId, createdAt, updatedAt: createdAt, width: image.w, height: image.h, source: 'file', board, thumb };
      // 元写真はカメラアプリが作ったファイルをそのまま保存する（再圧縮しないので画質が落ちない）
      await savePhotoAndQueue(photo, blob);
      saveCfg({ ...cfg, typeId: board.typeId, values: board.values, fontScale: board.fontScale, showDate: board.showDate });
      pendingFile = null;
      toast(`保存しました（${project.name}）`);
      location.hash = '#/photo/' + photo.id;
    },
  });
}
