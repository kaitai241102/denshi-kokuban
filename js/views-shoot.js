// 現場での撮影: 準備（工事・黒板タイプ・記入値・文字サイズ・プレビュー）→ カメラ画面 → 撮影・保存
import { h, toast, uid } from './ui.js';
import * as store from './store.js';
import { findType, paintBoardCanvas } from './board.js';
import { BoardPlacer } from './placer.js';
import { boardForm } from './boardform.js';
import { boardData, canvasToBlob, makeThumb, loadImage, MAX_PIXELS } from './compose.js';
import { photoEditor } from './editor.js';
import { savePhotoAndQueue } from './uploader.js';
import { readExifDate } from './exif.js';

const KEY = 'dk-shoot';
// 撮影の準備を 2 列（左に入力欄、右にプレビュー）にする画面。css/style.css の同じ条件と合わせる
const WIDE_LAYOUT = '(min-width: 900px), (orientation: landscape) and (min-width: 600px)';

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

// 黒板を配置する前の写真（端末のカメラアプリで撮ったもの、またはファイルから選んだもの）。
// 複数枚を選んだときは 1 枚ずつ #/new/<番号> で配置して保存する。再読み込みで消えてよい一時的なもの
let pendingFiles = null;

// fromLibrary: ファイルから選んだ写真（撮ってあった写真）。黒板の撮影日に写真の EXIF の撮影日時を使う。
// 端末のカメラアプリで今撮った写真は、これまでどおり保存した日時にする
function startPlacing(files, projectId, { fromLibrary = false } = {}) {
  pendingFiles = { files, projectId, fromLibrary, saved: [] };
  location.hash = '#/new/0';
}

/** 端末のカメラアプリ（<input capture>）で撮る。getUserMedia が使えないときの代わり */
export function captureWithFileInput(projectId) {
  const input = document.getElementById('file-capture');
  input.value = '';
  input.onchange = () => {
    const file = input.files && input.files[0];
    if (!file) return;
    startPlacing([file], projectId);
  };
  input.click();
}

/**
 * ファイル（iPhone・iPad では写真ライブラリやファイル App）から写真を選ぶ。複数枚を選べる。
 * 選ぶのをやめたときは change が来ない（または空）ので、何もしない
 */
export function pickFromFiles(projectId) {
  const input = document.getElementById('file-pick');
  input.value = '';
  input.onchange = () => {
    const files = input.files ? [...input.files] : [];
    if (!files.length) return;
    startPlacing(files, projectId, { fromLibrary: true });
  };
  input.click();
}

const looksLikeImage = (f) => (f.type ? f.type.startsWith('image/') : /\.(jpe?g|png|gif|webp|bmp|heic|heif)$/i.test(f.name || ''));

/**
 * 選んだファイルを、元写真として保存できる形にする。
 * JPEG はそのまま（再圧縮しないので画質が落ちない）。ほかの形式（PNG など）は JPEG にする
 * （SharePoint へは _元写真/<id>.jpg で送るため。透明な部分は白にする）
 */
async function prepareOriginal(file) {
  const image = await loadImage(file); // 読めない（画像でない・ブラウザーが対応しない形式）ときは例外
  try {
    if (file.type === 'image/jpeg') return file;
    let scale = 1;
    if (image.w * image.h > MAX_PIXELS) scale = Math.sqrt(MAX_PIXELS / (image.w * image.h));
    const c = document.createElement('canvas');
    c.width = Math.round(image.w * scale);
    c.height = Math.round(image.h * scale);
    const g = c.getContext('2d');
    g.fillStyle = '#fff';
    g.fillRect(0, 0, c.width, c.height);
    g.drawImage(image.img, 0, 0, c.width, c.height);
    const blob = await canvasToBlob(c, 0.92);
    c.width = c.height = 1;
    return blob;
  } finally {
    URL.revokeObjectURL(image.url);
  }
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
  const actions = h('div', { class: 'shoot-actions' },
    h('button', { class: 'btn btn-primary', id: 'open-camera', onclick: () => { saveCfg(cfg); location.hash = '#/camera'; } }, h('span', null, '📷 ', h('span', { class: 'wide-only' }, 'この黒板で'), '撮影する')),
    h('button', { class: 'btn', id: 'pick-file', onclick: () => { saveCfg(cfg); pickFromFiles(cfg.projectId); } }, h('span', null, '🖼 ファイルから選ぶ', h('span', { class: 'wide-only' }, '（写真ライブラリ）'))),
    h('button', { class: 'btn', id: 'use-file', onclick: () => { saveCfg(cfg); captureWithFileInput(cfg.projectId); } }, h('span', null, h('span', { class: 'wide-only' }, '端末の'), 'カメラアプリで撮る')));
  const previewCard = h('div', { class: 'card shoot-preview-card' }, h('h3', null, '黒板のプレビュー'), previewBox);
  const side = h('div', { class: 'shoot-side' });
  const layout = h('div', { class: 'shoot-layout compact' });
  // 縦長の画面: プレビュー（上に固定）→ 入力欄 → 撮影のボタン（下に固定）を並べる。横長の画面: 左に入力欄、右にプレビューとボタンの列。
  // 並びは CSS の order や display: contents では作らずに要素を組み替える（WebKit＝Safari では display: contents の子の sticky が効かない）
  const arrange = () => {
    if (matchMedia(WIDE_LAYOUT).matches) {
      if (side.parentNode !== layout) {
        side.append(previewCard, actions);
        layout.append(side);
      }
    } else if (previewCard.parentNode !== layout) {
      side.remove();
      layout.prepend(previewCard);
      layout.append(actions);
    }
  };
  const paint = () => {
    const type = findType(types, cfg.typeId);
    // プレビューは画面の上（縦長の画面）か右の列（横長の画面）に固定するので、入力欄と同時に見える高さに収める
    const top = document.querySelector('.appbar').getBoundingClientRect().height;
    const bottom = document.querySelector('.tabbar').getBoundingClientRect().height;
    layout.style.setProperty('--sticky-top', top + 'px');
    const avail = window.innerHeight - top - bottom - actions.offsetHeight;
    const maxH = matchMedia(WIDE_LAYOUT).matches ? avail - 72 : avail * 0.36;
    const w = Math.max(160, Math.min(previewBox.clientWidth || 320, 560, maxH * type.aspect));
    paintBoardCanvas(preview, w, type, boardData(cfg, project(), Date.now()));
  };
  const changed = () => { saveCfg(cfg); paint(); };

  const formBox = h('div');
  const renderForm = () => formBox.replaceChildren(boardForm(cfg, { types, fields, project: project(), onChange: changed }));

  const projectSel = h('select', {
    id: 'shoot-project',
    onchange: () => { cfg.projectId = projectSel.value; renderForm(); changed(); },
  }, projects.map((p) => h('option', { value: p.id, selected: p.id === cfg.projectId }, p.name)));

  renderForm();
  layout.append(h('div', { class: 'card shoot-form' },
    h('label', { class: 'field' }, h('span', { class: 'field-label' }, '保存先の工事'), projectSel),
    formBox));
  arrange();
  main.append(layout);
  paint();
  const ro = new ResizeObserver(paint);
  ro.observe(previewBox);
  const onResize = () => { arrange(); paint(); };
  window.addEventListener('resize', onResize);
  return () => {
    ro.disconnect();
    window.removeEventListener('resize', onResize);
  };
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

// これより小さい映像は、カメラの準備が済んでいない（起動直後に 2×2 などの仮の大きさを返す端末・ブラウザーがある）とみなす
const MIN_VIDEO_SIDE = 64;

/** 映像の大きさが確定し、今のフレームが描ける状態か */
function videoReady(video) {
  return video.readyState >= 2 && video.videoWidth >= MIN_VIDEO_SIDE && video.videoHeight >= MIN_VIDEO_SIDE;
}

/**
 * 実際の大きさの映像の最初のフレームが描かれるまで待つ。play() が終わっただけでは、
 * videoWidth・videoHeight が仮の値（2×2 など）のままだったり、まだフレームが無かったりする
 */
function waitVideoFrame(video, isStopped) {
  return new Promise((resolve) => {
    const check = () => {
      if (isStopped()) return resolve(false);
      if (videoReady(video)) {
        // requestVideoFrameCallback があれば、そのフレームが実際に描かれるまで待つ。
        // 映像が止まっていて呼ばれない場合に押せないままにならないよう、1 秒で readyState の判定に任せる
        if (video.requestVideoFrameCallback) {
          let done = false;
          const finish = () => {
            if (done) return;
            done = true;
            if (videoReady(video)) resolve(true);
            else next();
          };
          video.requestVideoFrameCallback(finish);
          setTimeout(finish, 1000);
        } else {
          resolve(true);
        }
        return;
      }
      next();
    };
    const next = () => setTimeout(check, 50);
    check();
  });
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
    h('div', { class: 'cam-left' },
      h('button', { class: 'btn cam-btn btn-small', onclick: () => { location.hash = '#/shoot'; } }, '← 戻る'),
      h('button', { class: 'btn cam-btn btn-small', id: 'cam-pick-file', onclick: () => pickFromFiles(project.id) }, '🖼 ファイル')),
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

  // 映像の準備を待つ前に登録する（準備中に押された場合も「カメラの準備中です」と知らせる）
  shutter.addEventListener('click', async () => {
    // 準備前の映像（2×2・まだフレームが無いなど）は保存しない（準備中に押された場合や、ボタンを有効にした後に映像が切り替わった場合の守り）
    if (!videoReady(video)) {
      toast('カメラの準備中です。少し待ってからもう一度押してください');
      return;
    }
    const vw = video.videoWidth;
    const vh = video.videoHeight;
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

  const cleanup = () => {
    stopped = true;
    if (stream) stream.getTracks().forEach((t) => t.stop());
    placer.destroy();
    if (lastUrl) URL.revokeObjectURL(lastUrl);
  };

  try {
    // 準備の間に別の画面へ移っていたら（描画先が画面から外れていたら）、カメラを起動しない
    if (!main.isConnected) {
      cleanup();
      return;
    }
    stream = await openStream();
    // 起動を待つ間に別の画面へ移ったときは、後片付けがまだ app.js に渡っていないので、ここで止める
    if (stopped || !main.isConnected) {
      cleanup();
      return;
    }
    video.srcObject = stream;
    await video.play().catch(() => {});
    // 実際の大きさの最初のフレームが描かれるまでは撮影ボタンを押せないままにする。
    // ここでは待たない（映像が出ないまま画面を離れても、下の後片付けが登録されてカメラが止まるように）
    waitVideoFrame(video, () => stopped).then((ok) => { if (ok) shutter.disabled = false; });
  } catch (e) {
    console.warn(e);
    msg.replaceChildren(h('p', null, cameraErrorText(e)),
      h('div', { class: 'btn-col' },
        h('button', { class: 'btn btn-primary', onclick: () => captureWithFileInput(project.id) }, '端末のカメラアプリで撮る'),
        h('button', { class: 'btn', onclick: () => pickFromFiles(project.id) }, '🖼 ファイルから選ぶ')));
    msg.classList.remove('hidden');
  }

  return cleanup;
}

// ---------- 端末のカメラアプリで撮った写真・ファイルから選んだ写真に黒板を配置 ----------

/** 選んだ写真を全部片付けた（または取りやめた）ときの行き先: 1 枚ならその写真、2 枚以上なら工事フォルダ */
function finishPlacing() {
  const { saved, projectId } = pendingFiles;
  pendingFiles = null;
  if (saved.length === 1) location.replace('#/photo/' + saved[0]);
  else if (saved.length > 1) location.replace('#/project/' + projectId);
  else location.replace('#/shoot');
}

function nextFile(index) {
  if (index + 1 < pendingFiles.files.length) location.replace('#/new/' + (index + 1));
  else finishPlacing();
}

export async function viewNewFromFile(main, n) {
  const index = Number(n) || 0;
  if (!pendingFiles || !pendingFiles.files[index]) {
    pendingFiles = null;
    location.replace('#/shoot');
    return;
  }
  const { files, projectId, fromLibrary } = pendingFiles;
  const file = files[index];
  const total = files.length;
  const of = total > 1 ? `（${index + 1} / ${total} 枚目）` : '';
  const [project, types, fields] = await Promise.all([store.getProject(projectId), store.listTypes(), store.listFields()]);
  if (!project) {
    pendingFiles = null;
    location.replace('#/shoot');
    return;
  }
  let blob;
  try {
    if (!looksLikeImage(file)) throw new Error('画像ではありません');
    blob = await prepareOriginal(file);
  } catch (e) {
    console.warn(e);
    toast(`「${file.name || 'ファイル'}」は写真として読み込めないため、飛ばしました${of}`, 5000);
    nextFile(index);
    return;
  }
  // 前の写真で使った黒板の記入値を引き継ぐ（保存のたびに覚えている）
  const cfg = loadCfg();
  // 撮影日時: ファイルから選んだ写真は、写真を撮った日時（EXIF）。記録がない・JPEG でないときは選んだ日時。
  // 黒板の日付・写真一覧の並び・SharePoint のファイル名・書き出しは、どれもこの createdAt を使うので揃う
  const taken = fromLibrary ? await readExifDate(file) : null;
  const createdAt = taken ?? Date.now();
  return photoEditor(main, {
    blob,
    board: { typeId: cfg.typeId, values: cfg.values, fontScale: cfg.fontScale, showDate: cfg.showDate, rect: null },
    project, types, fields, createdAt,
    heading: '黒板を配置して保存' + of,
    saveLabel: total > 1 && index + 1 < total ? '保存して次の写真へ' : 'この位置で保存',
    onCancel: () => {
      const done = pendingFiles.saved.length;
      if (done && index + 1 < total) toast(`${done} 枚を保存しました。残りの写真は取りやめました`, 4000);
      finishPlacing();
    },
    onSave: async (board, image) => {
      const thumb = await makeThumb(image.img, image.w, image.h, board, types, project, createdAt);
      const photo = { id: uid(), projectId, createdAt, updatedAt: createdAt, width: image.w, height: image.h, source: 'file', board, thumb };
      // 元写真は JPEG ならカメラアプリ・写真ライブラリのファイルをそのまま保存する（再圧縮しないので画質が落ちない）
      await savePhotoAndQueue(photo, blob);
      saveCfg({ ...cfg, typeId: board.typeId, values: board.values, fontScale: board.fontScale, showDate: board.showDate });
      pendingFiles.saved.push(photo.id);
      toast(`保存しました（${project.name}）${of}`);
      nextFile(index);
    },
  });
}
