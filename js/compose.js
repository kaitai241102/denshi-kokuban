// 元写真＋黒板の設定から合成画像を作る。保存しているのは元写真と設定だけなので、何度編集しても画質は落ちない。
import { drawBoard, findType, typesForPhoto } from './board.js';
import { fmtBoardDate, fmtStamp, safeName } from './ui.js';

// iOS Safari の canvas は約 1,670 万画素が上限。超える写真は合成時だけ縮小する
export const MAX_PIXELS = 16_000_000;

/** Blob を画像として読み込む（EXIF の向きはブラウザーが反映した状態の画素数になる） */
export function loadImage(blob) {
  return new Promise((resolve, reject) => {
    const url = URL.createObjectURL(blob);
    const img = new Image();
    img.onload = () => resolve({ img, url, w: img.naturalWidth, h: img.naturalHeight });
    img.onerror = () => {
      URL.revokeObjectURL(url);
      reject(new Error('画像を読み込めませんでした'));
    };
    img.src = url;
  });
}

export function canvasToBlob(canvas, quality = 0.92) {
  return new Promise((resolve, reject) => {
    canvas.toBlob((b) => (b ? resolve(b) : reject(new Error('画像を作れませんでした'))), 'image/jpeg', quality);
  });
}

/**
 * 黒板の描画に渡す内容。
 * board.showDate が false のときだけ撮影日を入れない（この設定ができる前の写真は持っていないので、今までどおり入れる）
 */
export function boardData(board, project, createdAt) {
  return {
    projectName: project ? project.name : '',
    contractor: project ? project.contractor : '',
    date: board.showDate === false ? '' : fmtBoardDate(createdAt),
    values: board.values || {},
    fontScale: board.fontScale || 1,
  };
}

/**
 * 合成画像を作る。
 * @param source  img / canvas / video
 * @param sw, sh  元写真の画素数
 * @param board   { typeId, values, fontScale, showDate, rect }
 * @param opts    { types, project, createdAt, maxSide, quality }
 */
export async function renderComposite(source, sw, sh, board, opts) {
  let scale = 1;
  if (opts.maxSide) scale = Math.min(1, opts.maxSide / Math.max(sw, sh));
  if (sw * sh * scale * scale > MAX_PIXELS) scale = Math.sqrt(MAX_PIXELS / (sw * sh));
  const W = Math.round(sw * scale);
  const H = Math.round(sh * scale);
  const canvas = document.createElement('canvas');
  canvas.width = W;
  canvas.height = H;
  const ctx = canvas.getContext('2d');
  ctx.drawImage(source, 0, 0, W, H);
  const type = findType(opts.types, board.typeId);
  const r = board.rect;
  drawBoard(ctx, r.x * W, r.y * H, r.w * W, type, boardData(board, opts.project, opts.createdAt));
  const blob = await canvasToBlob(canvas, opts.quality || 0.92);
  // iOS ではメモリを早く手放すため canvas を縮めておく
  canvas.width = canvas.height = 1;
  return blob;
}

/** 保存済み写真の合成画像（元の解像度） */
export async function compositeOfPhoto(photo, original, project, types) {
  const { img, url } = await loadImage(original);
  try {
    return await renderComposite(img, photo.width, photo.height, photo.board, {
      types: typesForPhoto(types, photo), project, createdAt: photo.createdAt,
    });
  } finally {
    URL.revokeObjectURL(url);
  }
}

export function makeThumb(source, sw, sh, board, types, project, createdAt, maxSide = 480) {
  return renderComposite(source, sw, sh, board, { types, project, createdAt, maxSide, quality: 0.8 });
}

/** 画像を長辺 maxSide 以内に縮める（黒板は描かない） */
export async function scaleImage(source, sw, sh, maxSide, quality = 0.8) {
  const scale = Math.min(1, maxSide / Math.max(sw, sh));
  const canvas = document.createElement('canvas');
  canvas.width = Math.round(sw * scale);
  canvas.height = Math.round(sh * scale);
  canvas.getContext('2d').drawImage(source, 0, 0, canvas.width, canvas.height);
  const blob = await canvasToBlob(canvas, quality);
  canvas.width = canvas.height = 1;
  return blob;
}

/** 書き出しのファイル名: 工事名_撮影日時.jpg */
export function photoFileName(photo, project) {
  return `${safeName(project ? project.name : '工事')}_${fmtStamp(photo.createdAt)}.jpg`;
}
