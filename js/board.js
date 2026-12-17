// 黒板の定義と描画。プレビュー・カメラ画面の重ね表示・合成画像のすべてがこの drawBoard() を使うので、
// 画面で見た黒板と保存される合成画像の黒板は同じ見た目になる。
// 寸法はすべて黒板の幅 W に対する比率で決めるので、どの解像度で描いても配置が変わらない。

export const FONT_FAMILY = '"Hiragino Sans","Hiragino Kaku Gothic ProN","Yu Gothic UI","Yu Gothic","Meiryo","Noto Sans JP",sans-serif';
export const BOARD_COLOR = '#1e5b3c';
export const LINE_COLOR = 'rgba(255,255,255,0.92)';

// 標準の項目。id は端末をまたいで同じになるよう固定の UUID にしている（SharePoint の master.json でも同じ id）
export const BUILTIN_FIELDS = [
  { id: '8d1f3c2a-5b6e-4c7d-9e0f-1a2b3c4d5e01', label: '工種' },
  { id: '8d1f3c2a-5b6e-4c7d-9e0f-1a2b3c4d5e02', label: '測点' },
  { id: '8d1f3c2a-5b6e-4c7d-9e0f-1a2b3c4d5e03', label: '施工内容' },
  { id: '8d1f3c2a-5b6e-4c7d-9e0f-1a2b3c4d5e04', label: '工事場所' },
];
const [F_KOSHU, F_SOKUTEN, F_NAIYO, F_BASHO] = BUILTIN_FIELDS.map((f) => f.id);

/*
 * 黒板タイプの形
 *   aspect: 幅 / 高さ
 *   rows:   上から並ぶ欄。kind は project（工事名を自動表示）/ field（マスタ項目）/ text（自由入力の欄。旧版の形）
 *           field の legacyKey は、マスタ項目に結び付ける前（text の欄だったころ）の記入値のキー。
 *           古い写真の記入値をそのまま読むために使う（rowValue）
 *   memo:   下の自由記述欄。'center'（中央揃え）/ 'left'（左上揃え）/ null（なし）
 *   下端には施工業者名と撮影日を入れる（撮影日は写真ごとに入れないこともできる: board.showDate）
 */
export const BUILTIN_TYPES = [
  {
    id: 'c4a7e2b0-1f3d-4e5a-8b6c-7d8e9f0a1b01',
    name: 'タイプ1（工事名・工種・測点＋メモ欄）',
    builtin: true,
    aspect: 4 / 3,
    rows: [
      { kind: 'project', label: '工事名' },
      { kind: 'field', fieldId: F_KOSHU, label: '工種' },
      { kind: 'field', fieldId: F_SOKUTEN, label: '測点' },
      { kind: 'field', fieldId: F_NAIYO, label: '施工内容' },
    ],
    memo: 'center',
  },
  {
    id: 'c4a7e2b0-1f3d-4e5a-8b6c-7d8e9f0a1b02',
    name: 'タイプ2（工事件名・工事場所＋自由記述欄）',
    builtin: true,
    aspect: 4 / 3,
    rows: [
      { kind: 'project', label: '工事件名' },
      { kind: 'field', fieldId: F_BASHO, label: '工事場所', legacyKey: 't:工事場所' },
    ],
    memo: 'left',
  },
];

/** 欄の記入値を photo.board.values に保存するときのキー。工事名は工事から自動で入るのでキーなし */
export function valueKey(row) {
  if (row.kind === 'field') return 'f:' + row.fieldId;
  if (row.kind === 'text') return 't:' + row.label;
  return null;
}
export const MEMO_KEY = 'memo';

/**
 * 欄の記入値。マスタ項目の欄で新しいキーに値がなければ、旧版のキー（legacyKey）の値を使う。
 * 新しいキーがあれば空でもそちらを採る（編集で消した値が古い値に戻らないように）
 */
export function rowValue(values, row) {
  const v = values || {};
  const k = valueKey(row);
  if (k && Object.prototype.hasOwnProperty.call(v, k)) return v[k];
  if (row.legacyKey && Object.prototype.hasOwnProperty.call(v, row.legacyKey)) return v[row.legacyKey];
  return undefined;
}

// 文字列から 128 ビットのハッシュ（cyrb128）。暗号用ではなく、同じ文字列から同じ id を作るため
function hash128(str) {
  let h1 = 1779033703, h2 = 3144134277, h3 = 1013904242, h4 = 2773480762;
  for (let i = 0; i < str.length; i++) {
    const k = str.charCodeAt(i);
    h1 = h2 ^ Math.imul(h1 ^ k, 597399067);
    h2 = h3 ^ Math.imul(h2 ^ k, 2869860233);
    h3 = h4 ^ Math.imul(h3 ^ k, 951274213);
    h4 = h1 ^ Math.imul(h4 ^ k, 2716044559);
  }
  h1 = Math.imul(h3 ^ (h1 >>> 18), 597399067);
  h2 = Math.imul(h4 ^ (h2 >>> 22), 2869860233);
  h3 = Math.imul(h1 ^ (h3 >>> 17), 951274213);
  h4 = Math.imul(h2 ^ (h4 >>> 19), 2716044559);
  h1 ^= h2 ^ h3 ^ h4; h2 ^= h1; h3 ^= h1; h4 ^= h1;
  return [h1, h2, h3, h4].map((x) => (x >>> 0).toString(16).padStart(8, '0')).join('');
}

/**
 * 旧版の自由項目（text の欄）を結び付けるマスタ項目の id。
 * 標準の項目と同じ名前ならその項目、それ以外は名前から決まる UUID の形の id にする。
 * どの端末で読み替えても同じ id になるので、別々の端末で項目を作っても同期で 1 つにまとまる
 */
export function textRowFieldId(label) {
  const b = BUILTIN_FIELDS.find((f) => f.label === label);
  if (b) return b.id;
  const x = hash128('denshi-kokuban:text-row:' + label);
  return `${x.slice(0, 8)}-${x.slice(8, 12)}-8${x.slice(13, 16)}-${((parseInt(x[16], 16) & 3) | 8).toString(16)}${x.slice(17, 20)}-${x.slice(20, 32)}`;
}

/**
 * 黒板タイプを画面・描画で使う形にする。旧版で作った自由項目（text の欄）は、同じ名前のマスタ項目の欄として扱う。
 * 保存しているタイプの記録（master.json に載るもの）は書き換えない。古い版のアプリを開いたままの端末が
 * 同じタイプを今までどおり読めるようにするため
 */
export function normalizeType(type) {
  if (!type.rows || !type.rows.some((r) => r.kind === 'text')) return type;
  return {
    ...type,
    rows: type.rows.map((r) => (r.kind === 'text'
      ? { kind: 'field', fieldId: textRowFieldId(r.label), label: r.label, legacyKey: valueKey(r) }
      : r)),
  };
}

/**
 * 写真を描くときの黒板タイプの一覧。他の端末で撮った写真は、撮ったときの黒板タイプの定義（photo.typeDef。
 * SharePoint の写真の設定 json に載っているもの）を持つので、この端末にそのタイプがなければ足す
 */
export function typesForPhoto(types, photo) {
  const def = photo && photo.typeDef;
  if (!def || !def.id || !Array.isArray(def.rows) || types.some((t) => t.id === def.id)) return types;
  return [...types, normalizeType({ aspect: 4 / 3, memo: null, name: '（他の端末の黒板タイプ）', ...def, builtin: false })];
}

export function findType(types, id) {
  return types.find((t) => t.id === id) || types[0] || BUILTIN_TYPES[0];
}

function font(size) {
  return `bold ${Math.max(1, size)}px ${FONT_FAMILY}`;
}

/** 幅 maxW に収まるよう文字を縮め、それでも入らなければ末尾を … にする */
function fitText(ctx, text, maxW, size) {
  const minSize = size * 0.45;
  ctx.font = font(size);
  let w = ctx.measureText(text).width;
  if (w <= maxW) return { text, size };
  // 文字幅は大きさに正確には比例しないので、見積もってから少しずつ縮めて合わせる
  let s = Math.max(minSize, ((size * maxW) / w) * 0.99);
  for (;;) {
    ctx.font = font(s);
    if (ctx.measureText(text).width <= maxW) return { text, size: s };
    if (s <= minSize) break;
    s = Math.max(minSize, s * 0.96);
  }
  let t = text;
  while (t.length > 1 && ctx.measureText(t + '…').width > maxW) t = t.slice(0, -1);
  return { text: t + '…', size: s };
}

/** 日本語向けに 1 文字単位で折り返す（改行は保持） */
function wrapLines(ctx, text, maxW) {
  const lines = [];
  for (const para of String(text).split(/\r?\n/)) {
    let line = '';
    for (const ch of Array.from(para)) {
      if (line && ctx.measureText(line + ch).width > maxW) {
        lines.push(line);
        line = ch;
      } else {
        line += ch;
      }
    }
    lines.push(line);
  }
  return lines;
}

/**
 * 黒板を描く。
 * @param ctx  CanvasRenderingContext2D
 * @param x0,y0 左上の位置（px）
 * @param W    黒板の幅（px）。高さは W / type.aspect
 * @param type 黒板タイプ
 * @param d    { projectName, contractor, date(文字列。空なら日付を描かない), values, fontScale }
 */
export function drawBoard(ctx, x0, y0, W, type, d) {
  const H = W / type.aspect;
  const s = d.fontScale || 1;
  const values = d.values || {};
  ctx.save();
  ctx.translate(x0, y0);

  ctx.fillStyle = BOARD_COLOR;
  ctx.fillRect(0, 0, W, H);

  const m = W * 0.025;
  const ix = m, iy = m, iw = W - 2 * m, ih = H - 2 * m;
  ctx.strokeStyle = LINE_COLOR;
  ctx.lineWidth = Math.max(1, W * 0.004);
  ctx.strokeRect(ix, iy, iw, ih);

  const n = type.rows.length;
  const footH = ih * 0.12;
  const bodyH = ih - footH;
  let rowH = 0;
  if (n) rowH = type.memo ? Math.min(ih * 0.14, (bodyH * 0.7) / n) : bodyH / n;
  const labelW = iw * 0.24;
  const padX = W * 0.015;
  const baseRowFont = Math.min(rowH * 0.5, W * 0.05);
  const rowFont = Math.min(baseRowFont * s, rowH * 0.85);

  ctx.fillStyle = '#fff';
  ctx.textBaseline = 'middle';

  const line = (x1, y1, x2, y2) => {
    ctx.beginPath();
    ctx.moveTo(x1, y1);
    ctx.lineTo(x2, y2);
    ctx.stroke();
  };

  type.rows.forEach((row, i) => {
    const ry = iy + i * rowH;
    const cy = ry + rowH / 2;
    line(ix, ry + rowH, ix + iw, ry + rowH);
    line(ix + labelW, ry, ix + labelW, ry + rowH);

    const lab = fitText(ctx, row.label || '', labelW - padX * 2, rowFont);
    ctx.font = font(lab.size);
    ctx.textAlign = 'center';
    ctx.fillText(lab.text, ix + labelW / 2, cy);

    const raw = row.kind === 'project' ? d.projectName : rowValue(values, row);
    const text = String(raw || '').replace(/\s*\r?\n\s*/g, ' ');
    if (text) {
      const v = fitText(ctx, text, iw - labelW - padX * 2, rowFont);
      ctx.font = font(v.size);
      ctx.textAlign = 'left';
      ctx.fillText(v.text, ix + labelW + padX, cy);
    }
  });

  if (type.memo) {
    const my = iy + n * rowH;
    const mh = bodyH - n * rowH;
    const text = String(values[MEMO_KEY] || '');
    if (text.trim() && mh > 0) drawMemo(ctx, text, ix + padX, my + padX, iw - padX * 2, mh - padX * 2, W, s, type.memo);
  } else if (n === 0) {
    // 欄がひとつもないタイプでもフッターの区切り線は引く
    line(ix, iy + bodyH, ix + iw, iy + bodyH);
  }

  const fy = iy + bodyH + footH / 2;
  const footFont = Math.min(footH * 0.5 * s, footH * 0.85);
  if (d.contractor) {
    const c = fitText(ctx, d.contractor, iw * 0.6, footFont);
    ctx.font = font(c.size);
    ctx.textAlign = 'left';
    ctx.fillText(c.text, ix + padX, fy);
  }
  if (d.date) {
    const t = fitText(ctx, d.date, iw * 0.36, footFont);
    ctx.font = font(t.size);
    ctx.textAlign = 'right';
    ctx.fillText(t.text, ix + iw - padX, fy);
  }
  ctx.restore();
}

function drawMemo(ctx, text, x, y, w, hgt, W, s, align) {
  const base = Math.min(hgt * 0.2, W * 0.045) * s;
  let size = base;
  let lines;
  // 入りきらなければ少しずつ縮める（元の 40% まで）
  for (;;) {
    ctx.font = font(size);
    lines = wrapLines(ctx, text, w);
    if (lines.length * size * 1.3 <= hgt || size <= base * 0.4) break;
    size *= 0.9;
  }
  const lh = size * 1.3;
  const maxLines = Math.max(1, Math.floor(hgt / lh));
  if (lines.length > maxLines) {
    lines = lines.slice(0, maxLines);
    let last = lines[maxLines - 1];
    while (last.length > 0 && ctx.measureText(last + '…').width > w) last = last.slice(0, -1);
    lines[maxLines - 1] = last + '…';
  }
  const blockH = lines.length * lh;
  const top = align === 'center' ? y + (hgt - blockH) / 2 : y;
  ctx.textAlign = align === 'center' ? 'center' : 'left';
  const tx = align === 'center' ? x + w / 2 : x;
  lines.forEach((ln, i) => ctx.fillText(ln, tx, top + lh * i + lh / 2));
}

/** canvas 要素に黒板を描く（CSS 幅 cssW の表示用。端末の画素密度に合わせてくっきり描く） */
export function paintBoardCanvas(canvas, cssW, type, d) {
  const dpr = Math.min(window.devicePixelRatio || 1, 3);
  const cssH = cssW / type.aspect;
  canvas.style.width = cssW + 'px';
  canvas.style.height = cssH + 'px';
  canvas.width = Math.max(1, Math.round(cssW * dpr));
  canvas.height = Math.max(1, Math.round(cssH * dpr));
  const ctx = canvas.getContext('2d');
  ctx.clearRect(0, 0, canvas.width, canvas.height);
  drawBoard(ctx, 0, 0, canvas.width, type, d);
}
