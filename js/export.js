// 書き出し: iPad/iPhone では共有シート（「画像を保存」「"ファイル"に保存」など）、それ以外はダウンロード
import { h, modal, toast, fmtStamp, safeName } from './ui.js';
import { getOriginal } from './photosync.js';
import { compositeOfPhoto, photoFileName } from './compose.js';
import { makeZip } from './zip.js';

export function canShareFiles(files) {
  try {
    return !!(navigator.canShare && navigator.share && navigator.canShare({ files }));
  } catch {
    return false;
  }
}

function download(file) {
  const url = URL.createObjectURL(file);
  const a = h('a', { href: url, download: file.name, style: { display: 'none' } });
  document.body.append(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60_000);
}

/**
 * ボタンを押した直後に呼ぶこと（iOS の共有シートは指で押した操作の中でしか開けないため、
 * 重い準備は先に済ませておき、ここでは待ち時間なしに navigator.share を呼ぶ）
 */
export async function shareOrDownload(files, title) {
  if (canShareFiles(files)) {
    try {
      await navigator.share({ files, title });
      return 'shared';
    } catch (e) {
      if (e && e.name === 'AbortError') return 'cancel';
      console.warn('共有できませんでした。ダウンロードに切り替えます', e);
    }
  }
  for (const f of files) download(f);
  toast(files.length > 1 ? `${files.length} 件をダウンロードしました` : `${files[0].name} をダウンロードしました`);
  return 'downloaded';
}

/** 準備ができたファイルを「共有／保存」ボタン付きのダイアログで渡す */
export function readyDialog(files, { title = '書き出しの準備ができました', note } = {}) {
  const share = canShareFiles(files);
  const list = h('ul', { class: 'file-list' }, files.slice(0, 5).map((f) => h('li', null, f.name)),
    files.length > 5 ? h('li', null, `ほか ${files.length - 5} 件`) : null);
  modal({
    title,
    body: h('div', null, list,
      h('p', { class: 'hint' }, note || (share
        ? '「共有／保存」を押すと共有シートが開きます。「画像を保存」で写真アプリへ、「"ファイル"に保存」でファイルアプリへ保存できます。'
        : '「保存」を押すとダウンロードします。'))),
    actions: [
      { label: '閉じる' },
      { label: share ? '共有／保存' : '保存', primary: true, onClick: () => { shareOrDownload(files, files[0].name); } },
    ],
  });
}

/**
 * 進み具合を表示しながら、工事の全写真の合成画像を作る。
 * 他の端末で撮った写真は SharePoint から本体を取る。取れなかった写真（電波なしなど）は含めず、files.skipped に数を入れる
 */
export async function buildComposites(project, photos, types, progress) {
  const files = [];
  files.skipped = 0;
  const used = new Set();
  // 古い順に並べる（ファイル名の連番と撮影順をそろえる）
  const sorted = [...photos].sort((a, b) => a.createdAt - b.createdAt);
  for (const [i, p] of sorted.entries()) {
    progress && progress(i, sorted.length);
    let orig = null;
    try {
      orig = await getOriginal(p);
    } catch (e) {
      console.warn('写真の本体を取れませんでした', p.id, e);
    }
    if (!orig) {
      if (p.remote) files.skipped++;
      continue;
    }
    const blob = await compositeOfPhoto(p, orig, project, types);
    let name = photoFileName(p, project);
    // 同じ秒に撮った写真はファイル名が重なるので連番を付ける
    for (let n = 2; used.has(name); n++) name = photoFileName(p, project).replace(/\.jpg$/, `_${n}.jpg`);
    used.add(name);
    files.push({ name, blob, date: p.createdAt });
  }
  progress && progress(sorted.length, sorted.length);
  return files;
}

export async function projectZipFile(project, photos, types, progress) {
  const items = await buildComposites(project, photos, types, progress);
  const zip = await makeZip(items);
  const file = new File([zip], `${safeName(project.name)}_${fmtStamp(Date.now())}.zip`, { type: 'application/zip' });
  file.skipped = items.skipped;
  return file;
}

export function progressDialog(title) {
  const bar = h('progress', { max: 1, value: 0 });
  const label = h('p', { class: 'hint' }, '準備中…');
  const m = modal({ title, body: h('div', null, bar, label), dismissible: false });
  return {
    update(i, n) {
      bar.max = Math.max(1, n);
      bar.value = i;
      label.textContent = `${i} / ${n} 枚`;
    },
    close: m.close,
  };
}
