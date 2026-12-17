// 現場・事務所での確認: 保存した写真の表示・書き出し・削除と、黒板の編集（元のデータに上書き保存）
import { h, toast, confirmDialog, fmtDateTime } from './ui.js';
import * as store from './store.js';
import * as db from './db.js';
import { findType, typesForPhoto } from './board.js';
import { compositeOfPhoto, makeThumb, photoFileName } from './compose.js';
import { shareOrDownload, canShareFiles } from './export.js';
import { photoEditor } from './editor.js';
import { savePhotoAndQueue, refreshPending } from './uploader.js';
import { isConfigured } from './config.js';
import { subscribe } from './syncstate.js';
import { refreshPhoto, getOriginal as getRemoteOriginal, getRemoteComposite, MissingOriginalError } from './photosync.js';
import { OfflineError, AuthRequiredError } from './errors.js';

function notFound(main) {
  main.append(h('div', { class: 'card' }, h('p', null, '写真が見つかりません。'), h('a', { class: 'btn', href: '#/projects' }, '工事一覧へ')));
}

export async function viewPhoto(main, id) {
  const photo = await db.get('photos', id);
  if (!photo) return notFound(main);
  const [project, types, localOriginal] = await Promise.all([store.getProject(photo.projectId), store.listTypes(), db.getOriginal(id)]);
  // 他の端末で撮った写真は、本体（元写真）を SharePoint から取る。この端末の写真で元写真がないのは壊れた記録
  if (!localOriginal && !photo.remote) return notFound(main);
  if (project) document.getElementById('page-title').textContent = project.name;
  // SharePoint で変わっていないか確かめる（変わっていれば app.js が画面を作り直す）
  refreshPhoto(id);

  const imgBox = h('div', { class: 'photo-view' }, h('p', { class: 'hint' }, localOriginal ? '合成画像を作っています…' : 'SharePoint から写真を取っています…'));
  // SharePoint への送信の状況（送信が終わったら表示を変える）
  const remoteLine = isConfigured() ? h('p', { class: 'hint', id: 'photo-remote' }) : null;
  const showRemote = async () => {
    const [queued, uploaded] = await Promise.all([db.get('outbox', id), db.get('uploads', id)]);
    remoteLine.textContent = queued
      ? `SharePoint: 未送信${queued.error ? '（前回の送信に失敗: ' + queued.error + '）' : ''}`
      : photo.remote ? 'SharePoint: 他の端末で撮った写真（本体は SharePoint にあります）'
        : uploaded && uploaded.itemId ? `SharePoint: 送信済み（${uploaded.name}）` : 'SharePoint: 送信対象外（接続設定の前に撮った写真）';
  };
  const unsub = remoteLine ? subscribe(() => { showRemote().catch(() => {}); }) : () => {};
  const exportBtn = h('button', { class: 'btn btn-primary', id: 'btn-export', disabled: true }, '書き出し');
  const type = findType(typesForPhoto(types, photo), photo.board.typeId);
  // 他の端末の写真は、本体を取れるまで編集できない（段階 3 で編集に対応する）
  const editBtn = photo.remote ? null : h('a', { class: 'btn btn-primary', id: 'btn-edit', href: '#/edit/' + id }, '黒板を編集');

  main.append(
    h('div', { class: 'card' },
      h('div', { class: 'row-between' },
        h('div', null,
          h('h2', { class: 'tight' }, fmtDateTime(photo.createdAt) + ' の写真'),
          h('p', { class: 'hint' }, `工事: ${project ? project.name : '（削除された工事）'}　黒板: ${type.name}　${photo.width}×${photo.height}`,
            photo.updatedAt > photo.createdAt + 1000 ? `　最終編集: ${fmtDateTime(photo.updatedAt)}` : ''),
          remoteLine),
        h('a', { class: 'btn', href: '#/project/' + photo.projectId }, '← フォルダへ')),
      h('div', { class: 'btn-row' },
        editBtn,
        exportBtn,
        h('button', {
          class: 'btn btn-danger',
          onclick: async () => {
            const msg = photo.remote
              ? 'この写真をこの端末の一覧から外します。SharePoint の写真は消えません（この端末では、同期しても一覧に戻りません）。'
              : isConfigured()
                ? 'この写真を端末から削除します。SharePoint に送った写真は消えません（未送信なら送られなくなります）。'
                : 'この写真を端末から削除します。元に戻せません。';
            if (!await confirmDialog(msg, { okLabel: '削除する', danger: true })) return;
            await db.deletePhoto(id);
            refreshPending();
            toast('削除しました');
            location.hash = '#/project/' + photo.projectId;
          },
        }, '削除'))),
    h('div', { class: 'card' }, imgBox));

  // 書き出し用の合成画像は表示のときに作っておき、ボタンを押したらすぐ共有シートを開けるようにする
  let url = null;
  let alive = true;
  const cleanup = () => {
    alive = false;
    unsub();
    if (url) URL.revokeObjectURL(url);
  };
  const showImage = (blob, note) => {
    url = URL.createObjectURL(blob);
    const file = new File([blob], photoFileName(photo, project), { type: 'image/jpeg', lastModified: photo.createdAt });
    imgBox.replaceChildren(note ? h('p', { class: 'notice-text', id: 'photo-note' }, note) : null,
      h('img', { id: 'composite', src: url, alt: '黒板を合成した写真' }),
      h('p', { class: 'hint' }, `書き出しファイル名: ${file.name}`));
    exportBtn.disabled = false;
    exportBtn.textContent = canShareFiles([file]) ? '書き出し（写真・ファイルに保存）' : '書き出し（ダウンロード）';
    exportBtn.addEventListener('click', () => shareOrDownload([file], file.name));
  };
  // 本体を取れないとき: 見本を出して理由を書く
  const showThumbOnly = (message) => {
    let turl = null;
    if (photo.thumb) {
      turl = URL.createObjectURL(photo.thumb);
      url = turl;
    }
    imgBox.replaceChildren(
      h('p', { class: 'notice-text', id: 'photo-note' }, message),
      turl ? h('img', { class: 'remote-thumb', id: 'photo-thumb', src: turl, alt: '写真の見本' }) : null);
  };
  try {
    let original = localOriginal;
    if (!original) {
      try {
        original = await getRemoteOriginal(photo);
      } catch (e) {
        if (!alive) return cleanup;
        if (e instanceof OfflineError) {
          showThumbOnly('電波がないため、他の端末で撮った写真の本体を開けません。見本だけ表示しています。電波のある所でもう一度開いてください。');
        } else if (e instanceof AuthRequiredError) {
          showThumbOnly('サインインが切れているため、他の端末で撮った写真の本体を開けません。右上の ☁ からサインインしてください。');
        } else if (e instanceof MissingOriginalError) {
          // 元写真のない壊れた組: SharePoint の合成写真があれば、それを見せる（黒板の編集はできない）
          const composite = await getRemoteComposite(photo).catch(() => null);
          if (!alive) return cleanup;
          if (composite) showImage(composite, '元写真（黒板なしの写真）が SharePoint に見つからないため、SharePoint の合成写真を表示しています。黒板の編集はできません。');
          else showThumbOnly('元写真（黒板なしの写真）が SharePoint に見つからないため、写真を開けません。');
        } else {
          throw e;
        }
        return cleanup;
      }
    }
    const blob = await compositeOfPhoto(photo, original, project, types);
    if (!alive) return cleanup;
    showImage(blob);
  } catch (e) {
    console.error(e);
    imgBox.replaceChildren(h('p', { class: 'error' }, '合成画像を作れませんでした: ' + e.message));
  }
  return cleanup;
}

export async function viewEdit(main, id) {
  const photo = await db.get('photos', id);
  if (!photo) return notFound(main);
  const [project, types, fields, original] = await Promise.all([
    store.getProject(photo.projectId), store.listTypes(), store.listFields(), db.getOriginal(id)]);
  if (!original) return notFound(main);
  return photoEditor(main, {
    blob: original,
    board: photo.board,
    project, types, fields,
    createdAt: photo.createdAt,
    heading: '黒板を編集',
    saveLabel: '保存（上書き）',
    onCancel: () => { location.hash = '#/photo/' + id; },
    onSave: async (board, image) => {
      // 元写真は変えず、黒板の設定とサムネイルだけを同じ id で上書きする（写真の枚数は増えない）
      const thumb = await makeThumb(image.img, image.w, image.h, board, types, project, photo.createdAt);
      // SharePoint へは同じファイルを上書きで送る（送信待ちに入れる）
      await savePhotoAndQueue({ ...photo, board, thumb, updatedAt: Date.now() });
      toast('上書き保存しました');
      location.replace('#/photo/' + id);
    },
  });
}
