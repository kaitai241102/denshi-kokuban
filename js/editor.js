// 写真の上で黒板を配置・編集する画面部品。保存した写真の編集と、端末のカメラアプリで撮った写真への配置で使う。
import { h } from './ui.js';
import { findType } from './board.js';
import { BoardPlacer } from './placer.js';
import { boardForm } from './boardform.js';
import { loadImage, boardData } from './compose.js';

/**
 * @param main  表示先
 * @param o     { blob, board, project, types, fields, createdAt, heading, saveLabel, onSave(board, image), onCancel }
 * @returns 後片付けの関数
 */
export async function photoEditor(main, o) {
  const image = await loadImage(o.blob);
  const cfg = {
    typeId: o.board.typeId,
    values: { ...(o.board.values || {}) },
    fontScale: o.board.fontScale || 1,
    showDate: o.board.showDate !== false, // 設定のない（前の版で撮った）写真は日付入り
  };
  const stage = h('div', { class: 'stage editor-stage' });
  // 縦長の画面では、写真の縦横比に合わせて写真の枠の高さを決める（上下に黒い余白を作らず、入力欄を広く取る）
  stage.style.setProperty('--ar', String(image.w / image.h));
  const img = h('img', { src: image.url, alt: '写真', draggable: 'false' });
  const placer = new BoardPlacer(stage, img, { getSize: () => ({ w: image.w, h: image.h }) });

  const apply = () => placer.setBoard(findType(o.types, cfg.typeId), boardData(cfg, o.project, o.createdAt));
  const form = boardForm(cfg, { types: o.types, fields: o.fields, project: o.project, onChange: apply });

  const saveBtn = h('button', {
    class: 'btn btn-primary', id: 'editor-save',
    onclick: async () => {
      saveBtn.disabled = true;
      try {
        await o.onSave({ typeId: cfg.typeId, values: cfg.values, fontScale: cfg.fontScale, showDate: cfg.showDate, rect: placer.getRect() }, image);
      } finally {
        saveBtn.disabled = false;
      }
    },
  }, o.saveLabel || '保存');

  // 見出しと保存ボタンは固定し、間の入力欄だけをスクロールする（写真と保存ボタンが常に見える）
  const panel = h('div', { class: 'editor-panel compact' },
    h('div', { class: 'editor-head' },
      h('h2', { class: 'tight' }, o.heading || '黒板の編集'),
      h('button', { class: 'btn btn-small', onclick: o.onCancel }, 'キャンセル')),
    h('div', { class: 'editor-scroll' },
      h('p', { class: 'hint' }, '黒板はドラッグで移動、2 本指か右下の丸で大きさを変えられます。'),
      form),
    h('div', { class: 'editor-foot' }, saveBtn));

  main.append(h('div', { class: 'editor' }, stage, panel));
  placer.setBoard(findType(o.types, cfg.typeId), boardData(cfg, o.project, o.createdAt), o.board.rect || null);

  return () => {
    placer.destroy();
    URL.revokeObjectURL(image.url);
  };
}
