// 設定画面: SharePoint の接続設定（入力・接続設定のリンクの読み込みと作成・削除）とサインイン
import { h, toast, confirmDialog, fmtDateTime } from './ui.js';
import * as config from './config.js';
import * as auth from './auth.js';
import { subscribe, setState, resetLastSync } from './syncstate.js';

/** 設定を保存（または削除）した後の後始末。app.js が連携の開始・停止を差し込む */
let onConfigChanged = () => {};
let onSyncNow = () => {};
export function setConfigChangedHandler(fn, syncNow) {
  onConfigChanged = fn;
  if (syncNow) onSyncNow = syncNow;
}

export async function applyConfig(c) {
  const saved = config.saveConfig(c);
  auth.resetAuth({ clearCache: true });
  resetLastSync();
  setState({ configured: true });
  await onConfigChanged();
  return saved;
}

export async function removeConfig() {
  config.clearConfig();
  auth.resetAuth({ clearCache: true });
  resetLastSync();
  setState({ configured: false });
  await onConfigChanged();
}

function statusCard() {
  const body = h('div');
  const card = h('div', { class: 'card', id: 'sp-status' }, h('h2', null, 'SharePoint 連携'), body);
  const unsub = subscribe((s) => {
    if (!s.configured) {
      body.replaceChildren(h('p', null, '接続設定がありません。写真・マスタはこの端末の中だけに保存されます。'),
        h('p', { class: 'hint' }, '管理者から届いた「接続設定のリンク」を開くか、下の欄に貼り付けてください。'));
      return;
    }
    const rows = [
      h('p', { id: 'sp-account' }, s.signedIn && !s.needLogin
        ? ['サインイン中: ', h('strong', null, s.account || '（不明）')]
        : h('strong', { class: 'error' }, s.signedIn ? 'サインインの有効期限が切れました。サインインしてください。' : 'サインインしてください。')),
      h('div', { class: 'btn-row' },
        s.signedIn && !s.needLogin
          ? h('button', { class: 'btn', id: 'sp-signout', onclick: () => auth.signOut().catch((e) => toast(e.message, 5000)) }, 'サインアウト')
          : h('button', { class: 'btn btn-primary', id: 'sp-signin', onclick: () => auth.signIn().catch((e) => toast('サインインを始められませんでした: ' + e.message, 5000)) }, 'Microsoft 365 にサインイン')),
    ];
    rows.push(h('p', { id: 'sp-sync' },
      `未送信の写真: ${s.pending} 件`,
      s.masterDirty ? '　共有データ（工事・マスタ・黒板タイプ）: 未同期の変更あり' : '',
      h('br'),
      '最後に同期: ' + (s.lastSync ? fmtDateTime(s.lastSync) : 'まだ同期していません'),
      !s.online ? '（オフライン）' : ''));
    if (s.conflicts) {
      rows.push(h('p', { class: 'error', id: 'sp-conflicts' },
        `他の端末で先に変更されたため、SharePoint に保存していない写真が ${s.conflicts} 枚あります。写真を開いて内容を確かめ、「読み直す」を押してください。`));
    }
    for (const [k, cls] of [['lastError', 'error'], ['masterError', 'error'], ['photoError', 'error'], ['warning', 'notice-text']]) {
      if (s[k]) rows.push(h('p', { class: cls, id: 'sp-' + k }, s[k]));
    }
    rows.push(h('div', { class: 'btn-row' }, h('button', {
      class: 'btn', id: 'sp-sync-now', disabled: s.masterBusy || s.photoBusy,
      onclick: () => onSyncNow(),
    }, s.masterBusy || s.photoBusy ? '送信中…' : '今すぐ送る・同期する')));
    body.replaceChildren(...rows);
  });
  return { card, unsub };
}

function configCard(rerender) {
  const cur = config.getConfig();
  const inputs = {};
  const fields = Object.entries(config.FIELD_LABELS).map(([k, label]) => {
    inputs[k] = h('input', { type: 'text', id: 'cfg-' + k, value: cur ? cur[k] : '', autocomplete: 'off', autocapitalize: 'off', spellcheck: 'false' });
    return h('label', { class: 'field' }, h('span', { class: 'field-label' }, label), inputs[k]);
  });
  const read = () => Object.fromEntries(Object.keys(inputs).map((k) => [k, inputs[k].value]));
  const linkOut = h('div', { id: 'cfg-link-out' });

  const paste = h('textarea', { id: 'cfg-paste', rows: 2, placeholder: '接続設定のリンク（https://…#setup=…）を貼り付け', autocapitalize: 'off', spellcheck: 'false' });

  return h('div', { class: 'card' },
    h('h2', null, '接続設定'),
    h('h3', null, '接続設定のリンクから読み込む'),
    h('p', { class: 'hint' }, 'ホーム画面に追加したアプリでは、Safari で開いたリンクの設定が引き継がれないことがあります。そのときはリンクをここに貼り付けてください。'),
    paste,
    h('div', { class: 'btn-row' }, h('button', {
      class: 'btn btn-primary', id: 'cfg-paste-apply',
      onclick: async () => {
        try {
          await applyConfig(config.parseSetupText(paste.value));
          toast('接続設定を保存しました。サインインしてください。');
          rerender();
        } catch (e) {
          toast(e.message, 6000);
        }
      },
    }, '読み込んで保存')),
    h('h3', null, '値を直接入力する'),
    fields,
    h('div', { class: 'btn-row' },
      h('button', {
        class: 'btn btn-primary', id: 'cfg-save',
        onclick: async () => {
          try {
            await applyConfig(read());
            toast('接続設定を保存しました');
            rerender();
          } catch (e) {
            toast(e.message, 6000);
          }
        },
      }, '保存'),
      h('button', {
        class: 'btn', id: 'cfg-make-link',
        onclick: () => {
          try {
            const link = config.makeSetupLink(read(), location.href);
            const ta = h('textarea', { id: 'cfg-link', rows: 3, readonly: true }, link);
            linkOut.replaceChildren(
              h('p', { class: 'hint' }, 'このリンクを社内（Teams など）で配ってください。開くと、その端末に接続設定が保存されます。社外には出さないでください。'),
              ta,
              h('div', { class: 'btn-row' }, h('button', {
                class: 'btn btn-small',
                onclick: async () => {
                  try {
                    await navigator.clipboard.writeText(link);
                    toast('コピーしました');
                  } catch {
                    ta.select();
                    toast('選択しました。コピーしてください');
                  }
                },
              }, 'リンクをコピー')));
          } catch (e) {
            toast(e.message, 6000);
          }
        },
      }, '接続設定のリンクを作る'),
      cur ? h('button', {
        class: 'btn btn-danger', id: 'cfg-delete',
        onclick: async () => {
          if (!await confirmDialog('この端末の接続設定とサインイン情報を削除します。端末内の写真・マスタは消えません（未送信の写真は、もう一度設定するまで送られません）。', { okLabel: '削除する', danger: true })) return;
          await removeConfig();
          toast('接続設定を削除しました');
          rerender();
        },
      }, '接続設定を削除') : null),
    linkOut);
}

export async function viewSettings(main) {
  const status = statusCard();
  // 作り直しは app.js の画面切り替えに任せる（後片付けも含めて）
  const rerender = () => window.dispatchEvent(new HashChangeEvent('hashchange'));
  main.append(status.card, configCard(rerender));
  return () => status.unsub();
}
