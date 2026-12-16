// SharePoint 連携で使うエラーの種類。どれも「作業は止めずに、送信待ちにためて後で再送する」ために区別する。

/** サインインしていない・トークンが切れた */
export class AuthRequiredError extends Error {
  constructor(message = 'サインインしてください') {
    super(message);
    this.name = 'AuthRequiredError';
  }
}

/** 電波がない・サーバーにつながらない */
export class OfflineError extends Error {
  constructor(message = 'インターネットにつながっていません') {
    super(message);
    this.name = 'OfflineError';
  }
}

/** Microsoft Graph がエラーを返した */
export class GraphError extends Error {
  constructor(status, code, message) {
    super(message || `SharePoint への要求が失敗しました（${status}${code ? ' ' + code : ''}）`);
    this.name = 'GraphError';
    this.status = status;
    this.code = code || '';
  }
}

/** 画面に出す短い説明 */
export function describeError(e) {
  if (!e) return '';
  if (e instanceof AuthRequiredError) return 'サインインしてください';
  if (e instanceof OfflineError) return 'オフラインのため送れませんでした（電波が戻ったら自動で送ります）';
  if (e instanceof GraphError) {
    if (e.status === 403) return 'SharePoint への書き込みが許可されていません（アプリの権限・管理者の同意・フォルダのアクセス権を確認してください）';
    if (e.status === 404) return 'SharePoint のフォルダが見つかりません（接続設定のフォルダ ID を確認してください）';
    return e.message;
  }
  return e.message || String(e);
}
