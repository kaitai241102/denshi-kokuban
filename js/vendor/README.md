# 同梱しているライブラリ

| ファイル | ライブラリ | 版 | ライセンス |
| --- | --- | --- | --- |
| `msal-browser.min.js` | [@azure/msal-browser](https://github.com/AzureAD/microsoft-authentication-library-for-js)（Microsoft Authentication Library for JavaScript） | 5.31.2 | MIT（`msal-browser.LICENSE.txt`） |

- npm の配布物（`@azure/msal-browser-5.31.2.tgz` の `lib/msal-browser.min.js`）を変更せずに置いています。
  配布物の整合性（npm の `integrity`）: `sha512-nLoWuabcj67wiefYFryIXFlWUd9bm7Klv6+l7GmuhKBZ9WVqvRSYoYlqAOVMDgaPpXjhzrnAUeKE0dIZEr/nfQ==`
- CDN から読み込まないのは、オフラインでも起動できるようにする（service worker でキャッシュする）ためと、外部の配信元に依存しないためです。
- 接続設定がある端末でだけ読み込みます（`js/auth.js`）。
