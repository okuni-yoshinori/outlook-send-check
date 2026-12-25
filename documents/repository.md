# GitHubの資材

## 1. 場所

| もの | URL | 公開範囲 |
|---|---|---|
| リポジトリ | https://github.com/okuni-yoshinori/outlook-send-check | 公開 |
| 配信場所(GitHub Pages) | https://okuni-yoshinori.github.io/outlook-send-check/ | 公開 |

配信場所には、`main` ブランチの `docs/` フォルダーだけが出ます。設定はリポジトリの Settings > Pages にあります。
GitHubの無料プランでは、リポジトリを非公開にするとPagesが止まり、使っている職員がメールを送れなくなるおそれがあります。

## 2. フォルダーとファイル

```text
outlook-send-check/
├─ README.md        はじめに読む説明
├─ docs/            配信場所に出るファイル(ここの変更が職員に届く)
├─ documents/       この開発資料
├─ demo.html        Outlookなしで試せる体験版
├─ test/            自動テスト
└─ tools/           体験版とアイコンを作る道具
```

### docs/

| ファイル | 役割 | 変えるとき |
|---|---|---|
| `config.js` | 添付忘れの警告に使う言葉、共通ドメイン | 言葉を足す・減らすとき |
| `commands.html`、`commands.js` | 「送信」を押したときの処理。メールを読み、チェック画面を開き、送信の可否を返す | 送信の流れを変えるとき |
| `check.html`、`check.js` | チェック画面 | 画面の項目や文言を変えるとき |
| `settings.html`、`settings-view.js` | 設定画面 | 設定項目を変えるとき |
| `core.js` | ドメインの判定、添付忘れの判定、変更の照合 | 判定の条件を変えるとき |
| `style.css` | チェック画面と設定画面の見た目 | 色や大きさを変えるとき |
| `setup.html` | 導入ページ | 手順を変えるとき |
| `manifest-template.js` | manifest.xml のひな形 | 名前、ボタン、権限を変えるとき |
| `index.html` | 配信場所のトップ。導入ページへ移る | ふだんは変えない |
| `assets/` | アイコン | `node tools/icons.js` で作り直す |
| `.nojekyll` | Pagesがファイルを加工せずに配るための目印 | 消さない |

### そのほか

| ファイル | 役割 |
|---|---|
| `demo.html` | 体験版。直接は編集せず、`node tools/build-demo.js` で作る |
| `tools/demo-template.html` | 体験版のひな形。Outlookの動きを模した部分が入っている。自動テストでも使う |
| `test/core.test.js` | 判定ロジックのテスト |
| `test/flow.test.js` | 画面と送信の流れのテスト(Playwrightが必要) |

manifest.xml はリポジトリに入れていません。導入ページで作り、管理者が保管します。役場のドメインが入ることがあるので、リポジトリに載せないでください。

## 3. 変更の手順

1. ファイルを変える。
2. `docs/` のJavaScript、CSS、`check.html` を変えたときは、参照している `?v=5` の番号を、`docs/` の中ですべて同じ新しい番号にする。古いファイルと新しいファイルが混ざるのを防ぐためです。
3. `node tools/build-demo.js` で体験版を作り直す。
4. `node --test test/core.test.js test/flow.test.js` で、すべて通ることを確かめる。
5. `main` に反映する。数分でPagesに出て、職員のパソコンには10分ほどで届く。

反映は、リポジトリの Actions タブで確かめられます。問題が出たときは、`main` をひとつ前の内容に戻すと、同じ時間で元に戻ります。

## 4. manifest.xml の配り直しが必要な変更

| 変更 | 配り直し |
|---|---|
| チェック画面、判定の条件、警告の言葉、設定画面 | 不要 |
| アドインの名前、ボタンの名前や位置、アイコンの場所 | 必要 |
| 全職員に共通のドメイン(manifest) | 必要 |
| 配信場所のURL | 必要 |
| 権限 | 必要。利用者や管理者の同意も改めて必要になることがある |

アドインのIDは変えないでください。変えると別のアドインとして扱われ、二重に登録されます。

## 5. 配信場所を移すとき

1. `docs/` の中身を、HTTPSで開ける新しい場所に置く。
2. そこで `setup.html` を開き、manifest.xml を作り直す。
3. 新しいmanifest.xml を登録し、全員に反映されるまで(最大72時間)古い配信場所も残しておく。
