# 送信前チェック(新しいOutlook用アドイン)

- `docs/` … 配信場所にそのまま置くファイル一式(ビルド不要)
  - `setup.html` … 導入手順と manifest.xml の作成
  - `config.js` … 全員共通のドメイン、添付忘れの警告に使う言葉
  - `commands.js` … 「送信」を押したときの処理(on-send / ItemSend)
  - `check.*` … チェック画面
  - `settings.html`、`settings-view.js` … ドメインの設定画面(リボンのボタンから開く)
  - `core.js` … 判定ロジック
- `demo.html` … Outlookなしで試せる体験版(`node tools/build-demo.js` で作り直す)
- `test/` … `node --test test/core.test.js test/flow.test.js`(Playwrightが必要)

配信場所に `docs/` の中身を置き、`https://配信場所/setup.html` を開いて手順に進んでください。
マニフェストの内容を変えたときは、`manifest-template.js` の `Version` を上げて登録し直します。
