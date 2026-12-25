# Outlook M-Ama（誤送信防止）

新しいOutlookで「送信」を押したときに、宛先・添付ファイル・本文を確認する画面を出すアドインです。

- 導入手順とmanifest.xmlの作成: https://okuni-yoshinori.github.io/outlook-send-check/setup.html
- 配信場所(GitHub Pages): https://okuni-yoshinori.github.io/outlook-send-check/

配信場所のURLは、このリポジトリの Settings > Pages でも確認できます。

## 資料

- [画面一覧](documents/screens.md)
- [機能一覧と処理フロー](documents/features.md)
- [エラー処理](documents/errors.md)
- [導入・利用マニュアル(PowerPoint)](documents/manual.pptx)
- [アドインの仕組みと通信](documents/architecture.md)
- [配置場所の検討資料(PowerPoint)](documents/hosting.pptx)
- [GitHubの資材](documents/repository.md)

## ファイル

- `docs/` … 配信場所にそのまま置くファイル一式(ビルド不要)
  - `setup.*` … 導入手順と manifest.xml の作成
  - `config.js` … 全員共通のドメイン、添付忘れの警告に使う言葉
  - `commands.js` … 「送信」を押したときの処理(on-send / ItemSend)
  - `check.*` … チェック画面
  - `settings.*`、`settings-view.js` … ドメインの設定画面(リボンのボタンから開く)
  - `core.js` … 判定ロジック
- `documents/` … 開発資料(配信場所には出ない)
- `demo.html` … Outlookなしで試せる体験版(`npm run build` で作り直す)
- `test/` … `npm test`(Playwrightが必要)

`main` の `docs/` を更新すると、数分で配信場所に反映されます。
別の場所に移すときは、`docs/` の中身を置き、そこで `setup.html` を開いてmanifest.xmlを作り直してください。
全職員に共通のドメインは、`setup.html` で入力すると manifest.xml のURL(`?domains=…`)に入ります。リポジトリには載せません。
