# 機能一覧

画面の形は[画面一覧](screens.md)、エラーのときの動きは[エラー処理](errors.md)にあります。

## 1. 送信前の確認

| 機能 | 動き |
|---|---|
| 送信の一時停止 | 「送信」を押すと送信を止め、チェック画面を直接開く |
| 宛先の確認 | TO、CC、BCCを1件ずつ確認する。登録ドメインの宛先は最初からチェック済み |
| 配布リストの注意 | 配布リストには「含まれる宛先はここに表示されません」と出す |
| 添付ファイルの確認 | ファイル名と大きさを1件ずつ出す。最初は必ず未チェック。本文に埋め込まれた画像は出さない |
| メール情報の表示 | 差出人、件名、種別、本文を出す。本文は先頭の5万文字まで |
| 送信の条件 | 警告を含むすべての項目にチェックが付くまで「送信する」を押せない。宛先が0件のときも押せない |
| 送信直前の照合 | 「送信する」を押したときにメールを読み直し、表示した内容と違えば送らずに再確認を求める |
| 取り消し | 「キャンセル」か「×」で送信をやめ、メール作成に戻る |

## 2. 警告

| 警告 | 出る条件 |
|---|---|
| 添付を忘れていませんか | 添付が0件で、本文か件名が下の「添付忘れの判定」に当てはまる |
| 添付されていないファイルがあります | 添付が1件以上あり、本文か件名に書かれたファイル名が添付の中にない |
| 宛先が多すぎて全部は表示できません | TO、CC、BCCのどれかが1,000件以上ある(Outlookが一度に渡せる上限) |

## 3. 添付忘れの判定

添付が0件のとき、次のどれかに当てはまると警告します。

1. 「添付」「別添」「別紙」「同封」「attach」などの言葉がある。
2. 書類を表す言葉と、渡す言い方が同じ文にそろっている。例: 「資料をお送りします」「見積書をご査収ください」
3. 「名簿.xlsx」のようなファイル名が書かれている。

次のものは判定から外します。

- 返信や転送で引用された、過去のメール(1〜3すべて)
- 「資料をお送りください」のような、相手への依頼(2)
- 「後日」「別途」「郵送」「持参」など、このメールでは渡さない文(2)
- 「先ほどお送りした資料をご確認ください」のような、受け渡し済みの書類(2)
- 「〇〇.pdfを受け取りました」のような、受け取ったファイル(3)
- SharePointやOneDriveなどの共有リンクがあるメール(2と3)

言葉の一覧は `docs/config.js` の `attachmentWords`(1)と `documentWords`(2)で変えられます。文の形で判断するため、見逃しや余計な警告は残ります。

## 4. ドメインの登録

| 種類 | 設定するタイミング | 設定する場所 | 設定する人 | 効く範囲 | 反映の目安 |
|---|---|---|---|---|---|
| 個人のドメイン | いつでも。よく送る相手が増えたとき | 設定画面 | 職員 | 本人だけ | 次に作るメールから |
| 共通のドメイン(manifest) | 導入するとき。共通のドメインを変えるときは作り直し | 導入ページで manifest.xml を作るとき | 管理者 | 配布した全員 | 最大72時間 |
| 共通のドメイン(config.js) | 配信ファイルを更新するとき | `docs/config.js` の `commonDomains` | 開発・運用担当 | 全員。公開リポジトリに載るので、いまは空にしている | 10分ほど |

- `example.jp` は、`@example.jp` だけに一致します。`@sub.example.jp` には一致しません。
- `*.example.jp` は、`@sub.example.jp` のようなサブドメインだけに一致します。
- 共通のドメイン(manifest)は、実際のOutlookで効くかをまだ確認していません。設定画面に「全員共通」と出れば効いています。

## 5. 対象と対象外

| 環境・種類 | 動き |
|---|---|
| 新しいOutlook for Windows | 対象 |
| Outlook on the web | 対象(実機では未確認) |
| classic Outlook for Windows | 確認せずに送信を通す(OutlookOkanと重ならないようにするため) |
| 会議の招待 | 確認せずに送信を通す |
| スマートフォンのOutlook | 対象外。チェック画面は出ない |

## 6. 処理フロー

JavaScriptの関数のレベルで書いています。`ファイル名: 関数名()` の形で、実際のコードと対応しています。エラーのときの分かれ道は[エラー処理](errors.md)にまとめ、ここでは主な流れだけを書きます。

| No. | フロー | きっかけ | 主なファイル |
|---|---|---|---|
| 6.1 | manifest.xml の生成 | 導入ページのボタンを押す | `setup.js`、`manifest-template.js` |
| 6.2 | 送信を押してからチェック画面を描くまで | Outlookの「送信」を押す | `commands.js`、`core.js`、`check.js` |
| 6.3 | チェックの付け外し | チェック画面で項目を押す | `check.js` |
| 6.4 | チェック後に「送信する」を押したとき | チェック画面の「送信する」を押す | `check.js`、`commands.js` |
| 6.5 | 取り消し | 「キャンセル」か「×」を押す | `check.js`、`commands.js` |
| 6.6 | 設定画面の表示と保存 | 「M-Amaの設定」を押す | `settings.js`、`settings-view.js` |
| 6.7 | 添付忘れの判定 | 6.2と6.4の途中で呼ばれる | `core.js` |

### 6.1 manifest.xml の生成

すべてブラウザの中で行い、入力した内容はどこにも送りません。

```mermaid
flowchart TB
  A["「manifest.xml をダウンロード」を押す<br>setup.js: click の処理"] --> B["入力されたドメインを読み取る<br>core.js: parseDomains()"]
  B --> C{読み取れない<br>ドメインがあるか}
  C -->|ある| D["画面に出して終わる<br>#domain-err"]
  C -->|ない| E["日時から版番号を作る<br>setup.js: versionOf()"]
  E --> F["ひな形に、配信場所のURL・提供者名・<br>共通ドメイン・版番号を入れる<br>manifest-template.js: buildManifest()"]
  F --> G["ファイルとして保存させる<br>setup.js: download()"]
```

- `parseDomains()` は、全角を半角にし、`@` より前を取り除き、重複を消します。
- `buildManifest()` は、共通ドメインを `commands.html?domains=…` と `settings.html?domains=…` のように、URLの後ろに付けます。
- 版番号は `1.2.(2026年1月1日からの日数).(その日の0時からの分)` です。作り直すたびに大きくなります。

### 6.2 送信を押してからチェック画面を描くまで

```mermaid
sequenceDiagram
  autonumber
  participant O as Outlook
  participant C as commands.js
  participant R as core.js
  participant K as check.js
  O->>C: onItemSend(event)
  C->>C: isTarget() 対象か調べる
  Note over C: 会議の招待とclassic Outlookは<br>ここで finish(true) を呼び、そのまま送信
  par メールの先読み
    C->>R: readFirst() から readAll()、readMail()
    R->>O: getAsync などを7つ同時に呼ぶ
    O-->>R: 差出人・宛先・件名・添付・本文
    R-->>C: メールの内容と控え(snapshot)
  and 画面を開く
    C->>O: openDialog() から displayDialogAsync()
    O->>K: check.html を開く
    K->>K: Office.onReady() 受け取りの準備
  end
  K->>C: tell("ready")
  C->>C: onReady() 先読みの結果を使う
  C->>R: buildMessage() から commonDomains()、findAttachmentMention() など
  R-->>C: 登録ドメインと警告の内容
  C->>K: show() から messageChild()
  K->>K: onParentMessage() から render()
  C->>C: saveTimes() かかった時間を残す
```

`render()` の中では、次の順に描きます。

| 順 | 関数 | 描くもの |
|---|---|---|
| 1 | `buildWarnings()` | 添付忘れなどの警告 |
| 2 | `recipientSection()` → `recipientItem()` | TO、CC、BCC。`isRegistered()` で登録ドメインかを調べ、未登録を上に並べる |
| 3 | `listSection()` → `attachmentItem()` | 添付ファイル |
| 4 | `renderMailInfo()` | 差出人、件名、種別、本文 |
| 5 | `updateCounts()` | 残りの件数と、「送信する」を押せるかどうか |

### 6.3 チェックの付け外し

1. `checkRow()` で作ったチェックボックスが変わる。
2. 変わった状態を `manual` に覚える。メールが変わって描き直しても、同じ項目のチェックは残る。
3. `updateCounts()` が、未チェックの数を数え直す。0件で、宛先が1件以上あれば「送信する」を押せるようにする。

### 6.4 チェック後に「送信する」を押したとき

```mermaid
sequenceDiagram
  autonumber
  participant K as check.js
  participant C as commands.js
  participant R as core.js
  participant O as Outlook
  K->>K: sending = true、updateCounts() 二度押しを防ぐ
  K->>C: tell("send")
  C->>C: onSend()
  C->>R: readAll() から readMail()、snapshot()
  R->>O: メールをもう一度読む
  O-->>R: いまの内容
  R-->>C: いまの控え
  C->>R: changedParts(表示した内容, いまの内容)
  alt 変わった項目がない
    C->>C: finish(true)
    C->>K: dialog.close() 画面を閉じる
    C->>O: event.completed({ allowEvent: true })
    O->>O: 送信する
  else 変わった項目がある
    C->>K: show(いまの内容, 変わった項目)
    K->>K: onParentMessage() お知らせを出して render()
  end
```

### 6.5 取り消し

| 操作 | 流れ |
|---|---|
| 「キャンセル」 | `check.js: tell("cancel")` → `commands.js: finish(false)` → 画面を閉じる → `event.completed({ allowEvent: false })` |
| 「×」 | Outlookが画面を閉じ、`DialogEventReceived`(番号12006)を知らせる → `finish(false)` → `event.completed({ allowEvent: false })` |

`finish()` は、何度呼ばれても最初の1回だけ結果を返します。

### 6.6 設定画面の表示と保存

```mermaid
flowchart TB
  A["settings.html を開く<br>settings.js: Office.onReady()"] --> B["個人のドメインを読む<br>roamingSettings.get()"]
  B --> C["共通のドメインを読む<br>core.js: commonDomains()"]
  C --> D["画面を組み立てる<br>settings-view.js: SendCheckSettings()"]
  D --> E["一覧を描く: draw()"]
  E --> F{操作}
  F -->|追加| G["入力を読み取る<br>core.js: parseDomains()"]
  F -->|削除| H["一覧から除く"]
  G --> I["update()"]
  H --> I
  I --> J["メールボックスに保存する<br>settings.js: save() から saveAsync()"]
  J --> E
```

### 6.7 添付忘れの判定

```mermaid
flowchart TB
  A["buildMessage()"] --> B{添付があるか}
  B -->|1件以上| C["findMissingFiles()<br>書かれたファイル名と添付を比べる"]
  B -->|0件| D["findAttachmentMention()"]
  D --> E["ownText()<br>引用された過去のメールを除く"]
  E --> F{「添付」などの<br>言葉があるか}
  F -->|ある| W[その文を警告に出す]
  F -->|ない| G{共有リンクが<br>あるか}
  G -->|ある| N[警告なし]
  G -->|ない| H["findSendPhrase()<br>「資料」+「お送りします」などを探す"]
  H -->|見つかった| W
  H -->|なし| I["findMissingFiles()<br>ファイル名が書かれているか"]
  I -->|見つかった| W
  I -->|なし| N
  C -->|添付にない名前がある| X[その名前を警告に出す]
  C -->|すべてある| N
```
