# アドインの仕組みと通信

## 1. 要点

- メールの宛先、件名、本文、添付ファイルは、**GitHubには送られません**。確認は職員のパソコンのOutlookの中で行います。
- GitHub Pagesは、画面とプログラムのファイルを配るだけです。サーバー側の処理もデータベースもありません。
- 全職員に共通のドメインをmanifestに書いた場合だけ、**そのドメイン名がURLの一部としてGitHubに送られます**。
- Pagesのファイルを書き換えられる人は、アドインの動きを変えられます。GitHubアカウントの管理が、安全を保つうえで最も重要です。

## 2. 登場するもの

### 何がどこにあるか

| 記号 | もの | 場所 | 役割 |
|---|---|---|---|
| A | 導入ページ | GitHub Pages | manifest.xml を作るページ。`setup.html` |
| B | manifest.xml | 管理者が保管し、Outlookに登録 | アドインの名前、ボタン、開くURL、求める権限を書いた登録用ファイル。プログラムは入っていない |
| C | アドイン本体 | GitHub Pages | チェック画面などのプログラム。`docs/` のファイルをそのまま配る |
| D | office.js | Microsoftの配信サーバー | アドインがOutlookとやり取りするための、Microsoftの共通部品 |
| E | Outlook | 職員のパソコン | メールを作る場所。アドインもこの中で動く |
| F | Exchange Online | Microsoft 365 | 職員のメールボックス。個人で登録したドメインもここに保存される |

### 図の見方

**①から順に、番号どおりに見てください。** 矢印は、データが動く向きです。①〜③は導入するときに1回だけ、④〜⑨は送信のたびに、⑩〜⑪は設定を変えるときに起きます。

### 図1 導入するとき(1回だけ)

```mermaid
flowchart LR
  A["A 導入ページ<br>(GitHub Pages)"] -->|"① manifest.xml を作る"| M["管理者"]
  M -->|"② manifest.xml を登録"| T["Microsoft 365<br>管理センター"]
  T -->|"③ 職員に配布"| E["E 職員のOutlook"]
```

| 番号 | 起きること |
|---|---|
| ① | 管理者が導入ページで B の manifest.xml を作り、ダウンロードする |
| ② | 管理センターに登録する |
| ③ | 職員のOutlookに、アドインの名前と「本体はこのURLにある」という案内が届く。本体はまだ届かない |

### 図2 送信するとき(毎回)

```mermaid
flowchart TB
  C["C アドイン本体<br>(GitHub Pages)"] -->|"④ プログラムを<br>取り寄せる"| P
  D["D office.js<br>(Microsoft)"] -->|"⑤ 共通部品を<br>取り寄せる"| P
  subgraph E["E 職員のOutlookの中"]
    W["作成中のメール"] -->|"⑥ 宛先・件名・本文・<br>添付の名前を読む"| P["送信時の処理<br>commands.html"]
    P -->|"⑦ 読んだ内容を渡す"| K["チェック画面<br>check.html"]
    K -->|"⑧ 送ってよいかを返す"| P
  end
  P -->|"⑨ 許可したら、Outlookが送信する"| F["F Exchange Online"]
```

| 番号 | 起きること | メールの内容が含まれるか |
|---|---|---|
| ④ | 「送信」を押すと、Outlookが本体を取り寄せる。一度取り寄せたものは、しばらくパソコンに残る | 含まれない |
| ⑤ | 同じように、Microsoftの共通部品を取り寄せる | 含まれない |
| ⑥ | 送信時の処理が、作成中のメールを読む | 含まれる(Outlookの中だけ) |
| ⑦ | チェック画面に渡して表示する | 含まれる(Outlookの中だけ) |
| ⑧ | 職員の「送信する」か「キャンセル」を返す | 含まれない |
| ⑨ | 「送信する」なら、Outlookがいつもどおりメールを送る | 含まれる(ふだんのメール送信と同じ) |

**④と⑤は「取り寄せる」向きだけです。** メールの内容がGitHubに向かう矢印はありません。

### 図3 設定を変えるとき

```mermaid
flowchart LR
  F["F Exchange Online"] -->|"⑩ 登録済みのドメインを読む"| S["設定画面<br>settings.html<br>(E Outlookの中)"]
  S -->|"⑪ 追加・削除した結果を保存"| F
```

設定画面のプログラムも、④⑤と同じように取り寄せます。

## 3. 送信を押してからの流れ

図2の④〜⑨を、時間の順に細かく書いたものです。上から下へ見てください。番号は図2とは別に、上から順に付けています。関数の名前まで書いた流れは[機能一覧の処理フロー](features.md#6-処理フロー)にあります。

```mermaid
sequenceDiagram
  autonumber
  actor U as 職員
  participant O as Outlook
  participant C as 送信時の処理<br>(commands.js)
  participant P as GitHub Pages
  participant K as チェック画面<br>(check.js)
  U->>O: 送信を押す
  O->>O: 送信を止める
  O->>P: commands.html などを取り寄せる
  P-->>O: 画面とプログラム
  O->>C: ItemSend(送信の通知)
  par 同時に進める
    C->>O: メールの内容を読む
    O-->>C: 宛先・件名・本文・添付の名前と大きさ
  and
    C->>K: チェック画面を開く
    K->>P: check.html などを取り寄せる
    P-->>K: 画面とプログラム
  end
  K->>C: 準備ができた
  C->>K: メールの内容(Outlookの中で渡す)
  U->>K: チェックして「送信する」
  K->>C: 送信してよい
  C->>O: もう一度読んで、変わっていないか照合
  alt 変わっていない
    C->>O: 送信を許可
    O->>O: いつもどおり送信
  else 変わっていた
    C->>K: 新しい内容と、変わった項目
  end
```

「キャンセル」を押したときは、送信を許可しない結果をOutlookに返し、メール作成に戻ります。
一度取り寄せたファイルはブラウザの部品がしばらく保存するので、毎回すべてを取り寄せるわけではありません。

## 4. どこへ何が送られるか

| 送り先 | 送られるもの | 送られないもの |
|---|---|---|
| GitHub Pages(`okuni-yoshinori.github.io`) | ファイルの取り寄せ要求。接続元のIPアドレス、ブラウザの種類、Outlookが付ける環境情報(種類や版、言語など)、manifestに書いた共通ドメイン | メールの宛先・件名・本文・添付、個人で登録したドメイン |
| Microsoftの配信サーバー(`appsforoffice.microsoft.com`) | office.jsの取り寄せ要求(IPアドレス、ブラウザの種類など) | このアドインからメールの内容を送ることはない |
| Exchange Online | 個人で登録したドメイン(設定を保存したとき)。メール本体はOutlookが本来の動きとして送受信する | — |

補足:

- GitHubは、Pagesを開いた人のIPアドレスを安全のために記録・保存すると[説明しています](https://docs.github.com/en/pages/getting-started-with-github-pages/what-is-github-pages)。GitHubからは「役場の回線からアドインが使われた」ことと、おおよその時刻や回数が分かり得ます。
- office.jsには、Microsoftが利用状況を集める仕組みが含まれています。何が送られるかはMicrosoftの仕様によるもので、このアドインでは変えられません。
- 通信はすべてHTTPSです。
- このアドインのプログラムに、外部へデータを送る処理(`fetch`、`XMLHttpRequest`、`sendBeacon`、`WebSocket`)はありません。`docs/` を検索すると確かめられます。通信先が上の2か所だけであることは、自動テストでも確かめています。

## 5. 画面どうしの受け渡し

チェック画面は、Outlookの決まりでメールを直接読めません。そのため、送信時の処理が読み取り、office.jsの機能で渡します。どちらもOutlookの中で動き、Pagesを通りません。

| 向き | 中身 |
|---|---|
| チェック画面 → 送信時の処理 | `ready`(準備完了)、`send`(送信する)、`cancel`(取り消し)のどれか |
| 送信時の処理 → チェック画面 | 差出人、宛先、件名、種別、添付の名前・大きさ・種類、本文(5万文字まで)、警告、登録ドメイン、変わった項目名 |

添付ファイルの**中身**は読みません。読むのは名前、大きさ、種類だけです。

確認中の変更は、表示したときの内容と、「送信する」を押したときの内容を項目ごとに比べて見つけます。比べるための控えは、画面を閉じると消えます。

## 6. 保存されるもの

| 保存先 | 内容 | 消し方 |
|---|---|---|
| 職員のメールボックス(`roamingSettings`、上限32KB) | 個人で登録したドメイン | 設定画面で削除する |
| 職員のパソコン(ブラウザの部品の保存領域) | 前回チェック画面が開くまでの時間。メールの内容は含まない | ブラウザの部品のデータを消す |
| manifest.xml | 全職員に共通のドメイン、提供者名 | 作り直して登録し直す |

確認の記録(だれが何を確認して送ったか)は、どこにも残しません。

## 7. 権限

manifestで求める権限は `ReadWriteItem` です。

- できること: 開いているメールの読み取りと変更。
- できないこと: メールボックスのほかのメールを読むこと、アドインが新しいメールを送ること。

このアドインはメールの内容を変更しません。書き込むのは、送信を止めた理由の表示と、登録ドメインの設定だけです。

## 8. 気をつける点

| 点 | 内容 | 対策 |
|---|---|---|
| Pagesのファイルの改ざん | `main` に変更を入れられる人は、メールを読むアドインの動きを変えられる。manifestを配り直さなくても全員に反映される | GitHubの2段階認証、`main` の保護、共同編集者を最小限にする |
| Pagesの停止 | つながらないと、Outlookが送信を止めることがある | 本格運用の前に、別の配信場所への移行を検討する。[配置場所の検討資料](hosting.pptx)を参照 |
| リポジトリの公開 | プログラムと資料はだれでも読める | 役場名、実際のドメイン、パスワードなどを書かない |
| Microsoftの方針 | いまの方式(on-send)より、新しいSmart Alertsが推奨されている。ただし、Smart Alertsでは送信直後に自前のチェック画面を直接開けない | Microsoftの発表を年に1回は確かめる |
| 利用規約 | Pagesには月100GBの目安と、商用サイトなどの禁止がある | 全職員に広げる前に[制限のページ](https://docs.github.com/en/pages/getting-started-with-github-pages/github-pages-limits)を確認する |

役場のネットワークで接続先を制限している場合は、次の2つを許可してください。

- `https://okuni-yoshinori.github.io`
- `https://appsforoffice.microsoft.com`

## 9. 参考にした公式資料

- [on-send機能](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/outlook-on-send-addins)
- [アドインの権限](https://learn.microsoft.com/en-us/office/dev/add-ins/outlook/understanding-outlook-add-in-permissions)
- [roamingSettings](https://learn.microsoft.com/en-us/javascript/api/outlook/office.roamingsettings)
- [ダイアログ](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/dialog-api-in-office-add-ins)
