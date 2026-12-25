# アドインの仕組みと通信

## 1. 要点

- メールの宛先、件名、本文、添付ファイルは、**GitHubには送られません**。確認は職員のパソコンのOutlookの中で行います。
- GitHub Pagesは、画面とプログラムのファイルを配るだけです。サーバー側の処理もデータベースもありません。
- 全職員に共通のドメインをmanifestに書いた場合だけ、**そのドメイン名がURLの一部としてGitHubに送られます**。
- Pagesのファイルを書き換えられる人は、アドインの動きを変えられます。GitHubアカウントの管理が、安全を保つうえで最も重要です。

## 2. 登場するもの

```mermaid
flowchart TB
  subgraph PC[職員のパソコン]
    subgraph OL[新しいOutlook]
      M[作成中のメール]
      C[送信時の処理<br>commands.html]
      K[チェック画面<br>check.html]
      S[設定画面<br>settings.html]
    end
  end
  GH[GitHub Pages<br>画面とプログラム]
  MS[Microsoftの配信サーバー<br>共通部品 office.js]
  EX[Exchange Online<br>メールボックス]
  GH -->|HTML・JS・CSS・画像| OL
  MS -->|office.js| OL
  M -->|宛先・件名・本文・添付の名前| C
  C <-->|画面どうしの受け渡し| K
  S -->|登録ドメインを保存| EX
  M <-->|Outlook本来の通信| EX
```

| もの | 役割 |
|---|---|
| manifest.xml | Outlookに登録するファイル。アドインの名前、ボタン、開くURL、求める権限が書いてある。プログラムは入っていない |
| GitHub Pages | manifest.xml に書かれたURLの先。`docs/` のファイルをそのまま配る |
| office.js | アドインがOutlookとやり取りするための、Microsoftの共通部品 |
| Exchange Online | 職員のメールボックス。登録したドメインもここに保存される |

## 3. 送信を押してからの流れ

```mermaid
sequenceDiagram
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
| Pagesの停止 | つながらないと、Outlookが送信を止めることがある | 本格運用の前に、役場が管理する配信場所への移行を検討する |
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
