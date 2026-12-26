# claude-board — Claude指示ボード

iPad の左側に置き、右側の Claude アプリへ指示を出すためのページです。`index.html` 1つで動きます。

| 開く場所 | ランチャー | AI進行中（作業の状態） |
|---|---|---|
| GitHub Pages | 使える | 接続を設定した端末にだけ表示する |
| [Claude 上のボード](https://claude.ai/artifact/2dMHxDvrkbr5u6azQBfYhb) | 使える | 表示する（本人だけが見られる） |

## 状態のデータをここに置かない
このリポジトリは公開なので、作業名や状況はコミットしません。状態は Artifact のデータベース（`tasks`）と非公開リポジトリにあり、Claude が作業の節目に書き込みます。

ページから会話の一覧は読めないため、ランチャーで開く指示文の末尾に「ボードへの記録」を付け、始めた会話が自分の状態を書きます（`index.html` の `rec`）。

## GitHub Pages で状態を見る（任意）
状態用の**非公開**リポジトリの `tasks/<会話のID>.json` を、端末に入れたトークンで読みます。「AI進行中」→「この端末を設定する」から設定します。

1. 状態だけを入れる非公開リポジトリを用意する（ほかの用途と兼ねない）
2. GitHub の Settings → Developer settings → Fine-grained tokens でトークンを作る。対象はそのリポジトリ1つ、権限は Contents の Read-only だけ、期限を付ける
3. 設定画面にトークンを入れる（リポジトリ名は入力済み）

- トークンは端末の localStorage だけに保存します。コードにもこのリポジトリにも書きません
- localStorage は `github.io` の同じアドレスにあるほかのページからも読めます。漏れても状態を読まれるだけで済むよう、トークンに上の権限より広いものを付けないでください
- 端末をなくしたときは、GitHub でトークンを削除すれば読めなくなります
- 会話は、Claude 上のボードと非公開リポジトリ（`index.html` の `DATA`）の両方に状態を書きます
- Dock やホーム画面に追加したものは、Safari とは保存場所が別です。追加したアプリの中で設定します

ファイルの項目: `title`, `place`, `state`（`working` / `you` / `done`）, `now`, `model`, `url`, `at`（UTC の ISO 時刻）。`step` と `total` は任意

## 開き方
- パソコン: 「アプリで開く」は `claude://code/new` で Claude デスクトップアプリの新しい画面を、「ブラウザで開く」は別のタブを開きます。アプリのリンクでは実行場所（Cloud / Local）を指定できないため、送信前に確認します
- iPad / iPhone: 「アプリで開く」は `claude://code/new`（カードは `claude://code/<会話のID>`）で Claude アプリに切り替えます。claude.ai 上のページから claude.ai へのリンクは iOS がアプリに渡さず、同じ画面で開くためです。うまく開かないときは「ブラウザで開く」を使います
- `open.html`: Claude 上のボードからアプリを開くための中継ページです。Claude の画面の中では `claude://` が止められるため、GitHub Pages を経由します。会話のIDか指示文を `#` の後ろで受け取ります。`#` の後ろはサーバーに送られません。作業名や状況は渡しません

## ボタンを増やすとき
`index.html` の `jobs` に `["名前","説明","Claude への指示文"]` を1行足します。指示文も公開されるため、社名や個人名は書きません。

## 公開し直すとき
`index.html` を直したら、Claude のチャットで同じ Artifact（上の URL）にも反映します。
