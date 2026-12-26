# claude-board — Claude指示ボード

iPad の左側に置き、右側の Claude アプリへ指示を出すためのページです。`index.html` 1つで動きます。

| 開く場所 | ランチャー | AI進行中（作業の状態） |
|---|---|---|
| GitHub Pages | 使える | 表示しない（Claude 上のボードへのリンクを出す） |
| [Claude 上のボード](https://claude.ai/artifact/2dMHxDvrkbr5u6azQBfYhb) | 使える | 表示する（本人だけが見られる） |

## 状態のデータをここに置かない
このリポジトリは公開なので、作業名や状況はコミットしません。状態は Artifact のデータベース（`tasks`）にあり、Claude が作業の節目に書き込みます。

ページから会話の一覧は読めないため、ランチャーで開く指示文の末尾に「ボードへの記録」を付け、始めた会話が自分の状態を書きます（`index.html` の `rec`）。

## 開き方
- パソコン: 「アプリで開く」は `claude://code/new` で Claude デスクトップアプリの新しい画面を、「ブラウザで開く」は別のタブを開きます。アプリのリンクでは実行場所（Cloud / Local）を指定できないため、送信前に確認します
- iPad / iPhone: 「アプリで開く」は `claude://code/new`（カードは `claude://code/<会話のID>`）で Claude アプリに切り替えます。claude.ai 上のページから claude.ai へのリンクは iOS がアプリに渡さず、同じ画面で開くためです。うまく開かないときは「ブラウザで開く」を使います

## ボタンを増やすとき
`index.html` の `jobs` に `["名前","説明","Claude への指示文"]` を1行足します。指示文も公開されるため、社名や個人名は書きません。

## 公開し直すとき
`index.html` を直したら、Claude のチャットで同じ Artifact（上の URL）にも反映します。
