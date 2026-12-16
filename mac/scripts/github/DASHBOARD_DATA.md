# ダッシュボードのデータを GitHub に置く（JSONBin の置き換え）

ダッシュボードのメール・予定・AI設定は、JSONBin をやめて、ダッシュボードの保存先リポジトリ
（設定 > データ > GitHub。`data` リポジトリ）に置きます。

```
data リポジトリ
└── dashboard/                 ← ダッシュボードの保存フォルダ（state.enc.json と同じ所）
    ├── mail/mail.enc.json     ← メールカード（アカウントの "name": "mail"）
    ├── schedule/schedule.enc.json
    └── ai/ai-settings.enc.json ← AI設定（カードの設定画面から保存）
```

フォルダ名（`mail` `schedule` `ai`）は、ダッシュボードで決めた名前です。
メール・予定はアカウントの `name`（無ければ `id`）、AI設定はカードの「AI設定の名前」。

## Mac 側（メール・予定）

1. ダッシュボードの GitHub 接続と**同じパスフレーズ**を 1 行だけ書いたファイルを作る

   ```
   mkdir -p ~/.config/github_aes_sync
   printf '%s' 'ダッシュボードのパスフレーズ' > ~/.config/github_aes_sync/dashboard.pass
   chmod 600 ~/.config/github_aes_sync/dashboard.pass
   ```

2. `config/dashboard-mail.json` と `config/dashboard-schedule.json` の `source_folder` /
   `repository_root`（data リポジトリの clone 先）を確かめ、`"enabled": true` にする
3. 試す: `python3 github_aes_sync.py --config config/dashboard-mail.json --dry-run`
4. 動いたら、これまでの `jsonbin/jsonbin_sync.py`（mail / schedule）の定期実行を止める

## ダッシュボード側

- メール・予定のアカウントを `{ "id": "mail", "provider": "github" }` のように書く
  （以前の `"provider": "jsonbin"` もそのまま GitHub から読みます。`binId`/`apiKey` は不要）
- AI設定: 生成カード（clipgen）の設定で「この端末のAI設定をGitHubに保存」を一度押す
