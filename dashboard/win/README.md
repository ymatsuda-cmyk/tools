# DashboardBar（Windows版）

ダッシュボードを Windows の画面の端から出し入れするアプリです。Mac版（`dashboard/mac`）と同じ作りで、ダッシュボードを専用のウインドウ（WebView2）に埋め込んでいます。

動きは CopyTank と同じです。ふだんは画面の端に半透明のタブだけが出ています。タブをクリックすると、ダッシュボードがタブごと滑り出て、他のウインドウの上に重なります。マウスが離れると引っ込みます。

- python.exe・pywebview・Edge WebView2 だけで動くので、スマートアプリコントロール（SAC）をオンにしたまま使えます
- 以前の版（`win/tools/DashboardBarPy`、Edge のアプリウインドウを動かす方式）とは別のアプリです

## 必要なもの
- Python 3.10 以降（python.org 版。`py` コマンドが使えること）
- pywebview：PowerShell で `py -m pip install pywebview`
- Edge WebView2 ランタイム（Windows 11 には最初から入っています）

## 起動
```powershell
cd <tools をクローンした場所>\dashboard\win
pyw dashboard_bar.py
```
`pyw` はコンソールを出さずに起動します。エラーを画面で見たいときは `py dashboard_bar.py` で起動してください。
タスクトレイにアイコンが出て、画面の左端にタブが出れば起動しています。

### 以前の版から乗り換える場合
1. 以前の版（`win/tools/DashboardBarPy`）をトレイのメニューから終了します
2. 新しい版を起動し、設定画面で「Windows の起動時に自動で起動する」をオンにします（以前の版の自動起動は、この操作で新しい版に置き換わります）

### デスクトップにショートカットを作る（任意）
PowerShell で `dashboard\win` に移動してから実行します。
```powershell
$s = (New-Object -ComObject WScript.Shell).CreateShortcut("$env:USERPROFILE\Desktop\DashboardBar.lnk")
$s.TargetPath = (Get-Command pyw).Source
$s.Arguments = '"' + (Resolve-Path .\dashboard_bar.py) + '"'
$s.WorkingDirectory = (Resolve-Path .).Path
$s.IconLocation = "$env:LOCALAPPDATA\DashboardBar\dashboard_bar.ico"
$s.Save()
```

## 使い方
| 操作 | 内容 |
|---|---|
| 画面の端の半透明のタブをクリック | ダッシュボードがタブごとスライドして開く。開いている間タブはダッシュボードの縁にくっつき、もう一度クリックで閉じる |
| タブにマウスを 0.4 秒乗せる | 開く（設定でオフにできます） |
| マウスをダッシュボードの外へ出す | 0.5 秒ほどで引っ込む（固定表示のときは出したまま） |
| Ctrl + Alt + D | 表示／非表示（Mac版の ⌃⌥D と同じ） |
| タブを上下にドラッグ | タブの位置を変える（位置は保存されます） |
| ダッシュボードの内側の縁を左右にドラッグ | 幅を変える（縁の上にマウスを置くと左右矢印になります。幅は保存されます） |
| タブを右クリック／トレイのアイコン | 表示・固定表示・再読み込み・設定・終了 |

- ダッシュボードの中で別のタブで開くリンクは、既定のブラウザで開きます
- exe の起動やメールを開く `dashrun://` のリンクは、Windows に登録された dashrun ハンドラへ渡します（`dashboard/dashrun` の登録が必要なのは以前と同じです）
- ダッシュボードのログイン状態や、GitHub 保存のパスフレーズなど localStorage に入る設定は、このアプリの中に残ります（Edge とは別なので、最初の 1 回は設定が要ります。ダッシュボードの「設定」→「データ」で、他の端末から出したコードを入力してください）

## 設定
トレイかタブの右クリックメニューの「設定…」から開きます。変更はその場で反映されます。
- **ダッシュボード**：URL（`?sidebar=1` は自動で付きます）
- **サイドバー**：左右の位置、幅、固定表示
- **画面の端からの開き方**：タブを常に表示／端に置いたらすぐ開く／使わない（Ctrl+Alt+D だけ）、タブにマウスを乗せたら開くか、タブの濃さ
- **一般**：Windows の起動時に自動で起動する

## データの保存場所
`%LOCALAPPDATA%\DashboardBar\`（メニューの「ログと設定のフォルダを開く」で開けます）

| ファイル | 内容 |
|---|---|
| `settings.json` | 設定 |
| `dashboard_bar.log` | ログ（うまく動かないときはこの最後のほうを見せてください） |
| `webview\` | ダッシュボードの保存データ（localStorage・ログイン状態） |

## 困ったとき
| 症状 | 対処 |
|---|---|
| 起動しない | `py dashboard_bar.py` で起動して、出たエラーを確認します。`pywebview が入っていません` と出たら `py -m pip install pywebview` |
| タブが見えない | タブは薄く表示されます。画面の左端・縦の真ん中あたりにマウスを寄せると濃くなります。Ctrl+Alt+D でも開けます |
| 2 回目の起動で何も起きない | すでに起動しているときは、新しく起動せずに今のダッシュボードを開きます |
