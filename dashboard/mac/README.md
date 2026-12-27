# DashboardBar（Mac版）

ダッシュボードを Mac の画面の端から出し入れするアプリです。動きは CopyTank と同じで、ふだんは画面の端に半透明のタブだけが出ています。タブをクリックすると、ダッシュボードがタブごと滑り出て、他のウインドウの上に重なります。マウスが離れると引っ込みます。

Windows 版は `win/tools/DashboardBarPy` にあります。

## 必要なもの
- macOS 13（Ventura）以降
- Xcode、または Command Line Tools（`xcode-select --install`）

## ビルドとインストール
```bash
cd dashboard/mac
./build.sh install
```
`build/DashboardBar.app` を作り、`/Applications` に入れて起動します。`./build.sh` だけなら作るだけです。
メニューバーにサイドバーのアイコンが出れば起動しています（Dock には出ません）。

> 署名は自己署名（`-`）です。ビルドし直すと「ログイン時に起動」が外れることがあります。毎回が面倒なら、キーチェーンアクセスで自己署名のコード署名証明書（例：「DashboardBar Dev」）を作り、`SIGN_ID="DashboardBar Dev" ./build.sh install` でビルドしてください。

## 使い方
| 操作 | 内容 |
|---|---|
| 画面の端の半透明のタブをクリック | ダッシュボードがタブごとスライドして開く。開いている間タブはダッシュボードの縁にくっつき、もう一度クリックで閉じる |
| タブにマウスを 0.4 秒乗せる | 開く（設定でオフにできます） |
| マウスをダッシュボードの外へ出す | 0.5 秒ほどで引っ込む（固定表示のときは出したまま） |
| ⌃⌥D（設定で変更可） | 表示／非表示（Windows 版の Ctrl+Alt+D と同じ） |
| タブを上下にドラッグ | タブの位置を変える（位置は保存されます） |
| ダッシュボードの内側の縁を左右にドラッグ | 幅を変える（幅は保存されます） |
| タブを右クリック／メニューバーのアイコン | 表示・固定表示・再読み込み・設定・終了 |
| Esc | 閉じる |
| ⌘R | 再読み込み |

- ダッシュボードの中のリンクで、別のタブで開くもの（メールなど）は既定のブラウザで開きます
- `mailto:` などのリンクは Mac の既定のアプリに渡します
- ダッシュボードのログイン状態や、GitHub 保存のパスフレーズなど localStorage に入る設定は、このアプリの中に残ります（Safari や Chrome とは別なので、最初の 1 回は設定が要ります。DeviceLink のコードや QR で取り込めます）

## 設定
メニューの「設定…」から開きます。
- **表示**：ダッシュボードの URL、左右の位置、幅、固定表示、画面の端からの開き方（タブを常に表示／端に置いたらすぐ開く／使わない）、タブにマウスを乗せたら開くか、タブの濃さ
- **一般**：表示／非表示のショートカット、ログイン時に起動

URL には `?sidebar=1` が自動で付きます（ダッシュボード側でスクロールバーを隠す合図。Windows 版と同じ）。

設定は `defaults read local.matsuda.DashboardBar` で確認できます。

## ファイル構成
```
dashboard/mac/
  Package.swift
  Info.plist
  build.sh                 ビルドと /Applications への配置
  Icon/                    アイコン（AppIcon.iconset から build.sh が .icns を作る）
  Sources/DashboardBar/
    main.swift             アプリ起動・メニューバー・設定ウインドウ
    Prefs.swift            設定のキーと既定値
    HotKey.swift           全体ショートカット
    SidebarController.swift サイドバーの表示制御・幅の変更・Web の受け口（リンク・ダイアログ）
    EdgeTab.swift          画面の端の半透明のタブ（CopyTank と同じもの）
    SettingsView.swift     設定画面
```
