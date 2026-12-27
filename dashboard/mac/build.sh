#!/bin/bash
# DashboardBar（Mac版）をビルドして .app にする
#   ./build.sh          … build/DashboardBar.app を作る
#   ./build.sh install  … 作ったあと /Applications に入れて起動する
# 署名に自分の証明書を使う場合: SIGN_ID="DashboardBar Dev" ./build.sh install
set -euo pipefail
cd "$(dirname "$0")"

APP=DashboardBar
OUT="build/$APP.app"

swift build -c release
BIN="$(swift build -c release --show-bin-path)/$APP"

rm -rf "$OUT"
mkdir -p "$OUT/Contents/MacOS" "$OUT/Contents/Resources"
cp "$BIN" "$OUT/Contents/MacOS/$APP"
cp Info.plist "$OUT/Contents/Info.plist"
# アイコン（Mac の iconutil で Icon/AppIcon.iconset から作る。失敗してもアイコンなしで続ける）
if command -v iconutil >/dev/null && [ -d Icon/AppIcon.iconset ]; then
    iconutil -c icns Icon/AppIcon.iconset -o "$OUT/Contents/Resources/AppIcon.icns" 2>/dev/null || true
fi
codesign --force --deep --sign "${SIGN_ID:--}" "$OUT"
echo "できました: $OUT"

if [ "${1:-}" = "install" ]; then
    pkill -x "$APP" 2>/dev/null || true
    sleep 0.5
    rm -rf "/Applications/$APP.app"
    cp -R "$OUT" /Applications/
    touch "/Applications/$APP.app"   # Finder・Dock のアイコン表示を更新
    open "/Applications/$APP.app"
    echo "/Applications/$APP.app に入れて起動しました"
fi
