#!/usr/bin/env python3
"""公式の Plaud CLI（@plaud-ai/cli）のログインを使って、録音の一覧と音声のURLを取る。

ブラウザからトークンをコピーする方法と違い、ブラウザのログアウトに左右されにくい。

  python3 plaud_official.py login 1    # アカウント1でログイン（ブラウザが開く）
  python3 plaud_official.py check 1    # 取れるか確かめ、問題なければ取り込みで使うようにする
  python3 plaud_official.py off 1      # 使うのをやめて、元の方法（.env のトークン）に戻す

CLI はログインとトークンの更新だけに使う。一覧は CLI に JSON 出力が無いので、CLI と同じ公式の窓口から直接読む。
CLI は1アカウントしか覚えられないので、アカウントごとに HOME を分ける（~/.plaud_cli/account1 など）。
"""
import json
import os
import shutil
import subprocess
import sys
import time
from datetime import datetime, timezone
from pathlib import Path

import requests

API = "https://platform.plaud.ai/developer/api/open/third-party"
ROOT = Path(os.environ.get("PLAUD_CLI_ROOT") or Path.home() / ".plaud_cli")
BIN_DIRS = ["/opt/homebrew/bin", "/usr/local/bin", str(Path.home() / ".npm-global/bin")]


class OfficialError(Exception):
    pass


def home(name):
    return ROOT / name


def enabled(name):
    return (home(name) / "enabled").exists()


def find_cli():
    path = os.pathsep.join([os.environ.get("PATH", ""), *BIN_DIRS])
    return shutil.which("plaud", path=path)


def run_cli(name, *args, quiet=False):
    cli = find_cli()
    if not cli:
        raise OfficialError("plaud コマンドが見つかりません。npm install -g @plaud-ai/cli を実行してください")
    env = dict(os.environ, HOME=str(home(name)), PLAUD_TELEMETRY_DISABLED="1", PLAUD_NO_UPDATE_NOTIFIER="1")
    # launchd から動かしたときも node が見つかるようにする
    env["PATH"] = os.pathsep.join([str(Path(cli).parent), env.get("PATH", ""), *BIN_DIRS])
    out = {"stdout": subprocess.DEVNULL, "stderr": subprocess.DEVNULL} if quiet else {}
    return subprocess.run([cli, *args], env=env, timeout=120 if quiet else 400, **out).returncode


def load_tokens(name):
    try:
        return json.loads((home(name) / ".plaud" / "tokens.json").read_text())
    except (OSError, ValueError):
        return {}


def access_token(name):
    t = load_tokens(name)
    if t.get("expires_at") and time.time() * 1000 > t["expires_at"] - 5 * 60 * 1000:
        # 更新は CLI に任せる（期限の1分前から更新されるので、まだ早ければ今のトークンをそのまま使う）
        try:
            run_cli(name, "me", quiet=True)
        except subprocess.TimeoutExpired:
            pass
        t = load_tokens(name)
    if not t.get("access_token"):
        raise OfficialError(f"ログインしていません。plaud_official.py login {name[7:]} を実行してください")
    return t["access_token"]


def api(name, path, params=None):
    try:
        r = requests.get(f"{API}{path}", params=params, timeout=60,
                         headers={"Authorization": f"Bearer {access_token(name)}", "Accept": "application/json"})
    except requests.RequestException as ex:
        raise OfficialError(f"通信エラー: {type(ex).__name__}")
    if r.status_code != 200:
        raise OfficialError(f"HTTP {r.status_code} {r.text[:150]}")
    try:
        return r.json()
    except ValueError:
        raise OfficialError("応答を読み取れません")


def to_ms(value):
    """時刻をミリ秒に。タイムゾーンの無い文字列は UTC（公式 CLI と同じ扱い）"""
    if not value:
        return 0
    if isinstance(value, (int, float)):
        return int(value)
    try:
        d = datetime.fromisoformat(str(value).strip().replace("Z", "+00:00"))
    except ValueError:
        return 0
    return int((d if d.tzinfo else d.replace(tzinfo=timezone.utc)).timestamp() * 1000)


def list_files(name):
    """録音の一覧（旧APIと同じ項目名）。途中で失敗したら OfficialError"""
    out, seen = [], set()
    for page in range(1, 1001):
        body = api(name, "/files/", {"page": page, "page_size": 100})
        rows = body.get("data") if isinstance(body, dict) else None
        if not isinstance(rows, list):
            raise OfficialError("一覧の形式が想定と違います")
        fresh = [f for f in rows if f.get("id") and f["id"] not in seen]
        for f in fresh:
            seen.add(f["id"])
            fid = f["id"][3:] if f["id"].startswith("of_") else f["id"]
            out.append({
                "id": fid, "filename": f.get("name") or "", "fullname": f"{fid}.ogg",
                "start_time": to_ms(f.get("start_at") or f.get("created_at")), "duration": f.get("duration") or 0,
                "_account": name,
            })
        if not fresh or len(rows) < 100:
            break
    return out


def audio_url(name, file_id):
    ids = [file_id] if file_id.startswith("f_") else [file_id, f"of_{file_id}"]
    err = None
    for fid in ids:
        try:
            url = api(name, f"/files/{fid}").get("presigned_url")
        except OfficialError as ex:
            err = ex
            continue
        if url:
            return url
    if err:
        raise err
    return None


def check(name):
    import plaud_transcribe_notion as P
    flag = home(name) / "enabled"
    flag.unlink(missing_ok=True)
    files = list_files(name)
    print(f"○ 一覧: {len(files)}件")
    if not files:
        raise OfficialError("録音が0件です")
    files.sort(key=lambda f: f["start_time"], reverse=True)
    for f in files[:3]:
        print(f"    ・{datetime.fromtimestamp(f['start_time'] / 1000).strftime('%Y-%m-%d %H:%M')}  {f['filename']}")

    ids = P.get_registered_ids(P.fetch_notion_pages())
    new = [f for f in files if f["id"] not in ids]
    print(f"○ Notion と照合: 登録済み {len(files) - len(new)}件 / 未登録 {len(new)}件")
    if len(new) > max(20, len(files) // 5):
        raise OfficialError(f"未登録が多すぎます（IDの例: {files[0]['id'][:6]}…、{len(files[0]['id'])}文字）。二重登録を避けるため、切り替えません")

    for f in files[:5]:
        url = audio_url(name, f["id"])
        if not url:
            print(f"    音声のURLなし: {f['filename']}")
            continue
        with requests.get(url, stream=True, timeout=60) as r:
            chunk = next(r.iter_content(4096), b"") if r.status_code == 200 else b""
        if chunk:
            print(f"○ 音声: ダウンロードできます（{f['filename']}）")
            break
        print(f"    音声を取得できません: HTTP {r.status_code}（{f['filename']}）")
    else:
        raise OfficialError("新しい5件とも、音声を取得できませんでした。切り替えません")
    flag.write_text(datetime.now().isoformat())
    print(f"アカウント{name[7:]} は、次の取り込みから公式 CLI のログインを使います")


def main():
    cmd, n = (sys.argv[1:3] + ["", ""])[:2]
    if cmd not in ("login", "check", "off") or n not in ("1", "2", "3", "4", "5"):
        raise SystemExit("使い方: python3 plaud_official.py login|check|off アカウント番号")
    name = f"account{n}"
    if cmd == "off":
        (home(name) / "enabled").unlink(missing_ok=True)
        print(f"アカウント{n} を元の方法（.env のトークン）に戻しました")
        return
    if cmd == "login":
        home(name).mkdir(parents=True, exist_ok=True)
        os.chmod(ROOT, 0o700)
        raise SystemExit(run_cli(name, "login"))
    check(name)


if __name__ == "__main__":
    try:
        main()
    except OfficialError as ex:
        raise SystemExit(f"× {ex}")
