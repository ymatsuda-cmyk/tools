#!/usr/bin/env python3
"""ブラウザからコピーした PLAUD のトークンを確かめて ~/.plaud_notion_sync.env に入れる。

使い方: 先に実行しておき、そのあと web.plaud.ai の通信を「cURL としてコピー」する（自動で検知する）
    python3 set_token.py        # アカウント1
    python3 set_token.py 2      # アカウント2

・ユーザーのトークン（team-app/workspaces/list などに付く）なら、ワークスペースのトークンと
  自動更新用のトークンに引き換えて保存する。以後は自動で更新される
・ワークスペースのトークン（wid を含む。1日ほどで切れる）なら、それだけを保存する
トークンはブラウザのログインと結び付いているので、プライベートウインドウでログインしてコピーし、
ログアウトせずに閉じるのがよい。
録音の一覧が取れたときだけ保存する。トークンの値は画面に出さない。
"""
import base64
import json
import re
import subprocess
import sys
import time

import requests

import plaud_transcribe_notion as P

WAIT_SEC = 300


def read_clipboard():
    return subprocess.run(["pbpaste"], capture_output=True, text=True).stdout


def find_token(text):
    """ヘッダー全体や cURL の中からでもトークンを取り出す（bearer は外す）。無ければ空"""
    m = re.search(r"eyJ[\w-]+\.[\w-]+\.[\w-]+", text)
    if m:
        return m.group(0)
    m = re.search(r"bearer\s+([\w.\-+/=]{40,})", text, flags=re.I)
    return m.group(1) if m else ""


def claims(token):
    try:
        p = token.split(".")[1]
        c = json.loads(base64.urlsafe_b64decode(p + "=" * (-len(p) % 4)))
        return c if isinstance(c, dict) else {}
    except Exception:
        return {}


def wait_token():
    last = read_clipboard()
    token = find_token(last)
    if token:
        return token
    print("コピーを待っています。Safari で通信の行を右クリックし「cURL としてコピー」を選んでください（中止は Control+C）")
    end = time.time() + WAIT_SEC
    while time.time() < end:
        time.sleep(0.5)
        cur = read_clipboard()
        if cur == last:
            continue
        last = cur
        token = find_token(cur)
        if token:
            return token
        print(f"  トークンが入っていません（{len(cur)}文字）。別の行をコピーしてください")
    raise SystemExit("時間切れです。何も変更していません")


def call(method, url, token):
    headers = P.plaud_headers({"token": f"Bearer {token}"})
    try:
        r = requests.request(method, url, headers=headers, timeout=30, **({"json": {}} if method == "POST" else {}))
        d = r.json()
    except (requests.RequestException, ValueError) as e:
        return {"msg": type(e).__name__}
    return d if isinstance(d, dict) else {}


def why(d):
    return f"status={d.get('status')} msg={d.get('msg')}"


def list_recordings(token, ws, domain):
    """(録音の一覧, 方式, エラー)"""
    d = call("GET", f"{domain}/file/simple/web?pageSize=50&pageNum=1&workspaceId={ws}", token)
    if not P.is_v4_migrated(d):
        files = d.get("data_file_list") or []
        return files, "旧方式", "" if files else why(d)
    acc = {"name": "確認", "token": f"Bearer {token}", "_bearer_toggled": True, "domain": domain, "workspace": ws}
    files, err = P.list_files_v4(acc)
    return files, "PLAUD 4.0", err or ("" if files else "録音が0件")


def workspaces(token, domain):
    d = call("GET", f"{domain}/team-app/workspaces/list?include_details=true", token)
    rows = (d.get("data") or {}).get("workspaces") if isinstance(d.get("data"), dict) else None
    ids = [w.get("workspace_id") for w in rows or [] if isinstance(w, dict) and w.get("workspace_id")]
    if not ids:
        print(f"× ワークスペースの一覧を取得できません: {why(d)}")
    return ids


def main():
    n = sys.argv[1] if len(sys.argv) > 1 else "1"
    if n not in ("1", "2", "3", "4", "5"):
        raise SystemExit("アカウントの番号は 1〜5 で指定してください")
    sfx = "" if n == "1" else f"_{n}"
    domain = (P.os.environ.get(f"PLAUD_DOMAIN{sfx}", "").strip() or P.DEFAULT_PLAUD_DOMAIN).rstrip("/")

    token = wait_token()
    c = claims(token)
    wid = str(c.get("wid") or "")
    print(f"受け取りました（{'ワークスペース' if wid else 'ユーザー'}のトークン）。PLAUD で確かめています…")

    if wid:
        cands = [(wid if wid.startswith("ws_") else f"ws_{wid}", token, "")]
    else:
        cands = []
        for ws in workspaces(token, domain):
            d = call("POST", f"{domain}/user-app/auth/workspace/token/{ws}", token)
            data = d.get("data") if isinstance(d.get("data"), dict) else {}
            if data.get("workspace_token"):
                cands.append((ws, data["workspace_token"], data.get("refresh_token") or ""))
            else:
                print(f"× {ws}: トークンを引き換えられません: {why(d)}")

    for ws, wt, refresh in cands:
        files, how, err = list_recordings(wt, ws, domain)
        if err:
            print(f"× {ws}（{how}）: {err}")
            continue
        print(f"○ {ws}（{how}）: 録音 {len(files)}件。新しい録音:")
        for f in sorted(files, key=lambda x: x.get("start_time", 0), reverse=True)[:3]:
            print(f"    ・{f.get('filename')}")
        P.update_env_var(f"PLAUD_WS_ID{sfx}", ws)
        P.update_env_var(f"PLAUD_TOKEN{sfx}", f"Bearer {wt}")
        # 前の更新用トークンが残っていると、別のログインのもので更新しようとするので、必ず入れ替える
        P.update_env_var(f"PLAUD_REFRESH_TOKEN{sfx}", refresh)
        print(f"アカウント{n} の設定を更新しました")
        if refresh:
            end = claims(refresh).get("exp")
            print("自動更新: あり" + (f"（{time.strftime('%m/%d', time.localtime(int(end)))} まで）" if end else ""))
            print("※ コピー元のブラウザでは PLAUD からログアウトせず、ウインドウを閉じてください（ログアウトすると使えなくなることがあります）")
        else:
            exp = claims(wt).get("exp")
            when = time.strftime("%m/%d %H:%M", time.localtime(int(exp))) if exp else "不明"
            print(f"自動更新: なし（このトークンの期限は {when}）")
        return
    raise SystemExit("録音を取得できませんでした。何も変更していません。上の表示をそのまま Claude に貼ってください")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        raise SystemExit("\n中止しました。何も変更していません")
