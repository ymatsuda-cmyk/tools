#!/usr/bin/env python3
import importlib.util, json, os, re, requests, shlex, shutil, subprocess, sys, tempfile, time
from datetime import datetime, timezone, timedelta
from pathlib import Path

ENV_FILE = Path.home() / ".plaud_notion_sync.env"
def load_env():
    if ENV_FILE.exists():
        for line in ENV_FILE.read_text().splitlines():
            line = line.strip()
            if line and not line.startswith("#") and "=" in line:
                k, v = line.split("=", 1)
                k = k.strip()
                # ローテーションするトークン類はファイルの値が常に最新のため、
                # 実行環境に古い値が残っていても上書きする（setdefaultだと更新が永久に反映されない）
                if k.startswith("PLAUD_REFRESH_TOKEN") or k.startswith("PLAUD_TOKEN"):
                    os.environ[k] = v.strip()
                else:
                    os.environ.setdefault(k, v.strip())
load_env()

def update_env_var(key, value):
    """~/.plaud_notion_sync.env の該当キーを書き換える（無ければ追記）。ローテーションするrefresh_tokenの永続化用。"""
    os.environ[key] = value
    lines = ENV_FILE.read_text().splitlines() if ENV_FILE.exists() else []
    found = False
    for i, line in enumerate(lines):
        stripped = line.strip()
        if stripped and not stripped.startswith("#") and "=" in stripped:
            k = stripped.split("=", 1)[0].strip()
            if k == key:
                lines[i] = f"{key}={value}"
                found = True
                break
    if not found:
        lines.append(f"{key}={value}")
    ENV_FILE.write_text("\n".join(lines) + "\n")

DEFAULT_PLAUD_DOMAIN = "https://api-apne1.plaud.ai"
DEFAULT_PLAUD_WS_ID  = "ws_clQPe6Vll0"
PLAUD_MAX_ACCOUNTS   = 5

def load_plaud_accounts():
    """PLAUD_TOKEN, PLAUD_TOKEN_2 … を順に読み、複数アカウント分の設定を返す。
    2つ目以降で PLAUD_WS_ID_n が未設定なら workspaceId を付けずに既定ワークスペースを見る。
    PLAUD_REFRESH_TOKEN_n を設定しておくと、workspaceToken期限切れ(10日程度)を自動更新できる。"""
    accounts = []
    for idx in range(1, PLAUD_MAX_ACCOUNTS + 1):
        sfx = "" if idx == 1 else f"_{idx}"
        token = os.environ.get(f"PLAUD_TOKEN{sfx}", "").strip().strip('"').strip("'")
        if not token:
            continue
        accounts.append({
            "name": f"account{idx}",
            "env_suffix": sfx,
            "token": token,
            "refresh_token": os.environ.get(f"PLAUD_REFRESH_TOKEN{sfx}", "").strip().strip('"').strip("'"),
            "domain": (os.environ.get(f"PLAUD_DOMAIN{sfx}", "").strip() or DEFAULT_PLAUD_DOMAIN).rstrip("/"),
            "workspace": os.environ.get(
                f"PLAUD_WS_ID{sfx}", DEFAULT_PLAUD_WS_ID if idx == 1 else "").strip(),
        })
    return accounts

PLAUD_ACCOUNTS = load_plaud_accounts()
# retranscribe.py など外部から参照されるため1つ目のトークンは残す
PLAUD_TOKEN  = PLAUD_ACCOUNTS[0]["token"] if PLAUD_ACCOUNTS else ""
NOTION_TOKEN = os.environ.get("NOTION_TOKEN", "")
NOTION_DB_ID = os.environ.get("NOTION_DS_ID", "28b0e7a535dc805697c6d4b9f8032d18")

# ── 文字起こし設定 ───────────────────────────────────────────
# medium(769M) → large-v3-turbo(809M) へ。サイズはほぼ同じで精度は大幅に上、
# かつ MLX の GPU 経路では medium より速い。
WHISPER_MODEL = os.environ.get(
    "WHISPER_MODEL", "mlx-community/whisper-large-v3-turbo"
)

# 幻聴(ハルシネーション)抑止＋精度向上のためのデコード設定
DECODE_OPTIONS = {
    "language": "ja",
    # 直前の出力を次のプロンプトに使わない。幻聴の自己増殖ループを断つ最重要設定
    "condition_on_previous_text": False,
    # 尤度の低い区間を温度を上げて再デコードするフォールバック
    "temperature": (0.0, 0.2, 0.4, 0.6, 0.8, 1.0),
    "compression_ratio_threshold": 2.4,
    "logprob_threshold": -1.0,
    "no_speech_threshold": 0.6,
}

# 用語集ファイル（無ければ自動生成される）
GLOSSARY_PATH = Path(os.environ.get(
    "PLAUD_GLOSSARY_PATH",
    str(Path.home() / ".plaud_glossary.json")
))
GLOSSARY_TEMPLATE = {
    "_comment": "hints: initial_promptに渡す正しい表記。replacements: 誤変換→正表記の一括置換",
    "hints": ["ライターム", "JBA", "PoC", "ロボットアーム"],
    "replacements": {
        "ライタイム": "ライターム",
        "ライタームー": "ライターム"
    }
}

JST = timezone(timedelta(hours=9))
_MLX_WHISPER_CMD = None
_MLX_WHISPER_MODULE = None
_RUNTIME_PATH_PREPARED = False
_GLOSSARY_CACHE = None
SCRIPT_DIR = Path(__file__).resolve().parent
DEBUG_LOG_DIR = SCRIPT_DIR / "logs" / "transcribe_debug"

# ★ ローカルの tools リポジトリのクローン先に合わせて変更してください
MINUTES_INDEX_PATH = Path(os.environ.get(
    "MINUTES_INDEX_PATH",
    str(Path.home() / "tools" / "data" / "minutes" / "index.json")
))
GIT_AUTO_PUSH = False
#GIT_AUTO_PUSH = os.environ.get("MINUTES_GIT_PUSH", "0") == "1"

# launchd/cronの多重起動で同じPLAUDファイルを二重登録するのを防ぐ（drive_inbox.pyと同じ方式）
LOCK_FILE = Path("/tmp/plaud_transcribe_notion.lock")
LOCK_MAX_AGE_SEC = int(os.environ.get("PLAUD_LOCK_MAX_AGE_SEC", "21600"))  # 6時間。長い会議の文字起こしを考慮

# 進み具合の記録。「今すぐ実行」の画面（minutes/run.html）用に、Mac の見張り役（run_watch.py）が読む
PROGRESS_FILE = Path(os.environ.get("PLAUD_PROGRESS_FILE") or Path.home() / ".minutes2" / "plaud_progress.json").expanduser()
_PROGRESS = {}

def progress_start():
    _PROGRESS.clear()
    _PROGRESS.update({"pid": os.getpid(), "start": int(time.time() * 1000), "end": None, "error": "", "items": []})
    progress_save()

def progress_save():
    """書けなくても本処理は続ける"""
    if not _PROGRESS:
        return
    try:
        _PROGRESS["at"] = int(time.time() * 1000)
        PROGRESS_FILE.parent.mkdir(parents=True, exist_ok=True)
        tmp = PROGRESS_FILE.with_suffix(".tmp")
        tmp.write_text(json.dumps(_PROGRESS, ensure_ascii=False))
        tmp.chmod(0o600)
        tmp.replace(PROGRESS_FILE)
    except Exception as ex:  # noqa: BLE001
        print(f"    ⚠️ 進み具合を書けませんでした: {ex}")

def progress_items(files):
    _PROGRESS["items"] = [progress_item(f) for f in files]
    progress_save()

def progress_item(f):
    return {"id": f["id"], "title": f.get("filename") or "", "start": f.get("start_time") or 0,
            "dur": int((f.get("duration") or 0) / 1000), "acc": str(f.get("_account") or ""), "st": "sync", "err": ""}

def progress_set(file_id, st, err=""):
    """st: sync（待ち）/ get（取得中）/ asr（文字起こし中）/ reg（登録中）/ done / err"""
    for it in _PROGRESS.get("items", []):
        if it["id"] == file_id:
            it.update(st=st, err=err, since=int(time.time() * 1000))
    progress_save()

def progress_error(msg):
    if _PROGRESS:
        _PROGRESS["error"] = msg
        progress_save()

def plaud_headers(account):
    return {
        "Authorization": account["token"],
        "Origin": "https://web.plaud.ai",
        "Referer": "https://web.plaud.ai/",
        "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 Chrome/148.0.0.0 Safari/537.36"
    }

def find_account(name):
    for acc in PLAUD_ACCOUNTS:
        if acc["name"] == name:
            return acc
    return None

def _is_auth_error(resp):
    if resp.status_code in (401, 403):
        return True
    try:
        return resp.json().get("status") == -3900
    except ValueError:
        return False

def _toggle_bearer(token):
    return token[7:].strip() if token.lower().startswith("bearer ") else f"Bearer {token}"

def plaud_get(account, url):
    """Authorization に Bearer を付けるかは取得元によって違うので、認証失敗時に1度だけ反転して再試行する。"""
    resp = requests.get(url, headers=plaud_headers(account), timeout=60)
    if _is_auth_error(resp) and not account.get("_bearer_toggled"):
        account["token"] = _toggle_bearer(account["token"])
        account["_bearer_toggled"] = True
        resp = requests.get(url, headers=plaud_headers(account), timeout=60)
        if not _is_auth_error(resp):
            print(f"    ℹ️ [{account['name']}] Authorizationの Bearer 有無を自動調整しました")
    return resp

def ms_to_hms(ms):
    s = int(ms / 1000)
    h, r = divmod(s, 3600)
    m, sec = divmod(r, 60)
    if h > 0: return f"{h}時間 {m}分 {sec}秒"
    elif m > 0: return f"{m}分 {sec}秒"
    else: return f"{sec}秒"

# ── 用語集 ───────────────────────────────────────────────────
def load_glossary():
    global _GLOSSARY_CACHE
    if _GLOSSARY_CACHE is not None:
        return _GLOSSARY_CACHE
    if not GLOSSARY_PATH.exists():
        try:
            GLOSSARY_PATH.parent.mkdir(parents=True, exist_ok=True)
            GLOSSARY_PATH.write_text(
                json.dumps(GLOSSARY_TEMPLATE, ensure_ascii=False, indent=2) + "\n",
                encoding="utf-8")
            print(f"    ℹ️ 用語集を作成しました: {GLOSSARY_PATH}")
        except OSError:
            pass
        _GLOSSARY_CACHE = dict(GLOSSARY_TEMPLATE)
        return _GLOSSARY_CACHE
    try:
        data = json.loads(GLOSSARY_PATH.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, OSError) as e:
        print(f"    ⚠️ 用語集を読めませんでした({type(e).__name__})。既定値を使用します")
        data = dict(GLOSSARY_TEMPLATE)
    data.setdefault("hints", [])
    data.setdefault("replacements", {})
    _GLOSSARY_CACHE = data
    return _GLOSSARY_CACHE

def build_initial_prompt():
    """initial_prompt は先頭ウィンドウへのヒント。効果が薄れるので入れ過ぎない。"""
    hints = [h for h in load_glossary().get("hints", []) if h]
    if not hints:
        return None
    prompt = "、".join(hints[:30])
    return f"以下は日本語の会議音声です。次の固有名詞が登場します: {prompt}。"

def apply_replacements(text):
    """毎回同じ誤り方をする語は機械的に置換する。AI判断より確実で速い。"""
    repl = load_glossary().get("replacements", {})
    if not text or not repl:
        return text, 0
    count = 0
    # 長い語から置換して部分一致による取りこぼしを防ぐ
    for wrong in sorted(repl, key=len, reverse=True):
        right = repl[wrong]
        if not wrong or wrong == right:
            continue
        n = text.count(wrong)
        if n:
            text = text.replace(wrong, right)
            count += n
    return text, count

def detect_repetition(text, min_len=8, threshold=6):
    """同一フレーズの連続を検出。幻聴ループの早期警告。"""
    if not text:
        return None
    m = re.search(r"(.{%d,40}?)\1{%d,}" % (min_len, threshold), text)
    return m.group(1) if m else None

# ── PLAUD ────────────────────────────────────────────────────
def _fetch_file_page(account, url):
    resp = plaud_get(account, url)
    return resp, (resp.json() if resp.status_code == 200 else None)

def refresh_workspace_token(account):
    """refresh_token を使って workspaceToken(account["token"]) を再発行する。
    成功すると account["token"] / account["refresh_token"] を更新し、rotateしたrefresh_tokenは
    .env にも書き戻して次回実行以降も使えるようにする。"""
    refresh_token = account.get("refresh_token")
    if not refresh_token or not account.get("workspace"):
        return False
    url = f"{account['domain']}/user-app/auth/workspace/refresh/{account['workspace']}"
    bearer_prefix = "Bearer" if not refresh_token.lower().startswith("bearer ") else ""
    headers = {"Authorization": f"{bearer_prefix} {refresh_token}".strip()}
    try:
        resp = requests.post(url, json={}, headers=headers, timeout=30)
    except requests.RequestException as ex:
        account["_refresh_error"] = f"通信エラー: {type(ex).__name__}"
        return False
    try:
        body = resp.json()
    except ValueError:
        body = {}
    data = body.get("data") or {}
    new_token = data.get("workspace_token") or data.get("access_token")
    if resp.status_code != 200 or body.get("status") != 0 or not new_token:
        account["_refresh_error"] = f"HTTP {resp.status_code} status={body.get('status')} msg={body.get('msg')}"
        return False
    account.pop("_refresh_error", None)
    account["token"] = new_token if new_token.lower().startswith("bearer ") else f"Bearer {new_token}"
    account["_bearer_toggled"] = True  # 形式は判明済みなのでplaud_get側の自動反転は不要
    # refresh_tokenの実際の有効期間は非公開APIで未文書化のため、観測のため毎回出力する
    expires_in = data.get("expires_in")
    refresh_expires_in = data.get("refresh_expires_in")
    now_ms = int(time.time() * 1000)
    try:
        account["_exp"] = now_ms + int(expires_in) * 1000 if expires_in is not None else jwt_exp_ms(account["token"])
        account["_rexp"] = now_ms + int(refresh_expires_in) * 1000 if refresh_expires_in is not None else jwt_exp_ms(data.get("refresh_token") or refresh_token)
    except (TypeError, ValueError):
        pass
    if expires_in is not None or refresh_expires_in is not None:
        print(f"    ℹ️ [{account['name']}] token有効期限: expires_in={expires_in}s "
              f"refresh_expires_in={refresh_expires_in}s")
    # 再発行したworkspaceTokenも.envに書き戻す。plaud_transcribe_v2.py等このrefresh機構を
    # 持たない別スクリプトが直接PLAUD_TOKEN_nを読んでも最新の値を使えるようにするため
    update_env_var(f"PLAUD_TOKEN{account['env_suffix']}", account["token"])
    new_refresh = data.get("refresh_token")
    if new_refresh and new_refresh != refresh_token:
        account["refresh_token"] = new_refresh
        update_env_var(f"PLAUD_REFRESH_TOKEN{account['env_suffix']}", new_refresh)
    return True

# ── トークンの有効期限を MinutesStock に知らせる ───────────────────
# ~/.minutes2/plaud_status.json に書く。minutes_worker.py が worker.json に載せ、アプリの「変換管理」に出る。
# トークンそのものは書かない（期限・状態だけ）
PLAUD_STATUS_FILE = Path(os.path.expanduser(os.environ.get("PLAUD_STATUS_FILE") or
                         str(Path(os.environ.get("MINUTES2_HOME") or Path.home() / ".minutes2") / "plaud_status.json")))

def jwt_exp_ms(token):
    """JWT の exp（ミリ秒）。JWT でなければ None"""
    import base64
    t = (token or "").strip()
    if t.lower().startswith("bearer "):
        t = t[7:].strip()
    parts = t.split(".")
    if len(parts) != 3:
        return None
    try:
        pad = "=" * (-len(parts[1]) % 4)
        exp = json.loads(base64.urlsafe_b64decode(parts[1] + pad)).get("exp")
        return int(exp) * 1000 if exp else None
    except Exception:
        return None

def write_plaud_status(account, ok, err="", n=None):
    """アカウントごとの状態を書く。書けなくても本処理は続ける"""
    try:
        now = int(time.time() * 1000)
        st = {}
        if PLAUD_STATUS_FILE.exists():
            try:
                st = json.loads(PLAUD_STATUS_FILE.read_text())
            except ValueError:
                st = {}
        accs = {a.get("name"): a for a in st.get("accounts", [])}
        prev = accs.get(account["name"], {})
        exp = account.get("_exp") or jwt_exp_ms(account.get("token")) or None
        rexp = account.get("_rexp") or (None if account.get("_cli") else jwt_exp_ms(account.get("refresh_token"))) or None
        accs[account["name"]] = {
            "name": account["name"], "ok": bool(ok), "err": err, "at": now,
            "exp": exp, "rexp": rexp, "auto": bool(account.get("_cli") or account.get("refresh_token")),
            "n": n if n is not None else prev.get("n"),
            "okAt": now if ok else prev.get("okAt"),
            "cliErr": account.get("_cli_err") or "",
        }
        live = {a["name"] for a in PLAUD_ACCOUNTS}
        st = {"at": now, "accounts": [accs[k] for k in sorted(accs) if k in live]}
        PLAUD_STATUS_FILE.parent.mkdir(parents=True, exist_ok=True)
        tmp = PLAUD_STATUS_FILE.with_suffix(".tmp")
        tmp.write_text(json.dumps(st, ensure_ascii=False))
        tmp.replace(PLAUD_STATUS_FILE)
    except Exception as ex:  # noqa: BLE001
        print(f"    ⚠️ PLAUDの状態ファイルを書けませんでした: {ex}")

def get_plaud_files_for_account(account):
    account.pop("_list_err", None)
    files = _get_plaud_files_for_account(account)
    err = account.get("_list_err") or ""
    write_plaud_status(account, ok=not err, err=err, n=len(files) if not err else None)
    return files

# ── PLAUD 4.0（/file-app/v4）────────────────────────────────
# 4.0 に移行したアカウントでは、旧 /file/... は HTTP 200 で status=-1800907 を返すだけになる。
# 移行前の録音は of_<旧ID> で返るので、旧IDに戻して Notion の登録済み判定（URLのID）と合わせる。
# 移行後の録音は f_<ID> のまま使う。非公開APIのため、変わったらここを直す
V4_MIGRATED = -1800907

def is_v4_migrated(data):
    return isinstance(data, dict) and data.get("status") == V4_MIGRATED

def v4_to_local_id(file_id):
    return file_id[3:] if file_id.startswith("of_") else file_id

def local_to_v4_id(file_id):
    return file_id if file_id.startswith(("f_", "of_")) else f"of_{file_id}"

def _v4_json(resp):
    try:
        body = resp.json()
    except ValueError:
        body = {}
    return body if isinstance(body, dict) else {}

def list_files_v4(account):
    """(録音の一覧, エラー文)。一覧は旧APIと同じ項目名にそろえる。途中で失敗したら、欠けた一覧は返さない"""
    out, cursor = [], None
    for _ in range(400):
        url = f"{account['domain']}/file-app/v4/recordings/all?sort_by=created&sort_order=desc&page_size=50"
        if cursor:
            url += f"&cursor={requests.utils.quote(cursor, safe='')}"
        resp = plaud_get(account, url)
        body = _v4_json(resp)
        data = body.get("data") or {}
        items = data.get("items")
        if body.get("status") != 0 or not isinstance(items, list):
            return [], f"HTTP {resp.status_code} status={body.get('status')} msg={body.get('msg')}"
        for it in items:
            if not it.get("file_id"):
                continue
            fid = v4_to_local_id(it["file_id"])
            out.append({
                "id": fid, "filename": it.get("name") or "", "fullname": f"{fid}.ogg",
                "start_time": it.get("created_at_show_ms") or 0, "duration": it.get("duration_ms") or 0,
                "_account": account["name"], "_v4": True,
            })
        cursor = data.get("next_cursor")
        if not cursor or not items:
            break
    return out, ""

def get_download_url_v4(file_id, account):
    resp = plaud_get(account, f"{account['domain']}/file-app/v4/files/detail/{local_to_v4_id(file_id)}")
    body = _v4_json(resp)
    if body.get("status") != 0:
        print(f"    ⚠️ [{account['name']}] 録音の詳細を取得できません: status={body.get('status')} msg={body.get('msg')}")
        return None
    objects = (body.get("data") or {}).get("objects") or []
    for kind in ("AUDIO_TRANSCODED", "AUDIO"):
        for o in objects:
            if o.get("object_type") != kind:
                continue
            if o.get("content_url"):
                return o["content_url"]
            cid = o.get("content_id")
            if cid:
                r = requests.post(f"{account['domain']}/file-app/v4/files/content/url",
                                  headers=plaud_headers(account), json={"content_ids": [cid]}, timeout=60)
                url = ((_v4_json(r).get("data") or {}).get("url_map") or {}).get(cid)
                if url:
                    return url
    # 音声がまだ PLAUD のクラウドに無いのか、形式が変わったのかを見分けるため、種類と状態だけ出す
    kinds = ", ".join(f"{o.get('object_type')}(状態={o.get('task_status')}, URL={'あり' if o.get('content_url') else 'なし'})" for o in objects)
    print(f"    ⚠️ [{account['name']}] 音声のURLがありません。PLAUDにあるもの: {kinds or 'なし'}")
    return None

def cli_error_text(name, err):
    """公式 CLI の失敗を、次に何をすればよいか分かる文にする"""
    if re.search(r"AUTH_FAILED|AUTH_REQUIRED|reconnect plaud|not authenticated|invalid or expired|plaud login|ログインしていません|HTTP 401", err, re.I):
        return f"公式 CLI のログインが切れています。plaud_official.py login {name[7:]} を実行してください"
    return f"公式 CLI で取得できません: {err}"[:200]

def print_plaud_check():
    """実行の最後に、PLAUD のログインの状態をまとめて出す（cron のログで気付けるように）"""
    rows = [(a["name"], a.get("_cli_err") or a.get("_list_err") or "", a) for a in PLAUD_ACCOUNTS if "_cli" in a]
    if not rows:
        return
    print("\n[PLAUD ログインの確認]")
    for name, err, a in rows:
        if err:
            rest = "（今回は予備のトークンで取得できました）" if a.get("_cli_err") and not a.get("_list_err") else ""
            print(f"    ❌ [{name}] {err}{rest}")
        else:
            print(f"    ✅ [{name}] {'公式 CLI のログインは有効です' if a.get('_cli') else '.env のトークンで取得しました'}")

def _official():
    """公式 CLI のログインを使う部品（plaud_official.py）。無ければ None"""
    try:
        import plaud_official
        return plaud_official
    except ImportError:
        return None

def _get_plaud_files_for_account(account):
    off = _official()
    account["_cli"] = False
    account["_cli_err"] = ""
    if off and off.enabled(account["name"]):
        try:
            files = off.list_files(account["name"])
            account["_cli"] = True
            account["_rexp"] = jwt_exp_ms(off.load_tokens(account["name"]).get("refresh_token"))
            print(f"    ℹ️ [{account['name']}] 公式 CLI のログインで取得しました")
            return files
        except Exception as ex:  # noqa: BLE001  公式の窓口が使えないときは、元の方法を試す
            print(f"    ⚠️ [{account['name']}] 公式 CLI で取得できません: {ex}。元の方法を試します")
            account["_cli_err"] = cli_error_text(account["name"], str(ex))
    if account.get("refresh_token"):
        # workspaceTokenは約24時間で切れる。更新のたびにrefresh_tokenも替わるので、
        # 残りが少ないとき（または期限が読めないとき）だけ更新する
        exp = jwt_exp_ms(account["token"])
        if exp and exp - time.time() * 1000 > 3 * 3600 * 1000:
            print(f"    ℹ️ [{account['name']}] トークンは有効です（あと約{int((exp / 1000 - time.time()) // 3600)}時間）")
        elif not refresh_workspace_token(account):
            print(f"    ⚠️ [{account['name']}] 自動更新に失敗しました: {account.get('_refresh_error') or '設定不足'}")
    all_files = []
    page = 1
    while True:
        url = f"{account['domain']}/file/simple/web?pageSize=50&pageNum={page}"
        if account["workspace"]:
            url += f"&workspaceId={account['workspace']}"
        resp, data = _fetch_file_page(account, url)
        if data is None:
            print(f"    ⚠️ [{account['name']}] 一覧取得失敗: {resp.status_code} {resp.text[:200]}")
            account["_list_err"] = "トークンが無効か期限切れ" if _is_auth_error(resp) else f"一覧取得失敗（{resp.status_code}）"
            break
        if is_v4_migrated(data):
            files, err = list_files_v4(account)
            if err:
                print(f"    ⚠️ [{account['name']}] 一覧取得失敗（PLAUD 4.0）: {err}")
                account["_list_err"] = f"一覧取得失敗（PLAUD 4.0）: {err}"[:120]
            return files
        files = data.get("data_file_list", [])
        total = data.get("data_file_total", 0)
        # 200だが0件かつ code=-419(workspaceToken期限切れ)の場合、プロアクティブ更新をすり抜けて
        # 実行中に失効したケースなので、ここでも一度だけ更新して再試行する
        if not files and page == 1 and not account.get("_refresh_retried") and account.get("refresh_token"):
            code = data.get("code") or data.get("status")
            msg = data.get("msg") or data.get("message") or ""
            if code == -419 or "expired" in str(msg).lower():
                account["_refresh_retried"] = True
                if refresh_workspace_token(account):
                    resp, data = _fetch_file_page(account, url)
                    if data is not None:
                        files = data.get("data_file_list", [])
                        total = data.get("data_file_total", 0)
                        if files:
                            print(f"    ℹ️ [{account['name']}] workspaceToken期限切れを検知して再取得しました")
        # 200だが0件の場合、401/403にならず素通りする「Bearer有無の不一致」があり得るので
        # 一度だけ反転して再試行する（成功しなければ元のトークンに戻す）
        if not files and page == 1 and not account.get("_bearer_toggled"):
            prev_token = account["token"]
            account["token"] = _toggle_bearer(prev_token)
            resp2, data2 = _fetch_file_page(account, url)
            files2 = data2.get("data_file_list", []) if data2 else []
            if files2:
                print(f"    ℹ️ [{account['name']}] Authorizationの Bearer 有無を自動調整しました")
                account["_bearer_toggled"] = True
                data, files, total = data2, files2, data2.get("data_file_total", 0)
            else:
                account["token"] = prev_token
        if not files:
            if page == 1:
                report_empty_listing(account, data)
            break
        for f in files:
            f["_account"] = account["name"]
        all_files.extend(files)
        if len(all_files) >= total or len(files) < 50: break
        page += 1
    return all_files

def report_empty_listing(account, data):
    """200だが0件。トークン切れ・workspaceトークン期限切れ・workspaceId未指定のいずれかを判別できる情報を出す。"""
    code = data.get("code") or data.get("status")
    msg = data.get("msg") or data.get("message") or ""
    print(f"    ℹ️ [{account['name']}] total={data.get('data_file_total')} "
          f"code={code} msg={msg} keys={list(data)[:6]}")
    if code == -3900 or "auth" in str(msg).lower():
        print("       予備のトークンも使えません" if account.get("_cli_err") else
              f"       トークンが無効または期限切れです。set_token.py {account['name'][7:]} で取り直してください")
        account["_list_err"] = "トークンが無効か期限切れ（取り直しが必要）"
    elif code == -419 or "expired" in str(msg).lower():
        account["_list_err"] = "ログインの期限切れ（取り直しが必要）"
        refresh_error = account.get("_refresh_error")
        if refresh_error:
            # 自動更新も試みたが失敗した具体的な理由（refresh_token側の問題切り分け用）
            print(f"       workspaceTokenの自動更新に失敗しました: {refresh_error}")
        print("       予備のトークンも期限切れです" if account.get("_cli_err") else
              f"       ログインの期限切れです。set_token.py {account['name'][7:]} で取り直してください")
    elif not account["workspace"]:
        print(f"       workspaceId 未指定です。web.plaud.ai にそのアカウントでログインし、"
              f"DevToolsのNetworkで file/simple/web の workspaceId を控えて"
              f"PLAUD_WS_ID_n に設定してください")

def get_plaud_files(accounts=None):
    """全アカウントのファイルを結合する。同一IDは先に見つかったアカウントを採用。"""
    accounts = PLAUD_ACCOUNTS if accounts is None else accounts
    merged, seen = [], set()
    for acc in accounts:
        files = get_plaud_files_for_account(acc)
        print(f"    [{acc['name']}] {len(files)}件")
        for f in files:
            fid = f.get("id")
            if not fid or fid in seen:
                continue
            seen.add(fid)
            merged.append(f)
    return merged

def get_download_url(file_id, account=None):
    """account 未指定時は全アカウントを順に試す（再文字起こし用）。"""
    off = _official()
    for acc in ([account] if account else PLAUD_ACCOUNTS):
        if off and off.enabled(acc["name"]):
            try:
                url = off.audio_url(acc["name"], file_id)
                if url:
                    return url
                print(f"    ⚠️ [{acc['name']}] 公式 CLI では音声のURLがまだありません")
            except Exception as ex:  # noqa: BLE001
                print(f"    ⚠️ [{acc['name']}] 公式 CLI で音声のURLを取れません: {ex}")
        try:
            resp = plaud_get(acc, f"{acc['domain']}/file/temp-url/{file_id}")
        except requests.RequestException as ex:
            print(f"    ⚠️ [{acc['name']}] 音声のURL取得で通信エラー: {type(ex).__name__}")
            continue
        if resp.status_code != 200:
            print(f"    ⚠️ [{acc['name']}] 音声のURL取得失敗: HTTP {resp.status_code}")
        else:
            data = resp.json()
            url = get_download_url_v4(file_id, acc) if is_v4_migrated(data) else (data.get("temp_url") or data.get("temp_url_opus"))
            if url:
                return url
            if not is_v4_migrated(data):
                print(f"    ⚠️ [{acc['name']}] 音声のURLがありません: status={data.get('status')} msg={data.get('msg')}")
    return None

def download_audio(temp_url, dest_path):
    resp = requests.get(temp_url, timeout=300, stream=True)
    if resp.status_code == 200:
        with open(dest_path, 'wb') as f:
            for chunk in resp.iter_content(chunk_size=8192):
                f.write(chunk)
        return True
    return False

# ── 実行環境の解決 ───────────────────────────────────────────
def resolve_mlx_whisper_module():
    """Python API が使えるなら最優先。全デコードオプションを確実に渡せる。"""
    global _MLX_WHISPER_MODULE
    if _MLX_WHISPER_MODULE is not None:
        return _MLX_WHISPER_MODULE or None
    try:
        import mlx_whisper  # noqa: F401
        _MLX_WHISPER_MODULE = mlx_whisper
    except Exception:
        _MLX_WHISPER_MODULE = False
    return _MLX_WHISPER_MODULE or None

def resolve_mlx_whisper_cmd():
    global _MLX_WHISPER_CMD
    if _MLX_WHISPER_CMD is not None:
        return _MLX_WHISPER_CMD

    cli_path = shutil.which("mlx_whisper")
    if cli_path:
        _MLX_WHISPER_CMD = [cli_path]
        return _MLX_WHISPER_CMD

    # PATHにユーザーサイトのbinが入っていない環境向けに既知パスも確認する
    py_ver = f"{sys.version_info.major}.{sys.version_info.minor}"
    known_candidates = [
        Path.home() / "Library" / "Python" / py_ver / "bin" / "mlx_whisper",
        Path.home() / "Library" / "Python" / "3.9" / "bin" / "mlx_whisper",
        Path("/opt/homebrew/bin/mlx_whisper"),
        Path("/usr/local/bin/mlx_whisper"),
    ]
    for candidate in known_candidates:
        if candidate.exists() and os.access(candidate, os.X_OK):
            _MLX_WHISPER_CMD = [str(candidate)]
            return _MLX_WHISPER_CMD

    if importlib.util.find_spec("mlx_whisper") is not None:
        _MLX_WHISPER_CMD = [sys.executable, "-m", "mlx_whisper"]
        return _MLX_WHISPER_CMD

    _MLX_WHISPER_CMD = []
    return _MLX_WHISPER_CMD

def ensure_runtime_path():
    global _RUNTIME_PATH_PREPARED
    if _RUNTIME_PATH_PREPARED:
        return

    current = [p for p in os.environ.get("PATH", "").split(":") if p]
    py_ver = f"{sys.version_info.major}.{sys.version_info.minor}"
    candidates = [
        "/opt/homebrew/bin",
        "/usr/local/bin",
        str(Path.home() / "Library" / "Python" / py_ver / "bin"),
        str(Path.home() / "Library" / "Python" / "3.9" / "bin"),
    ]
    for c in candidates:
        if c not in current and Path(c).exists():
            current.append(c)
    os.environ["PATH"] = ":".join(current)
    _RUNTIME_PATH_PREPARED = True

def resolve_ffmpeg_cmd():
    ffmpeg = shutil.which("ffmpeg")
    if ffmpeg:
        return ffmpeg
    for candidate in [Path("/opt/homebrew/bin/ffmpeg"), Path("/usr/local/bin/ffmpeg")]:
        if candidate.exists() and os.access(candidate, os.X_OK):
            return str(candidate)
    return None

def write_transcribe_debug_log(audio_path, cmd, *, result=None, error=None, note=""):
    DEBUG_LOG_DIR.mkdir(parents=True, exist_ok=True)
    ts = datetime.now(JST).strftime("%Y%m%d_%H%M%S")
    audio_stem = Path(audio_path).stem
    safe_stem = "".join(ch if ch.isalnum() or ch in "-_" else "_" for ch in audio_stem)[:64]
    log_path = DEBUG_LOG_DIR / f"{ts}_{safe_stem}.log"

    lines = [
        f"timestamp_jst: {datetime.now(JST).strftime('%Y-%m-%d %H:%M:%S %z')}",
        f"audio_path: {audio_path}",
        f"cwd: {Path(audio_path).parent}",
        f"python: {sys.executable}",
        f"model: {WHISPER_MODEL}",
        f"path: {os.environ.get('PATH', '')}",
        f"which_ffmpeg: {shutil.which('ffmpeg') or '(not found)'}",
        f"command: {shlex.join(cmd)}",
    ]
    if note:
        lines.append(f"note: {note}")
    if error is not None:
        lines.extend([
            "error_type:",
            type(error).__name__,
            "error_message:",
            str(error),
        ])
    if result is not None:
        lines.extend([
            f"returncode: {result.returncode}",
            "stdout:",
            result.stdout or "",
            "stderr:",
            result.stderr or "",
        ])

    txt_files = sorted([str(p.name) for p in Path(audio_path).parent.glob("*.txt")])
    lines.extend([
        "txt_files_in_output_dir:",
        "\n".join(txt_files) if txt_files else "(none)",
    ])

    log_path.write_text("\n".join(lines), encoding="utf-8")
    return log_path

# ── 文字起こし ───────────────────────────────────────────────
def _transcribe_via_module(audio_path):
    """Python API 経路。全デコードオプションを確実に反映できる。"""
    mlx_whisper = resolve_mlx_whisper_module()
    if mlx_whisper is None:
        return None, "module_unavailable"
    opts = dict(DECODE_OPTIONS)
    initial_prompt = build_initial_prompt()
    if initial_prompt:
        opts["initial_prompt"] = initial_prompt
    try:
        result = mlx_whisper.transcribe(
            str(audio_path),
            path_or_hf_repo=WHISPER_MODEL,
            **opts,
        )
    except Exception as e:
        log_path = write_transcribe_debug_log(
            audio_path, ["python:mlx_whisper.transcribe"],
            error=e, note="module_transcribe_failed")
        print(f"  ⚠️ Python API での文字起こしに失敗({type(e).__name__})。CLIを試します")
        print(f"  📝 デバッグログ: {log_path}")
        return None, "module_failed"
    return (result.get("text") or "").strip(), None

def _transcribe_via_cli(audio_path):
    """CLI 経路。出力txtは音声ファイル名に対応するものだけを読む。"""
    audio_path = Path(audio_path)
    # 出力先を専用ディレクトリに分離する。
    # 旧実装は tmpdir 直下に出力し、失敗時に out_dir.glob("*.txt")[0] で
    # 「前のファイルのtxt」を拾って別の会議の内容を登録する事故があり得た。
    out_dir = audio_path.parent / f"_stt_{audio_path.stem}"
    out_dir.mkdir(parents=True, exist_ok=True)

    cmd_prefix = resolve_mlx_whisper_cmd()
    if not cmd_prefix:
        print("  ❌ mlx_whisper が見つかりません。")
        print("     例: pip install mlx-whisper")
        log_path = write_transcribe_debug_log(audio_path, ["mlx_whisper"], note="mlx_whisper_not_found")
        print(f"  📝 デバッグログ: {log_path}")
        return None

    temps = ",".join(str(t) for t in DECODE_OPTIONS["temperature"])
    cmd = [
        *cmd_prefix, str(audio_path),
        "--model", WHISPER_MODEL,
        "--output-format", "txt",
        "--output-dir", str(out_dir),
        "--language", "ja",
        "--condition-on-previous-text", "False",
        "--temperature", temps,
        "--compression-ratio-threshold", str(DECODE_OPTIONS["compression_ratio_threshold"]),
        "--logprob-threshold", str(DECODE_OPTIONS["logprob_threshold"]),
        "--no-speech-threshold", str(DECODE_OPTIONS["no_speech_threshold"]),
    ]
    initial_prompt = build_initial_prompt()
    if initial_prompt:
        cmd += ["--initial-prompt", initial_prompt]

    try:
        result = subprocess.run(cmd, capture_output=True, text=True,
                                timeout=1800, cwd=str(out_dir), env=os.environ.copy())
    except FileNotFoundError:
        print("  ❌ mlx_whisper コマンドを起動できませんでした。")
        print("     例: pip install mlx-whisper")
        log_path = write_transcribe_debug_log(audio_path, cmd, note="mlx_whisper_exec_not_found")
        print(f"  📝 デバッグログ: {log_path}")
        return None
    except subprocess.TimeoutExpired as e:
        print("  ❌ 文字起こしがタイムアウトしました。")
        log_path = write_transcribe_debug_log(audio_path, cmd, error=e, note="timeout")
        print(f"  📝 デバッグログ: {log_path}")
        return None
    except Exception as e:
        print(f"  ❌ 文字起こし実行で例外: {type(e).__name__}")
        log_path = write_transcribe_debug_log(audio_path, cmd, error=e, note="unexpected_exception")
        print(f"  📝 デバッグログ: {log_path}")
        return None

    if result.returncode != 0:
        print(f"  Whisperエラー: {result.stderr[:200]}")
        log_path = write_transcribe_debug_log(audio_path, cmd, result=result, note="non_zero_exit")
        print(f"  📝 デバッグログ: {log_path}")
        return None
    if "No such file or directory: 'ffmpeg'" in (result.stdout + result.stderr):
        print("  ❌ ffmpeg が見つからず音声読み込みに失敗しました。")
        log_path = write_transcribe_debug_log(audio_path, cmd, result=result, note="ffmpeg_missing_inside_mlx_whisper")
        print(f"  📝 デバッグログ: {log_path}")
        return None

    txt_path = out_dir / (audio_path.stem + ".txt")
    if not txt_path.exists():
        # 専用ディレクトリなので、ここにあるtxtは必ずこの音声由来
        candidates = list(out_dir.glob("*.txt"))
        if not candidates:
            log_path = write_transcribe_debug_log(audio_path, cmd, result=result, note="txt_not_found")
            print(f"  ⚠️ 文字起こし結果ファイルが見つかりません。デバッグログ: {log_path}")
            return None
        txt_path = candidates[0]

    transcript = txt_path.read_text(encoding="utf-8").strip()
    if not transcript:
        log_path = write_transcribe_debug_log(audio_path, cmd, result=result, note="empty_transcript")
        print(f"  ⚠️ 文字起こし結果が空です。デバッグログ: {log_path}")
        return None
    return transcript

def transcribe(audio_path):
    audio_path = Path(audio_path)
    ensure_runtime_path()

    if not resolve_ffmpeg_cmd():
        print("  ❌ ffmpeg が見つかりません。")
        print("     例: brew install ffmpeg")
        log_path = write_transcribe_debug_log(audio_path, ["ffmpeg"], note="ffmpeg_not_found")
        print(f"  📝 デバッグログ: {log_path}")
        return None

    print(f"  文字起こし実行中... (model={WHISPER_MODEL})")
    transcript, _ = _transcribe_via_module(audio_path)
    if not transcript:
        transcript = _transcribe_via_cli(audio_path)
    if not transcript:
        return None

    # 幻聴ループの検出（無音区間で定型句を連呼する Whisper 特有の失敗）
    looped = detect_repetition(transcript)
    if looped:
        print(f"  ⚠️ 同一フレーズの連続を検出: 「{looped[:30]}」")
        print("     録音冒頭の無音や極端に小さい音量が原因のことが多いです")

    transcript, n = apply_replacements(transcript)
    if n:
        print(f"  ✏️ 用語辞書で {n}箇所を補正")
    return transcript

# ── Notion ───────────────────────────────────────────────────
def notion_headers():
    return {"Authorization": f"Bearer {NOTION_TOKEN}", "Notion-Version": "2022-06-28", "Content-Type": "application/json"}

def fetch_notion_pages(strict=False):
    """strict=True：途中で失敗したら例外にする。欠けた一覧を「登録済み」の判定に使うと、二重登録になるため"""
    pages, has_more, cursor = [], True, None
    while has_more:
        payload = {"page_size": 100}
        if cursor: payload["start_cursor"] = cursor
        resp = requests.post(f"https://api.notion.com/v1/databases/{NOTION_DB_ID}/query",
                             headers=notion_headers(), json=payload, timeout=60)
        if resp.status_code != 200:
            print(f"    ⚠️ Notion取得失敗: {resp.status_code} {resp.text[:200]}")
            if strict:
                raise RuntimeError(f"Notion の一覧を取得できません（{resp.status_code}）")
            break
        data = resp.json()
        pages.extend(data.get("results", []))
        has_more = data.get("has_more", False)
        cursor = data.get("next_cursor")
    return pages

def plaud_id_from_url(url_val):
    if url_val and "/file/" in url_val:
        return url_val.split("/file/")[-1].strip()
    return None

def get_registered_ids(pages):
    ids = set()
    for p in pages:
        rt = p.get("properties", {}).get("URL", {}).get("rich_text", [])
        fid = plaud_id_from_url(rt[0].get("plain_text", "")) if rt else None
        if fid: ids.add(fid)
    return ids

def text_to_blocks(text):
    blocks = []
    for para in [p.strip() for p in text.split('\n') if p.strip()]:
        while para:
            chunk, para = para[:2000], para[2000:]
            blocks.append({"object":"block","type":"paragraph","paragraph":{"rich_text":[{"type":"text","text":{"content":chunk}}]}})
    return blocks or [{"object":"block","type":"paragraph","paragraph":{"rich_text":[{"type":"text","text":{"content":"（文字起こし結果なし）"}}]}}]

def create_notion_page(f, transcript_text):
    dt_jst = datetime.fromtimestamp(f.get("start_time", 0) / 1000, tz=JST)
    utc_iso = dt_jst.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.000Z")
    name = f.get("filename") or dt_jst.strftime("%Y-%m-%d %H:%M:%S")
    children = [{"object":"block","type":"heading_2","heading_2":{"rich_text":[{"type":"text","text":{"content":f"🎙️ {f.get('fullname', f['id'] + '.ogg')}"}}]}}]
    children.extend(text_to_blocks(transcript_text))

    payload = {
        "parent": {"database_id": NOTION_DB_ID},
        "properties": {
            "ミーティング名": {"title": [{"text": {"content": name[:100]}}]},
            "日時": {"date": {"start": utc_iso}},
            "会議時間": {"rich_text": [{"text": {"content": ms_to_hms(f.get("duration", 0))}}]},
            "状態": {"select": {"name": "文字起こし"}},
            "URL": {"rich_text": [{"text": {"content": f"https://web.plaud.ai/file/{f['id']}"}}]}
        },
        "children": children[:100]
    }
    resp = requests.post("https://api.notion.com/v1/pages", headers=notion_headers(), json=payload, timeout=60)
    if resp.status_code != 200:
        print(f"  ❌ Notion登録失敗: {resp.status_code} {resp.text[:200]}")
        return None
    page_id = resp.json().get("id")
    remaining = children[100:]
    while remaining:
        batch, remaining = remaining[:100], remaining[100:]
        requests.patch(f"https://api.notion.com/v1/blocks/{page_id}/children", headers=notion_headers(), json={"children": batch}, timeout=60)
    return page_id

def _rich_text(props, name):
    items = props.get(name, {}).get("rich_text", [])
    return items[0].get("plain_text", "") if items else ""

def _multi_select_tags(props, name):
    items = props.get(name, {}).get("multi_select", [])
    return [it.get("name", "") for it in items if it.get("name")]

def _number(props, name):
    val = props.get(name, {}).get("number")
    return val if isinstance(val, (int, float)) else 0

def to_iso_z(s):
    if not s: return ""
    try:
        dt = datetime.fromisoformat(s.replace("Z", "+00:00"))
    except ValueError:
        return s
    if dt.tzinfo is None: dt = dt.replace(tzinfo=JST)
    return dt.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.000Z")

def page_to_entry(page):
    props = page.get("properties", {})
    if page.get("archived") or page.get("in_trash"): return None
    url_val = _rich_text(props, "URL")
    notion_page_id = page.get("id", "")
    # PLAUD由来ならPLAUDのfileIdをkeyに、Drive Inbox経由などURLが無いページはNotionページIDをkeyにする
    key = plaud_id_from_url(url_val) or notion_page_id
    if not key: return None
    title_items = props.get("ミーティング名", {}).get("title", [])
    return {
        "key": key,
        "title": title_items[0].get("plain_text", "") if title_items else "",
        "date": to_iso_z((props.get("日時", {}).get("date") or {}).get("start") or ""),
        "duration": _rich_text(props, "会議時間"),
        "status": (props.get("状態", {}).get("select") or {}).get("name", ""),
        "tags": _multi_select_tags(props, "カテゴリー"),
        "permissions": _multi_select_tags(props, "権限"),
        "rawContextCount": _number(props, "原文文字数"),
        "notionPageId": notion_page_id,
        "updatedAt": None,
    }

def write_minutes_index(pages):
    entries = [e for e in (page_to_entry(p) for p in pages) if e]

    previous = {}
    if MINUTES_INDEX_PATH.exists():
        try:
            for old in json.loads(MINUTES_INDEX_PATH.read_text(encoding="utf-8")):
                previous[old.get("key")] = old
        except (json.JSONDecodeError, OSError):
            previous = {}

    now_iso = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.%f")[:-3] + "Z"
    for e in entries:
        old = previous.get(e["key"])
        unchanged = old and all(old.get(k) == e[k] for k in ("title", "date", "duration", "status", "tags", "permissions", "rawContextCount", "notionPageId"))
        e["updatedAt"] = (old.get("updatedAt") or now_iso) if unchanged else now_iso

    entries.sort(key=lambda e: e["date"], reverse=True)

    MINUTES_INDEX_PATH.parent.mkdir(parents=True, exist_ok=True)
    tmp = MINUTES_INDEX_PATH.with_name(MINUTES_INDEX_PATH.name + ".tmp")
    tmp.write_text(json.dumps(entries, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    tmp.replace(MINUTES_INDEX_PATH)
    return entries

def push_minutes_index():
    repo = str(Path.home() / "tools")
    target_file = "data/minutes/index.json"
    branch = "main"

    try:
        subprocess.run(["git", "-C", repo, "add", target_file],
                       check=True, capture_output=True, text=True)

        if subprocess.run(["git", "-C", repo, "diff", "--cached", "--quiet"],
                          capture_output=True, text=True).returncode == 0:
            print("    差分なしのためcommitをスキップ")
            return

        msg = (f"chore: update minutes index "
               f"({datetime.now(JST).strftime('%Y-%m-%d %H:%M')})")
        subprocess.run(["git", "-C", repo, "commit", "-m", msg],
                       check=True, capture_output=True, text=True)
        subprocess.run(["git", "-C", repo, "push", "origin", branch],
                       check=True, capture_output=True, text=True, timeout=180)
        print("    ✅ git push 完了")

    except subprocess.CalledProcessError as e:
        print(f"    ⚠️ git操作に失敗: {(e.stderr or '')[:500]}")
    except subprocess.TimeoutExpired:
        print("    ⚠️ git push がタイムアウトしました")

def build_index(pages=None):
    if pages is None:
        pages = fetch_notion_pages()
    entries = write_minutes_index(pages)
    print(f"    ✅ {MINUTES_INDEX_PATH} ({len(entries)}件)")
    if GIT_AUTO_PUSH:
        push_minutes_index()

def _run():
    now = datetime.now(JST).strftime("%Y-%m-%d %H:%M:%S JST")
    print(f"\n{'='*60}\nPLAUD→文字起こし→Notion開始: {now}\n{'='*60}")
    if not PLAUD_ACCOUNTS or not NOTION_TOKEN:
        print("❌ トークンが設定されていません"); progress_error("Mac にトークンが設定されていません"); return
    print(f"PLAUDアカウント: {len(PLAUD_ACCOUNTS)}件 ({', '.join(a['name'] for a in PLAUD_ACCOUNTS)})")

    load_glossary()

    print("\n[1] Notionの既存ページを取得中...")
    notion_pages = fetch_notion_pages(strict=True)
    registered_ids = get_registered_ids(notion_pages)
    print(f"    ページ: {len(notion_pages)}件 / 登録済みID: {len(registered_ids)}件")

    print("\n[2] PLAUDからファイル一覧を取得中...")
    plaud_files = get_plaud_files()
    print(f"    取得: {len(plaud_files)}件")
    if not plaud_files:
        print("❌ PLAUDからファイルを取得できませんでした"); progress_error("PLAUD の一覧を取得できません"); return

    print("\n[3] 未登録ファイルを抽出中...")
    new_files = [f for f in plaud_files if f["id"] not in registered_ids]
    new_files.sort(key=lambda x: x.get("start_time", 0))
    print(f"    未登録: {len(new_files)}件")
    if not new_files:
        print("\n✅ 新規ファイルなし。index.json を更新して終了します。")
        print("\n[4] index.json を更新中...")
        build_index(notion_pages)
        return

    print(f"\n[4] {len(new_files)}件を処理中...")
    progress_items(new_files)
    for i, f in enumerate(new_files, 1):
        file_id = f["id"]
        filename = f.get("fullname", f"{file_id}.ogg")
        name = f.get("filename", file_id)
        account = find_account(f.get("_account"))
        origin = f" <{account['name']}>" if account else ""
        print(f"\n  [{i}/{len(new_files)}] {name}{origin}")

        # 長時間の文字起こし中に別プロセスが同じファイルを拾わないよう、
        # ダウンロード直前に一度だけ再チェックする（多重起動時の保険。根本対策はロックファイル）。
        try:
            recheck_pages = fetch_notion_pages(strict=True)
        except (RuntimeError, requests.RequestException) as ex:
            print(f"  ❌ 登録済みかを確かめられません。スキップ: {ex}")
            progress_set(file_id, "err", "Notion を確認できません"); continue
        if file_id in get_registered_ids(recheck_pages):
            print(f"  ⏭️ 他プロセスが既に登録済みのためスキップ"); progress_set(file_id, "done"); continue

        progress_set(file_id, "get")
        temp_url = get_download_url(file_id, account)
        if not temp_url:
            print(f"  ❌ URL取得失敗。スキップ"); progress_set(file_id, "err", "音声のURLを取得できません"); continue

        # ファイルごとに独立した一時ディレクトリを使う。
        # 共有tmpdirだと前のファイルのtxtを拾う事故が起き得るため。
        with tempfile.TemporaryDirectory() as tmpdir:
            audio_path = Path(tmpdir) / filename
            print(f"  → ダウンロード中... ({filename})")
            if not download_audio(temp_url, str(audio_path)):
                print(f"  ❌ ダウンロード失敗。スキップ"); progress_set(file_id, "err", "音声をダウンロードできません"); continue
            print(f"  ✅ {audio_path.stat().st_size/1024/1024:.1f} MB")

            progress_set(file_id, "asr")
            transcript = transcribe(str(audio_path))

        if not transcript:
            print(f"  ❌ 文字起こし失敗。スキップ"); progress_set(file_id, "err", "文字起こしに失敗しました"); continue
        print(f"  ✅ 文字起こし完了 ({len(transcript)}文字)")

        progress_set(file_id, "reg")
        page_id = create_notion_page(f, transcript)
        if page_id:
            print(f"  ✅ Notion登録完了")
            progress_set(file_id, "done")
        else:
            progress_set(file_id, "err", "Notion に登録できません")

    print("\n[5] 最新のNotionページから index.json を更新中...")
    latest_notion_pages = fetch_notion_pages()
    build_index(latest_notion_pages)

    print(f"\n{'='*60}\n✅ 全処理完了: {datetime.now(JST).strftime('%Y-%m-%d %H:%M:%S JST')}\n{'='*60}\n")

def lock_owner_dead():
    """ロックを書いたプロセスが、もう動いていないと分かるときだけ True"""
    try:
        os.kill(int(LOCK_FILE.read_text().strip()), 0)
    except ProcessLookupError:
        return True
    except (OSError, ValueError):
        return False
    return False

def main():
    # launchd/cronの実行が重なると同じPLAUDファイルを二重処理するので排他をかける（drive_inbox.pyと同じ方式）
    if LOCK_FILE.exists():
        age = time.time() - LOCK_FILE.stat().st_mtime
        if age < LOCK_MAX_AGE_SEC and not lock_owner_dead():
            print(f"❌ 前回の実行が継続中の可能性があります（ロック経過: {int(age)}秒）。終了します。")
            print(f"   誤検知の場合は {LOCK_FILE} を削除してから再実行してください。")
            return
        print(f"⚠️ 古いロック（{int(age)}秒経過）を破棄します: {LOCK_FILE}")
    LOCK_FILE.write_text(str(os.getpid()))
    progress_start()
    try:
        _run()
    except Exception as ex:
        progress_error(str(ex)[:200])
        raise
    finally:
        _PROGRESS["end"] = int(time.time() * 1000)
        progress_save()
        print_plaud_check()
        LOCK_FILE.unlink(missing_ok=True)

if __name__ == "__main__":
    main()
