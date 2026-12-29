#!/usr/bin/env python3
"""run_watch.py — 「今すぐ実行」の見張り役（Mac に常駐。MinutesStock の「今すぐ取り込む」からの依頼を待つ）

  画面 → GAS → minutes-data の run/req.json → （約10秒おきに確認）→ この見張り役
  見張り役 → run/state.json（進み具合。会議名などは管理者の鍵で暗号化）→ 画面

依頼は2つだけ
  check … 待ちの一覧を調べ直す（plaud_pending.py）
  run   … 待ちを処理する（plaud_transcribe_notion.py・retranscribe.py・minutes_worker.py を順に呼ぶ）
取り込みの本体は今までのスクリプトのまま。毎日の cron で動いた分の進み具合も、同じように画面へ出す。

使い方
  python run_watch.py check      設定を確かめ、待ちの一覧を表示する（何も処理しない）
  python run_watch.py install    ログイン中は常に動くように登録する（launchd）
  python run_watch.py uninstall  登録をやめる
"""
import json
import os
import pathlib
import plistlib
import re
import shlex
import shutil
import subprocess
import sys
import time
import traceback

from m2common import ENV, GitHub, HOME, load_keys
from m2crypto import jwk_to_priv, new_dek, open_json, pub_raw_b64, seal_json, unwrap_dek, wrap_dek

ADMIN_ROLE = "xYz"
REQ, STATE = "run/req.json", "run/state.json"
POLL_SEC = 10
REQ_MAX_AGE = 15 * 60 * 1000      # Mac が止まっていた間の古い依頼は、あとから急に動かさない
BEAT_SEC = 240                    # 処理中は、変化がなくても、この間隔で知らせる
JOB_TIMEOUT = 6 * 3600
LABEL = "com.minutes2.runwatch"
HERE = pathlib.Path(__file__).resolve().parent
CONF = HOME / "run_watch.json"    # install が見つけた、PLAUD 用の Python と置き場所
SEEN = HOME / "run_watch_seen.json"
PROGRESS = HOME / "plaud_progress.json"
PLAUD_STATUS = pathlib.Path(ENV.get("PLAUD_STATUS_FILE") or HOME / "plaud_status.json").expanduser()
PLAUD_LOCK = pathlib.Path("/tmp/plaud_transcribe_notion.lock")
LOG = pathlib.Path(ENV.get("MINUTES2_LOG_DIR") or "~/scripts/logs").expanduser() / "run_watch.log"
MARK = "@@PENDING "
ACTIVE = ("get", "asr", "reg")
now_ms = lambda: int(time.time() * 1000)


def log(msg):
    line = time.strftime("%Y-%m-%d %H:%M:%S ") + msg
    print(line, flush=True)
    try:
        LOG.parent.mkdir(parents=True, exist_ok=True)
        if LOG.exists() and LOG.stat().st_size > 5 * 1024 * 1024:
            LOG.replace(LOG.with_suffix(".log.1"))
        with open(LOG, "a", encoding="utf-8") as f:
            f.write(line + "\n")
    except OSError:
        pass


def read_json(path, default=None):
    try:
        return json.loads(pathlib.Path(path).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return default


def plaud_running():
    """取り込みが動いているか（cron で始まった分も含む）。止まったまま残ったロックは、動いていないとみなす"""
    try:
        os.kill(int(PLAUD_LOCK.read_text().strip()), 0)
        return True
    except PermissionError:
        return True
    except (OSError, ValueError):
        return False


class Watcher:
    def __init__(self, gh=None, keys=None, conf=None):
        self.gh = gh or GitHub()
        keys = keys or load_keys()
        role = keys["roles"][ADMIN_ROLE]
        self.gid = role["gid"]
        self.priv = jwk_to_priv(role["priv"])
        self.dek = new_dek()
        self.k = {self.gid: wrap_dek(self.dek, pub_raw_b64(self.priv.public_key()))}
        self.conf = conf or read_json(CONF, {}) or {}
        self.etag = None
        self.req_cache = None
        self.seen = (read_json(SEEN, {}) or {}).get("id")
        self.items = {}          # id → 画面に出す1行
        self.phase, self.error, self.checked, self.req = "idle", "", 0, self.seen
        self.sent, self.sent_at = None, 0
        self._up_at = 0
        self.ext = False         # cron など、ほかから始まった取り込みを見ている

    # ---------- GitHub ----------

    def fetch_req(self):
        """依頼を読む。変わっていなければ 304 で返り、GitHub の回数制限には数えられない"""
        h = {"Accept": "application/vnd.github.raw+json"}
        if self.etag:
            h["If-None-Match"] = self.etag
        r = self.gh.s.get(self.gh._url(REQ), params={"ref": self.gh.branch}, headers=h, timeout=30)
        if r.status_code == 304:
            return self.req_cache
        if r.status_code == 404:
            return None
        r.raise_for_status()
        self.etag, self.req_cache = r.headers.get("ETag"), json.loads(r.text)
        return self.req_cache

    def publish(self, force=False):
        body = {"items": sorted(self.items.values(), key=lambda x: x.get("start") or 0), "error": self.error, "accounts": self.accounts()}
        key = json.dumps([self.phase, self.req, self.checked, body], ensure_ascii=False, sort_keys=True)
        if not force and key == self.sent:
            return
        st = {"v": 1, "at": now_ms(), "phase": self.phase, "req": self.req, "checked": self.checked,
              "k": self.k, "d": seal_json(self.dek, body)}
        try:
            self.gh.write(STATE, json.dumps(st), "run state")
            self.sent, self.sent_at = key, time.time()
        except Exception as ex:  # noqa: BLE001  知らせが書けなくても、処理は続ける
            log(f"進み具合を書けませんでした: {ex}")

    @staticmethod
    def accounts():
        st = read_json(PLAUD_STATUS, {}) or {}
        return [{k: a.get(k) for k in ("name", "ok", "err", "cliErr")} for a in st.get("accounts", [])]

    # ---------- 一覧 ----------

    def upload_items(self):
        """アプリから登録した音声（文字起こし待ち・文字起こし中）"""
        out = {}
        for e in self.gh.get_json("index.json", []) or []:
            if e.get("st") not in ("tw", "tr") and e["id"] not in self.items:
                continue
            old = self.items.get(e["id"])
            if old and old["st"] == "done":
                continue
            title = old["title"] if old else ""
            if not old:
                w = (e.get("k") or {}).get(self.gid)
                try:
                    title = open_json(unwrap_dek(w, self.priv), e["m"]).get("title", "")
                except Exception:  # noqa: BLE001  題名が読めなくても、件数には入れる
                    title = "（題名を読めません）"
            try:
                start = int(time.mktime(time.strptime(e.get("date", "")[:16], "%Y-%m-%dT%H:%M")) * 1000)
            except ValueError:
                start = 0
            st = {"tw": "tw", "tr": "asr", "err": "err"}.get(e.get("st"), "done")
            it = {"id": e["id"], "title": title, "start": start, "dur": e.get("dur") or 0, "acc": "", "src": "audio",
                  "st": st, "err": (e.get("err") or "") if st == "err" else ""}
            it["since"] = old["since"] if old and old["st"] == st and old.get("since") else now_ms()
            out[e["id"]] = it
        return out

    def pending(self):
        """→ (PLAUD と再取得の行, エラー)"""
        py, home = self.conf.get("python"), self.conf.get("plaud")
        if not py or not home:
            return {}, "PLAUD の取り込みの場所が分かりません（install をやり直してください）"
        try:
            r = subprocess.run([py, "-u", "plaud_pending.py"], cwd=home, capture_output=True, text=True, timeout=300)
        except (OSError, subprocess.TimeoutExpired) as ex:
            return {}, f"待ちの確認に失敗しました（{type(ex).__name__}）"
        line = next((x for x in reversed(r.stdout.splitlines()) if x.startswith(MARK)), None)
        if not line:
            log(f"plaud_pending.py が失敗しました: {(r.stderr or r.stdout)[-800:]}")
            return {}, "待ちの確認に失敗しました（Mac の run_watch.log を見てください）"
        res = json.loads(line[len(MARK):])
        rows = {x["id"]: {**x, "src": "plaud"} for x in res["plaud"]}
        rows.update({x["id"]: {**x, "src": "redo"} for x in res["redo"]})
        return rows, res.get("error") or ""

    def check(self):
        self.phase, self.error = "checking", ""
        self.publish()
        if plaud_running():      # 取り込み中は PLAUD へ同時に入らない（自動更新のトークンを取り合わないため）
            self.ext = True
            self.phase = "running"
            self.publish()
            return
        rows, err = self.pending()
        if err:                  # 確かめられなかったときは「0件」に見せず、前の一覧を残す
            rows = {k: v for k, v in self.items.items() if v["src"] != "audio" and v["st"] in ("sync", "redo", "err")} | rows
        self.items = {}
        self.items = {**rows, **self.upload_items()}
        self.phase, self.error = "idle", err
        if not err:
            self.checked = now_ms()
        self.publish()

    # ---------- 実行 ----------

    def merge_progress(self, since=0):
        p = read_json(PROGRESS, {}) or {}
        if p.get("start", 0) < since:
            return None
        for x in p.get("items", []):
            self.items[x["id"]] = {**x, "src": "plaud"}
        return p

    def spawn(self, cmd, cwd, tick):
        """子プロセスを動かし、終わるまで数秒おきに tick() して進み具合を知らせる → 終了コード"""
        if shutil.which("caffeinate"):
            cmd = ["caffeinate", "-i", *cmd]
        LOG.parent.mkdir(parents=True, exist_ok=True)
        with open(LOG.with_name("run_watch_jobs.log"), "a", encoding="utf-8") as out:
            p = subprocess.Popen(cmd, cwd=cwd, stdout=out, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL,
                                 env={**os.environ, "PYTHONUNBUFFERED": "1"})
            began = time.time()
            while p.poll() is None:
                time.sleep(3)
                try:
                    tick()
                    self.publish(force=time.time() - self.sent_at > BEAT_SEC)
                except Exception as ex:  # noqa: BLE001
                    log(f"進み具合を確かめられませんでした: {ex}")
                if time.time() - began > JOB_TIMEOUT:
                    p.terminate()
                    log("6時間を超えたので止めました: " + " ".join(cmd))
        return p.returncode

    def set(self, iid, st, err=""):
        if iid in self.items:
            self.items[iid].update(st=st, err=err, since=now_ms())

    def refresh_uploads(self):
        if time.time() - self._up_at < 15:
            return
        self._up_at = time.time()
        self.items.update(self.upload_items())

    def worker(self):
        self.spawn([sys.executable, str(HERE / "minutes_worker.py")], str(HERE), self.refresh_uploads)
        self._up_at = 0
        self.refresh_uploads()

    def run(self):
        self.phase, self.error = "running", ""
        self.publish()
        if plaud_running():      # もう動いているなら、二重に始めず、その進み具合を見せる
            self.ext = True
            return
        py, home = self.conf["python"], self.conf["plaud"]
        # 1. アプリから登録した音声
        self.items = {k: v for k, v in self.items.items() if v["st"] != "done"}
        self.items.update(self.upload_items())
        if any(v["src"] == "audio" and v["st"] in ("tw", "asr") for v in self.items.values()):
            self.worker()
        # 2. PLAUD：取得 → 文字起こし → Notion 登録
        t0 = now_ms()
        for v in self.items.values():
            if v["src"] == "plaud" and v["st"] == "err":
                v.update(st="sync", err="")
        code = self.spawn([py, "-u", "plaud_transcribe_notion.py"], home, lambda: self.merge_progress(t0))
        p = self.merge_progress(t0)
        if p is None:
            self.error = "取り込みを始められませんでした（Mac の run_watch_jobs.log を見てください）"
        elif p.get("error") or code:
            self.error = p.get("error") or "取り込みが途中で止まりました"
        self.close_plaud(p)
        # 3. Notion で「再取得」にしたもの（1件ずつ）
        for v in [x for x in self.items.values() if x["src"] == "redo" and x["st"] in ("redo", "err")]:
            self.set(v["id"], "asr")
            self.publish()
            code = self.spawn([py, "-u", "retranscribe.py", "--page-id", v["id"]], home, lambda: None)
            self.set(v["id"], "err" if code else "done", "文字起こしに失敗しました" if code else "")
        # 4. MinutesStock へ（Notion から取り込み、要約待ちにする）
        self.phase = "finishing"
        self.publish()
        self.worker()
        self.phase = "idle"
        self.checked = now_ms() if not self.error else self.checked
        self.publish()
        n = [v["st"] for v in self.items.values()]
        log(f"実行が終わりました：完了 {n.count('done')}件・失敗 {n.count('err')}件" + (f"・{self.error}" if self.error else ""))

    def close_plaud(self, p):
        """終わったのに途中のままの行を、待ちか失敗に直す"""
        listed = {x["id"] for x in (p or {}).get("items", [])}
        for v in self.items.values():
            if v["src"] != "plaud":
                continue
            if v["st"] in ACTIVE:
                v.update(st="err", err="途中で止まりました")
            elif v["st"] == "sync" and p and not p.get("error") and v["id"] not in listed:
                v.update(st="done")   # ほかで登録済みになっていた

    # ---------- 見張り ----------

    def follow_external(self):
        """cron などで始まった取り込みの進み具合を出す"""
        if plaud_running():
            if not self.ext:
                self.items = {k: v for k, v in self.items.items() if v["st"] != "done"}
            self.ext, self.phase, self.error = True, "running", ""
            self.merge_progress()
            self.publish(force=time.time() - self.sent_at > BEAT_SEC)
        elif self.ext:
            self.ext = False
            p = self.merge_progress()
            self.error = (p or {}).get("error") or ""
            self.close_plaud(p)
            self.phase, self.checked = "idle", now_ms() if not self.error else self.checked
            self.publish()

    def step(self):
        self.follow_external()
        if not self.ext and any(v["src"] == "audio" and v["st"] in ("tw", "asr") for v in self.items.values()):
            self.refresh_uploads()   # 5分おきの監視（minutes_worker.py）が文字起こししている分
            self.publish()
        q = self.fetch_req()
        if not q or not q.get("id") or q["id"] == self.seen:
            return
        self.seen = self.req = q["id"]
        SEEN.write_text(json.dumps({"id": self.seen}))   # 処理の前に覚える（途中で落ちても、同じ依頼を繰り返さない）
        if now_ms() - int(q.get("at") or 0) > REQ_MAX_AGE:
            log("古い依頼なので見送りました")
            self.publish()
            return
        log(f"依頼を受けました: {q.get('cmd')}")
        try:
            {"run": self.run, "check": self.check}[q.get("cmd")]()
        except Exception as ex:  # noqa: BLE001
            log(f"失敗しました: {ex}\n{traceback.format_exc()}")
            self.phase, self.error = "idle", f"Mac で失敗しました：{str(ex)[:150]}"
            self.publish(force=True)

    def forever(self):
        log("見張りを始めました")
        wait = POLL_SEC
        while True:
            try:
                self.step()
                wait = POLL_SEC
            except Exception as ex:  # noqa: BLE001  通信が切れても、間をあけて続ける
                wait = min(wait * 2, 300)
                log(f"確認できませんでした（{wait}秒後にやり直します）: {ex}")
            time.sleep(wait)


# ---------- 設定 ----------

def cron_python(text):
    """crontab の中から、取り込みを動かしている Python を探す"""
    path = "/usr/bin:/bin"
    for line in text.splitlines():
        line = line.strip()
        m = re.match(r"PATH\s*=\s*(.+)", line)
        if m:
            path = m[1].strip().strip("\"'")
        if line.startswith("#") or "plaud_transcribe_notion.py" not in line:
            continue
        m = re.search(r"(\S*python[\d.]*)\s+(?:-\S+\s+)*(\S*plaud_transcribe_notion\.py)", line)
        if m:
            py = os.path.expandvars(os.path.expanduser(m[1].strip("\"'")))
            return py if "/" in py else shutil.which(py, path=path)
    return None


def find_plaud(argv):
    home = pathlib.Path("~/scripts/plaud").expanduser()
    if not (home / "plaud_pending.py").is_file():
        raise SystemExit(f"{home} に plaud_pending.py がありません")
    opt = argv[argv.index("--python") + 1] if "--python" in argv[:-1] else None
    tab = subprocess.run(["crontab", "-l"], capture_output=True, text=True).stdout
    for py in filter(None, [opt, cron_python(tab), (read_json(CONF, {}) or {}).get("python"), sys.executable, shutil.which("python3")]):
        test = "import requests, importlib.util as u, shutil, sys; sys.exit(0 if u.find_spec('mlx_whisper') else 3)"
        try:
            ok = subprocess.run([py, "-c", test], capture_output=True).returncode == 0
        except OSError:
            ok = False
        if ok:
            return {"python": py, "plaud": str(home)}
        print(f"  ・{py} は使えません（requests か mlx_whisper がありません）")
    raise SystemExit("取り込みに使う Python が見つかりません。--python /パス/python3 を付けてやり直してください")


def setup(argv):
    conf = find_plaud(argv)
    print(f"✓ 取り込みの Python：{conf['python']}")
    w = Watcher(conf=conf)
    w.gh.check()
    print("✓ GitHub")
    rows, err = w.pending() if not plaud_running() else ({}, "いま取り込み中なので、一覧の確認は飛ばしました")
    print(f"{'✗ ' + err if err else '✓ PLAUD・Notion'}")
    rows.update(w.upload_items())
    print(f"  待ち {len(rows)}件")
    for v in rows.values():
        print(f"   - {v['title']}")
    return conf


def install(argv):
    conf = setup(argv)
    HOME.mkdir(parents=True, exist_ok=True)
    CONF.write_text(json.dumps(conf, ensure_ascii=False, indent=2))
    LOG.parent.mkdir(parents=True, exist_ok=True)
    plist = pathlib.Path(f"~/Library/LaunchAgents/{LABEL}.plist").expanduser()
    plist.parent.mkdir(parents=True, exist_ok=True)
    err = str(LOG.with_name("run_watch_launchd.err"))
    with open(plist, "wb") as f:
        plistlib.dump({"Label": LABEL, "ProgramArguments": [sys.executable, str(HERE / "run_watch.py")], "WorkingDirectory": str(HERE),
                       "RunAtLoad": True, "KeepAlive": True, "ThrottleInterval": 30, "StandardOutPath": "/dev/null", "StandardErrorPath": err}, f)
    dom = f"gui/{os.getuid()}"
    subprocess.run(["launchctl", "bootout", f"{dom}/{LABEL}"], capture_output=True)
    time.sleep(1)
    r = subprocess.run(["launchctl", "bootstrap", dom, str(plist)], capture_output=True, text=True)
    if r.returncode:
        raise SystemExit("登録できませんでした: " + shlex.quote(r.stderr.strip()))
    print("✓ 見張り役を登録しました（ログ：" + str(LOG) + "）")


def main():
    cmd = sys.argv[1] if len(sys.argv) > 1 else ""
    if cmd == "check":
        setup(sys.argv)
    elif cmd == "install":
        install(sys.argv)
    elif cmd == "uninstall":
        subprocess.run(["launchctl", "bootout", f"gui/{os.getuid()}/{LABEL}"], capture_output=True)
        pathlib.Path(f"~/Library/LaunchAgents/{LABEL}.plist").expanduser().unlink(missing_ok=True)
        print("✓ 登録をやめました")
    else:
        import fcntl
        lock = open("/tmp/minutes2_runwatch.lock", "w")
        try:
            fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
        except BlockingIOError:
            raise SystemExit("見張り役は、もう動いています")
        Watcher().forever()


if __name__ == "__main__":
    main()
