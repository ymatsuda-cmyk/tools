#!/usr/bin/env python3
"""plaud_pending.py — 待ちの一覧だけを調べる（文字起こしも登録もしない）

・PLAUD にあって、Notion に未登録の録音（同期待ち）
・Notion で状態が「再取得」のページ（文字起こし待ち）

minutes/mac/run_watch.py が呼び、最後の1行（@@PENDING に続く JSON）を読む。
"""
import json
import sys
from datetime import datetime

import plaud_transcribe_notion as PN

MARK = "@@PENDING "


def redo_items(pages):
    out = []
    for p in pages:
        props = p.get("properties", {})
        sel = (props.get("状態") or {}).get("select") or {}
        if sel.get("name") != "再取得":
            continue
        title = "".join(x.get("plain_text", "") for x in (props.get("ミーティング名") or {}).get("title", []))
        start = ((props.get("日時") or {}).get("date") or {}).get("start") or ""
        try:
            ms = int(datetime.fromisoformat(start.replace("Z", "+00:00")).timestamp() * 1000)
        except ValueError:
            ms = 0
        out.append({"id": p["id"], "title": title, "start": ms, "dur": 0, "acc": "", "st": "redo", "err": ""})
    return out


def collect():
    if not PN.PLAUD_ACCOUNTS or not PN.NOTION_TOKEN:
        raise RuntimeError("Mac にトークンが設定されていません")
    pages = PN.fetch_notion_pages(strict=True)
    known = PN.get_registered_ids(pages)
    files = PN.get_plaud_files()
    items = [PN.progress_item(f) for f in files if f["id"] not in known]
    items.sort(key=lambda x: x["start"])
    return {"plaud": items, "redo": redo_items(pages), "error": "" if files else "PLAUD の一覧を取得できません"}


def main():
    try:
        res = collect()
    except Exception as ex:  # noqa: BLE001  理由を画面に出すため
        res = {"plaud": [], "redo": [], "error": str(ex)[:200] or type(ex).__name__}
    print(MARK + json.dumps(res, ensure_ascii=False))
    return 1 if res["error"] else 0


if __name__ == "__main__":
    sys.exit(main())
