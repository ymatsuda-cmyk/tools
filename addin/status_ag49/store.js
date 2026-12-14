/* ============================================================
 * 進捗（AG-49）アドイン store.js — シートの読み書きと JSON取込の検査
 * ------------------------------------------------------------
 * シート（詳しくは README.md）
 *   進捗_AG-49        表示。A〜E 人（顧客名・文書ID・様式ID・行番号・名称）、F〜K アプリ（最新回次の判定＋バグID）、L 備考
 *   進捗_AG-49_回次   非表示。1回次＝1行（回次・回次名）。回次はフェーズの区切りで、人が作る
 *   進捗_AG-49_取込   非表示。JSON取込1回＝1行（取込番号・回次・更新日時・件数）
 *   進捗_AG-49_判定   非表示。取込×セル＝1行（判定・結果・正解・名称・モデル）
 *   進捗_AG-49_割当   非表示。バグ×セル＝1行（状況・日時・担当）
 *   進捗_AG-49_操作   非表示。画面操作の記録（追記のみ）
 *   進捗_AG-49_log    非表示。日ごとの件数
 *   バグ              表示。起票で行を追加、全セル完了で状況＝完了
 * セルのキー：顧客名＋様式ID＋文書ID＋行番号（文書の判定は0）＋工程
 * ブラウザでは window.Store、node では module.exports。
 * ============================================================ */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.Store = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  const SH = {
    prog: "進捗_AG-49", round: "進捗_AG-49_回次", imp: "進捗_AG-49_取込", judge: "進捗_AG-49_判定", link: "進捗_AG-49_割当",
    op: "進捗_AG-49_操作", log: "進捗_AG-49_log", bug: "バグ", cust: "進捗_AG-49_顧客",
  };
  const HEAD = {
    round: ["回次", "回次名", "作成日時", "作成者"],
    imp: ["取込番号", "回次", "更新日時", "取込日時", "取込者", "ファイル名", "version", "再反映回数", "前回と同じ", "OK", "NG", "未", "変化", "完了", "再発", "要確認", "新しいNG", "取り込まなかった件数"],
    judge: ["取込番号", "顧客名", "様式ID", "文書ID", "行番号", "工程", "判定", "結果", "正解", "名称", "モデル"],
    link: ["バグID", "顧客名", "様式ID", "文書ID", "行番号", "工程", "状況", "割当日時", "割当者", "対応済み日時", "対応者", "完了日時", "完了の取込番号", "再発の取込番号", "更新日時", "対応履歴"],
    op: ["日時", "操作者", "画面", "操作", "バグID", "変更前", "変更後", "件数", "対象セル", "回次", "補足"],
    log: ["日付", "全チェック", "OK", "NG", "未", "OK→NG"],
    cust: ["順位", "顧客名", "支店数", "件数", "含める顧客名", "対象", "備考", "シェア", "累計シェア"],
  };
  /* 顧客の初期値（変換率リストの上位30社。件数は 2026年1〜8月の受注伝票 20,098 件中） */
  const CUST_TOTAL = 20098;
  const CUST_SEED = [[1,"マツヤ",16,3031],[2,"西原洋食",7,1536],[3,"協同食品",5,1110],[4,"リカマン",1,867],[5,"FIS",3,847],[6,"TATSUMI",2,760],[7,"アサヒグラント",2,684],[8,"アクト中食",1,524],[9,"EC",1,474],[10,"丸大食品",1,397],[11,"三本珈琲",10,372],[12,"イタリアンフーズ",1,355],[13,"ユーロトレーディング",1,333],[14,"亀屋食品",4,278],[15,"大和食品",1,243],[16,"国分",1,238],[17,"諏訪角",1,235],[18,"川島食品",1,215],[19,"ニッカネ",5,214],[20,"久世",4,170],[21,"有限会社ミレイコ…",null,168],[22,"株式会社フードフ…",null,164],[23,"日進畜産工業",2,164],[24,"有限会社イマニシ",null,163],[25,"千駄木腰塚",5,153],[26,"協和物産株式会社",null,150],[27,"永和物産",4,146],[28,"FUSAYOSHI",4,136],[29,"岩田産業",10,133],[30,"株式会社成城石井",null,124]];
  const STEPS = [
    { k: "E", l: "様式", s: "様式", doc: 1, col: 5 },
    { k: "F", l: "顧客", s: "顧客", doc: 1, col: 6 },
    { k: "G", l: "出荷先", s: "出荷先", doc: 1, col: 7 },
    { k: "H", l: "納期", s: "納期", doc: 1, col: 8 },
    { k: "I", l: "商品", s: "商品", doc: 0, col: 9 },
    { k: "J", l: "数量", s: "数量", doc: 0, col: 10 },
  ];
  /* 古い呼び方 → 新しい呼び方（シートの見出し・発生起因の読み替え） */
  const OLD = { "様式判定": "様式", "取引先": "顧客", "出荷予定": "納期", "商品名": "商品", "個数": "数量" };
  const HEADER_ROWS = 2;      // 進捗_AG-49 は3行目から
  const BUG_HEADER_ROWS = 3;  // バグ は4行目から
  const COL = { cust: 0, doc: 1, form: 2, line: 3, name: 4, first: 5, last: 10 }; // F〜K が判定
  /* D列が「行番号」か（行番号列を入れる前の古い並びなら false） */
  function hasLineCol(values) { const h1 = values[0] || [], h2 = values[1] || []; return str(h2[3]) === "行番号" || str(h1[3]) === "行番号"; }
  /* 行番号列を入れる前の並び（D2 が「名称」か「商品名」）なら true */
  function needsLineCol(values) { const h2 = values[1] || []; return !hasLineCol(values) && (str(h2[3]) === "名称" || str(h2[3]) === "商品名"); }
  const FILL = { ng: "#FCE4D6", un: "#FCE4D6", wait: "#DDEBF7", recur: "#F8CBAD", left: "#FFF2CC", done: "#E2EFDA" };

  /* ---------- 小物 ---------- */
  const str = v => (v === null || v === undefined) ? "" : String(v).trim();
  const pad = (n, w) => String(n).padStart(w || 2, "0");
  function nowText(d) { d = d || new Date(); return `${d.getFullYear()}/${pad(d.getMonth() + 1)}/${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`; }
  function dayText(d) { d = d || new Date(); return `${d.getFullYear()}/${pad(d.getMonth() + 1)}/${pad(d.getDate())}`; }
  function serialToDay(v) { const d = new Date(Math.round((v - 25569) * 86400000)); return `${d.getUTCFullYear()}/${pad(d.getUTCMonth() + 1)}/${pad(d.getUTCDate())}`; }
  const z2h = s => s.replace(/[０-９]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0));
  function parseIds(v) {
    const out = [];
    z2h(str(v)).replace(/[、，・\s]+/g, ",").split(",").forEach(x => { const n = parseInt(x, 10); if (n > 0 && out.indexOf(n) < 0) out.push(n); });
    return out.sort((a, b) => a - b);
  }
  /* "OK" / "NG（1,3）" / "OK（2）" / "" → {v, bugs} */
  function parseCell(v) {
    const s = z2h(str(v)).replace(/\s/g, "");
    if (!s) return { v: "", bugs: [] };
    const m = /^(OK|NG)(?:[（(]([0-9,、，・]*)[)）])?/i.exec(s);
    if (m) return { v: m[1].toUpperCase(), bugs: parseIds(m[2] || "") };
    return { v: "", bugs: [], raw: s };
  }
  const stepByK = k => STEPS.find(s => s.k === k);
  const stepByLabel = l => { l = str(l); return STEPS.find(s => s.l === l) || STEPS.find(s => s.l === OLD[l]); };
  function colLetter(i) { let s = ""; i++; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }
  const A1 = (r, c) => colLetter(c) + (r + 1);

  /* ---------- 進捗_AG-49 → 文書とセル ---------- */
  /* values: A列〜L列（1行目から）。B列（文書ID）に値のある行が文書の先頭。A列は結合可（上の値を引き継ぐ）。
     D列＝行番号（JSONの行番号と照合）、E列＝名称。oldLayout=true は行番号列を入れる前の並び（D列＝名称）。
     L列（備考）が「削除」の行は除外（文書の先頭行なら文書ごと）。空行が2行続いたところで一覧は終わり（その下のメモ書きは読まない） */
  function buildModel(values, oldLayout) {
    const docs = [], cells = [];
    const old = oldLayout === undefined ? !hasLineCol(values) : oldLayout;
    let cur = null, lastCust = "", blank = 0, skipDoc = false;
    for (let r = HEADER_ROWS; r < values.length; r++) {
      const v = values[r] || [];
      const cust = str(v[0]), doc = str(v[1]), form = str(v[2]), name = str(v[old ? 3 : 4]), lineRaw = old ? "" : str(v[3]);
      if (!cust && !doc && !name) { if (++blank >= 2 && docs.length) break; continue; } // 空行が2行続いたら一覧の終わり（下のメモ書きは読まない）
      blank = 0;
      if (cust) lastCust = cust; // 除外行でもA列の顧客名は引き継ぐ（下の行の顧客名が空欄のため）
      // L列（備考）が「削除」の行は読まない。文書の先頭行が「削除」ならその文書は丸ごと除外、途中の行なら その行だけ除外
      const del = str(v[11]).replace(/\s/g, "") === "削除";
      if (doc) skipDoc = del; else if (!cur) skipDoc = del;
      if (del || skipDoc) continue;
      if (doc || !cur) { cur = { g: docs.length, key: String(docs.length), cust: lastCust, doc: doc, form: form, items: [], rows: [], lines: [], firstRow: r }; docs.push(cur); }
      cur.items.push(name); cur.rows.push(r); cur.lines.push(lineRaw);
    }
    // 行番号：D列の値（正の整数・文書内で重複なし）。空欄や重複は上からの並び順で補う
    docs.forEach(d => {
      const used = {}, out = [];
      d.lines.forEach((x, i) => { const n = parseInt(z2h(x), 10); if (n > 0 && String(n) === z2h(x).replace(/\.0+$/, "") && !used[n]) { used[n] = 1; out[i] = n; } });
      let next = 1; d.lines = d.items.map((_, i) => { if (out[i]) return out[i]; while (used[next]) next++; used[next] = 1; return next; });
    });
    docs.forEach((d, gi) => STEPS.forEach(st => {
      if (st.doc) cells.push({ id: `${gi}-${st.k}`, g: gi, step: st.k, item: null, r: d.firstRow, c: st.col, line: 0 });
      else d.items.forEach((it, ii) => cells.push({ id: `${gi}-${st.k}${ii}`, g: gi, step: st.k, item: ii, r: d.rows[ii], c: st.col, line: d.lines[ii] }));
    }));
    return { docs: docs, cells: cells };
  }
  const keyJoin = a => a.map(x => String(x)).join("\u0001");
  function keyOfCell(model, c) { const d = model.docs[c.g]; return keyJoin([d.cust, d.form, d.doc, c.line, stepByK(c.step).l]); }
  function keyFromParts(cust, form, doc, line, step) { const st = stepByLabel(step); return keyJoin([str(cust), str(form), str(doc), parseInt(line, 10) || 0, st ? st.l : str(step)]); }
  const keyText = k => k.split("\u0001").join("/");
  function keyIndex(model) { const m = {}; model.cells.forEach(c => { m[keyOfCell(model, c)] = c.id; }); return m; }

  /* ---------- JSON取込の検査 ---------- */
  const TS_RE = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}\.\d{3}$/;
  /* 判定の組 { 判定, 結果, 正解 } → {v,res,ans} / {err} */
  function judgeOf(x, where) {
    if (x === undefined || x === null) return { v: "", res: "", ans: "" };
    if (typeof x !== "object" || Array.isArray(x)) return { err: `${where}：判定の形が違います（{ "判定", "結果", "正解" }）` };
    if (!("判定" in x) || !("結果" in x) || !("正解" in x)) return { err: `${where}：判定・結果・正解が揃っていません` };
    const raw = x["判定"] === null ? "" : x["判定"];
    if (typeof raw !== "string") return { err: `${where}：判定の値が違います（${JSON.stringify(raw)}）` };
    const v = raw.trim().toUpperCase();
    if (v !== "OK" && v !== "NG" && v !== "") return { err: `${where}：判定の値が違います（${JSON.stringify(raw)}）` };
    const t = y => (y === null || y === undefined) ? "" : (typeof y === "object" ? JSON.stringify(y) : String(y));
    return { v: v, res: t(x["結果"]), ans: t(x["正解"]) };
  }
  /* 戻り値：{ fatal:[], issues:[{kind,msg}], ts, version, set:{cellId:{v,res,ans,name,model}}, docsIn, skipped } */
  function parseImport(text, model) {
    /* newDocs：シートにない文書（顧客名は取引先グループがあればそれ）、newItems：シートの文書にない行番号 */
    const out = { fatal: [], issues: [], ts: "", version: "", set: {}, docsIn: 0, skipped: 0, newDocs: [], newItems: [] };
    let j;
    try { j = JSON.parse(String(text).replace(/^﻿/, "")); } catch (e) { out.fatal.push("JSONとして読めません（" + e.message + "）"); return out; }
    if (!j || typeof j !== "object" || Array.isArray(j)) { out.fatal.push("JSONの形が違います（{ … } で始まる必要があります）"); return out; }
    out.version = str(j.version);
    const ts = j["更新日時"];
    if (typeof ts !== "string" || !TS_RE.test(ts)) out.fatal.push(`更新日時の書式が違います（YYYY-MM-DDThh:mm:ss.SSS、時差なし）：${ts === undefined ? "なし" : JSON.stringify(ts)}`);
    else out.ts = ts;
    const arr = j["文書"];
    if (!Array.isArray(arr) || !arr.length) { out.fatal.push("「文書」がありません（1件以上の配列）"); return out; }
    const idx = {}, byDoc = {};
    model.docs.forEach(d => { idx[keyJoin([d.cust, d.form, d.doc])] = d; (byDoc[d.doc] = byDoc[d.doc] || []).push(d); });
    const seenG = {};
    const seenDoc = {};
    arr.forEach((jd, i) => {
      if (!jd || typeof jd !== "object" || Array.isArray(jd)) { out.issues.push({ kind: "エラー", msg: `文書${i + 1}件目：形が違います` }); out.skipped++; return; }
      const cust = str(jd["顧客名"]), form = str(jd["様式ID"]), docId = str(jd["文書ID"]);
      const label = `${cust} 様式${form} 文書${docId}`;
      const dk = keyJoin([cust, form, docId]);
      if (seenDoc[dk]) { out.fatal.push(`同じ文書が2つ以上あります：${label}`); return; }
      seenDoc[dk] = 1;
      // 文書の決め方：顧客名＋様式ID＋文書ID → 取引先グループ＋様式ID＋文書ID → 顧客（取引先グループ）が同じで文書IDがシートに1つだけならそれ（APIの顧客名は支店まで・様式IDが空のことがあるため）
      const grp = str(jd["取引先グループ"]);
      let d = idx[dk] || (grp ? idx[keyJoin([grp, form, docId])] : null);
      if (!d && byDoc[docId] && byDoc[docId].length === 1 && (byDoc[docId][0].cust === grp || byDoc[docId][0].cust === cust)) d = byDoc[docId][0];
      if (!d) {
        if (!docId) { out.issues.push({ kind: "エラー", msg: `${label}：文書IDがありません` }); out.skipped++; return; }
        const nd = { cust: grp || cust, form: form, doc: docId, items: [] }, seenL = {};
        (Array.isArray(jd["商品明細"]) ? jd["商品明細"] : []).forEach(it => { const ln = it && it["行番号"]; if (Number.isInteger(ln) && ln > 0 && !seenL[ln]) { seenL[ln] = 1; nd.items.push({ line: ln, name: str(it["名称"]) }); } });
        nd.items.sort((a, b) => a.line - b.line);
        if (!nd.cust) { out.issues.push({ kind: "エラー", msg: `${label}：顧客名・取引先グループがありません` }); out.skipped++; return; }
        out.newDocs.push(nd); out.skipped++; return;
      }
      if (seenG[d.g]) { out.fatal.push(`同じ文書が2つ以上あります：${label}`); return; }
      seenG[d.g] = 1;
      out.docsIn++;
      const mdl = str(jd["モデル"]);
      // 文書の判定：1つでもエラーなら文書の判定（4つ）は取り込まない
      const dj = {}; let bad = false;
      STEPS.filter(s => s.doc).forEach(st => {
        const r = judgeOf(jd[st.l], `${label}・${st.l}`);
        if (r.err) { out.issues.push({ kind: "エラー", msg: r.err }); bad = true; } else dj[st.k] = r;
      });
      if (bad) out.skipped++;
      else STEPS.filter(s => s.doc).forEach(st => { out.set[`${d.g}-${st.k}`] = Object.assign({ name: "", model: mdl }, dj[st.k]); });
      // 商品明細：行番号で商品を決める（名称は照合しない）
      const items = jd["商品明細"];
      if (!Array.isArray(items)) { out.issues.push({ kind: "エラー", msg: `${label}：商品明細がありません` }); out.skipped++; return; }
      const seenLine = {};
      items.forEach((it, k) => {
        const where = `${label}・商品明細${k + 1}件目`;
        if (!it || typeof it !== "object") { out.issues.push({ kind: "エラー", msg: `${where}：形が違います` }); out.skipped++; return; }
        const line = it["行番号"];
        if (typeof line !== "number" || !Number.isInteger(line) || line < 1) { out.issues.push({ kind: "エラー", msg: `${where}：行番号が整数ではありません（${JSON.stringify(line)}）` }); out.skipped++; return; }
        if (seenLine[line]) { out.fatal.push(`同じ行番号が2つ以上あります：${label}・行番号${line}`); return; }
        seenLine[line] = 1;
        const ii = d.lines.indexOf(line);
        if (ii < 0) { out.newItems.push({ g: d.g, line: line, name: str(it["名称"]) }); out.skipped++; return; }
        const rs = {}; let ibad = false;
        STEPS.filter(s => !s.doc).forEach(st => {
          const r = judgeOf(it[st.l], `${label}・行番号${line}・${st.l}`);
          if (r.err) { out.issues.push({ kind: "エラー", msg: r.err }); ibad = true; } else rs[st.k] = r;
        });
        if (ibad) { out.skipped++; return; }
        const name = str(it["名称"]);
        STEPS.filter(s => !s.doc).forEach(st => { out.set[`${d.g}-${st.k}${ii}`] = Object.assign({ name: name, model: mdl }, rs[st.k]); });
      });
    });
    return out;
  }

  /* ---------- Excel ---------- */
  /* 使用範囲を A1 起点の2次元配列にする */
  function toMatrix(rg) {
    if (!rg || rg.isNullObject) return [];
    const out = [];
    const r0 = rg.rowIndex || 0, c0 = rg.columnIndex || 0;
    (rg.values || []).forEach((row, i) => { const a = []; for (let j = 0; j < c0; j++) a.push(""); out[r0 + i] = a.concat(row); });
    for (let i = 0; i < out.length; i++) if (!out[i]) out[i] = [];
    return out;
  }
  function usedRange(ws) {
    const rg = ws.getUsedRangeOrNullObject ? ws.getUsedRangeOrNullObject(true) : ws.getUsedRange(true);
    rg.load("values,rowIndex,columnIndex,rowCount,columnCount");
    return rg;
  }
  async function loadAll() {
    return Excel.run(async ctx => {
      const wss = ctx.workbook.worksheets, ws = {}, ur = {}, out = { exists: {}, values: {} };
      Object.keys(SH).forEach(k => { ws[k] = wss.getItemOrNullObject(SH[k]); ws[k].load("isNullObject"); });
      await ctx.sync();
      Object.keys(SH).forEach(k => { out.exists[k] = !ws[k].isNullObject; if (out.exists[k]) ur[k] = usedRange(ws[k]); });
      await ctx.sync();
      Object.keys(ur).forEach(k => { out.values[k] = toMatrix(ur[k]); });
      return out;
    });
  }
  /* 文字列のまま書く（日時などが日付に変わらないように "@"） */
  function writeRows(ws, r0, rows, ncol) {
    if (!rows.length) return;
    const rg = ws.getRangeByIndexes(r0, 0, rows.length, ncol);
    rg.numberFormat = rows.map(() => { const a = []; for (let j = 0; j < ncol; j++) a.push("@"); return a; });
    rg.values = rows.map(r => { const a = []; for (let j = 0; j < ncol; j++) a.push(r[j] === undefined || r[j] === null ? "" : String(r[j])); return a; });
  }
  /* 行が多いときは分けて書き、そのつど sync する（Excel Online のタイムアウト対策） */
  async function writeRowsChunked(ctx, ws, r0, rows, ncol, size) {
    size = size || 200;
    for (let i = 0; i < rows.length; i += size) { writeRows(ws, r0 + i, rows.slice(i, i + size), ncol); await ctx.sync(); }
  }
  /* 進捗_AG-49 の判定列（F〜K）をまとめて書く：値は1回、色は色ごとに複数セルをまとめて（RangeAreas） */
  async function writeProgBlock(ctx, ws, r0, matrix, fills, reds) {
    const n = matrix.length; if (!n) return;
    const blk = ws.getRangeByIndexes(r0, COL.first, n, COL.last - COL.first + 1);
    blk.values = matrix; blk.format.fill.clear(); blk.format.font.color = "#000000"; blk.format.font.bold = false;
    await ctx.sync();
    const multi = typeof Office !== "undefined" && Office.context && Office.context.requirements && Office.context.requirements.isSetSupported("ExcelApi", "1.9") && ws.getRanges;
    const apply = (addrs, fn) => {
      if (multi) { for (let i = 0; i < addrs.length; i += 150) fn(ws.getRanges(addrs.slice(i, i + 150).join(","))); }
      else addrs.forEach(a => fn(ws.getRange(a)));
    };
    Object.keys(fills).forEach(color => apply(fills[color], r => { r.format.fill.color = color; }));
    apply(reds, r => { r.format.font.color = "#C00000"; r.format.font.bold = true; });
    await ctx.sync();
  }
  function clearRows(ws, r0, n, ncol) { if (n > 0) ws.getRangeByIndexes(r0, 0, n, ncol).clear("Contents"); }
  function addHiddenSheet(ctx, key) {
    const ws = ctx.workbook.worksheets.add(SH[key]);
    writeRows(ws, 0, [HEAD[key]], HEAD[key].length);
    ws.getRangeByIndexes(0, 0, 1, HEAD[key].length).format.font.bold = true;
    ws.visibility = "Hidden";
    return ws;
  }
  /* 進捗_AG-49 のセル書き込み：changes=[{r,c,text,fill,red}] */
  function writeProg(ws, changes) {
    changes.forEach(ch => {
      const cell = ws.getCell(ch.r, ch.c);
      cell.values = [[ch.text]];
      if (ch.fill) cell.format.fill.color = ch.fill; else cell.format.fill.clear();
      cell.format.font.color = ch.red ? "#C00000" : "#000000";
      cell.format.font.bold = !!ch.red;
    });
  }
  /* コメント（最新回次の結果／正解）。map: {"r,c": text}。F〜K列以外・見出し行は触らない */
  async function rewriteComments(ctx, ws, map, maxRow) {
    try {
      const cs = ws.comments; cs.load("items"); await ctx.sync();
      const locs = cs.items.map(c => { c.load("content"); const l = c.getLocation(); l.load("rowIndex,columnIndex"); return l; });
      await ctx.sync();
      const want = Object.assign({}, map);
      cs.items.forEach((c, i) => {
        const r = locs[i].rowIndex, col = locs[i].columnIndex, k = r + "," + col;
        if (col < COL.first || col > COL.last || r < HEADER_ROWS || r > maxRow) return;
        if (want[k] !== undefined && want[k] === c.content) { delete want[k]; return; }
        c.delete();
      });
      await ctx.sync();
      const ks = Object.keys(want);
      for (let i = 0; i < ks.length; i += 40) {
        ks.slice(i, i + 40).forEach(k => { const [r, c] = k.split(",").map(Number); cs.add(SH.prog + "!" + A1(r, c), want[k]); });
        await ctx.sync();
      }
      return true;
    } catch (e) { return false; }
  }

  return {
    SH, HEAD, STEPS, OLD, HEADER_ROWS, BUG_HEADER_ROWS, FILL, COL, hasLineCol, needsLineCol,
    str, nowText, dayText, serialToDay, parseIds, parseCell, stepByK, stepByLabel, A1,
    buildModel, keyOfCell, keyFromParts, keyText, keyIndex, parseImport, judgeOf,
    CUST_TOTAL, CUST_SEED, loadAll, writeRows, writeRowsChunked, writeProgBlock, clearRows, addHiddenSheet, writeProg, rewriteComments,
  };
});
