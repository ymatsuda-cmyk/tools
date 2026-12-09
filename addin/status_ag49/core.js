/* ============================================================
 * 進捗（AG-49）アドイン core.js — Excelに依存しない処理
 * ------------------------------------------------------------
 * ・「進捗_AG-49」シートの値 → 画面用のモデル
 * ・OK / NG（バグID。複数可：NG（1,3））/ 未 の解析と書式化
 * ・OK→NG（一度OKになった後にNGへ戻った）の判定
 * ・バグ別の件数（解消済みも含む）
 * ・集計（進捗率・工程別・顧客×工程）とフィルタ
 * ブラウザでは window.ProgressCore、node では module.exports。
 * ============================================================ */
(function (root, factory) {
  if (typeof module === "object" && module.exports) module.exports = factory();
  else root.ProgressCore = factory();
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  /* ---------- シート定義 ---------- */
  const SHEET = "進捗_AG-49";
  const LOG_SHEET = "進捗_AG-49_log";
  const BUG_SHEET = "バグ";
  const HEADER_ROWS = 2;          // 1〜2行目は見出し。3行目からデータ
  const BUG_HEADER_ROWS = 3;      // バグシートは4行目からデータ
  const BUG_COL = { id: 0, title: 1, status: 2, updated: 3, owner: 4, cause: 7 };
  const BUG_DONE = "完了";
  const BUG_WAIT = ["修正", "確認"]; // 「確認待ち」とみなす状況
  const COL = { cust: 0, doc: 1, form: 2, product: 3, note: 10 }; // A,B,C,D,K
  const HIDDEN_COL0 = 26;         // AA列から：最終OK日時×6、OK→NG日時×6、解消済みバグID×6（非表示）
  const STEPS = [
    { key: "E", col: 4, label: "様式判定", short: "様式", level: "doc" },
    { key: "F", col: 5, label: "取引先",   short: "取引", level: "doc" },
    { key: "G", col: 6, label: "出荷先",   short: "出荷先", level: "doc" },
    { key: "H", col: 7, label: "出荷予定", short: "予定", level: "doc" },
    { key: "I", col: 8, label: "商品名",   short: "商品", level: "item" },
    { key: "J", col: 9, label: "個数",     short: "個数", level: "item" },
  ];
  const NS = STEPS.length;
  const HIDDEN_HEADERS = STEPS.map(s => "_最終OK_" + s.label)
    .concat(STEPS.map(s => "_OK→NG_" + s.label))
    .concat(STEPS.map(s => "_解消済みバグ_" + s.label));

  /* ---------- 小物 ---------- */
  const str = v => (v === null || v === undefined) ? "" : String(v).trim();
  const pad = n => String(n).padStart(2, "0");
  function fmtDate(d) {
    return d.getFullYear() + "/" + pad(d.getMonth() + 1) + "/" + pad(d.getDate()) + " " + pad(d.getHours()) + ":" + pad(d.getMinutes());
  }
  function dayKey(d) { return d.getFullYear() + "/" + pad(d.getMonth() + 1) + "/" + pad(d.getDate()); }
  /* 非表示列の日時：文字列（推奨）／Excelのシリアル値のどちらでも読む */
  function readStamp(v) {
    if (v === null || v === undefined || v === "") return "";
    if (typeof v === "number" && isFinite(v)) {
      const d = new Date(Math.round((v - 25569) * 86400000));
      return d.getUTCFullYear() + "/" + pad(d.getUTCMonth() + 1) + "/" + pad(d.getUTCDate()) + " " + pad(d.getUTCHours()) + ":" + pad(d.getUTCMinutes());
    }
    return str(v);
  }
  function parseStamp(s) {
    const m = /^(\d{4})\/(\d{1,2})\/(\d{1,2})(?:\s+(\d{1,2}):(\d{2}))?/.exec(str(s));
    if (!m) return null;
    return new Date(+m[1], +m[2] - 1, +m[3], +(m[4] || 0), +(m[5] || 0));
  }
  function colLetter(i) { let s = ""; i++; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }
  function addr(row, col) { return colLetter(col) + (row + 1); }
  const z2h = s => s.replace(/[０-９]/g, c => String.fromCharCode(c.charCodeAt(0) - 0xFEE0));
  /* "1,3" / "1、3" / 3 → [1,3]（重複なし・昇順） */
  function parseIds(v) {
    const s = z2h(str(v)).replace(/[、，・\s]+/g, ",");
    const out = [];
    s.split(",").forEach(x => { const n = parseInt(x, 10); if (n > 0 && out.indexOf(n) < 0) out.push(n); });
    return out.sort((a, b) => a - b);
  }
  const idsText = ids => (ids || []).join(",");
  const sameIds = (a, b) => idsText(a) === idsText(b);

  /* ---------- セル値 ---------- */
  /* "OK" / "NG（3）" / "NG（1,3）" / "NG(1、3)" / "NG" / "" を解析 */
  function parseCell(v) {
    const s = z2h(str(v)).replace(/\s/g, "");
    if (!s) return { st: "", bugs: [] };
    if (/^OK$/i.test(s)) return { st: "OK", bugs: [] };
    const m = /^NG(?:[（(]([0-9,、，・]*)[)）])?/i.exec(s);
    if (m) return { st: "NG", bugs: parseIds(m[1] || "") };
    return { st: "?", bugs: [], raw: str(v) }; // 想定外の値（そのまま表示）
  }
  function formatCell(st, bugs) {
    if (st === "OK") return "OK";
    if (st === "NG") return bugs && bugs.length ? "NG（" + idsText(bugs) + "）" : "NG";
    return "";
  }
  /* 一覧の狭いセル用：NG1 / NG1+（複数）/ NG / OK / 未 */
  function stateLabel(st, bugs) {
    if (st === "OK") return "OK";
    if (st === "NG") return !bugs || !bugs.length ? "NG" : "NG" + bugs[0] + (bugs.length > 1 ? "+" : "");
    if (st === "?") return "?";
    return "未";
  }
  function stateLabelFull(st, bugs, raw) {
    if (st === "OK") return "OK";
    if (st === "NG") return formatCell("NG", bugs);
    if (st === "?") return raw || "?";
    return "未";
  }

  /* ---------- モデル ---------- */
  /* values: シートA列〜L列の2次元配列（1行目から）
     hidden: AA列〜AR列の2次元配列（1行目から、無ければ空） */
  function buildModel(values, hidden) {
    hidden = hidden || [];
    const rows = [], groups = [];
    let cur = null, lastCust = "";
    for (let r = HEADER_ROWS; r < values.length; r++) {
      const v = values[r] || [];
      const product = str(v[COL.product]);
      const docId = str(v[COL.doc]);
      const cust = str(v[COL.cust]);
      if (!product && !docId && !cust) continue;           // 空行
      if (cust) lastCust = cust;                              // 顧客名は結合セル→上の値を引き継ぐ
      if (docId || !cur) {                                    // 帳票IDのある行が帳票の先頭
        cur = { g: groups.length, firstRow: r, cust: lastCust, docId: docId, formId: str(v[COL.form]), rows: [] };
        groups.push(cur);
      }
      const row = { id: "r" + r, r: r, group: cur, cust: cur.cust, docId: cur.docId, formId: cur.formId, product: product, note: str(v[COL.note]), units: {} };
      cur.rows.push(row);
      rows.push(row);
    }
    const units = [];
    const mkUnit = (step, r, group, row) => {
      const v = values[r] || [], h = hidden[r] || [];
      const si = STEPS.indexOf(step);
      const p = parseCell(v[step.col]);
      const u = {
        id: addr(r, step.col), step: step, r: r, c: step.col, group: group, row: row,
        cust: group.cust, docId: group.docId, formId: group.formId,
        products: step.level === "doc" ? group.rows.map(x => x.product) : [row.product],
        st: p.st, bugs: p.bugs, raw: p.raw || "",
        lastOK: readStamp(h[si]), flip: readStamp(h[si + NS]), resolved: parseIds(h[si + NS * 2]),
      };
      units.push(u);
      return u;
    };
    groups.forEach(g => {
      STEPS.forEach(step => {
        if (step.level === "doc") {
          const u = mkUnit(step, g.firstRow, g, g.rows[0]);
          g.rows.forEach(row => { row.units[step.key] = u; });
        } else {
          g.rows.forEach(row => { row.units[step.key] = mkUnit(step, row.r, g, row); });
        }
      });
    });
    return { rows: rows, groups: groups, units: units, lastRow: values.length - 1 };
  }

  function isRegression(u) { return u.st === "NG" && !!u.lastOK; }
  function hasBug(u, id) { return u.st === "NG" && u.bugs.indexOf(+id) >= 0; }

  /* 読み込み時の整合：手でExcelを直した分も非表示列に反映する
     ・OKなのに最終OK日時が空 → 今を記録
     ・NGで最終OK日時あり、OK→NG日時が空 → 今を記録（OK→NG）
     ・NG以外なのにOK→NG日時あり → 消す
     ・今付いているバグIDが「解消済み」に残っていたら外す */
  function reconcile(units, now) {
    const stamp = fmtDate(now || new Date());
    const dirty = [];
    units.forEach(u => {
      let changed = false;
      if (u.st === "OK" && !u.lastOK) { u.lastOK = stamp; changed = true; }
      if (u.st === "NG" && u.lastOK && !u.flip) { u.flip = stamp; changed = true; }
      if (u.st !== "NG" && u.flip) { u.flip = ""; changed = true; }
      const keep = u.resolved.filter(id => u.bugs.indexOf(id) < 0);
      if (keep.length !== u.resolved.length) { u.resolved = keep; changed = true; }
      if (changed) dirty.push(u);
    });
    return dirty;
  }

  /* 1セルの変更を計算する。変更が無ければ null
     op = { mode, bugs, bug, from, to }
       "OK"   : OK にする
       "NG"   : NG にし、バグIDを bugs（配列）にする（セル詳細）
       ""     : 未にする
       "ADD"  : バグ bug を追加（OK・未ならNG（bug）。bug無しならNGにするだけ）
       "SWAP" : バグ from を to に付け替え（from が付いているセルだけ）
       "REMOVE": バグ bug を外す＝解消。残りが無ければ OK
       "RESTORE": 直前の状態 snapshot に戻す（解消の取り消し） */
  function planChange(u, op, now) {
    const stamp = fmtDate(now || new Date());
    let st = u.st === "?" ? "" : u.st, bugs = u.bugs.slice(), resolved = u.resolved.slice();
    const m = op.mode;
    if (m === "RESTORE") {
      const s = op.snapshot;
      if (!s) return null;
      return finish(u, s.st, s.bugs.slice(), s.resolved.slice(), s.lastOK, s.flip, op);
    }
    if (m === "OK") { st = "OK"; bugs = []; }
    else if (m === "") { st = ""; bugs = []; }
    else if (m === "NG") { st = "NG"; bugs = parseIds(idsText(op.bugs)); }
    else if (m === "ADD") {
      if (st !== "NG") { st = "NG"; bugs = []; }
      if (op.bug && bugs.indexOf(+op.bug) < 0) bugs = parseIds(idsText(bugs.concat([+op.bug])));
    } else if (m === "SWAP") {
      if (st !== "NG" || bugs.indexOf(+op.from) < 0 || !op.to || +op.from === +op.to) return null;
      bugs = parseIds(idsText(bugs.filter(b => b !== +op.from).concat([+op.to])));
    } else if (m === "REMOVE") {
      if (st !== "NG" || bugs.indexOf(+op.bug) < 0) return null;
      bugs = bugs.filter(b => b !== +op.bug);
      if (resolved.indexOf(+op.bug) < 0) resolved = parseIds(idsText(resolved.concat([+op.bug])));
      if (!bugs.length) st = "OK";
    } else return null;
    // 付いたバグは解消済みから外す
    resolved = resolved.filter(id => bugs.indexOf(id) < 0);
    let lastOK = u.lastOK, flip = u.flip;
    if (st === "OK") { lastOK = stamp; flip = ""; }
    else if (st === "NG") { flip = lastOK ? (u.st === "NG" && u.flip ? u.flip : stamp) : ""; }
    else { flip = ""; }
    return finish(u, st, bugs, resolved, lastOK, flip, op);
  }
  function finish(u, st, bugs, resolved, lastOK, flip, op) {
    if (st === u.st && sameIds(bugs, u.bugs) && sameIds(resolved, u.resolved)) return null;
    return {
      unit: u, op: op, value: formatCell(st, bugs), st: st, bugs: bugs, resolved: resolved, lastOK: lastOK, flip: flip,
      before: stateLabelFull(u.st, u.bugs, u.raw), after: stateLabelFull(st, bugs),
      regression: st === "NG" && !!lastOK && !(u.st === "NG" && u.flip),
      snapshot: { st: u.st === "?" ? "" : u.st, bugs: u.bugs.slice(), resolved: u.resolved.slice(), lastOK: u.lastOK, flip: u.flip },
    };
  }
  function applyPlan(ch) {
    Object.assign(ch.unit, { st: ch.st, bugs: ch.bugs.slice(), resolved: ch.resolved.slice(), lastOK: ch.lastOK, flip: ch.flip, raw: "" });
  }
  function commentText(ch, reason, bulkCount) {
    let t = "[進捗] ";
    if (ch.op && ch.op.mode === "REMOVE") t += "バグ" + ch.op.bug + " 解消確認：";
    if (ch.op && ch.op.mode === "STILL") t += "バグ" + ch.op.bug + " 確認：まだNG";
    else t += ch.before + " → " + ch.after;
    if (ch.regression) t += " 【OK→NG】";
    if (reason) t += " ／ " + reason;
    if (bulkCount > 1) t += " （一括 " + bulkCount + "件）";
    return t;
  }

  /* ---------- 集計 ---------- */
  /* NGはセル単位で数える（NG（1,3）も1件） */
  function stats(model, now, days) {
    days = days || 7;
    const t = { total: 0, ok: 0, ng: 0, none: 0, reg: 0, regRecent: 0, ngNoId: 0 };
    const bySteps = STEPS.map(s => ({ key: s.key, label: s.label, total: 0, ok: 0, ng: 0, none: 0, reg: 0 }));
    const custs = [];
    const heat = {}; // cust -> stepKey -> {ng, none, total}
    const limit = new Date((now || new Date()).getTime() - days * 86400000);
    model.units.forEach(u => {
      const s = bySteps[STEPS.indexOf(u.step)];
      t.total++; s.total++;
      if (u.st === "OK") { t.ok++; s.ok++; }
      else if (u.st === "NG") { t.ng++; s.ng++; if (!u.bugs.length) t.ngNoId++; }
      else { t.none++; s.none++; }
      if (isRegression(u)) {
        t.reg++; s.reg++;
        const f = parseStamp(u.flip);
        if (f && f >= limit) t.regRecent++;
      }
      if (!heat[u.cust]) { heat[u.cust] = {}; custs.push(u.cust); }
      const h = heat[u.cust][u.step.key] || (heat[u.cust][u.step.key] = { ng: 0, none: 0, ok: 0, total: 0 });
      h.total++;
      if (u.st === "NG") h.ng++; else if (u.st === "OK") h.ok++; else h.none++;
    });
    t.done = t.ok + t.ng;
    t.rate = t.total ? Math.round(t.done / t.total * 100) : 0;
    t.docs = model.groups.length;
    t.items = model.rows.length;
    t.forms = Array.from(new Set(model.groups.map(g => g.formId))).length;
    return { total: t, steps: bySteps, custs: custs, heat: heat };
  }

  /* バグ別：そのバグが付いているセル（open）と、解消済みのセル（resolved）
     NG（1,3）はバグ1・バグ3それぞれに1件 */
  function bugStats(model, bugs) {
    const m = {};
    const get = id => m[id] || (m[id] = { id: id, open: [], resolved: [] });
    model.units.forEach(u => {
      if (u.st === "NG") u.bugs.forEach(id => get(id).open.push(u));
      u.resolved.forEach(id => { if (!hasBug(u, id)) get(id).resolved.push(u); });
    });
    (bugs || []).forEach(b => { if (!b.done) get(b.id); });
    return Object.keys(m).map(Number).sort((a, b) => a - b).map(id => {
      const x = m[id], b = (bugs || []).find(y => y.id === id) || null;
      return {
        id: id, bug: b, title: b ? b.title : "", status: b ? b.status : "", owner: b ? b.owner : "", cause: b ? b.cause : "",
        done: b ? b.done : false, waiting: b ? BUG_WAIT.indexOf(b.status) >= 0 : false,
        open: x.open, resolved: x.resolved, total: x.open.length + x.resolved.length,
      };
    });
  }

  /* ---------- フィルタ ---------- */
  /* 一覧（②）：行単位
     f = { cust, form, text, bug: ""|"none"|数値文字列, ngSteps: [stepKey], reg: bool } */
  function filterRows(model, f) {
    const text = str(f.text).toLowerCase();
    return model.rows.filter(row => {
      if (f.cust && row.cust !== f.cust) return false;
      if (f.form && row.formId !== f.form) return false;
      if (text && row.product.toLowerCase().indexOf(text) < 0) return false;
      const us = STEPS.map(s => row.units[s.key]);
      if (f.bug === "none") { if (us.some(u => u.bugs.length)) return false; }
      else if (f.bug) { if (!us.some(u => hasBug(u, f.bug))) return false; }
      if (f.ngSteps && f.ngSteps.length) { if (!f.ngSteps.some(k => row.units[k].st === "NG")) return false; }
      if (f.reg) { if (!us.some(isRegression)) return false; }
      return true;
    });
  }
  /* 一括変更（④）：1工程のセル単位
     f = { step, states: ["OK","NG","","REG"], cust, form, text, bug } */
  function filterUnits(model, f) {
    const text = str(f.text).toLowerCase();
    return model.units.filter(u => {
      if (u.step.key !== f.step) return false;
      if (f.cust && u.cust !== f.cust) return false;
      if (f.form && u.formId !== f.form) return false;
      if (text && !u.products.some(p => p.toLowerCase().indexOf(text) >= 0)) return false;
      if (f.bug === "none") { if (u.bugs.length) return false; }
      else if (f.bug) { if (!hasBug(u, f.bug)) return false; }
      if (f.states && f.states.length) {
        const hit = f.states.some(s => s === "REG" ? isRegression(u) : (s === "" ? (u.st === "" || u.st === "?") : u.st === s));
        if (!hit) return false;
      }
      return true;
    });
  }
  /* 使われているバグIDと件数（セル数） */
  function bugIdsInUse(model) {
    const m = {};
    model.units.forEach(u => { if (u.st === "NG") u.bugs.forEach(id => { m[id] = (m[id] || 0) + 1; }); });
    return Object.keys(m).map(Number).sort((a, b) => a - b).map(id => ({ id: id, count: m[id] }));
  }
  /* 顧客 → 帳票 のグループ（解消確認用） */
  function groupByDoc(units) {
    const out = [];
    units.forEach(u => {
      let c = out.find(x => x.cust === u.cust);
      if (!c) { c = { cust: u.cust, docs: [] }; out.push(c); }
      let d = c.docs.find(x => x.group === u.group);
      if (!d) { d = { group: u.group, docId: u.docId, formId: u.formId, units: [] }; c.docs.push(d); }
      d.units.push(u);
    });
    out.forEach(c => c.docs.forEach(d => d.units.sort((a, b) => a.r - b.r || a.c - b.c)));
    return out;
  }

  /* ---------- バグシート ---------- */
  /* A:ID B:タイトル C:状況 D:更新日 E:担当者 H:発生起因、4行目から */
  function parseBugs(values) {
    const list = [];
    for (let r = BUG_HEADER_ROWS; r < (values || []).length; r++) {
      const v = values[r] || [];
      const id = parseInt(z2h(str(v[BUG_COL.id])), 10);
      if (!id || isNaN(id)) continue;
      const status = str(v[BUG_COL.status]);
      list.push({ id: id, r: r, title: str(v[BUG_COL.title]), status: status, owner: str(v[BUG_COL.owner]), cause: str(v[BUG_COL.cause]), done: status === BUG_DONE });
    }
    return list;
  }
  /* 選択肢：完了以外。発生起因が工程と同じものを先に */
  function bugChoices(bugs, stepLabel) {
    const open = bugs.filter(b => !b.done);
    const match = stepLabel ? open.filter(b => b.cause && b.cause.indexOf(stepLabel) >= 0) : [];
    const rest = open.filter(b => match.indexOf(b) < 0);
    return { match: match, rest: rest };
  }

  /* ---------- 日次ログ ---------- */
  const LOG_HEADERS = ["日付", "全チェック", "OK", "NG", "未", "OK→NG"];
  function logRow(st, now) {
    const t = st.total;
    return [dayKey(now || new Date()), t.total, t.ok, t.ng, t.none, t.reg];
  }
  /* ログ（見出し付き2次元配列）に今日の行を入れる／差し替える。行番号(0始まり)を返す */
  function upsertLog(values, row) {
    const rows = (values || []).slice(1);
    const i = rows.findIndex(v => readDay(v[0]) === row[0]);
    return i >= 0 ? i + 1 : Math.max(1, (values || []).length);
  }
  function readDay(v) {
    if (typeof v === "number" && isFinite(v)) {
      const d = new Date(Math.round((v - 25569) * 86400000));
      return d.getUTCFullYear() + "/" + pad(d.getUTCMonth() + 1) + "/" + pad(d.getUTCDate());
    }
    const d = parseStamp(v);
    return d ? dayKey(d) : str(v);
  }

  return {
    SHEET, LOG_SHEET, BUG_SHEET, BUG_COL, BUG_DONE, BUG_WAIT, HEADER_ROWS, COL, HIDDEN_COL0, STEPS, HIDDEN_HEADERS, LOG_HEADERS,
    str, fmtDate, dayKey, readStamp, parseStamp, colLetter, addr, readDay, parseIds, idsText,
    parseCell, formatCell, stateLabel, stateLabelFull, buildModel, isRegression, hasBug, reconcile, planChange, applyPlan, commentText,
    stats, bugStats, filterRows, filterUnits, bugIdsInUse, groupByDoc, parseBugs, bugChoices, logRow, upsertLog,
  };
});
