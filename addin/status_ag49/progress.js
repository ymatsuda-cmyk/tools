/* ============================================================
 * 進捗（AG-49）アドイン progress.js — タスクペイン
 * ------------------------------------------------------------
 * ② 一覧        : 「進捗_AG-49」シートの E〜J 列（工程）を表示・絞り込み
 * ③ セル詳細    : 1セルを OK / NG（バグID）/ 未 に変更、コメント履歴を表示
 * ④ 一括変更    : 1工程を選んで絞り込み、選んだセルをまとめて変更
 * ⑤ ダッシュボード: dashboard.html をダイアログで開いて集計を表示
 *
 * 書き込みのたびに
 *   ・セルのコメントに履歴を追記（[進捗] 前 → 後 ／ 理由）
 *   ・非表示列（AA〜AL）に 最終OK日時 / OK→NG日時 を記録
 *   ・「進捗_AG-49_log」シート（非表示）に当日の集計を記録
 * A〜D 列（顧客名・帳票ID・様式ID・商品名）は人が事前に入力する。
 * ============================================================ */
"use strict";

const APP_VERSION = "rev_20261209_e";
const C = window.ProgressCore;
const COMMON_BASE = "https://ymatsuda-cmyk.github.io/tools/addin/common";
const LOG_KEEP_DAYS = 60;      // ダッシュボードに送る日次ログの日数
const RECENT_DAYS = 7;         // 「直近の OK→NG」とみなす日数
const MAX_COLS = 12;           // A〜L

/* ---------- 状態 ---------- */
let model = { rows: [], groups: [], units: [] };
let bugs = [];                 // バグシートの全行
let demoMode = false;
let busy = false;
let listF = { cust: "", form: "", text: "", bug: "", ngSteps: [], reg: false };
let listFlat = false, listClosed = new Set(), docClosed = new Set();   // ② 顧客・帳票ごと／閉じた顧客／閉じた帳票（先頭行番号）
let bulkF = { step: "I", states: [], cust: "", form: "", text: "", bug: "" };
let bulkSel = new Set();       // 選択中のセルID（例 "I3"）
let bulkMode = "";             // "OK" | "NG" | "" | "ID"
let bulkModeSet = false;
let bulkBug = null, bulkFrom = null;   // 追加するバグ／付け替え元
let cellUnitId = null, cellMode = null, cellBugs = [];
let verifyTab = "open", verifyBug = null, verifyFlat = false, verifyClosed = new Set(), verifyShowDone = false;
let verifyUndo = {};        // "セルID:バグID" → 解消前の状態（このセッションだけ取り消し可）
let verifyStill = new Set(); // このセッションで「まだNG」にした "セルID:バグID"
let focusRowId = null;
let dashDialog = null;

/* ============================================================
   起動
   ============================================================ */
if (window.Office) Office.onReady(() => init());
else window.addEventListener("DOMContentLoaded", () => init());

async function init() {
  bindStatic();
  await reload();
}

function bindStatic() {
  if (bindStatic.done) return; bindStatic.done = true;
  const on = (id, ev, fn) => document.getElementById(id).addEventListener(ev, fn);
  on("f-cust", "change", e => { listF.cust = e.target.value; renderSummary(); renderList(); });
  on("f-form", "change", e => { listF.form = e.target.value; renderList(); });
  on("f-bug", "change", e => { listF.bug = e.target.value; renderList(); });
  on("f-text", "input", e => { listF.text = e.target.value; renderList(); });
  on("b-cust", "change", e => { bulkF.cust = e.target.value; renderBulk(); });
  on("b-form", "change", e => { bulkF.form = e.target.value; renderBulk(); });
  on("b-bug", "change", e => { bulkF.bug = e.target.value; renderBulk(); });
  on("b-text", "input", e => { bulkF.text = e.target.value; renderBulk(); });
  document.addEventListener("keydown", e => { if (e.key === "Escape" && cellUnitId) closeCell(); });
}

async function reload() {
  setBusy(true);
  try {
    if (!window.Office || !window.Excel) { demoMode = true; loadDemo(); }
    else await loadExcel();
  } catch (e) {
    console.error(e);
    toast("読み込みに失敗しました：" + errMsg(e), true);
  } finally { setBusy(false); }
  document.getElementById("demo-badge").hidden = !demoMode;
  renderAll();
  pushDashboard();
}

/* ============================================================
   Excel 入出力
   ============================================================ */
function supports(set, ver) {
  try { return !!(Office.context.requirements && Office.context.requirements.isSetSupported(set, ver)); } catch (e) { return false; }
}

async function loadExcel() {
  let reconciled = [];
  await Excel.run(async ctx => {
    const wb = ctx.workbook;
    let ws = wb.worksheets.getItemOrNullObject(C.SHEET);
    await ctx.sync();
    if (ws.isNullObject) {
      ws = wb.worksheets.add(C.SHEET);
      ws.getRange("A1:K2").values = [
        ["顧客名", "帳票ID", "様式ID", "", "工程①プロセス", "", "", "", "", "", "備考"],
        ["", "", "", "商品名", "様式判定", "取引先", "出荷先", "出荷予定", "商品名", "個数", ""],
      ];
      ws.getRange("A1:K2").format.font.bold = true;
      toast("「" + C.SHEET + "」シートを作成しました。A〜D列に帳票と商品を入力してください。");
    }
    ws.activate();
    const used = ws.getUsedRange(true);
    used.load("rowIndex,rowCount");
    await ctx.sync();
    const n = Math.max(used.rowIndex + used.rowCount, C.HEADER_ROWS);
    const main = ws.getRangeByIndexes(0, 0, n, MAX_COLS); main.load("values");
    const hid = ws.getRangeByIndexes(0, C.HIDDEN_COL0, n, C.HIDDEN_HEADERS.length); hid.load("values");
    const bws = wb.worksheets.getItemOrNullObject(C.BUG_SHEET);
    await ctx.sync();
    let bugVals = [];
    if (!bws.isNullObject) {
      const bu = bws.getUsedRange(true); bu.load("values");
      await ctx.sync();
      bugVals = bu.values;
    }
    model = C.buildModel(main.values, hid.values);
    bugs = C.parseBugs(bugVals);

    // 非表示列の見出しと整合
    ensureHiddenHeader(ws, hid.values);
    reconciled = C.reconcile(model.units, new Date());
    reconciled.forEach(u => { writeHidden(ws, u, u.lastOK, u.flip, u.resolved); fmtCell(ws.getCell(u.r, u.c), u.st, C.isRegression(u)); });
    await ctx.sync();
    await writeLog(ctx);
  });
  if (reconciled.length) console.info("[progress] reconciled", reconciled.length);
}

function ensureHiddenHeader(ws, hidVals) {
  const row = (hidVals && hidVals[1]) || [];
  if (C.HIDDEN_HEADERS.every((h, i) => C.str(row[i]) === h)) return;
  const r = ws.getRangeByIndexes(1, C.HIDDEN_COL0, 1, C.HIDDEN_HEADERS.length);
  r.values = [C.HIDDEN_HEADERS];
  r.format.font.color = "#808080";
  ws.getRangeByIndexes(0, C.HIDDEN_COL0, 1, C.HIDDEN_HEADERS.length).getEntireColumn().columnHidden = true;
}
/* 非表示列：最終OK日時・OK→NG日時・解消済みバグID */
function writeHidden(ws, u, lastOK, flip, resolved) {
  const si = C.STEPS.indexOf(u.step), n = C.STEPS.length;
  [[lastOK || ""], [flip || ""], [C.idsText(resolved)]].forEach((v, k) => {
    const c = ws.getCell(u.r, C.HIDDEN_COL0 + n * k + si);
    c.numberFormat = [["@"]]; c.values = [v];
  });
}
function fmtCell(range, st, reg) {
  if (st === "NG") {
    range.format.fill.color = reg ? "#F8CBAD" : "#FCE4D6";
    range.format.font.color = reg ? "#C00000" : "#000000";
    range.format.font.bold = !!reg;
  } else {
    range.format.fill.clear();
    range.format.font.color = "#000000";
    range.format.font.bold = false;
  }
}

async function writeLog(ctx) {
  const wb = ctx.workbook;
  let lws = wb.worksheets.getItemOrNullObject(C.LOG_SHEET);
  await ctx.sync();
  if (lws.isNullObject) {
    lws = wb.worksheets.add(C.LOG_SHEET);
    lws.getRange("A1:F1").values = [C.LOG_HEADERS];
    lws.visibility = "Hidden";
    await ctx.sync();
  }
  const used = lws.getUsedRange(true); used.load("values");
  await ctx.sync();
  const row = C.logRow(C.stats(model), new Date());
  const i = C.upsertLog(used.values, row);
  const r = lws.getRangeByIndexes(i, 0, 1, row.length);
  r.numberFormat = [["@", "0", "0", "0", "0", "0"]];
  r.values = [row];
  await ctx.sync();
  logCache = used.values.slice(1).filter((v, k) => k + 1 !== i).map(v => [C.readDay(v[0]), +v[1] || 0, +v[2] || 0, +v[3] || 0, +v[4] || 0, +v[5] || 0]);
  logCache.push(row);
}
let logCache = [];

/* 変更を書き込む。changes: core.planChange の結果の配列 */
async function applyChanges(changes, reason) {
  if (!changes.length) { toast("変更はありません。"); return false; }
  const n = changes.length;
  if (demoMode) {
    changes.forEach(ch => {
      demoComment(ch.unit.id, C.commentText(ch, reason, n));
      C.applyPlan(ch);
    });
    logCache = logCache.filter(r => r[0] !== C.dayKey(new Date())).concat([C.logRow(C.stats(model), new Date())]);
    return true;
  }
  setBusy(true);
  try {
    await Excel.run(async ctx => {
      const ws = ctx.workbook.worksheets.getItem(C.SHEET);
      // 書き込み直前の値を読み直して、他の人の変更と食い違っていないか確認
      const cells = changes.map(ch => { const r = ws.getCell(ch.unit.r, ch.unit.c); r.load("values"); return r; });
      await ctx.sync();
      const stale = changes.filter((ch, i) => {
        const p = C.parseCell(cells[i].values[0][0]);
        return C.formatCell(p.st, p.bugs) !== C.formatCell(ch.unit.st, ch.unit.bugs);
      });
      if (stale.length) throw new Error("シートが他で変更されています（" + stale.map(s => s.unit.id).join(", ") + "）。再読み込みしてからやり直してください。");
      changes.forEach(ch => {
        const r = ws.getCell(ch.unit.r, ch.unit.c);
        r.values = [[ch.value]];
        fmtCell(r, ch.st, ch.st === "NG" && !!ch.lastOK);
        writeHidden(ws, ch.unit, ch.lastOK, ch.flip, ch.resolved);
      });
      await ctx.sync();
      await addComments(ctx, ws, changes.map(ch => ({ r: ch.unit.r, c: ch.unit.c, text: C.commentText(ch, reason, n) })));
      changes.forEach(ch => C.applyPlan(ch));
      await writeLog(ctx);
    });
    return true;
  } catch (e) {
    console.error(e);
    toast("書き込みに失敗しました：" + errMsg(e), true);
    return false;
  } finally { setBusy(false); }
}

/* 値は変えずにコメントだけ残す（解消確認の「まだNG」） */
async function addNotes(units, text) {
  if (demoMode) { units.forEach(u => demoComment(u.id, text)); return true; }
  setBusy(true);
  try {
    await Excel.run(async ctx => {
      const ws = ctx.workbook.worksheets.getItem(C.SHEET);
      await addComments(ctx, ws, units.map(u => ({ r: u.r, c: u.c, text: text })));
    });
    return true;
  } catch (e) { console.error(e); toast("コメントを残せませんでした：" + errMsg(e), true); return false; }
  finally { setBusy(false); }
}

/* 「バグ」シートの状況（C列）を完了に、更新日（D列）を今日に */
async function markBugDone(bug) {
  const today = C.dayKey(new Date());
  if (demoMode) { bug.status = C.BUG_DONE; bug.done = true; return true; }
  setBusy(true);
  try {
    await Excel.run(async ctx => {
      const bws = ctx.workbook.worksheets.getItem(C.BUG_SHEET);
      const idCell = bws.getCell(bug.r, C.BUG_COL.id); idCell.load("values");
      await ctx.sync();
      if (parseInt(C.str(idCell.values[0][0]), 10) !== bug.id) throw new Error("「" + C.BUG_SHEET + "」シートの並びが変わっています。再読み込みしてからやり直してください。");
      bws.getCell(bug.r, C.BUG_COL.status).values = [[C.BUG_DONE]];
      bws.getCell(bug.r, C.BUG_COL.updated).values = [[today]];
      await ctx.sync();
    });
    bug.status = C.BUG_DONE; bug.done = true;
    return true;
  } catch (e) { console.error(e); toast("「" + C.BUG_SHEET + "」シートを更新できませんでした：" + errMsg(e), true); return false; }
  finally { setBusy(false); }
}

/* コメント（スレッド）への追記：無ければ新規、あれば返信 */
async function loadCommentMap(ctx, ws) {
  const cs = ws.comments; cs.load("items");
  await ctx.sync();
  const locs = cs.items.map(c => { const r = c.getLocation(); r.load("address"); return r; });
  await ctx.sync();
  const map = {};
  cs.items.forEach((c, i) => { map[cellPart(locs[i].address)] = c; });
  return map;
}
function cellPart(a) { a = String(a || ""); const k = a.lastIndexOf("!"); return (k >= 0 ? a.slice(k + 1) : a).replace(/\$/g, "").toUpperCase(); }

async function addComments(ctx, ws, items) {
  if (!supports("ExcelApi", "1.10")) { toast("このExcelはコメントの追加に対応していないため、履歴は残せませんでした。", true); return; }
  try {
    const map = await loadCommentMap(ctx, ws);
    items.forEach(it => {
      const a = C.addr(it.r, it.c);
      if (map[a]) map[a].replies.add(it.text);
      else ws.comments.add(ws.getRange(a), it.text);
    });
    await ctx.sync();
  } catch (e) {
    console.error(e);
    toast("値は書き込みましたが、コメント履歴の追加に失敗しました：" + errMsg(e), true);
  }
}

async function readHistory(u) {
  if (demoMode) return (demoHistory[u.id] || []).slice();
  if (!supports("ExcelApi", "1.10")) return null;
  let out = [];
  await Excel.run(async ctx => {
    const ws = ctx.workbook.worksheets.getItem(C.SHEET);
    const map = await loadCommentMap(ctx, ws);
    const c = map[u.id];
    if (!c) return;
    c.load("content,authorName,creationDate");
    c.replies.load("items/content,items/authorName,items/creationDate");
    await ctx.sync();
    out.push({ content: c.content, author: c.authorName, date: c.creationDate });
    c.replies.items.forEach(r => out.push({ content: r.content, author: r.authorName, date: r.creationDate }));
  });
  return out;
}

async function selectInExcel(u) {
  if (demoMode || !u) return;
  try {
    await Excel.run(async ctx => {
      const ws = ctx.workbook.worksheets.getItem(C.SHEET);
      ws.activate();
      ws.getRange(u.id).select();
      await ctx.sync();
    });
  } catch (e) { console.warn(e); }
}

/* ============================================================
   描画：② 一覧
   ============================================================ */
function renderAll() {
  renderSummary();
  fillSelects();
  renderList();
  if (!document.getElementById("view-bulk").hidden) renderBulk();
  if (!document.getElementById("view-verify").hidden) renderVerify();
  if (cellUnitId) renderCell();
}

/* 顧客名で絞った範囲（グラフ・工程別NGの件数に使う） */
function custScope() {
  const c = listF.cust;
  if (!c) return model;
  return { units: model.units.filter(u => u.cust === c), groups: model.groups.filter(g => g.cust === c), rows: model.rows.filter(r => r.cust === c) };
}
function renderSummary() {
  const s = C.stats(custScope()).total;
  document.getElementById("sub-label").textContent = "シート：" + C.SHEET + " ・ " + APP_VERSION;
  const okW = s.total ? s.ok / s.total * 100 : 0, ngW = s.total ? s.ng / s.total * 100 : 0;
  document.getElementById("summary").innerHTML =
    `<div class="line"><b>${listF.cust ? "" : "全体 "}${s.rate}%</b><span class="muted">OK ${s.ok} ・ NG ${s.ng} ・ 未 ${s.none}</span></div>` +
    `<div class="bar" role="img" aria-label="${esc(listF.cust || "全体")} OK ${s.ok}、NG ${s.ng}、未 ${s.none}"><div class="ok" style="width:${okW}%"></div><div class="ng" style="width:${ngW}%"></div></div>` +
    `<div class="sum-sub muted">${esc(listF.cust || "すべての顧客")} ・ 帳票${s.docs}・商品${s.items}・${s.total}チェック</div>`;
}

function uniq(a) { return Array.from(new Set(a.filter(x => x !== ""))); }
function bugTitle(id) { const b = bugs.find(x => x.id === id); return b ? b.title : ""; }
function bugOptionsHtml(cur) {
  const used = C.bugIdsInUse(model);
  let h = `<option value="">すべて</option><option value="none"${cur === "none" ? " selected" : ""}>バグIDなし</option>`;
  used.forEach(x => {
    const t = bugTitle(x.id);
    h += `<option value="${x.id}"${String(cur) === String(x.id) ? " selected" : ""}>${x.id}　${esc(t || "（バグシートに無し）")}（${x.count}件）</option>`;
  });
  return h;
}
function fillSelects() {
  const custs = uniq(model.groups.map(g => g.cust));
  const forms = uniq(model.groups.map(g => g.formId)).sort((a, b) => (+a || 0) - (+b || 0));
  const opt = (list, cur) => `<option value="">すべて</option>` + list.map(v => `<option value="${esc(v)}"${v === cur ? " selected" : ""}>${esc(v)}</option>`).join("");
  document.getElementById("f-cust").innerHTML = opt(custs, listF.cust);
  document.getElementById("f-form").innerHTML = opt(forms, listF.form);
  document.getElementById("f-bug").innerHTML = bugOptionsHtml(listF.bug);
  document.getElementById("b-cust").innerHTML = opt(custs, bulkF.cust);
  document.getElementById("b-form").innerHTML = opt(forms, bulkF.form);
  document.getElementById("b-bug").innerHTML = bugOptionsHtml(bulkF.bug);
  document.getElementById("f-text").value = listF.text;
  document.getElementById("b-text").value = bulkF.text;
}

function renderChips() {
  const st = C.stats(custScope());
  let h = `<button class="chip reg${listF.reg ? " on" : ""}" data-act="reg" aria-pressed="${listF.reg}">↘OK→NG ${st.total.reg}</button>`;
  C.STEPS.forEach((s, i) => {
    const on = listF.ngSteps.indexOf(s.key) >= 0, n = st.steps[i].ng;
    h += `<button class="chip ng${on ? " on" : ""}${n ? " has" : ""}" data-step="${s.key}" aria-pressed="${on}">${s.label} ${n}${on ? " ✓" : ""}</button>`;
  });
  const el = document.getElementById("f-chips");
  el.innerHTML = h;
  el.onclick = e => {
    const b = e.target.closest("button"); if (!b) return;
    if (b.dataset.act === "reg") listF.reg = !listF.reg;
    else { const k = b.dataset.step, i = listF.ngSteps.indexOf(k); if (i >= 0) listF.ngSteps.splice(i, 1); else listF.ngSteps.push(k); }
    renderList();
  };
}

function cellHtml(u, dim) {
  const reg = C.isRegression(u);
  let cls = "cell", label = C.stateLabel(u.st, u.bugs);
  if (u.st === "OK") cls += " ok";
  else if (u.st === "NG") cls += " ng" + (reg ? " reg" : "");
  else if (u.st === "?") { cls += " unk"; label = "?"; }
  if (dim) cls += " dim";
  const titles = u.bugs.map(id => id + " " + (bugTitle(id) || "")).join("／");
  const tip = `${u.step.label}：${C.stateLabelFull(u.st, u.bugs, u.raw)}${titles ? "（" + titles + "）" : ""}${reg ? "／OK→NG" : ""}`;
  return `<button class="${cls}" data-unit="${u.id}" title="${esc(tip)}" aria-label="${esc(tip)}">${esc(label)}</button>`;
}

/* 帳票を閉じたときの商品名・個数のまとめ：1つでもNGならNG、すべてOKならOK、それ以外は未 */
function sumCellHtml(units, step, docKey) {
  const ng = units.filter(u => u.st === "NG"), ok = units.filter(u => u.st === "OK");
  const reg = ng.some(C.isRegression);
  const ids = C.parseIds(C.idsText([].concat.apply([], ng.map(u => u.bugs))));
  let cls = "cell sum", label;
  if (ng.length) { cls += " ng" + (reg ? " reg" : ""); label = "NG"; }
  else if (ok.length === units.length) { cls += " ok"; label = "OK"; }
  else label = "未";
  const tip = `${step.label}（${units.length}商品）：OK ${ok.length}・NG ${ng.length}・未 ${units.length - ok.length - ng.length}${ids.length ? "／バグ " + ids.join(",") : ""}${reg ? "／OK→NGあり" : ""}`;
  return `<button class="${cls}" data-docfold="${docKey}" title="${esc(tip)}" aria-label="${esc(tip)}（クリックで商品を開く）">${label}</button>`;
}

function renderList() {
  renderChips();
  const rows = C.filterRows(model, listF);
  document.getElementById("list-count").textContent = `${model.rows.length}件中 ${rows.length}件表示`;
  const box = document.getElementById("list-table");
  if (!model.rows.length) {
    box.innerHTML = `<div class="empty">「${C.SHEET}」シートの3行目以降に、A〜D列（顧客名・帳票ID・様式ID・商品名）を入力してください。</div>`;
    return;
  }
  if (!rows.length) { box.innerHTML = `<div class="empty">条件に合う行がありません。</div>`; return; }
  const head = `<table class="t"><thead><tr><th scope="col" class="name" style="width:40%">${listFlat ? "商品名" : "帳票／商品名"}</th>` +
    C.STEPS.map(s => `<th scope="col" style="width:10%">${s.short}</th>`).join("") + `</tr></thead><tbody>`;
  let h = head;
  if (listFlat) {
    rows.forEach(row => {
      h += `<tr data-row="${row.id}"${row.id === focusRowId ? ' class="focus"' : ""}><th scope="row" class="name"><span class="p" title="${esc(row.product)}">${esc(row.product)}</span><span class="m">${esc(row.cust)}・${esc(row.docId)}・様式${esc(row.formId)}</span></th>`;
      C.STEPS.forEach(s => {
        const u = row.units[s.key];
        h += `<td>${cellHtml(u, s.level === "doc" && u.r !== row.r)}</td>`;
      });
      h += `</tr>`;
    });
  } else {
    // 顧客 → 帳票 でまとめる。様式〜予定（帳票単位）は帳票の行に、商品名・個数は商品の行に出す
    const custs = [];
    rows.forEach(row => {
      let c = custs.find(x => x.cust === row.cust);
      if (!c) { c = { cust: row.cust, docs: [] }; custs.push(c); }
      let d = c.docs.find(x => x.group === row.group);
      if (!d) { d = { group: row.group, rows: [] }; c.docs.push(d); }
      d.rows.push(row);
    });
    const docSteps = C.STEPS.filter(s => s.level === "doc"), itemSteps = C.STEPS.filter(s => s.level === "item");
    custs.forEach(c => {
      const closed = listClosed.has(c.cust);
      const us = []; c.docs.forEach(d => { docSteps.forEach(s => us.push(d.group.rows[0].units[s.key])); d.rows.forEach(r => itemSteps.forEach(s => us.push(r.units[s.key]))); });
      const ng = us.filter(u => u.st === "NG").length, none = us.filter(u => u.st === "" || u.st === "?").length;
      const nRows = c.docs.reduce((n, d) => n + d.rows.length, 0);
      h += `<tr class="g-cust"><th colspan="${C.STEPS.length + 1}" scope="rowgroup"><button data-fold="${esc(c.cust)}" aria-expanded="${!closed}"><span>${closed ? "▸" : "▾"}</span><b>${esc(c.cust)}</b><span class="g-n">帳票${c.docs.length}・商品${nRows}${ng ? ` ・ <em>NG ${ng}</em>` : ""}${none ? " ・ 未 " + none : ""}</span></button></th></tr>`;
      if (closed) return;
      c.docs.forEach(d => {
        const g = d.group;
        const dc = docClosed.has(g.firstRow);
        h += `<tr class="g-doc"><th scope="row" class="name"><button class="doc-fold" data-docfold="${g.firstRow}" aria-expanded="${!dc}" title="${dc ? "商品を開く" : "商品を閉じる"}"><span class="arw">${dc ? "▸" : "▾"}</span><span class="dt"><span class="p"><b>帳票${esc(g.docId)}</b> ・ 様式${esc(g.formId)}</span><span class="m">${g.rows.length}商品${d.rows.length < g.rows.length ? `（表示 ${d.rows.length}）` : ""}</span></span></button></th>`;
        C.STEPS.forEach(s => { h += s.level === "doc" ? `<td>${cellHtml(g.rows[0].units[s.key], false)}</td>` : `<td>${dc ? sumCellHtml(d.rows.map(r => r.units[s.key]), s, g.firstRow) : ""}</td>`; });
        h += `</tr>`;
        if (dc) return;
        d.rows.forEach(row => {
          h += `<tr data-row="${row.id}" class="g-item${row.id === focusRowId ? " focus" : ""}"><th scope="row" class="name"><span class="p" title="${esc(row.product)}">${esc(row.product)}</span></th>`;
          C.STEPS.forEach(s => { h += s.level === "item" ? `<td>${cellHtml(row.units[s.key], false)}</td>` : `<td></td>`; });
          h += `</tr>`;
        });
      });
    });
  }
  box.innerHTML = h + `</tbody></table>`;
  box.onclick = e => {
    const f = e.target.closest("[data-fold]");
    if (f) { const c = f.dataset.fold; if (listClosed.has(c)) listClosed.delete(c); else listClosed.add(c); renderList(); return; }
    const df = e.target.closest("[data-docfold]");
    if (df) { const k = +df.dataset.docfold; if (docClosed.has(k)) docClosed.delete(k); else docClosed.add(k); renderList(); return; }
    const b = e.target.closest("[data-unit]"); if (b) openCell(b.dataset.unit);
  };
  const lm = document.getElementById("list-mode");
  lm.innerHTML = `<button class="${!listFlat ? "on" : ""}" data-flat="0">顧客・帳票ごと</button><button class="${listFlat ? "on" : ""}" data-flat="1">並べるだけ</button>` +
    (listFlat ? "" : `<button data-alldoc="1" title="帳票をすべて開く／閉じる">帳票 開閉</button>`);
  lm.onclick = e => {
    const b = e.target.closest("button"); if (!b) return;
    if (b.dataset.alldoc) {
      const keys = Array.from(new Set(rows.map(r => r.group.firstRow)));
      if (keys.every(k => docClosed.has(k))) keys.forEach(k => docClosed.delete(k)); else keys.forEach(k => docClosed.add(k));
    } else listFlat = b.dataset.flat === "1";
    renderList();
  };
  if (focusRowId) {
    const fr = model.rows.find(r => r.id === focusRowId);
    if (fr && (listClosed.has(fr.cust) || docClosed.has(fr.group.firstRow))) { listClosed.delete(fr.cust); docClosed.delete(fr.group.firstRow); renderList(); return; }
    const tr = box.querySelector(`tr[data-row="${focusRowId}"]`); if (tr) tr.scrollIntoView({ block: "center" });
  }
}

function clearFilters() {
  listF = { cust: "", form: "", text: "", bug: "", ngSteps: [], reg: false };
  focusRowId = null;
  fillSelects(); renderSummary(); renderList();
}

/* ============================================================
   ③ セル詳細
   ============================================================ */
function unitById(id) { return model.units.find(u => u.id === id); }

function openCell(id) {
  const u = unitById(id); if (!u) return;
  cellUnitId = id; cellMode = u.st === "?" ? "" : u.st; cellBugs = u.bugs.slice();
  document.getElementById("sheet-backdrop").hidden = false;
  document.getElementById("cell-sheet").hidden = false;
  renderCell();
  loadCellHistory(u);
  selectInExcel(u);
}
function closeCell() {
  cellUnitId = null;
  document.getElementById("sheet-backdrop").hidden = true;
  document.getElementById("cell-sheet").hidden = true;
}

/* バグIDの一覧。multi=true でチェック（複数選択）、false で1つ選択
   sel: 選択中のID配列。noneLabel を渡すと「バグIDなし」の行を出す */
function bugListHtml(stepLabel, sel, multi, noneLabel) {
  const ch = C.bugChoices(bugs, stepLabel);
  const on = id => sel.indexOf(id) >= 0;
  const item = b => `<button type="button" role="${multi ? "checkbox" : "option"}" aria-${multi ? "checked" : "selected"}="${on(b.id)}" class="${on(b.id) ? "on" : ""}" data-bug="${b.id}">${multi ? `<span class="ck">${on(b.id) ? "☑" : "☐"}</span>` : ""}<span class="id">${b.id}</span><span class="ti">${esc(b.title)}</span><span class="meta">${esc(b.status)}${b.owner ? " ・ " + esc(b.owner) : ""}</span></button>`;
  let h = "";
  if (noneLabel) h += `<button type="button" role="option" aria-selected="${!sel.length}" class="${!sel.length ? "on" : ""}" data-bug=""><span class="id">—</span><span class="ti">${esc(noneLabel)}</span></button>`;
  if (ch.match.length) h += `<div class="grp match">発生起因＝${esc(stepLabel)}</div>` + ch.match.map(item).join("");
  if (ch.rest.length) h += `<div class="grp">${ch.match.length ? "その他の工程" : "未完了のバグ"}</div>` + ch.rest.map(item).join("");
  if (!ch.match.length && !ch.rest.length) h += `<div class="grp">「${C.BUG_SHEET}」シートに未完了のバグがありません</div>`;
  // 今付いているIDが完了済み・存在しない場合も外せるように残す
  const listed = ch.match.concat(ch.rest).map(b => b.id);
  const extra = sel.filter(id => listed.indexOf(id) < 0);
  if (extra.length) h += `<div class="grp">完了済み・バグシートに無いID</div>` + extra.map(id => item(bugs.find(b => b.id === id) || { id: id, title: "（バグシートに無し）", status: "", owner: "" })).join("");
  return h;
}

function renderCell() {
  const u = unitById(cellUnitId); if (!u) { closeCell(); return; }
  const el = document.getElementById("cell-sheet");
  const docNote = u.step.level === "doc" ? `帳票内の${u.group.rows.length}商品に反映` : esc(u.products[0]);
  const plan = C.planChange(u, { mode: cellMode, bugs: cellBugs }, new Date());
  const warn = plan && plan.regression ? `<div class="warn" role="note">OKだったセルがNGになります（OK→NG として記録）</div>` : "";
  const hist = el.querySelector(".hist");
  el.innerHTML =
    `<div class="p-title"><div><span class="t1" id="cell-title">${esc(u.step.label)} ・ ${esc(u.cust)} 帳票${esc(u.docId)}</span><span class="t2">セル ${u.id} ・ ${docNote}</span></div><button class="close-x" aria-label="閉じる" onclick="closeCell()">✕</button></div>` +
    `<div class="modes" style="--n:3">` +
      `<button class="m-ok${cellMode === "OK" ? " on" : ""}" data-mode="OK">OK</button>` +
      `<button class="m-ng${cellMode === "NG" ? " on" : ""}" data-mode="NG">NG</button>` +
      `<button class="m-none${cellMode === "" ? " on" : ""}" data-mode="">未</button></div>` +
    (cellMode === "NG" ? `<div class="fld"><div class="fld-head"><b>バグID（複数選べます）</b><span>「${C.BUG_SHEET}」シート・完了以外</span></div><div class="buglist" role="group" aria-label="バグID">${bugListHtml(u.step.label, cellBugs, true)}</div><span class="muted" style="font-size:10px">シートには「${esc(C.formatCell("NG", cellBugs))}」と書き込みます</span></div>` : "") +
    `<label class="fld">変更理由（セルのコメントに残る）<input id="cell-reason" placeholder="例：再確認の結果"></label>` +
    warn +
    `<button class="btn-primary" id="cell-save"${plan ? "" : " disabled"}>${plan ? "書き込む（" + esc(plan.before) + " → " + esc(plan.after) + "）" : "変更なし"}</button>` +
    `<div class="hist">${hist ? hist.innerHTML : "<h3>履歴（セルのコメント）</h3><div class='muted'>読み込み中…</div>"}</div>`;
  const keep = fn => () => { const r = document.getElementById("cell-reason").value; fn(); renderCell(); document.getElementById("cell-reason").value = r; };
  el.querySelector(".modes").onclick = e => {
    const b = e.target.closest("button"); if (!b) return;
    keep(() => { cellMode = b.dataset.mode; cellBugs = cellMode === "NG" ? (u.st === "NG" ? u.bugs.slice() : []) : []; })();
  };
  const bl = el.querySelector(".buglist");
  if (bl) bl.onclick = e => {
    const b = e.target.closest("button[data-bug]"); if (!b) return;
    const id = +b.dataset.bug;
    keep(() => { const i = cellBugs.indexOf(id); if (i >= 0) cellBugs.splice(i, 1); else cellBugs = C.parseIds(C.idsText(cellBugs.concat([id]))); })();
  };
  document.getElementById("cell-save").onclick = async () => {
    const p = C.planChange(u, { mode: cellMode, bugs: cellBugs }, new Date());
    if (!p) return;
    const ok = await applyChanges([p], document.getElementById("cell-reason").value.trim());
    if (ok) {
      toast(`${u.id} を ${p.after} にしました${p.regression ? "（OK→NG）" : ""}。`);
      afterWrite(); renderCell(); loadCellHistory(u);
    }
  };
}
/* 書き込み後の再描画（開いている画面だけ） */
function afterWrite() {
  renderSummary(); fillSelects();
  if (!document.getElementById("view-list").hidden) renderList();
  if (!document.getElementById("view-bulk").hidden) renderBulk();
  if (!document.getElementById("view-verify").hidden) renderVerify();
  pushDashboard();
}

async function loadCellHistory(u) {
  let list;
  try { list = await readHistory(u); } catch (e) { list = null; console.error(e); }
  if (cellUnitId !== u.id) return;
  const box = document.querySelector("#cell-sheet .hist"); if (!box) return;
  if (list === null) { box.innerHTML = `<h3>履歴（セルのコメント）</h3><div class="muted">このExcelではコメントを読めません。</div>`; return; }
  if (!list.length) { box.innerHTML = `<h3>履歴（セルのコメント）</h3><div class="muted">まだ履歴はありません。</div>`; return; }
  const ev = list.slice().reverse();
  box.innerHTML = `<h3>履歴（セルのコメント・新しい順）</h3>` + ev.map((x, i) => {
    const txt = String(x.content || "");
    const dot = /【OK→NG】/.test(txt) ? "reg" : /→\s*NG/.test(txt) || /まだNG/.test(txt) ? "ng" : /→\s*OK|解消確認/.test(txt) ? "ok" : "";
    const when = x.date ? C.fmtDate(new Date(x.date)) : "";
    return `<div class="ev"><div class="dotcol"><span class="dot ${dot}"></span>${i < ev.length - 1 ? '<span class="line"></span>' : ""}</div>` +
      `<div class="body"><span>${esc(txt.replace(/^\[進捗\]\s*/, ""))}</span><span class="when">${esc(when)}${x.author ? " ・ " + esc(x.author) : ""}</span></div></div>`;
  }).join("");
}

/* ============================================================
   ④ 一括変更
   ============================================================ */
function openBulk(preset) {
  closeCell();
  showView("view-bulk");
  if (preset) { Object.assign(bulkF, preset); bulkSel.clear(); }
  fillSelects();
  renderBulk();
}
function closeBulk() { showView("view-list"); renderList(); }
function showView(id) {
  ["view-list", "view-bulk", "view-verify"].forEach(v => { document.getElementById(v).hidden = v !== id; });
}

function renderBulk() {
  const step = C.STEPS.find(s => s.key === bulkF.step);
  const seg = document.getElementById("b-steps");
  seg.innerHTML = C.STEPS.map(s => `<button class="${s.key === bulkF.step ? "on" : ""}" data-step="${s.key}" aria-pressed="${s.key === bulkF.step}">${s.short}</button>`).join("");
  seg.onclick = e => {
    const b = e.target.closest("button"); if (!b || b.dataset.step === bulkF.step) return;
    bulkF.step = b.dataset.step; bulkSel.clear(); bulkBug = null; bulkFrom = null; renderBulk();
  };
  const states = [["OK", "OK"], ["NG", "NG"], ["", "未"], ["REG", "↘OK→NG"]];
  const sc = document.getElementById("b-states");
  sc.innerHTML = states.map(([k, l]) => { const on = bulkF.states.indexOf(k) >= 0; return `<button class="chip${k === "REG" ? " reg" : ""}${on ? " on" : ""}" data-st="${k}" aria-pressed="${on}">${l}${on ? " ✓" : ""}</button>`; }).join("");
  sc.onclick = e => {
    const b = e.target.closest("button"); if (!b) return;
    const k = b.dataset.st, i = bulkF.states.indexOf(k);
    if (i >= 0) bulkF.states.splice(i, 1); else bulkF.states.push(k);
    renderBulk();
  };
  const list = C.filterUnits(model, bulkF);
  const visible = new Set(list.map(u => u.id));
  Array.from(bulkSel).forEach(id => { if (!visible.has(id)) bulkSel.delete(id); });

  document.getElementById("bulk-count").innerHTML = `③ 選択：${list.length}件中 <b style="color:#0e7a5a">${bulkSel.size}件</b>`;
  document.getElementById("bulk-unit-note").textContent = step.level === "doc" ? "帳票ごとに1行" : "商品ごとに1行";
  const box = document.getElementById("bulk-table");
  if (!list.length) { box.innerHTML = `<div class="empty">条件に合うセルがありません。</div>`; }
  else {
    const all = list.every(u => bulkSel.has(u.id));
    let h = `<table class="t bulk"><thead><tr><th scope="col" style="width:10%"><input type="checkbox" id="b-all" aria-label="表示中をすべて選択"${all ? " checked" : ""}></th><th scope="col" style="width:20%">顧客名</th><th scope="col" style="width:12%">帳票ID</th><th scope="col" style="width:38%">商品名</th><th scope="col" style="width:20%">${esc(step.label)}</th></tr></thead><tbody>`;
    list.forEach(u => {
      const sel = bulkSel.has(u.id), reg = C.isRegression(u);
      const cls = u.st === "OK" ? "st-ok" : u.st === "NG" ? (reg ? "st-reg" : "st-ng") : "st-none";
      const prod = u.products.length > 1 ? u.products[0] + ` ほか${u.products.length - 1}件` : u.products[0];
      const val = u.st === "NG" ? C.formatCell("NG", u.bugs).replace(/[（）]/g, m => m === "（" ? "(" : ")") : C.stateLabel(u.st, u.bugs);
      h += `<tr class="${sel ? "sel" : ""}" data-unit="${u.id}"><td class="c"><input type="checkbox" aria-label="${esc(u.id)}を選択"${sel ? " checked" : ""}></td><td>${esc(u.cust)}</td><td>${esc(u.docId)}</td><td title="${esc(u.products.join("、"))}">${esc(prod)}</td><td class="${cls}">${reg ? "↘" : ""}${esc(val)}</td></tr>`;
    });
    box.innerHTML = h + `</tbody></table>`;
    box.onclick = e => {
      if (e.target.id === "b-all") { if (e.target.checked) list.forEach(u => bulkSel.add(u.id)); else list.forEach(u => bulkSel.delete(u.id)); renderBulk(); return; }
      const tr = e.target.closest("tr[data-unit]"); if (!tr) return;
      const id = tr.dataset.unit; if (bulkSel.has(id)) bulkSel.delete(id); else bulkSel.add(id);
      renderBulk();
    };
  }
  renderBulkPanel(step);
}

/* モード：OK / NG（バグIDを追加）/ 未 / 付け替え（元のID → 新しいID） */
function bulkOp() {
  if (bulkMode === "ADD") return { mode: "ADD", bug: bulkBug };
  if (bulkMode === "SWAP") return { mode: "SWAP", from: bulkFrom, to: bulkBug };
  return { mode: bulkMode };
}
function renderBulkPanel(step) {
  const panel = document.getElementById("bulk-panel");
  if (!bulkSel.size) { panel.hidden = true; return; }
  panel.hidden = false;
  const units = Array.from(bulkSel).map(unitById).filter(Boolean);
  const now = new Date();
  const plans = bulkModeSet ? units.map(u => C.planChange(u, bulkOp(), now)).filter(Boolean) : [];
  const regs = plans.filter(p => p.regression).length;
  const skipped = bulkModeSet ? units.length - plans.length : 0;
  const reasonEl = document.getElementById("bulk-reason");
  const reason = reasonEl ? reasonEl.value : "";
  const cnt = { OK: 0, NG: 0, "": 0 }; units.forEach(u => { cnt[u.st === "?" ? "" : u.st]++; });
  const fromIds = C.parseIds(C.idsText([].concat.apply([], units.map(u => u.st === "NG" ? u.bugs : []))));
  if (bulkMode === "SWAP" && fromIds.indexOf(bulkFrom) < 0) bulkFrom = fromIds[0] || null;
  let body = "";
  if (bulkModeSet && bulkMode === "ADD") {
    body = `<div class="fld"><div class="fld-head"><b>追加するバグID</b><span>今のIDは残したまま追加</span></div><div class="buglist" role="listbox" aria-label="追加するバグID">${bugListHtml(step.label, bulkBug ? [bulkBug] : [], false, "追加しない（NGにするだけ）")}</div></div>`;
  } else if (bulkModeSet && bulkMode === "SWAP") {
    body = fromIds.length
      ? `<div class="fld"><div class="fld-head"><b>元のバグID</b><span>選んだセルに付いているID</span></div><div class="seg" id="swap-from">${fromIds.map(id => `<button class="${id === bulkFrom ? "on" : ""}" data-from="${id}" aria-pressed="${id === bulkFrom}">${id}</button>`).join("")}</div></div>` +
        `<div class="fld"><div class="fld-head"><b>新しいバグID</b><span>${bulkFrom ? "バグ" + bulkFrom + " → ？" : ""}</span></div><div class="buglist" role="listbox" aria-label="新しいバグID">${bugListHtml(step.label, bulkBug ? [bulkBug] : [], false)}</div></div>`
      : `<div class="muted" style="font-size:11px">選んだセルにバグIDが付いていません。</div>`;
  }
  panel.innerHTML =
    `<div class="p-title"><div><span class="t1">④ 選択した${units.length}件の「${esc(step.label)}」を変更</span><span class="t2">現在：OK ${cnt.OK} ・ NG ${cnt.NG} ・ 未 ${cnt[""]}</span></div></div>` +
    `<div class="modes" style="--n:4">` +
      `<button class="m-ok${bulkModeSet && bulkMode === "OK" ? " on" : ""}" data-mode="OK">OK</button>` +
      `<button class="m-ng${bulkModeSet && bulkMode === "ADD" ? " on" : ""}" data-mode="ADD">NG<br><span style="font-size:9px;font-weight:normal">ID追加</span></button>` +
      `<button class="m-none${bulkModeSet && bulkMode === "" ? " on" : ""}" data-mode="">未</button>` +
      `<button class="m-id${bulkModeSet && bulkMode === "SWAP" ? " on" : ""}" data-mode="SWAP">ID付け替え</button></div>` +
    body +
    `<label class="fld">変更理由（セルのコメントに残る）<input id="bulk-reason" placeholder="例：同じ変換定義の商品も漏れていた"></label>` +
    (regs ? `<div class="warn" role="note">OKだった${regs}件がNGになり、OK→NG として記録されます</div>` : "") +
    (skipped && bulkModeSet ? `<div class="muted" style="font-size:11px">変更不要・対象外：${skipped}件${bulkMode === "SWAP" ? "（元のIDが付いていないセル）" : ""}</div>` : "") +
    `<button class="btn-primary" id="bulk-save"${plans.length ? "" : " disabled"}>${!bulkModeSet ? "変更内容を選んでください" : plans.length ? plans.length + "件に書き込む" : "変更なし"}</button>`;
  document.getElementById("bulk-reason").value = reason;
  panel.querySelector(".modes").onclick = e => {
    const b = e.target.closest("button"); if (!b) return;
    bulkMode = b.dataset.mode; bulkModeSet = true; bulkBug = null;
    renderBulkPanel(step);
  };
  const bl = panel.querySelector(".buglist");
  if (bl) bl.onclick = e => { const b = e.target.closest("button[data-bug]"); if (!b) return; bulkBug = b.dataset.bug ? +b.dataset.bug : null; renderBulkPanel(step); };
  const sf = document.getElementById("swap-from");
  if (sf) sf.onclick = e => { const b = e.target.closest("button"); if (!b) return; bulkFrom = +b.dataset.from; renderBulkPanel(step); };
  document.getElementById("bulk-save").onclick = async () => {
    const ps = units.map(u => C.planChange(u, bulkOp(), new Date())).filter(Boolean);
    if (!ps.length) return;
    const ok = await applyChanges(ps, document.getElementById("bulk-reason").value.trim());
    if (ok) {
      toast(`${ps.length}件を書き込みました${ps.some(p => p.regression) ? "（OK→NG " + ps.filter(p => p.regression).length + "件）" : ""}。`);
      bulkSel.clear(); bulkModeSet = false; bulkBug = null; bulkFrom = null;
      afterWrite();
    }
  };
}

/* ============================================================
   ⑥ 解消確認（バグ別）
   ============================================================ */
function openVerify(bugId) {
  closeCell();
  showView("view-verify");
  verifyBug = bugId === undefined ? null : bugId;
  verifyShowDone = false;
  renderVerify();
}
function closeVerify() {
  if (verifyBug !== null) { verifyBug = null; renderVerify(); return; }
  showView("view-list"); renderList();
}
function verifyReasonDefault(id) { return "バグ" + id + " 修正確認"; }

function renderVerify() {
  const list = C.bugStats(model, bugs);
  const title = document.getElementById("v-title"), sub = document.getElementById("v-sub");
  const body = document.getElementById("verify-body"), foot = document.getElementById("verify-foot");
  if (verifyBug === null) {
    const open = list.filter(b => !b.done && b.open.length), waitN = open.filter(b => b.waiting).length;
    const doneL = list.filter(b => b.done || (!b.open.length && b.resolved.length));
    const st = C.stats(model).total;
    title.textContent = "解消確認（バグ別）";
    sub.textContent = `未完了 ${open.length}件 ・ NGのセル ${st.ng}`;
    foot.hidden = true;
    const tabs = [["open", "未完了 " + open.length], ["wait", "確認待ちのみ " + waitN], ["done", "完了 " + doneL.length]];
    let h = `<div class="tabs" role="tablist">${tabs.map(([k, l]) => `<button role="tab" aria-selected="${verifyTab === k}" class="${verifyTab === k ? "on" : ""}" data-tab="${k}">${l}</button>`).join("")}</div>`;
    const row = b => {
      const pct = b.total ? Math.round(b.resolved.length / b.total * 100) : 0;
      return `<button class="brow${b.waiting ? " wait" : ""}" data-bug="${b.id}"><b class="bid">${b.id}</b>` +
        `<span class="bt"><span class="t">${esc(b.title || "（バグシートに無し）")}</span><span class="m">${esc([b.status, b.owner, b.cause].filter(Boolean).join(" ・ "))}</span></span>` +
        `<span class="bn"><span><b>${b.resolved.length}</b>／${b.total}</span><span class="mini"><span style="width:${pct}%"></span></span></span><span class="chev">›</span></button>`;
    };
    h += `<div class="cols"><span>ID ・ タイトル ・ 状況</span><span>解消／全セル</span></div><div class="blist">`;
    if (verifyTab === "done") {
      h += doneL.length ? doneL.map(row).join("") : `<div class="empty">完了したバグはまだありません。</div>`;
    } else {
      const w = open.filter(b => b.waiting), o = open.filter(b => !b.waiting);
      if (w.length) h += `<div class="grp match">確認待ち（状況＝${C.BUG_WAIT.join("・")}）</div>` + w.map(row).join("");
      if (verifyTab === "open" && o.length) h += `<div class="grp">対応中</div>` + o.map(row).join("");
      if (!w.length && (verifyTab === "wait" || !o.length)) h += `<div class="empty">${verifyTab === "wait" ? "確認待ちのバグはありません。" : "NGのセルが付いた未完了のバグはありません。"}</div>`;
    }
    h += `</div>`;
    if (st.ngNoId) h += `<div class="noid"><span><b>バグIDなしのNG ${st.ngNoId}件</b> ・ IDを付けるとここで確認できます</span><button data-act="noid">IDを付ける</button></div>`;
    h += `<div class="legend">NG（1,3）のセルは、全体のNG数では1件、バグ別ではバグ1・バグ3にそれぞれ1件として数えます。</div>`;
    body.innerHTML = h;
    body.onclick = e => {
      const t = e.target.closest("[data-tab]"); if (t) { verifyTab = t.dataset.tab; renderVerify(); return; }
      if (e.target.closest('[data-act="noid"]')) { openBulk({ states: ["NG"], bug: "none", cust: "", form: "", text: "" }); return; }
      const b = e.target.closest(".brow"); if (b) { verifyBug = +b.dataset.bug; verifyShowDone = false; renderVerify(); document.getElementById("verify-scroll").scrollTop = 0; }
    };
    return;
  }

  // ---- バグ1件の確認 ----
  const b = list.find(x => x.id === verifyBug) || { id: verifyBug, title: "", status: "", owner: "", cause: "", open: [], resolved: [], total: 0, bug: null };
  title.textContent = `バグ${b.id} ${b.title || ""}`;
  sub.textContent = [b.status, b.owner, b.cause && "工程：" + b.cause].filter(Boolean).join(" ・ ");
  const reasonEl = document.getElementById("verify-reason");
  if (!reasonEl.dataset.bug || +reasonEl.dataset.bug !== b.id) { reasonEl.value = verifyReasonDefault(b.id); reasonEl.dataset.bug = b.id; }
  foot.hidden = false;
  const key = u => u.id + ":" + b.id;
  const pending = b.open.filter(u => !verifyStill.has(key(u)));
  const still = b.open.filter(u => verifyStill.has(key(u)));
  const pct = b.total ? Math.round(b.resolved.length / b.total * 100) : 0;
  const custN = new Set(pending.map(u => u.cust)).size, docN = new Set(pending.map(u => u.group)).size;
  let h = `<div class="vband"><div class="line"><b>解消 ${b.resolved.length} ／ ${b.total}</b><span class="muted">残り ${b.open.length}${pending.length ? `（顧客${custN}・帳票${docN}）` : ""}</span></div>` +
    `<div class="bar"><div class="ok" style="width:${pct}%"></div></div>` +
    `<div class="chips"><button class="chip${!verifyFlat ? " on" : ""}" data-act="group">顧客・帳票ごと</button><button class="chip${verifyFlat ? " on" : ""}" data-act="flat">並べるだけ</button><button class="chip" data-act="fold">すべて開く／閉じる</button></div></div>`;

  if (!b.open.length) {
    // 全部解消
    const nextW = list.filter(x => !x.done && x.waiting && x.open.length && x.id !== b.id)[0];
    h += `<div class="done-card"><div class="ok-mark" aria-hidden="true">✓</div><b>${b.total}件すべて解消しました</b>` +
      (b.bug && !b.bug.done ? `<div class="sub-card"><b>「${C.BUG_SHEET}」シートのバグ${b.id}を完了にしますか？</b><span class="muted">C列（状況）を「${esc(b.status)}」→「${C.BUG_DONE}」、D列（更新日）を今日にします。完了にするとバグIDの選択肢から外れます。</span><button class="btn-primary" data-act="bugdone">バグ${b.id}を完了にする</button></div>`
        : b.bug && b.bug.done ? `<span class="muted">「${C.BUG_SHEET}」シートでは完了になっています。</span>` : "") +
      (nextW ? `<div class="sub-card"><span class="muted">次の確認待ち</span><b>バグ${nextW.id} ${esc(nextW.title)}（残り${nextW.open.length}）</b><button class="btn-outline" data-bug-next="${nextW.id}">バグ${nextW.id}の確認を始める</button></div>` : "") +
      `</div>`;
  } else if (!pending.length) {
    h += `<div class="empty">未確認はありません。「まだNG」のセルが ${still.length}件 残っています。</div>`;
  }

  const unitRow = u => {
    const others = u.bugs.filter(x => x !== b.id);
    const after = others.length ? C.formatCell("NG", others) : "OK";
    const prod = u.products.length > 1 ? u.products[0] + ` ほか${u.products.length - 1}件` : u.products[0];
    return `<div class="vrow" data-unit="${u.id}"><div class="vinfo" data-sel="${u.id}"><span class="p">${esc(prod)}</span>` +
      `<span class="m">${u.id} ・ ${esc(u.step.label)} ・ <b class="${others.length ? "st-ng" : ""}">${esc(C.formatCell("NG", u.bugs))}</b>${others.length ? " ・ 解消後もバグ" + others.join(",") + "が残る" : ""}</span></div>` +
      `<button class="v-ok${others.length ? " multi" : ""}" data-ok="${u.id}">${others.length ? b.id + "を解消<small>→" + esc(after) + "</small>" : "OK"}</button>` +
      `<button class="v-ng" data-still="${u.id}">まだNG</button></div>`;
  };
  if (pending.length) {
    if (verifyFlat) h += `<div class="vgroup">${pending.sort((a, c) => a.r - c.r || a.c - c.c).map(unitRow).join("")}</div>`;
    else C.groupByDoc(pending).forEach(c => {
      const closed = verifyClosed.has(c.cust);
      h += `<div class="vgroup"><button class="vcust" data-cust="${esc(c.cust)}" aria-expanded="${!closed}"><span>${closed ? "▸" : "▾"}</span><b>${esc(c.cust)}</b><span>未確認 ${c.docs.reduce((n, d) => n + d.units.length, 0)}</span></button>`;
      if (!closed) c.docs.forEach(d => {
        h += `<div class="vdoc"><span><b>帳票${esc(d.docId)}</b> ・ 様式${esc(d.formId)} ・ ${d.units.length}件</span><button data-docok="${d.group.g}">この帳票をOK</button></div>` + d.units.map(unitRow).join("");
      });
      h += `</div>`;
    });
  }
  if (still.length) h += `<div class="grp-h">まだNG（このセッション）${still.length}</div><div class="vgroup">${still.map(u => `<div class="vrow dim"><div class="vinfo" data-sel="${u.id}"><span class="p">${esc(u.products[0])}</span><span class="m">${esc(u.cust)}・帳票${esc(u.docId)} ・ ${u.id}</span></div><button class="v-ng" data-unstill="${u.id}">戻す</button></div>`).join("")}</div>`;
  if (b.resolved.length) {
    h += `<button class="resolved-h" data-act="showdone" aria-expanded="${verifyShowDone}"><span>${verifyShowDone ? "▾" : "▸"}</span><b>解消済み ${b.resolved.length}</b><span class="muted">取り消しはこの画面で解消したものだけ</span></button>`;
    if (verifyShowDone) h += `<div class="vgroup">${b.resolved.map(u => `<div class="vrow done"><span class="okc">✓</span><div class="vinfo" data-sel="${u.id}"><span class="p">${esc(u.products[0])}</span><span class="m">${esc(u.cust)}・帳票${esc(u.docId)} ・ ${u.id} ・ 今：${esc(C.stateLabelFull(u.st, u.bugs, u.raw))}</span></div>${verifyUndo[key(u)] ? `<button class="link-btn" data-undo="${u.id}">取り消す</button>` : ""}</div>`).join("")}</div>`;
  }
  body.innerHTML = h;
  body.onclick = async e => {
    const t = e.target;
    const act = t.closest("[data-act]");
    if (act) {
      const a = act.dataset.act;
      if (a === "group") { verifyFlat = false; renderVerify(); }
      else if (a === "flat") { verifyFlat = true; renderVerify(); }
      else if (a === "fold") { const cs = C.groupByDoc(pending).map(c => c.cust); if (cs.every(c => verifyClosed.has(c))) verifyClosed.clear(); else cs.forEach(c => verifyClosed.add(c)); renderVerify(); }
      else if (a === "showdone") { verifyShowDone = !verifyShowDone; renderVerify(); }
      else if (a === "bugdone") { if (await markBugDone(b.bug)) { toast(`「${C.BUG_SHEET}」シートのバグ${b.id}を完了にしました。`); afterWrite(); } }
      return;
    }
    const nx = t.closest("[data-bug-next]"); if (nx) { verifyBug = +nx.dataset.bugNext; verifyShowDone = false; renderVerify(); return; }
    const cu = t.closest("[data-cust]"); if (cu) { const c = cu.dataset.cust; if (verifyClosed.has(c)) verifyClosed.delete(c); else verifyClosed.add(c); renderVerify(); return; }
    const reason = () => document.getElementById("verify-reason").value.trim();
    const ok = t.closest("[data-ok]");
    if (ok) { await resolveUnits([unitById(ok.dataset.ok)], b.id, reason()); return; }
    const dok = t.closest("[data-docok]");
    if (dok) { await resolveUnits(pending.filter(u => u.group.g === +dok.dataset.docok), b.id, reason()); return; }
    const st = t.closest("[data-still]");
    if (st) {
      const u = unitById(st.dataset.still);
      if (await addNotes([u], C.commentText({ op: { mode: "STILL", bug: b.id } }, reason(), 1))) { verifyStill.add(key(u)); renderVerify(); }
      return;
    }
    const us = t.closest("[data-unstill]"); if (us) { verifyStill.delete(us.dataset.unstill + ":" + b.id); renderVerify(); return; }
    const un = t.closest("[data-undo]");
    if (un) {
      const u = unitById(un.dataset.undo), snap = verifyUndo[key(u)];
      const p = snap && C.planChange(u, { mode: "RESTORE", snapshot: snap }, new Date());
      if (p && await applyChanges([p], "バグ" + b.id + " 解消確認の取り消し")) { delete verifyUndo[key(u)]; toast(`${u.id} を ${p.after} に戻しました。`); afterWrite(); }
      return;
    }
    const sel = t.closest("[data-sel]"); if (sel) selectInExcel(unitById(sel.dataset.sel));
  };
}

/* バグを外す（＝解消）。残りのバグが無ければ OK になる */
async function resolveUnits(units, bugId, reason) {
  const plans = units.filter(Boolean).map(u => C.planChange(u, { mode: "REMOVE", bug: bugId }, new Date())).filter(Boolean);
  if (!plans.length) return;
  const snaps = plans.map(p => [p.unit.id + ":" + bugId, p.snapshot]);
  if (await applyChanges(plans, reason)) {
    snaps.forEach(([k, s]) => { verifyUndo[k] = s; });
    const okN = plans.filter(p => p.st === "OK").length;
    toast(`バグ${bugId}を${plans.length}件解消しました${okN < plans.length ? `（${plans.length - okN}件は他のバグが残るためNGのまま）` : ""}。`);
    afterWrite();
  }
}

/* ============================================================
   ⑤ ダッシュボード
   ============================================================ */
function dashPayload() {
  const now = new Date();
  const st = C.stats(model, now, RECENT_DAYS);
  const limit = now.getTime() - RECENT_DAYS * 86400000;
  const unitInfo = u => ({
    id: u.id, cust: u.cust, docId: u.docId, formId: u.formId, step: u.step.label, stepKey: u.step.key,
    product: u.products[0] + (u.products.length > 1 ? ` ほか${u.products.length - 1}件` : ""),
    bug: C.idsText(u.bugs), bugs: u.bugs.slice(), bugTitle: u.bugs.map(id => bugTitle(id)).filter(Boolean).join("／"), reg: C.isRegression(u), flip: u.flip, lastOK: u.lastOK,
  });
  const ngList = model.units.filter(u => u.st === "NG").map(unitInfo);
  const regList = model.units.filter(u => C.isRegression(u) && (C.parseStamp(u.flip) || 0) >= limit)
    .map(unitInfo).sort((a, b) => (a.flip < b.flip ? 1 : -1));
  const cutoff = C.dayKey(new Date(now.getTime() - LOG_KEEP_DAYS * 86400000));
  return {
    version: APP_VERSION, generated: C.fmtDate(now), sheet: C.SHEET, recentDays: RECENT_DAYS, demo: demoMode,
    total: st.total, steps: st.steps, custs: st.custs, heat: st.heat,
    stepDefs: C.STEPS.map(s => ({ key: s.key, label: s.label, short: s.short, level: s.level })),
    forms: uniq(model.groups.map(g => g.formId)),
    ngList: ngList, regList: regList,
    log: logCache.filter(r => r[0] >= cutoff).sort((a, b) => (a[0] < b[0] ? -1 : 1)),
  };
}

function baseUrl() { return location.href.replace(/[?#].*$/, "").replace(/[^/]*$/, ""); }

function openDashboard() {
  const url = baseUrl() + "dashboard.html?v=" + APP_VERSION;
  if (demoMode || !Office.context || !Office.context.ui) {
    const ov = document.getElementById("dash-overlay"), fr = document.getElementById("dash-frame");
    ov.hidden = false;
    fr.onload = () => { fr.contentWindow.postMessage(JSON.stringify({ t: "data", payload: dashPayload() }), "*"); };
    fr.src = url + "&embed=1";
    return;
  }
  if (!supports("DialogApi", "1.2")) { toast("このExcelはダッシュボード（DialogApi 1.2）に対応していません。", true); return; }
  if (dashDialog) { pushDashboard(); toast("ダッシュボードはすでに開いています。"); return; }
  Office.context.ui.displayDialogAsync(url, { width: 85, height: 88, displayInIframe: true }, res => {
    if (res.status !== Office.AsyncResultStatus.Succeeded) { toast("ダッシュボードを開けませんでした：" + errMsg(res.error), true); return; }
    dashDialog = res.value;
    dashDialog.addEventHandler(Office.EventType.DialogMessageReceived, arg => onDashMessage(arg.message));
    dashDialog.addEventHandler(Office.EventType.DialogEventReceived, () => { dashDialog = null; });
  });
}
function onDashMessage(raw) {
  let m; try { m = JSON.parse(raw); } catch (e) { return; }
  if (m.t === "ready") pushDashboard();
  else if (m.t === "jump") jumpToUnit(m.id);
  else if (m.t === "close") closeDashboard();
}
window.addEventListener("message", e => { if (typeof e.data === "string" && e.source === document.getElementById("dash-frame").contentWindow) onDashMessage(e.data); });
function closeDashboard() {
  if (dashDialog) { try { dashDialog.close(); } catch (e) { /* 無視 */ } dashDialog = null; }
  document.getElementById("dash-overlay").hidden = true;
}
function pushDashboard() {
  const msg = JSON.stringify({ t: "data", payload: dashPayload() });
  if (dashDialog) { try { dashDialog.messageChild(msg); } catch (e) { console.warn(e); } }
  const ov = document.getElementById("dash-overlay");
  if (!ov.hidden) { const fr = document.getElementById("dash-frame"); if (fr.contentWindow) fr.contentWindow.postMessage(msg, "*"); }
}
/* ダッシュボードの行クリック：一覧をその行だけに絞り、セルを選択 */
function jumpToUnit(id) {
  const u = unitById(id); if (!u) return;
  if (demoMode) document.getElementById("dash-overlay").hidden = true;
  showView("view-list");
  listF = { cust: u.cust, form: "", text: "", bug: "", ngSteps: [], reg: false };
  focusRowId = u.row.id;
  fillSelects(); renderSummary(); renderList();
  openCell(id);
}

/* ============================================================
   共通スライドメニュー
   ============================================================ */
let menuReady = null;
function openMenu() {
  if (!menuReady) {
    menuReady = new Promise((resolve, reject) => {
      const s = document.createElement("script");
      s.src = COMMON_BASE + "/slide-menu.js";
      s.onload = () => {
        SlideMenu.init({
          appName: "進捗（AG-49）",
          version: APP_VERSION,
          currentId: "status_ag49",
          menuUrl: COMMON_BASE + "/menu.json",
          localItems: [
            { section: "操作" },
            { label: "再読み込み", icon: "🔄", onClick: () => reload() },
            { label: "一括変更", icon: "☑", onClick: () => openBulk() },
            { label: "解消確認（バグ別）", icon: "✅", onClick: () => openVerify() },
            { label: "ダッシュボード", icon: "📊", onClick: () => openDashboard() },
          ],
        });
        resolve();
      };
      s.onerror = e => { menuReady = null; reject(e); };
      document.head.appendChild(s);
    });
  }
  menuReady.then(() => SlideMenu.open()).catch(() => { menuReady = null; toast("メニューの読み込みに失敗しました。通信環境をご確認ください。", true); });
}

/* ============================================================
   小物
   ============================================================ */
function esc(s) { return String(s === null || s === undefined ? "" : s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c])); }
function errMsg(e) { return (e && (e.message || e.code)) || String(e); }
let toastTimer = null;
function toast(msg, err) {
  const t = document.getElementById("toast");
  t.textContent = msg; t.className = "toast" + (err ? " err" : ""); t.hidden = false;
  clearTimeout(toastTimer); toastTimer = setTimeout(() => { t.hidden = true; }, err ? 6000 : 3000);
}
function setBusy(b) { busy = b; document.getElementById("busy").hidden = !b; }

/* ============================================================
   デモ（Excel外で開いたとき）
   ============================================================ */
const demoHistory = {};
function demoComment(id, text) { (demoHistory[id] = demoHistory[id] || []).push({ content: text, author: "デモ", date: new Date() }); }
function loadDemo() {
  const v = [
    ["顧客名", "帳票ID", "様式ID", "", "工程①プロセス", "", "", "", "", "", "備考", ""],
    ["", "", "", "商品名", "様式判定", "取引先", "出荷先", "出荷予定", "商品名", "個数", "", ""],
    ["マツヤ", 251, 2, "pol サラミロゼッタスライス 150g", "OK", "OK", "OK", "", "OK", "OK", "", ""],
    ["", "", "", "pol コッパスライス 200g", "", "", "", "", "OK", "OK", "", ""],
    ["", "", "", "POL パンチェッタ スライス150g", "", "", "", "", "OK", "OK", "", ""],
    ["西原洋食", 33, 16, "レンズ 豆 緑５００ｇ", "OK", "OK", "NG（1）", "", "OK", "OK", "", ""],
    ["", "", "", "ハモンセラーノスライス CPD２００", "", "", "", "", "OK", "OK", "", ""],
    ["", 24, 16, "ハモンセラーノスライス ＣＰＤ ２００", "OK", "OK", "OK", "", "OK", "NG（3）", "", ""],
    ["", 57, 16, "ハモンホルダーナイフセット アサヒ", "OK", "OK", "OK", "", "NG（2,3）", "", "", ""],
  ];
  const h = [];
  h[7] = []; h[7][5] = "2026/12/05 15:10";   // 帳票24 個数（J8）：以前はOK → OK→NG の例
  h[8] = []; h[8][4] = "2026/12/04 11:00";   // 帳票57 商品名（I9）：以前はOK → OK→NG の例
  h[5] = []; h[5][5 + 12] = "3";             // 帳票33 レンズ豆 個数（J6）：バグ3を解消済み
  h[6] = []; h[6][5 + 12] = "3";             // 帳票33 ハモン 個数（J7）：バグ3を解消済み
  model = C.buildModel(v, h);
  C.reconcile(model.units, new Date());
  bugs = C.parseBugs([[], [], [],
    [1, "出荷先の判定がされない", "新規", "", "小川", "", "小川", "出荷先"],
    [2, "商品名の変換定義漏れ（デモ）", "解析", "", "紺谷", "", "小川", "商品名"],
    [3, "個数の換算誤り（デモ）", "修正", "", "荒川", "", "紺谷", "個数"],
    [4, "完了済みのバグ（デモ）", "完了", "", "撰田", "", "紺谷", "様式判定"]]);
  const d = new Date(), days = [];
  for (let i = 8; i >= 0; i--) {
    const x = new Date(d.getTime() - i * 86400000), k = 8 - i;
    days.push([C.dayKey(x), 30, Math.min(22, 4 + k * 2), k >= 2 ? Math.min(3, Math.floor(k / 2)) : 0, 0, k >= 7 ? 2 : 0]);
  }
  days.forEach(r => { r[4] = r[1] - r[2] - r[3]; });
  days[days.length - 1] = C.logRow(C.stats(model), d);
  logCache = days;
  demoHistory["J8"] = [
    { content: "[進捗] 未 → OK", author: "佐藤", date: new Date(2026, 11, 5, 15, 10) },
    { content: "[進捗] OK → NG（3） 【OK→NG】 ／ 個数換算ルール誤り", author: "松田", date: new Date(2026, 11, 9, 10, 42) },
  ];
}
