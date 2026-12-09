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

const APP_VERSION = "rev_20261209_a";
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
let bulkF = { step: "I", states: [], cust: "", form: "", text: "", bug: "" };
let bulkSel = new Set();       // 選択中のセルID（例 "I3"）
let bulkMode = "";             // "OK" | "NG" | "" | "ID"
let bulkModeSet = false;
let bulkBug = null;
let cellUnitId = null, cellMode = null, cellBug = null;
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
  on("f-cust", "change", e => { listF.cust = e.target.value; renderList(); });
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
    const hid = ws.getRangeByIndexes(0, C.HIDDEN_COL0, n, C.STEPS.length * 2); hid.load("values");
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
    reconciled.forEach(u => { writeHidden(ws, u, u.lastOK, u.flip); fmtCell(ws.getCell(u.r, u.c), u.st, C.isRegression(u)); });
    await ctx.sync();
    await writeLog(ctx);
  });
  if (reconciled.length) console.info("[progress] reconciled", reconciled.length);
}

function ensureHiddenHeader(ws, hidVals) {
  const row = (hidVals && hidVals[1]) || [];
  if (C.str(row[0]) === C.HIDDEN_HEADERS[0]) return;
  const r = ws.getRangeByIndexes(1, C.HIDDEN_COL0, 1, C.HIDDEN_HEADERS.length);
  r.values = [C.HIDDEN_HEADERS];
  r.format.font.color = "#808080";
  ws.getRangeByIndexes(0, C.HIDDEN_COL0, 1, C.HIDDEN_HEADERS.length).getEntireColumn().columnHidden = true;
}
function writeHidden(ws, u, lastOK, flip) {
  const si = C.STEPS.indexOf(u.step);
  const a = ws.getCell(u.r, C.HIDDEN_COL0 + si);
  const b = ws.getCell(u.r, C.HIDDEN_COL0 + C.STEPS.length + si);
  a.numberFormat = [["@"]]; a.values = [[lastOK || ""]];
  b.numberFormat = [["@"]]; b.values = [[flip || ""]];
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
      const u = ch.unit;
      demoHistory[u.id] = demoHistory[u.id] || [];
      demoHistory[u.id].push({ content: C.commentText(ch, reason, n), author: "デモ", date: new Date() });
      Object.assign(u, { st: ch.st, bug: ch.bug, lastOK: ch.lastOK, flip: ch.flip, raw: "" });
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
      const stale = changes.filter((ch, i) => C.formatCell(C.parseCell(cells[i].values[0][0]).st, C.parseCell(cells[i].values[0][0]).bug) !== C.formatCell(ch.unit.st, ch.unit.bug));
      if (stale.length) throw new Error("シートが他で変更されています（" + stale.map(s => s.unit.id).join(", ") + "）。再読み込みしてからやり直してください。");
      changes.forEach(ch => {
        const r = ws.getCell(ch.unit.r, ch.unit.c);
        r.values = [[ch.value]];
        fmtCell(r, ch.st, ch.st === "NG" && !!ch.lastOK);
        writeHidden(ws, ch.unit, ch.lastOK, ch.flip);
      });
      await ctx.sync();
      await addComments(ctx, ws, changes.map(ch => ({ r: ch.unit.r, c: ch.unit.c, text: C.commentText(ch, reason, n) })));
      changes.forEach(ch => Object.assign(ch.unit, { st: ch.st, bug: ch.bug, lastOK: ch.lastOK, flip: ch.flip, raw: "" }));
      await writeLog(ctx);
    });
    return true;
  } catch (e) {
    console.error(e);
    toast("書き込みに失敗しました：" + errMsg(e), true);
    return false;
  } finally { setBusy(false); }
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
  if (cellUnitId) renderCell();
}

function renderSummary() {
  const s = C.stats(model).total;
  document.getElementById("sub-label").textContent = "シート：" + C.SHEET + " ・ " + APP_VERSION;
  const okW = s.total ? s.ok / s.total * 100 : 0, ngW = s.total ? s.ng / s.total * 100 : 0;
  document.getElementById("summary").innerHTML =
    `<div class="line"><b>全体 ${s.rate}%</b><span class="muted">OK ${s.ok} ・ NG ${s.ng} ・ 未 ${s.none}（${s.total}チェック）</span></div>` +
    `<div class="bar" role="img" aria-label="OK ${s.ok}、NG ${s.ng}、未 ${s.none}"><div class="ok" style="width:${okW}%"></div><div class="ng" style="width:${ngW}%"></div></div>`;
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
  const st = C.stats(model);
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
  let cls = "cell", label = C.stateLabel(u.st, u.bug);
  if (u.st === "OK") cls += " ok";
  else if (u.st === "NG") cls += " ng" + (reg ? " reg" : "");
  else if (u.st === "?") { cls += " unk"; label = "?"; }
  if (dim) cls += " dim";
  const tip = `${u.step.label}：${C.stateLabelFull(u.st, u.bug, u.raw)}${u.bug && bugTitle(u.bug) ? "（" + bugTitle(u.bug) + "）" : ""}${reg ? "／OK→NG" : ""}`;
  return `<button class="${cls}" data-unit="${u.id}" title="${esc(tip)}" aria-label="${esc(tip)}">${esc(label)}</button>`;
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
  let h = `<table class="t"><thead><tr><th scope="col" class="name" style="width:34%">商品名</th>` +
    C.STEPS.map(s => `<th scope="col" style="width:11%">${s.short}</th>`).join("") + `</tr></thead><tbody>`;
  rows.forEach(row => {
    h += `<tr data-row="${row.id}"${row.id === focusRowId ? ' class="focus"' : ""}><th scope="row" class="name"><span class="p" title="${esc(row.product)}">${esc(row.product)}</span><span class="m">${esc(row.cust)}・${esc(row.docId)}・様式${esc(row.formId)}</span></th>`;
    C.STEPS.forEach(s => {
      const u = row.units[s.key];
      const dim = s.level === "doc" && u.r !== row.r;
      h += `<td>${cellHtml(u, dim)}</td>`;
    });
    h += `</tr>`;
  });
  box.innerHTML = h + `</tbody></table>`;
  box.onclick = e => { const b = e.target.closest("[data-unit]"); if (b) openCell(b.dataset.unit); };
  if (focusRowId) { const tr = box.querySelector(`tr[data-row="${focusRowId}"]`); if (tr) tr.scrollIntoView({ block: "center" }); }
}

function clearFilters() {
  listF = { cust: "", form: "", text: "", bug: "", ngSteps: [], reg: false };
  focusRowId = null;
  fillSelects(); renderList();
}

/* ============================================================
   ③ セル詳細
   ============================================================ */
function unitById(id) { return model.units.find(u => u.id === id); }

function openCell(id) {
  const u = unitById(id); if (!u) return;
  cellUnitId = id; cellMode = u.st === "?" ? "" : u.st; cellBug = u.bug;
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

function bugListHtml(stepLabel, cur, allowNone) {
  const ch = C.bugChoices(bugs, stepLabel);
  const item = b => `<button type="button" role="option" aria-selected="${cur === b.id}" class="${cur === b.id ? "on" : ""}" data-bug="${b.id}"><span class="id">${b.id}</span><span class="ti">${esc(b.title)}</span><span class="meta">${esc(b.status)}${b.owner ? " ・ " + esc(b.owner) : ""}</span></button>`;
  let h = "";
  if (allowNone) h += `<button type="button" role="option" aria-selected="${!cur}" class="${!cur ? "on" : ""}" data-bug=""><span class="id">—</span><span class="ti">バグIDなし</span></button>`;
  if (ch.match.length) h += `<div class="grp match">発生起因＝${esc(stepLabel)}</div>` + ch.match.map(item).join("");
  if (ch.rest.length) h += `<div class="grp">${ch.match.length ? "その他の工程" : "未完了のバグ"}</div>` + ch.rest.map(item).join("");
  if (!ch.match.length && !ch.rest.length) h += `<div class="grp">「${C.BUG_SHEET}」シートに未完了のバグがありません</div>`;
  // 現在のIDが完了済み・存在しない場合も選べるように残す
  if (cur && !ch.match.concat(ch.rest).some(b => b.id === cur)) {
    h += `<div class="grp">現在のID</div><button type="button" role="option" aria-selected="true" class="on" data-bug="${cur}"><span class="id">${cur}</span><span class="ti">${esc(bugTitle(cur) || "（バグシートに無し）")}</span><span class="meta">${esc((bugs.find(b => b.id === cur) || {}).status || "")}</span></button>`;
  }
  return h;
}

function renderCell() {
  const u = unitById(cellUnitId); if (!u) { closeCell(); return; }
  const el = document.getElementById("cell-sheet");
  const docNote = u.step.level === "doc" ? `帳票内の${u.group.rows.length}商品に反映` : esc(u.products[0]);
  const plan = C.planChange(u, cellMode, cellBug, new Date());
  const warn = plan && plan.regression ? `<div class="warn" role="note">OKだったセルがNGになります（OK→NG として記録）</div>` : "";
  const hist = el.querySelector(".hist");
  el.innerHTML =
    `<div class="p-title"><div><span class="t1" id="cell-title">${esc(u.step.label)} ・ ${esc(u.cust)} 帳票${esc(u.docId)}</span><span class="t2">セル ${u.id} ・ ${docNote}</span></div><button class="close-x" aria-label="閉じる" onclick="closeCell()">✕</button></div>` +
    `<div class="modes" style="--n:3">` +
      `<button class="m-ok${cellMode === "OK" ? " on" : ""}" data-mode="OK">OK</button>` +
      `<button class="m-ng${cellMode === "NG" ? " on" : ""}" data-mode="NG">NG</button>` +
      `<button class="m-none${cellMode === "" ? " on" : ""}" data-mode="">未</button></div>` +
    (cellMode === "NG" ? `<div class="fld"><div class="fld-head"><b>バグID</b><span>「${C.BUG_SHEET}」シート・完了以外</span></div><div class="buglist" role="listbox" aria-label="バグID">${bugListHtml(u.step.label, cellBug, true)}</div></div>` : "") +
    `<label class="fld">変更理由（セルのコメントに残る）<input id="cell-reason" placeholder="例：再確認の結果"></label>` +
    warn +
    `<button class="btn-primary" id="cell-save"${plan ? "" : " disabled"}>${plan ? "書き込む（" + esc(plan.before) + " → " + esc(plan.after) + "）" : "変更なし"}</button>` +
    `<div class="hist">${hist ? hist.innerHTML : "<h3>履歴（セルのコメント）</h3><div class='muted'>読み込み中…</div>"}</div>`;
  el.querySelector(".modes").onclick = e => {
    const b = e.target.closest("button"); if (!b) return;
    const reason = document.getElementById("cell-reason").value;
    cellMode = b.dataset.mode; if (cellMode !== "NG") cellBug = null; else if (cellBug === null) cellBug = u.bug;
    renderCell(); document.getElementById("cell-reason").value = reason;
  };
  const bl = el.querySelector(".buglist");
  if (bl) bl.onclick = e => {
    const b = e.target.closest("button"); if (!b) return;
    const reason = document.getElementById("cell-reason").value;
    cellBug = b.dataset.bug ? +b.dataset.bug : null;
    renderCell(); document.getElementById("cell-reason").value = reason;
  };
  document.getElementById("cell-save").onclick = async () => {
    const p = C.planChange(u, cellMode, cellBug, new Date());
    if (!p) return;
    const ok = await applyChanges([p], document.getElementById("cell-reason").value.trim());
    if (ok) {
      toast(`${u.id} を ${p.after} にしました${p.regression ? "（OK→NG）" : ""}。`);
      renderSummary(); fillSelects(); renderList(); renderCell(); loadCellHistory(u); pushDashboard();
    }
  };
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
    const dot = /【OK→NG】/.test(txt) ? "reg" : /→\s*NG/.test(txt) ? "ng" : /→\s*OK/.test(txt) ? "ok" : "";
    const when = x.date ? C.fmtDate(new Date(x.date)) : "";
    return `<div class="ev"><div class="dotcol"><span class="dot ${dot}"></span>${i < ev.length - 1 ? '<span class="line"></span>' : ""}</div>` +
      `<div class="body"><span>${esc(txt.replace(/^\[進捗\]\s*/, ""))}</span><span class="when">${esc(when)}${x.author ? " ・ " + esc(x.author) : ""}</span></div></div>`;
  }).join("");
}

/* ============================================================
   ④ 一括変更
   ============================================================ */
function openBulk() {
  closeCell();
  document.getElementById("view-list").hidden = true;
  document.getElementById("view-bulk").hidden = false;
  fillSelects();
  renderBulk();
}
function closeBulk() {
  document.getElementById("view-bulk").hidden = true;
  document.getElementById("view-list").hidden = false;
  renderList();
}

function renderBulk() {
  const step = C.STEPS.find(s => s.key === bulkF.step);
  // 工程
  const seg = document.getElementById("b-steps");
  seg.innerHTML = C.STEPS.map(s => `<button class="${s.key === bulkF.step ? "on" : ""}" data-step="${s.key}" aria-pressed="${s.key === bulkF.step}">${s.short}</button>`).join("");
  seg.onclick = e => {
    const b = e.target.closest("button"); if (!b || b.dataset.step === bulkF.step) return;
    bulkF.step = b.dataset.step; bulkSel.clear(); bulkBug = null; renderBulk();
  };
  // 状態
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
  // 絞り込みで見えなくなった選択は外す
  const visible = new Set(list.map(u => u.id));
  Array.from(bulkSel).forEach(id => { if (!visible.has(id)) bulkSel.delete(id); });

  document.getElementById("bulk-count").innerHTML = `③ 選択：${list.length}件中 <b style="color:#0e7a5a">${bulkSel.size}件</b>`;
  document.getElementById("bulk-unit-note").textContent = step.level === "doc" ? "帳票ごとに1行" : "商品ごとに1行";
  const box = document.getElementById("bulk-table");
  if (!list.length) { box.innerHTML = `<div class="empty">条件に合うセルがありません。</div>`; }
  else {
    const all = list.every(u => bulkSel.has(u.id));
    let h = `<table class="t bulk"><thead><tr><th scope="col" style="width:10%"><input type="checkbox" id="b-all" aria-label="表示中をすべて選択"${all ? " checked" : ""}></th><th scope="col" style="width:20%">顧客名</th><th scope="col" style="width:12%">帳票ID</th><th scope="col" style="width:40%">商品名</th><th scope="col" style="width:18%">${esc(step.label)}</th></tr></thead><tbody>`;
    list.forEach(u => {
      const sel = bulkSel.has(u.id), reg = C.isRegression(u);
      const cls = u.st === "OK" ? "st-ok" : u.st === "NG" ? (reg ? "st-reg" : "st-ng") : "st-none";
      const prod = u.products.length > 1 ? u.products[0] + ` ほか${u.products.length - 1}件` : u.products[0];
      h += `<tr class="${sel ? "sel" : ""}" data-unit="${u.id}"><td class="c"><input type="checkbox" aria-label="${esc(u.id)}を選択"${sel ? " checked" : ""}></td><td>${esc(u.cust)}</td><td>${esc(u.docId)}</td><td title="${esc(u.products.join("、"))}">${esc(prod)}</td><td class="${cls}">${reg ? "↘" : ""}${esc(C.stateLabel(u.st, u.bug))}</td></tr>`;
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

function renderBulkPanel(step) {
  const panel = document.getElementById("bulk-panel");
  if (!bulkSel.size) { panel.hidden = true; return; }
  panel.hidden = false;
  const units = Array.from(bulkSel).map(unitById).filter(Boolean);
  const now = new Date();
  const plans = bulkModeSet ? units.map(u => C.planChange(u, bulkMode, bulkBug, now)).filter(Boolean) : [];
  const regs = plans.filter(p => p.regression).length;
  const skipped = bulkModeSet ? units.length - plans.length : 0;
  const reasonEl = document.getElementById("bulk-reason");
  const reason = reasonEl ? reasonEl.value : "";
  const cnt = { OK: 0, NG: 0, "": 0 }; units.forEach(u => { cnt[u.st === "?" ? "" : u.st]++; });
  const needBug = bulkModeSet && (bulkMode === "NG" || bulkMode === "ID");
  panel.innerHTML =
    `<div class="p-title"><div><span class="t1">④ 選択した${units.length}件の「${esc(step.label)}」を変更</span><span class="t2">現在：OK ${cnt.OK} ・ NG ${cnt.NG} ・ 未 ${cnt[""]}</span></div></div>` +
    `<div class="modes" style="--n:4">` +
      `<button class="m-ok${bulkModeSet && bulkMode === "OK" ? " on" : ""}" data-mode="OK">OK</button>` +
      `<button class="m-ng${bulkModeSet && bulkMode === "NG" ? " on" : ""}" data-mode="NG">NG</button>` +
      `<button class="m-none${bulkModeSet && bulkMode === "" ? " on" : ""}" data-mode="">未</button>` +
      `<button class="m-id${bulkModeSet && bulkMode === "ID" ? " on" : ""}" data-mode="ID">IDのみ変更</button></div>` +
    (needBug ? `<div class="fld"><div class="fld-head"><b>バグID</b><span>「${C.BUG_SHEET}」シート・完了以外</span></div><div class="buglist" role="listbox" aria-label="バグID">${bugListHtml(step.label, bulkBug, true)}</div></div>` : "") +
    `<label class="fld">変更理由（セルのコメントに残る）<input id="bulk-reason" placeholder="例：同じ変換定義の商品も漏れていた"></label>` +
    (regs ? `<div class="warn" role="note">OKだった${regs}件がNGになり、OK→NG として記録されます</div>` : "") +
    (skipped && bulkModeSet ? `<div class="muted" style="font-size:11px">変更不要・対象外：${skipped}件${bulkMode === "ID" ? "（IDのみ変更はNGのセルが対象）" : ""}</div>` : "") +
    `<button class="btn-primary" id="bulk-save"${plans.length ? "" : " disabled"}>${!bulkModeSet ? "変更内容を選んでください" : plans.length ? plans.length + "件に書き込む" : "変更なし"}</button>`;
  document.getElementById("bulk-reason").value = reason;
  panel.querySelector(".modes").onclick = e => {
    const b = e.target.closest("button"); if (!b) return;
    bulkMode = b.dataset.mode; bulkModeSet = true;
    if (bulkMode !== "NG" && bulkMode !== "ID") bulkBug = null;
    renderBulkPanel(step);
  };
  const bl = panel.querySelector(".buglist");
  if (bl) bl.onclick = e => { const b = e.target.closest("button"); if (!b) return; bulkBug = b.dataset.bug ? +b.dataset.bug : null; renderBulkPanel(step); };
  document.getElementById("bulk-save").onclick = async () => {
    const ps = units.map(u => C.planChange(u, bulkMode, bulkBug, new Date())).filter(Boolean);
    if (!ps.length) return;
    const ok = await applyChanges(ps, document.getElementById("bulk-reason").value.trim());
    if (ok) {
      toast(`${ps.length}件を書き込みました${ps.some(p => p.regression) ? "（OK→NG " + ps.filter(p => p.regression).length + "件）" : ""}。`);
      bulkSel.clear(); bulkModeSet = false; bulkBug = null;
      renderSummary(); fillSelects(); renderBulk(); pushDashboard();
    }
  };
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
    bug: u.bug, bugTitle: u.bug ? bugTitle(u.bug) : "", reg: C.isRegression(u), flip: u.flip, lastOK: u.lastOK,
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
  if (!document.getElementById("view-bulk").hidden) closeBulk();
  listF = { cust: u.cust, form: "", text: "", bug: "", ngSteps: [], reg: false };
  focusRowId = u.row.id;
  fillSelects(); renderList();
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
    ["", 57, 16, "ハモンホルダーナイフセット アサヒ", "OK", "OK", "OK", "", "NG（2）", "", "", ""],
  ];
  const h = [];
  h[7] = []; h[7][5] = "2026/12/05 15:10";   // 帳票24 個数（J8）：以前はOK → OK→NG の例
  h[8] = []; h[8][4] = "2026/12/04 11:00";   // 帳票57 商品名（I9）：以前はOK → OK→NG の例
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
