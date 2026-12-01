/* ============================================================
 * pipe-editor.js — 予実①売上の下：案件一覧（受注確定・パイプライン）と編集
 * ------------------------------------------------------------
 * 月次PLの 売上高／売上原価 の下にある 開発(既存)・開発(新規) の行（受注確定・パイプライン）について、
 * 各月のセルのコメントを「案件名：金額（税抜）」として読み、一覧（計上月・案件名・金額・状況）にする。
 * 一覧はアコーディオンで開閉。追加・編集・削除・状況の切り替え（受注確定⇔パイプライン）ができる。
 * 保存すると、対象セルのコメントを書き直し、セルの値を 金額の合計×1.1 にして、画面を読み直す。
 * セルに値があってコメントのない月は「内訳なし」として表示し、案件に分けられる。
 * ============================================================ */
(function (global) {
  "use strict";
  const LS = "finance2.pipeEditor";
  const esc = (s) => String(s == null ? "" : s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const yen = (n) => (n == null || !isFinite(n) ? "—" : (n < 0 ? "−" : "") + Math.abs(Math.round(n)).toLocaleString());
  const mLab = (p) => Number(p.slice(5)) + "月";
  const ST = { firm: "受注確定", pipe: "パイプライン" };
  const NONAME = "（内訳なし）";
  const st = { k: "e", filter: "all", open: false, edit: null, del: null, busy: false, addMonth: null, addTo: null };
  try { Object.assign(st, JSON.parse(localStorage.getItem(LS) || "{}"), { edit: null, del: null, busy: false }); } catch (e) {}
  const save = () => { try { localStorage.setItem(LS, JSON.stringify({ k: st.k, filter: st.filter, open: st.open, addTo: st.addTo })); } catch (e) {} };
  let cur = null;

  // 選んだ区分の一覧（月順・受注確定が先）
  function itemsOf(pc, cat, months) {
    const out = [];
    pc.rows.filter(r => r.cat === cat).forEach(row => {
      months.forEach(p => {
        const x = pc.cells[row.id][p];
        if (!x) return;
        if (x.entries.length) x.entries.forEach((e, i) => out.push({ row, p, i, name: e.name, amount: e.amount, key: row.id + "|" + p + "|" + i }));
        else if (x.value) out.push({ row, p, i: -1, pseudo: true, value: x.value, name: NONAME, amount: Math.round(x.value / MonthlySheets.PIPE_TAX), key: row.id + "|" + p + "|x" });
      });
    });
    const so = { firm: 0, pipe: 1 };
    return out.sort((a, b) => months.indexOf(a.p) - months.indexOf(b.p) || so[a.row.status] - so[b.row.status] || a.i - b.i);
  }

  function html(c) {
    const pc = c.pipeCells;
    cur = { c };
    if (!pc || !pc.rows.length) return "";
    const months = c.M.fyMonths(c.fy);
    if (!months.every(p => pc.periods.includes(p))) {
      return `<div class="pe"><p class="muted small">案件一覧は月次PLの年度（${esc(c.M.fyLabel(c.M.fyOf(pc.periods[0])))}）で表示します。</p></div>`;
    }
    // 既存／新規の切り替え（行がある方だけ）
    const ks = ["e", "n"].filter(k => pc.rows.some(r => r.k === k));
    if (!ks.includes(st.k)) st.k = ks[0];
    const K = st.k, KN = { e: "既存", n: "新規" };
    const TAX = MonthlySheets.PIPE_TAX;
    const dis = st.busy || !pc.canWrite ? "disabled" : "";
    const blocks = [{ b: "sales", cat: "s" + K, name: "売上" }, { b: "cost", cat: "c" + K, name: "原価" }].filter(x => pc.rows.some(r => r.cat === x.cat));
    const rowsOfCat = (cat) => pc.rows.filter(r => r.cat === cat).sort((a, b) => (a.status === "firm" ? -1 : 1));
    const badge = (s) => `<span class="pe-st pe-${s}">${ST[s]}</span>`;
    const mSel = (id, val, lock) => `<select id="${id}" class="inp" aria-label="計上月" ${lock ? "disabled" : ""}>${months.map(q => `<option value="${q}" ${q === val ? "selected" : ""}>${mLab(q)}</option>`).join("")}</select>`;
    const stSel = (id, cat, val, lock) => { const ss = rowsOfCat(cat).map(r => r.status); return `<select id="${id}" class="inp" aria-label="状況" ${lock || ss.length < 2 ? "disabled" : ""}>${ss.map(s => `<option value="${s}" ${s === val ? "selected" : ""}>${ST[s]}</option>`).join("")}</select>`; };
    const sumLine = [];

    const blockHtml = (bk) => {
      const all = itemsOf(pc, bk.cat, months);
      const statuses = rowsOfCat(bk.cat).map(r => r.status);
      const tot = (s) => all.filter(x => x.row.status === s).reduce((t, x) => t + x.amount, 0);
      const cnt = (s) => all.filter(x => x.row.status === s).length;
      sumLine.push(`${bk.name} ${statuses.map(s => `${ST[s]} ${yen(tot(s))}`).join("・")}`);
      const list = all.filter(x => st.filter === "all" || x.row.status === st.filter);
      const warns = [];
      rowsOfCat(bk.cat).forEach(row => months.forEach(p => {
        const x = pc.cells[row.id][p];
        if (x && x.entries.length && (x.value || 0) !== x.calc) warns.push({ row, p, x });
      }));
      const rows = list.map(it => {
        if (st.edit === it.key) {
          return `<div class="pe-form" role="group" aria-label="案件の編集">
          ${mSel("pe-ed-m", it.p, it.pseudo)}${stSel("pe-ed-s", bk.cat, it.row.status, it.pseudo)}
          <input id="pe-ed-n" class="inp pe-name" type="text" value="${it.pseudo ? "" : esc(it.name)}" placeholder="案件名" aria-label="案件名">
          <input id="pe-ed-v" class="inp num" type="text" inputmode="numeric" value="${it.amount.toLocaleString()}" aria-label="金額（税抜）">
          <span class="pe-btns">${it.pseudo ? "" : `<button type="button" class="btn sm danger-o" data-pact="del" data-key="${it.key}" ${dis}>削除</button>`}<span class="pe-sp"></span><button type="button" class="btn sm" data-pact="cancel">取消</button><button type="button" class="btn primary sm" data-pact="save-edit" data-key="${it.key}" ${dis}>保存</button></span>
          ${it.pseudo ? `<p class="muted small pe-full">セルの値 ${yen(it.value)}（税込）を案件に分けます。保存するとセルは 金額×${TAX} になります。</p>` : ""}</div>`;
        }
        if (st.del === it.key) {
          return `<div class="pe-tr pe-del"><span class="pe-full">${mLab(it.p)}「${esc(it.name)}」${yen(it.amount)} を削除しますか？</span><span class="pe-btns"><button type="button" class="btn sm danger" data-pact="del-yes" data-key="${it.key}" ${dis}>削除する</button><button type="button" class="btn sm" data-pact="cancel">やめる</button></span></div>`;
        }
        return `<div class="pe-tr ${it.pseudo ? "pe-pseudo" : ""}">
        <span>${mLab(it.p)}</span>
        <span class="pe-n">${esc(it.name)}${it.pseudo ? `<small class="muted block">コメントなし（セル ${yen(it.value)}）</small>` : ""}</span>
        <span class="num">${it.pseudo ? `<span class="muted">(${yen(it.amount)})</span>` : yen(it.amount)}</span>
        <span>${badge(it.row.status)}</span>
        <button type="button" class="icon-sm" data-pact="edit" data-key="${it.key}" title="${it.pseudo ? "案件に分ける" : "編集・削除"}" aria-label="${it.pseudo ? mLab(it.p) + "の内訳を入れる" : esc(it.name) + "を編集"}" ${dis}>✎</button></div>`;
      }).join("");
      return `<div class="pe-block pe-${bk.b}">
    <div class="pe-bh"><span class="pe-bt">${bk.name}</span><span class="muted small">${statuses.map(s => `${ST[s]} ${cnt(s)}件 ${yen(tot(s))}円`).join("・")}</span></div>
    ${warns.map(w => `<div class="pe-warn">${mLab(w.p)} ${ST[w.row.status]}：セル ${yen(w.x.value)} がコメントの合計×${TAX}（${yen(w.x.calc)}）と合っていません。<button type="button" class="link" data-pact="sync" data-row="${w.row.id}" data-p="${w.p}" ${dis}>セルを合わせる</button></div>`).join("")}
    <div class="pe-table">
      <div class="pe-tr pe-th"><span>計上月</span><span>案件名</span><span class="num">金額（税抜）</span><span>状況</span><span></span></div>
      ${rows || `<p class="muted small pe-empty">該当する案件はありません。</p>`}
    </div>
  </div>`;
    };
    const body = blocks.map(blockHtml).join("");
    // 追加：区分・状況（ある行だけ）
    const targets = blocks.flatMap(bk => rowsOfCat(bk.cat).map(r => ({ id: r.id, label: `${bk.name}・${ST[r.status]}` })));
    const addTo = targets.some(t => t.id === st.addTo) ? st.addTo : (targets.find(t => /^s.:pipe$/.test(t.id)) || targets[0]).id;
    const addMonth = st.addMonth && months.includes(st.addMonth) ? st.addMonth : months[0];
    const fbtn = (v, t) => `<button type="button" class="${st.filter === v ? "on" : ""}" data-pact="filter" data-v="${v}">${t}</button>`;
    const anyStatus = (s) => pc.rows.some(r => r.k === K && r.status === s);
    return `<details class="pe" data-pact-acc ${st.open ? "open" : ""}>
  <summary><span class="pe-h">案件一覧（開発${KN[K]}）</span><span class="pe-sum-r">${sumLine.join("　")}<small>（税抜）</small></span></summary>
  <div class="pe-body">
  <div class="pe-bar">
    <div class="seg" role="group" aria-label="既存・新規">${ks.map(k => `<button type="button" class="${k === K ? "on" : ""}" data-pact="k" data-v="${k}" aria-pressed="${k === K}">開発${KN[k]}</button>`).join("")}</div>
    <div class="seg" role="group" aria-label="状況で絞り込み">${fbtn("all", "すべて")}${anyStatus("firm") ? fbtn("firm", "受注確定") : ""}${anyStatus("pipe") ? fbtn("pipe", "パイプライン") : ""}</div>
  </div>
  ${body}
  <div class="pe-form pe-add" role="group" aria-label="案件の追加">
    ${mSel("pe-add-m", addMonth)}
    <select id="pe-add-t" class="inp" aria-label="区分・状況">${targets.map(t => `<option value="${t.id}" ${t.id === addTo ? "selected" : ""}>${esc(t.label)}</option>`).join("")}</select>
    <input id="pe-add-n" class="inp pe-name" type="text" placeholder="案件名" aria-label="案件名">
    <input id="pe-add-v" class="inp num" type="text" inputmode="numeric" placeholder="金額（税抜）" aria-label="金額（税抜）">
    <span class="pe-btns"><span class="pe-sp"></span><button type="button" class="btn primary sm" data-pact="add" ${dis}>追加（開発${KN[K]}）</button></span>
  </div>
  ${!pc.canWrite ? `<p class="small t-amber">このExcelではコメントを書き込めないため、表示だけになります（ExcelApi 1.10以上が必要）。</p>` : ""}
  ${st.busy ? `<p class="muted small">Excelに書き込んでいます…</p>` : ""}
  <p class="muted small">月次PL（${esc(pc.sheetName)}）の ${blocks.map(bk => rowsOfCat(bk.cat).map(r => `${bk.name}${ST[r.status]}＝${r.r + 1}行目`).join("・")).join("・")}。金額は税抜、セル＝月の合計×${TAX}（円未満四捨五入）。保存するとそのセルのコメントを「案件名：金額」で書き直します。状況を変えると受注確定とパイプラインの行の間で移します。</p>
  </div>
</details>`;
  }

  const num = (s) => { const t = String(s || "").replace(/[,，\s円¥￥]/g, "").replace(/^[−△▲]/, "-"); const v = Number(t); return t !== "" && isFinite(v) ? Math.round(v) : null; };
  const $ = (id) => document.getElementById(id);
  const toast = (m, err) => cur && cur.c.toast && cur.c.toast(m, err);

  async function write(changes) {
    const c = cur.c, pc = c.pipeCells;
    st.busy = true; Yojitsu.refresh();
    try {
      for (const ch of changes) {
        const x = pc.cells[ch.row][ch.p];
        await MonthlySheets.writePipeCell(pc.sheetName, x.r, x.c, ch.entries, x.memo);
      }
      st.edit = null; st.del = null;
      toast(changes.map(ch => `${mLab(ch.p)} ${ST[ch.row.split(":")[1]]}`).join("・") + " を更新しました");
    } catch (e) {
      console.error(e);
      toast("Excelに書き込めませんでした：" + (e.message || e), true);
    }
    st.busy = false;
    if (c.reload) await c.reload(); else Yojitsu.refresh();
  }

  document.addEventListener("toggle", (e) => {
    const t = e.target;
    if (t && t.matches && t.matches("details[data-pact-acc]")) { st.open = t.open; save(); }
  }, true);

  document.addEventListener("click", async (e) => {
    const b = e.target.closest("[data-pact]");
    if (!b || b.disabled || !cur) return;
    const pc = cur.c.pipeCells; if (!pc) return;
    const key = b.dataset.key || "";
    const [rowId, kp, ki] = key.split("|");
    const pseudo = ki === "x", idx = Number(ki);
    const copy = (row, p) => (pc.cells[row] && pc.cells[row][p] ? pc.cells[row][p].entries.map(x => Object.assign({}, x)) : []);
    // コメントのないセルに値があれば「内訳なし」として残す（追加でセルの値が消えないように）
    const withPseudo = (row, p) => { const x = pc.cells[row] && pc.cells[row][p]; const a = copy(row, p); if (x && !x.entries.length && x.value) a.unshift({ name: NONAME, amount: Math.round(x.value / MonthlySheets.PIPE_TAX) }); return a; };
    const catOf = rowId ? rowId.split(":")[0] : null;
    switch (b.dataset.pact) {
      case "k": st.k = b.dataset.v; st.edit = null; st.del = null; save(); Yojitsu.refresh(); break;
      case "filter": st.filter = b.dataset.v; save(); Yojitsu.refresh(); break;
      case "edit": st.edit = key; st.del = null; Yojitsu.refresh(); { const n = $("pe-ed-n"); if (n) n.focus(); } break;
      case "del": st.del = key; st.edit = null; Yojitsu.refresh(); break;
      case "cancel": st.edit = null; st.del = null; Yojitsu.refresh(); break;
      case "del-yes": { const a = copy(rowId, kp); a.splice(idx, 1); await write([{ row: rowId, p: kp, entries: a }]); break; }
      case "save-edit": {
        const name = $("pe-ed-n").value.trim() || (pseudo ? NONAME : "（名称なし）"), v = num($("pe-ed-v").value);
        if (v == null) { toast("金額を数字で入れてください", true); break; }
        if (pseudo) { await write([{ row: rowId, p: kp, entries: [{ name, amount: v }] }]); break; }
        const to = $("pe-ed-m").value, toRow = catOf + ":" + ($("pe-ed-s").value || rowId.split(":")[1]);
        if (to === kp && toRow === rowId) { const a = copy(rowId, kp); a[idx] = { name, amount: v }; await write([{ row: rowId, p: kp, entries: a }]); }
        else {
          if (!pc.cells[toRow]) { toast("移動先の行がありません", true); break; }
          const a = copy(rowId, kp); a.splice(idx, 1);
          const t = withPseudo(toRow, to); t.push({ name, amount: v });
          await write([{ row: rowId, p: kp, entries: a }, { row: toRow, p: to, entries: t }]);
        }
        break;
      }
      case "add": {
        const to = $("pe-add-m").value, toRow = $("pe-add-t").value, name = $("pe-add-n").value.trim(), v = num($("pe-add-v").value);
        if (!name) { toast("案件名を入れてください", true); break; }
        if (v == null) { toast("金額を数字で入れてください", true); break; }
        if (!pc.cells[toRow]) { toast("追加先の行がありません", true); break; }
        st.addMonth = to; st.addTo = toRow; save();
        const t = withPseudo(toRow, to); t.push({ name, amount: v });
        await write([{ row: toRow, p: to, entries: t }]);
        break;
      }
      case "sync": { const r = b.dataset.row, p = b.dataset.p; await write([{ row: r, p, entries: copy(r, p) }]); break; }
    }
  });
  document.addEventListener("keydown", (e) => {
    if (e.key !== "Enter" || !e.target || !e.target.id) return;
    const id = e.target.id;
    const btn = id.startsWith("pe-add-") ? document.querySelector('[data-pact="add"]') : id.startsWith("pe-ed-") ? document.querySelector('[data-pact="save-edit"]') : null;
    if (btn) { e.preventDefault(); btn.click(); }
  });

  global.PipeEditor = { html, state: st };
})(window);
