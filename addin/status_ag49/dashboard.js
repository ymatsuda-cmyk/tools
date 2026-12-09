/* ============================================================
 * 進捗（AG-49） ダッシュボード dashboard.js
 * タスクペイン（progress.js）からデータを受け取って描画するだけ。
 * Excel には触らない。行クリックはタスクペインへ通知する。
 *   Excel内：Office ダイアログ（messageParent / DialogParentMessageReceived）
 *   デモ   ：iframe（window.postMessage）
 * ============================================================ */
"use strict";
(function () {
  const embed = /[?&]embed=1/.test(location.search) || !window.Office;
  let data = null;
  let f = { cust: "", form: "", heat: null }; // heat: {cust, stepKey}

  function send(o) {
    const s = JSON.stringify(o);
    if (embed) { if (window.parent !== window) window.parent.postMessage(s, "*"); return; }
    try { Office.context.ui.messageParent(s); } catch (e) { console.warn(e); }
  }
  function receive(raw) {
    let m; try { m = JSON.parse(raw); } catch (e) { return; }
    if (m.t === "data") { data = m.payload; render(); }
  }

  if (embed) {
    window.addEventListener("message", e => { if (typeof e.data === "string") receive(e.data); });
  } else {
    Office.onReady(() => {
      try {
        Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, arg => receive(arg.message));
      } catch (e) { console.warn(e); }
      send({ t: "ready" });
    });
  }

  const $ = id => document.getElementById(id);
  const esc = s => String(s === null || s === undefined ? "" : s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));

  $("d-close").onclick = () => send({ t: "close" });
  $("d-cust").onchange = e => { f.cust = e.target.value; render(); };
  $("d-form").onchange = e => { f.form = e.target.value; render(); };
  $("ng-clear").onclick = () => { f.heat = null; render(); };
  document.addEventListener("click", e => {
    const tr = e.target.closest("tr[data-id]"); if (tr) { send({ t: "jump", id: tr.dataset.id }); return; }
    const hb = e.target.closest("button[data-hc]");
    if (hb) {
      const k = { cust: hb.dataset.hc, stepKey: hb.dataset.hs };
      f.heat = (f.heat && f.heat.cust === k.cust && f.heat.stepKey === k.stepKey) ? null : k;
      render();
    }
  });

  function pass(x) { return (!f.cust || x.cust === f.cust) && (!f.form || String(x.formId) === String(f.form)); }

  function render() {
    if (!data) return;
    $("wait").hidden = true; $("main").hidden = false;
    $("gen").textContent = `${data.sheet} ・ ${data.generated} 時点${data.demo ? " ・ DEMO" : ""}`;
    const opt = (list, cur) => `<option value="">すべて</option>` + list.map(v => `<option${String(v) === String(cur) ? " selected" : ""}>${esc(v)}</option>`).join("");
    $("d-cust").innerHTML = opt(data.custs, f.cust);
    $("d-form").innerHTML = opt(data.forms, f.form);
    renderKpi(); renderChart(); renderBars(); renderReg(); renderHeat(); renderNg();
  }

  function renderKpi() {
    const t = data.total;
    const log = data.log || [];
    const prev = log.length >= 2 ? log[log.length - 2] : null;
    const prevRate = prev && prev[1] ? Math.round((prev[2] + prev[3]) / prev[1] * 100) : null;
    const diff = prevRate === null ? "" : `前回記録比 ${t.rate - prevRate >= 0 ? "+" : ""}${t.rate - prevRate}pt`;
    const ngIds = Array.from(new Set([].concat.apply([], data.ngList.map(x => x.bugs || [])))).sort((a, b) => a - b);
    const noneDoc = data.steps.filter(s => s.none).map(s => `${s.label} ${s.none}`).slice(0, 2).join("・");
    $("kpis").innerHTML =
      kpi("進捗率（OK+NG／全チェック）", t.rate + "%", diff) +
      kpi("NG", t.ng, ngIds.length ? "バグID " + ngIds.join("・") : "バグIDなし") +
      kpi("↘ OK→NG（直近" + data.recentDays + "日）", t.regRecent, "現在OK→NGのセル 計" + t.reg, "reg") +
      kpi("未入力", t.none, noneDoc ? "うち " + noneDoc : "") +
      kpi("対象", `${t.docs}<span style="font-size:13px;font-weight:normal"> 帳票 ／ </span>${t.items}<span style="font-size:13px;font-weight:normal"> 商品</span>`, `顧客 ${data.custs.length} ・ 様式 ${t.forms}`);
  }
  function kpi(l, v, s, cls) { return `<div class="kpi ${cls || ""}"><span class="l">${esc(l)}</span><span class="v">${v}</span><span class="s">${esc(s || "")}</span></div>`; }

  function renderChart() {
    const log = data.log || [];
    if (log.length < 1) { $("chart").innerHTML = `<div class="empty">まだ記録がありません（タスクペインを開くたびに当日分を記録します）</div>`; return; }
    const W = 640, H = 220, L = 36, R = 16, T = 12, B = 28;
    const maxV = Math.max(1, ...log.map(r => r[1]));
    const x = i => log.length === 1 ? (L + W - R) / 2 : L + (W - L - R) * i / (log.length - 1);
    const y = v => T + (H - T - B) * (1 - v / maxV);
    const line = (vals, color, w) => `<polyline fill="none" stroke="${color}" stroke-width="${w}" stroke-linejoin="round" points="${vals.map((v, i) => x(i).toFixed(1) + "," + y(v).toFixed(1)).join(" ")}"/>` +
      vals.map((v, i) => `<circle cx="${x(i).toFixed(1)}" cy="${y(v).toFixed(1)}" r="${log.length > 20 ? 1.5 : 3}" fill="${color}"><title>${esc(log[i][0])}：${v}</title></circle>`).join("");
    const step = Math.max(1, Math.ceil(log.length / 9));
    const labels = log.map((r, i) => (i % step === 0 || i === log.length - 1) ? `<text x="${x(i).toFixed(1)}" y="${H - 8}" font-size="10" fill="#6b7280" text-anchor="middle">${esc(String(r[0]).slice(5))}</text>` : "").join("");
    const last = log[log.length - 1];
    $("chart").innerHTML = `<svg viewBox="0 0 ${W} ${H}" width="100%" role="img" aria-label="入力済み・NG・OK→NGの日次推移">` +
      `<line x1="${L}" y1="${y(maxV)}" x2="${W - R}" y2="${y(maxV)}" stroke="#9ca3af" stroke-dasharray="4 4"/>` +
      `<text x="${L - 6}" y="${y(maxV) + 4}" font-size="10" fill="#6b7280" text-anchor="end">${maxV}</text>` +
      `<line x1="${L}" y1="${y(0)}" x2="${W - R}" y2="${y(0)}" stroke="#e5e7eb"/>` +
      `<text x="${L - 6}" y="${y(0) + 4}" font-size="10" fill="#6b7280" text-anchor="end">0</text>` +
      line(log.map(r => r[2] + r[3]), "#15803d", 2.5) + line(log.map(r => r[3]), "#ea580c", 2) + line(log.map(r => r[5] || 0), "#b91c1c", 1.5) +
      labels + `<text x="${W - R}" y="${y(last[2] + last[3]) - 8}" font-size="11" font-weight="bold" fill="#166534" text-anchor="end">${last[2] + last[3]}</text></svg>`;
  }

  function renderBars() {
    $("bars").innerHTML = data.steps.map(s => {
      const ok = s.total ? s.ok / s.total * 100 : 0, ng = s.total ? s.ng / s.total * 100 : 0;
      const n = s.ng ? `<span class="n ng">NG ${s.ng}${s.reg ? "（↘" + s.reg + "）" : ""}</span>` : s.none ? `<span class="n">未 ${s.none}</span>` : `<span class="n">${s.ok}/${s.total}</span>`;
      return `<div class="b"><span class="lb">${esc(s.label)}</span><div class="tr" role="img" aria-label="${esc(s.label)} OK ${s.ok} NG ${s.ng} 未 ${s.none}"><div class="ok" style="width:${ok}%"></div><div class="ng" style="width:${ng}%"></div></div>${n}</div>`;
    }).join("");
  }

  function renderReg() {
    const list = data.regList.filter(pass);
    $("reg-note").textContent = `非表示列の「OK→NG日時」が直近${data.recentDays}日のもの ・ 行クリックでセルを開く`;
    if (!list.length) { $("reg").innerHTML = `<div class="empty">ありません。</div>`; return; }
    $("reg").innerHTML = `<table><thead><tr><th>OK→NG日時</th><th>顧客名</th><th>帳票ID</th><th>商品名</th><th>工程</th><th>変化</th><th>バグ</th></tr></thead><tbody>` +
      list.map(x => `<tr data-id="${esc(x.id)}"><td>${esc(x.flip)}</td><td>${esc(x.cust)}</td><td>${esc(x.docId)}</td><td>${esc(x.product)}</td><td>${esc(x.step)}</td><td><span class="okc">OK</span>（${esc(String(x.lastOK).slice(5, 10))}）→ <span class="reg">${x.bug ? "NG（" + esc(x.bug) + "）" : "NG"}</span></td><td>${esc(x.bugTitle)}</td></tr>`).join("") + `</tbody></table>`;
  }

  function renderHeat() {
    const custs = data.custs.filter(c => !f.cust || c === f.cust);
    const defs = data.stepDefs;
    let h = `<div class="heat" style="grid-template-columns:90px repeat(${defs.length}, minmax(0,1fr))"><span></span>` + defs.map(s => `<span class="hd">${esc(s.short)}</span>`).join("");
    custs.forEach(c => {
      h += `<span class="cn" title="${esc(c)}">${esc(c)}</span>`;
      defs.forEach(s => {
        const v = (data.heat[c] || {})[s.key] || { ng: 0, none: 0, total: 0 };
        const cls = v.ng >= 2 ? "h2" : v.ng === 1 ? "h1" : (v.none && v.none === v.total) ? "u" : "z";
        const sel = f.heat && f.heat.cust === c && f.heat.stepKey === s.key;
        const label = v.ng ? v.ng : (v.none && v.none === v.total) ? "未" : "0";
        h += `<button class="${cls}${sel ? " sel" : ""}" data-hc="${esc(c)}" data-hs="${s.key}" aria-pressed="${!!sel}" aria-label="${esc(c)} ${esc(s.label)} NG ${v.ng}">${label}</button>`;
      });
    });
    $("heat").innerHTML = h + `</div>`;
    $("heat-sel").textContent = f.heat ? `選択中：${f.heat.cust} × ${(defs.find(s => s.key === f.heat.stepKey) || {}).label}` : "";
  }

  function renderNg() {
    let list = data.ngList.filter(pass);
    if (f.heat) list = list.filter(x => x.cust === f.heat.cust && x.stepKey === f.heat.stepKey);
    $("ng-count").textContent = `${data.ngList.length}件中 ${list.length}件`;
    $("ng-clear").hidden = !f.heat;
    if (!list.length) { $("ng").innerHTML = `<div class="empty">NGはありません。</div>`; return; }
    $("ng").innerHTML = `<table><thead><tr><th>顧客名</th><th>帳票ID</th><th>様式ID</th><th>商品名</th><th>工程</th><th>バグID</th><th>タイトル</th></tr></thead><tbody>` +
      list.map(x => `<tr data-id="${esc(x.id)}"><td>${esc(x.cust)}</td><td>${esc(x.docId)}</td><td>${esc(x.formId)}</td><td>${esc(x.product)}</td><td class="${x.reg ? "reg" : "ng"}">${x.reg ? "↘" : ""}${esc(x.step)}</td><td>${esc(x.bug || "—")}</td><td>${esc(x.bugTitle)}</td></tr>`).join("") + `</tbody></table>`;
  }
})();
